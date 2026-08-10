import {
  number, sum, isSourceActive, tankKey, baselineTankUnpumpable,
  calculateHydraulic, getTankTypeProfile, scenarioValue, summarizeTanks, groupTankImpact,
  simulatePumpOptions
} from './core.js';

const STORAGE = {
  database: 'unpump.database.v2',
  scenario: 'unpump.scenario.v2',
  engineering: 'unpump.engineering.v2',
  databaseMeta: 'unpump.database-meta.v2'
};

const FIELD_MAP = {
  'Plant': 'plant',
  'Plant name 1': 'plantNameTh',
  'Plant name 2': 'plantNameEn',
  'Material': 'material',
  'Product': 'product',
  'Sloc.': 'sloc',
  'Status': 'status',
  'Capacity Unit': 'unit',
  'Capacity 100 %': 'capacity100',
  'Legal Capacity (90%Oil, 85%LPG)': 'legalCapacity',
  'Unpumpable Quantity': 'unpumpableQuantity',
  'Unpumpable %': 'unpumpablePct',
  'Dead Stock': 'deadStock',
  'Tank Unpumpable': 'tankUnpumpable',
  'Tank Type': 'tankType'
};

const FIELD_EXPORT = Object.fromEntries(Object.entries(FIELD_MAP).map(([header, field]) => [field, header]));
const NUMERIC_FIELDS = new Set(['capacity100', 'legalCapacity', 'unpumpableQuantity', 'unpumpablePct', 'deadStock', 'tankUnpumpable']);
const PAGE_SIZE = 30;

const state = {
  defaultTanks: [],
  tanks: [],
  loading: null,
  scenario: loadJson(STORAGE.scenario, {}),
  engineering: loadJson(STORAGE.engineering, {}),
  databaseMeta: loadJson(STORAGE.databaseMeta, null),
  view: 'dashboard',
  tankPage: 1,
  selectedTankId: null,
  materialChart: null,
  diagramFocus: null
};

const $ = selector => document.querySelector(selector);
const $$ = selector => [...document.querySelectorAll(selector)];
const fmt = (value, digits = 0) => number(value).toLocaleString('th-TH', { maximumFractionDigits: digits, minimumFractionDigits: digits });
const fmtCompact = value => {
  const v = number(value);
  if (Math.abs(v) >= 1e9) return `${fmt(v / 1e9, 2)} พันล้าน`;
  if (Math.abs(v) >= 1e6) return `${fmt(v / 1e6, 2)} ล้าน`;
  if (Math.abs(v) >= 1e3) return `${fmt(v / 1e3, 1)} พัน`;
  return fmt(v, 0);
};
const fmtML = value => fmt(number(value) / 1e6, 2);
const escapeHtml = value => String(value ?? '').replace(/[&<>'"]/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' })[char]);
const sourceActive = tank => isSourceActive(tank);
const scenarioActive = tank => state.scenario[tank.recordId] ?? sourceActive(tank);
const proposedValue = tank => scenarioValue(tank, scenarioActive(tank), state.engineering[tank.recordId]);

function loadJson(key, fallback) {
  try {
    const value = localStorage.getItem(key);
    return value ? JSON.parse(value) : fallback;
  } catch {
    return fallback;
  }
}

function saveJson(key, value) {
  try {
    localStorage.setItem(key, JSON.stringify(value));
    return true;
  } catch {
    toast('เบราว์เซอร์ไม่สามารถบันทึกข้อมูลในเครื่องได้', 'error');
    return false;
  }
}

let xlsxPromise;
async function ensureXlsx() {
  if (globalThis.XLSX) return globalThis.XLSX;
  if (!xlsxPromise) {
    xlsxPromise = (async () => {
      if (typeof DecompressionStream === 'undefined') throw new Error('เบราว์เซอร์นี้เก่าเกินไปสำหรับการอ่าน Excel กรุณาใช้ Chrome หรือ Edge รุ่นปัจจุบัน');
      const response = await fetch('vendor/xlsx.full.min.js.gz');
      if (!response.ok) throw new Error('โหลดตัวอ่าน Excel ไม่สำเร็จ');
      const stream = response.body.pipeThrough(new DecompressionStream('gzip'));
      const source = await new Response(stream).text();
      Function(source)();
      if (!globalThis.XLSX) throw new Error('เริ่มตัวอ่าน Excel ไม่สำเร็จ');
      return globalThis.XLSX;
    })();
  }
  return xlsxPromise;
}

function toast(message, type = '') {
  const item = document.createElement('div');
  item.className = `toast ${type}`;
  item.textContent = message;
  $('#toastRegion').append(item);
  setTimeout(() => item.remove(), 4200);
}

async function loadApp() {
  try {
    const [tankResponse, loadingResponse] = await Promise.all([fetch('data/tanks.json'), fetch('data/loading.json')]);
    if (!tankResponse.ok || !loadingResponse.ok) throw new Error('โหลดข้อมูลไม่สำเร็จ');
    const tankPayload = await tankResponse.json();
    state.loading = await loadingResponse.json();
    state.defaultTanks = normalizeTankRows(tankPayload.rows);
    const stored = loadJson(STORAGE.database, null);
    state.tanks = Array.isArray(stored) && stored.length ? normalizeTankRows(stored) : state.defaultTanks.map(tank => ({ ...tank }));
    if (!state.databaseMeta) state.databaseMeta = { source: tankPayload.meta.source, updatedAt: tankPayload.meta.generatedAt, mode: 'default' };
    reconcileState();
    state.selectedTankId = state.tanks.find(sourceActive)?.recordId ?? state.tanks[0]?.recordId;
    bindEvents();
    populateFilters();
    populateHydraulicPicker();
    populateQueuePlants();
    renderAll();
    routeFromHash();
  } catch (error) {
    document.querySelector('.content').innerHTML = `<article class="panel"><h2>ไม่สามารถเปิดฐานข้อมูลได้</h2><p>${escapeHtml(error.message)}</p></article>`;
  }
}

function normalizeTankRows(rows) {
  return rows.map((row, index) => {
    const normalized = { ...row };
    Object.values(FIELD_MAP).forEach(field => {
      if (NUMERIC_FIELDS.has(field)) normalized[field] = row[field] === '' || row[field] === null || row[field] === undefined ? null : number(row[field], null);
      else normalized[field] = String(row[field] ?? '').trim();
    });
    if (normalized.tankUnpumpable === null) normalized.tankUnpumpable = Math.max(0, number(normalized.unpumpableQuantity) - number(normalized.deadStock));
    normalized.recordId = String(row.recordId || `${tankKey(normalized)}|${row.sourceRow || index + 2}`);
    normalized.sourceRow = row.sourceRow || index + 2;
    return normalized;
  }).filter(row => row.plant && row.sloc && row.material);
}

function reconcileState() {
  const ids = new Set(state.tanks.map(tank => tank.recordId));
  state.scenario = Object.fromEntries(Object.entries(state.scenario).filter(([id]) => ids.has(id)));
  state.engineering = Object.fromEntries(Object.entries(state.engineering).filter(([id]) => ids.has(id)));
  saveJson(STORAGE.scenario, state.scenario);
  saveJson(STORAGE.engineering, state.engineering);
}

function bindEvents() {
  $$('.nav-item').forEach(button => button.addEventListener('click', () => navigate(button.dataset.view)));
  $$('[data-jump]').forEach(button => button.addEventListener('click', () => navigate(button.dataset.jump)));
  $('#mobileMenu').addEventListener('click', () => document.body.classList.toggle('menu-open'));
  window.addEventListener('hashchange', routeFromHash);
  $('#resetScenarioTop').addEventListener('click', resetScenario);
  $('#dashboardSort').addEventListener('change', renderPlantImpact);
  ['tankSearch', 'tankPlantFilter', 'tankMaterialFilter', 'tankScenarioFilter'].forEach(id => {
    $(`#${id}`).addEventListener(id === 'tankSearch' ? 'input' : 'change', () => { state.tankPage = 1; renderTankTable(); });
  });
  $('#prevPage').addEventListener('click', () => { state.tankPage = Math.max(1, state.tankPage - 1); renderTankTable(); });
  $('#nextPage').addEventListener('click', () => { state.tankPage += 1; renderTankTable(); });
  $('#activateAllFiltered').addEventListener('click', () => setFilteredTanks(true));
  $('#deactivateAllFiltered').addEventListener('click', () => setFilteredTanks(false));
  $('#hydraulicTank').addEventListener('change', event => selectHydraulicTank(event.target.value));
  $('#hydraulicForm').addEventListener('input', saveEngineeringInput);
  $('#hydraulicForm').addEventListener('focusin', event => {
    if (!event.target.dataset.diagram) return;
    state.diagramFocus = event.target.dataset.diagram;
    renderHydraulicGraphic();
  });
  $('#hydraulicForm').addEventListener('focusout', event => {
    if (!event.target.dataset.diagram) return;
    state.diagramFocus = null;
    renderHydraulicGraphic();
  });
  $('#queuePlant').addEventListener('change', () => { populateQueueMaterials(); syncQueueDefaults(); renderQueue(); });
  $('#queueMaterial').addEventListener('change', () => { syncQueueDefaults(); renderQueue(); });
  $('#queueForm').addEventListener('input', renderQueue);

  const zone = $('#uploadZone');
  const fileInput = $('#tankFileInput');
  zone.addEventListener('click', () => fileInput.click());
  zone.addEventListener('keydown', event => { if (event.key === 'Enter' || event.key === ' ') fileInput.click(); });
  ['dragenter', 'dragover'].forEach(type => zone.addEventListener(type, event => { event.preventDefault(); zone.classList.add('is-dragging'); }));
  ['dragleave', 'drop'].forEach(type => zone.addEventListener(type, event => { event.preventDefault(); zone.classList.remove('is-dragging'); }));
  zone.addEventListener('drop', event => handleTankFile(event.dataTransfer.files[0]));
  fileInput.addEventListener('change', event => { handleTankFile(event.target.files[0]); event.target.value = ''; });
  $('#exportDatabase').addEventListener('click', exportDatabase);
  $('#resetDatabase').addEventListener('click', resetDatabase);
}

function routeFromHash() {
  const view = location.hash.replace('#', '');
  if (['dashboard', 'tanks', 'hydraulic', 'operations', 'data'].includes(view)) navigate(view, false);
}

function navigate(view, updateHash = true) {
  state.view = view;
  $$('.view').forEach(section => section.classList.toggle('is-active', section.id === `view-${view}`));
  $$('.nav-item').forEach(button => button.classList.toggle('is-active', button.dataset.view === view));
  const titles = { dashboard: 'ภาพรวมผู้บริหาร', tanks: 'จำลองรายถัง', hydraulic: 'Hydraulic / LSLL', operations: 'Pump & Queue', data: 'จัดการข้อมูล' };
  $('#pageTitle').textContent = titles[view];
  document.body.classList.remove('menu-open');
  if (updateHash && location.hash !== `#${view}`) history.pushState(null, '', `#${view}`);
  if (view === 'dashboard') requestAnimationFrame(renderMaterialChart);
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function renderAll() {
  renderDatabaseStatus();
  renderDashboard();
  renderTankTable();
  renderHydraulic();
  renderQueue();
  renderDataView();
}

function renderDatabaseStatus() {
  const custom = state.databaseMeta?.mode && state.databaseMeta.mode !== 'default';
  $('#dbStatus').textContent = `${fmt(state.tanks.length)} ถัง · ${custom ? 'ฐานข้อมูลที่อัปโหลด' : 'ฐานข้อมูลตั้งต้น'}`;
  const changed = Object.keys(state.scenario).length + Object.keys(state.engineering).length;
  $('#scenarioState').textContent = changed ? `${fmt(changed)} รายการมีการปรับ` : 'Scenario พร้อมใช้งาน';
}

function renderDashboard() {
  const summary = summarizeTanks(state.tanks, state.scenario, state.engineering);
  $('#heroReduction').textContent = fmtML(summary.reduction);
  $('#kpiCurrent').textContent = fmtML(summary.currentUnpumpable);
  $('#kpiScenario').textContent = fmtML(summary.scenarioUnpumpable);
  $('#kpiReduction').textContent = fmtML(summary.reduction);
  $('#kpiReductionPct').textContent = `${fmt(summary.reductionPct, 1)}% จากฐานปัจจุบัน`;
  $('#kpiCapacity').textContent = fmtML(summary.scenarioLegalCapacity);
  $('#kpiCapacityLoss').textContent = `เปลี่ยนแปลง ${summary.capacityChange >= 0 ? '+' : ''}${fmtML(summary.capacityChange)} ล้านลิตร`;
  $('#kpiTanks').textContent = fmt(summary.scenarioTanks);
  $('#kpiTankChange').textContent = `จาก Active ${fmt(summary.currentTanks)} ถัง (${summary.scenarioTanks - summary.currentTanks >= 0 ? '+' : ''}${fmt(summary.scenarioTanks - summary.currentTanks)})`;
  renderPriorities();
  renderPlantImpact();
  renderMaterialChart();
}

function renderPriorities() {
  const priorities = state.tanks.filter(sourceActive).sort((a, b) => baselineTankUnpumpable(b) - baselineTankUnpumpable(a)).slice(0, 6);
  $('#priorityList').innerHTML = priorities.map((tank, index) => `
    <button class="priority-item text-button" data-tank-id="${escapeHtml(tank.recordId)}">
      <span class="priority-rank">${index + 1}</span>
      <span><strong>${escapeHtml(tank.plant)} · ${escapeHtml(tank.sloc)}</strong><small>${escapeHtml(tank.material)} · ${escapeHtml(tank.product)}</small></span>
      <span class="priority-value">${fmtCompact(baselineTankUnpumpable(tank))} L</span>
    </button>`).join('');
  $$('#priorityList [data-tank-id]').forEach(button => button.addEventListener('click', () => { selectHydraulicTank(button.dataset.tankId); navigate('hydraulic'); }));
}

function renderPlantImpact() {
  const sort = $('#dashboardSort').value;
  const groups = groupTankImpact(state.tanks, 'plant', state.scenario, state.engineering)
    .sort((a, b) => sort === 'current' ? b.current - a.current : b.reduction - a.reduction)
    .slice(0, 15);
  $('#plantImpactBody').innerHTML = groups.map(item => {
    const capacityChange = item.scenarioLegalCapacity - item.currentLegalCapacity;
    const status = item.reduction > 0 ? '<span class="status-pill">ลดลง</span>' : item.reduction < 0 ? '<span class="status-pill warn">เพิ่มขึ้น</span>' : '<span class="status-pill neutral">ไม่เปลี่ยน</span>';
    return `<tr><td class="plant-cell"><strong>${escapeHtml(item.key)}</strong><small>${escapeHtml(item.sample.plantNameTh || item.sample.plantNameEn)}</small></td><td class="num">${fmtCompact(item.current)}</td><td class="num">${fmtCompact(item.scenario)}</td><td class="num ${item.reduction >= 0 ? 'positive' : 'negative'}">${item.reduction >= 0 ? '' : '+'}${fmtCompact(Math.abs(item.reduction))}</td><td class="num ${capacityChange < 0 ? 'negative' : ''}">${capacityChange >= 0 ? '+' : ''}${fmtCompact(capacityChange)}</td><td>${status}</td></tr>`;
  }).join('');
}

function renderMaterialChart() {
  const canvas = $('#materialChart');
  if (!canvas || typeof Chart === 'undefined') return;
  const groups = groupTankImpact(state.tanks, tank => `${tank.material} · ${tank.product}`, state.scenario, state.engineering)
    .sort((a, b) => b.current - a.current).slice(0, 10);
  const config = {
    type: 'bar',
    data: { labels: groups.map(item => item.key.length > 33 ? `${item.key.slice(0, 31)}…` : item.key), datasets: [
      { label: 'ปัจจุบัน', data: groups.map(item => item.current / 1e6), backgroundColor: '#f58a36', borderRadius: 5, maxBarThickness: 16 },
      { label: 'Scenario', data: groups.map(item => item.scenario / 1e6), backgroundColor: '#007f7d', borderRadius: 5, maxBarThickness: 16 }
    ] },
    options: { responsive: true, maintainAspectRatio: false, indexAxis: 'y', interaction: { mode: 'index', intersect: false }, plugins: { legend: { display: false }, tooltip: { callbacks: { label: context => `${context.dataset.label}: ${fmt(context.raw, 2)} ล้านลิตร` } } }, scales: { x: { beginAtZero: true, grid: { color: '#edf2f2' }, ticks: { callback: value => `${value} ML`, font: { size: 9 } } }, y: { grid: { display: false }, ticks: { font: { size: 9 } } } } }
  };
  if (state.materialChart) state.materialChart.destroy();
  state.materialChart = new Chart(canvas, config);
}

function populateFilters() {
  const plants = [...new Set(state.tanks.map(tank => tank.plant))].sort();
  const materials = [...new Map(state.tanks.map(tank => [tank.material, tank.product])).entries()].sort((a, b) => a[0].localeCompare(b[0]));
  $('#tankPlantFilter').innerHTML = '<option value="">ทั้งหมด</option>' + plants.map(value => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`).join('');
  $('#tankMaterialFilter').innerHTML = '<option value="">ทั้งหมด</option>' + materials.map(([code, product]) => `<option value="${escapeHtml(code)}">${escapeHtml(code)} · ${escapeHtml(product)}</option>`).join('');
}

function getFilteredTanks() {
  const query = $('#tankSearch').value.trim().toLowerCase();
  const plant = $('#tankPlantFilter').value;
  const material = $('#tankMaterialFilter').value;
  const scenarioFilter = $('#tankScenarioFilter').value;
  return state.tanks.filter(tank => {
    const matchesQuery = !query || [tank.plant, tank.sloc, tank.material, tank.product, tank.plantNameTh, tank.plantNameEn].join(' ').toLowerCase().includes(query);
    const active = scenarioActive(tank);
    const changed = active !== sourceActive(tank) || !!state.engineering[tank.recordId];
    const matchesScenario = !scenarioFilter || (scenarioFilter === 'active' && active) || (scenarioFilter === 'inactive' && !active) || (scenarioFilter === 'changed' && changed);
    return matchesQuery && (!plant || tank.plant === plant) && (!material || tank.material === material) && matchesScenario;
  });
}

function renderTankTable() {
  const filtered = getFilteredTanks();
  const maxPage = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  state.tankPage = Math.min(state.tankPage, maxPage);
  const rows = filtered.slice((state.tankPage - 1) * PAGE_SIZE, state.tankPage * PAGE_SIZE);
  const filteredCurrent = sum(filtered.filter(sourceActive), baselineTankUnpumpable);
  const filteredScenario = sum(filtered, tank => proposedValue(tank));
  $('#tankMiniSummary').innerHTML = `<span>พบ <strong>${fmt(filtered.length)}</strong> รายการ</span><span>Current <strong>${fmtCompact(filteredCurrent)} L</strong></span><span>Scenario <strong>${fmtCompact(filteredScenario)} L</strong></span><span>ผลต่าง <strong class="${filteredCurrent - filteredScenario >= 0 ? 'positive' : 'negative'}">${fmtCompact(filteredCurrent - filteredScenario)} L</strong></span>`;
  $('#tankTableBody').innerHTML = rows.map(tank => {
    const current = sourceActive(tank) ? baselineTankUnpumpable(tank) : 0;
    const proposed = proposedValue(tank);
    const reduction = current - proposed;
    const hydraulic = calculateHydraulic(tank, state.engineering[tank.recordId]);
    const engineering = hydraulic.complete ? `<span class="status-pill">คำนวณแล้ว${hydraulic.calibrationMode === 'estimate' ? ' · Estimate' : ''}</span>` : '<span class="status-pill neutral">รอข้อมูล</span>';
    return `<tr>
      <td><label class="toggle" title="เปิดหรือปิดถังใน Scenario"><input type="checkbox" data-toggle-id="${escapeHtml(tank.recordId)}" ${scenarioActive(tank) ? 'checked' : ''}><i></i></label></td>
      <td class="plant-cell"><strong>${escapeHtml(tank.plant)} · ${escapeHtml(tank.sloc)}</strong><small>${escapeHtml(tank.plantNameTh || tank.plantNameEn)} · ${escapeHtml(tank.tankType)}</small></td>
      <td class="plant-cell"><strong>${escapeHtml(tank.material)}</strong><small>${escapeHtml(tank.product)}</small></td>
      <td class="num">${fmt(current)}</td><td class="num">${fmt(proposed)}</td><td class="num ${reduction >= 0 ? 'positive' : 'negative'}">${reduction >= 0 ? '' : '+'}${fmt(Math.abs(reduction))}</td><td>${engineering}</td>
      <td><button class="button tiny ghost" data-engineer-id="${escapeHtml(tank.recordId)}">คำนวณ</button></td>
    </tr>`;
  }).join('') || '<tr><td colspan="8" class="muted">ไม่พบถังตามเงื่อนไข</td></tr>';
  $('#tankTableCount').textContent = `แสดง ${rows.length ? (state.tankPage - 1) * PAGE_SIZE + 1 : 0}–${Math.min(state.tankPage * PAGE_SIZE, filtered.length)} จาก ${fmt(filtered.length)}`;
  $('#pageIndicator').textContent = `${state.tankPage} / ${maxPage}`;
  $('#prevPage').disabled = state.tankPage <= 1;
  $('#nextPage').disabled = state.tankPage >= maxPage;
  $$('[data-toggle-id]').forEach(input => input.addEventListener('change', () => setTankActive(input.dataset.toggleId, input.checked)));
  $$('[data-engineer-id]').forEach(button => button.addEventListener('click', () => { selectHydraulicTank(button.dataset.engineerId); navigate('hydraulic'); }));
}

function setTankActive(id, active) {
  const tank = state.tanks.find(item => item.recordId === id);
  if (!tank) return;
  if (active === sourceActive(tank)) delete state.scenario[id];
  else state.scenario[id] = active;
  saveJson(STORAGE.scenario, state.scenario);
  renderAll();
}

function setFilteredTanks(active) {
  const tanks = getFilteredTanks();
  tanks.forEach(tank => {
    if (active === sourceActive(tank)) delete state.scenario[tank.recordId];
    else state.scenario[tank.recordId] = active;
  });
  saveJson(STORAGE.scenario, state.scenario);
  renderAll();
  toast(`${active ? 'เปิด' : 'ปิด'} ${fmt(tanks.length)} ถังใน Scenario แล้ว`);
}

function resetScenario() {
  if (!Object.keys(state.scenario).length && !Object.keys(state.engineering).length) return toast('Scenario ยังไม่มีการเปลี่ยนแปลง');
  if (!window.confirm('ล้างสถานะ Scenario และข้อมูล Engineering ที่กรอกทั้งหมดหรือไม่?')) return;
  state.scenario = {};
  state.engineering = {};
  saveJson(STORAGE.scenario, state.scenario);
  saveJson(STORAGE.engineering, state.engineering);
  renderAll();
  toast('กลับสู่ Baseline แล้ว');
}

function populateHydraulicPicker() {
  const sorted = [...state.tanks].sort((a, b) => `${a.plant}|${a.sloc}`.localeCompare(`${b.plant}|${b.sloc}`));
  $('#hydraulicTank').innerHTML = sorted.map(tank => `<option value="${escapeHtml(tank.recordId)}">${escapeHtml(tank.plant)} · ${escapeHtml(tank.sloc)} · ${escapeHtml(tank.material)} · ${escapeHtml(tank.product)}</option>`).join('');
  if (state.selectedTankId) $('#hydraulicTank').value = state.selectedTankId;
}

function selectHydraulicTank(id) {
  state.selectedTankId = id;
  $('#hydraulicTank').value = id;
  loadEngineeringForm();
  renderHydraulic();
}

function formObject(form) {
  return Object.fromEntries([...new FormData(form).entries()].map(([key, value]) => [key, value]));
}

function loadEngineeringForm() {
  const form = $('#hydraulicForm');
  const saved = state.engineering[state.selectedTankId] || {};
  [...form.elements].forEach(element => {
    if (!element.name) return;
    if (Object.hasOwn(saved, element.name)) element.value = saved[element.name];
    else if (element.tagName === 'SELECT') element.selectedIndex = Math.max(0, [...element.options].findIndex(option => option.defaultSelected));
    else element.value = element.defaultValue;
  });
}

function saveEngineeringInput() {
  if (!state.selectedTankId) return;
  const values = formObject($('#hydraulicForm'));
  const meaningful = Object.entries(values).some(([key, value]) => {
    const element = $('#hydraulicForm').elements[key];
    const defaultValue = element?.tagName === 'SELECT' ? element.options[0]?.value : element?.defaultValue;
    return value !== '' && value !== defaultValue;
  });
  if (meaningful) state.engineering[state.selectedTankId] = values;
  else delete state.engineering[state.selectedTankId];
  saveJson(STORAGE.engineering, state.engineering);
  renderHydraulicResult();
  renderDashboard();
  renderDatabaseStatus();
}

function renderHydraulic() {
  const tank = state.tanks.find(item => item.recordId === state.selectedTankId) || state.tanks[0];
  if (!tank) return;
  if (state.selectedTankId !== tank.recordId) state.selectedTankId = tank.recordId;
  $('#hydraulicTank').value = tank.recordId;
  $('#hydraulicTankName').textContent = `${tank.plant} · ${tank.sloc} — ${tank.material} ${tank.product}`;
  loadEngineeringForm();
  updateTankTypeUi(tank);
  renderHydraulicResult();
}

function setLabelText(id, text) {
  const label = $(`#${id}`);
  if (!label) return;
  const node = [...label.childNodes].find(child => child.nodeType === Node.TEXT_NODE);
  if (node) node.nodeValue = `${text} `;
}

function updateTankTypeUi(tank) {
  const profile = getTankTypeProfile(tank);
  const saved = state.engineering[tank.recordId] || {};
  $('#tankTypeBadge').textContent = tank.tankType || profile.type;
  $('#tankGraphicNote').textContent = `${profile.note} · ภาพอธิบายตำแหน่ง ไม่ใช่สัดส่วนจริง`;
  $('#mechanicalLimitRow').hidden = !profile.mechanicalRequired;
  $('#hydraulicForm').elements.mechanicalLimit.required = profile.mechanicalRequired;
  $('#fullHeightLabel').hidden = profile.requiresStrapping;
  setLabelText('mechanicalLimitRow', profile.floatingRoof && profile.floatingSuction
    ? 'ระดับที่สูงกว่าระหว่าง Roof landing / Floating suction stop'
    : profile.floatingRoof ? 'ระดับเดินเครื่องต่ำสุดของ Floating roof' : 'ตำแหน่งต่ำสุดของ Floating suction');
  setLabelText('nozzleTopLabel', profile.floatingSuction ? 'ระดับปากท่อดูด ณ ตำแหน่งต่ำสุด' : 'ระดับบนสุดของปากท่อดูดคงที่');
  setLabelText('submergenceLabel', profile.floatingSuction ? 'ระยะจมของปาก Floating suction ขั้นต่ำ' : 'น้ำมันคลุมปากท่อขั้นต่ำ');
  setLabelText('pumpElevationLabel', profile.underground ? 'ศูนย์กลางใบพัดปั๊มเหนือถัง' : 'ศูนย์กลางใบพัดปั๊ม');
  setLabelText('strappingLabel', profile.requiresStrapping ? 'L/mm จาก Strapping table ใกล้ LSLL (จำเป็น)' : 'Strapping factor ใกล้ LSLL');
  setLabelText('surfacePressureLabel', profile.sphere ? 'Pressure ใน vapor space ของถัง' : 'Pressure ที่ผิวน้ำมัน');
  $('#hydraulicForm').elements.litersPerMm.placeholder = profile.requiresStrapping ? 'ต้องใช้ค่าจาก Tank table' : 'เว้นว่างได้ถ้ามีความสูงถัง';
  $('#hydraulicForm').elements.surfacePressure.placeholder = profile.sphere ? 'ใช้ค่า actual/design แบบ absolute' : '101.325 สำหรับถัง vented';
  if (profile.sphere && !Object.hasOwn(saved, 'surfacePressure')) $('#hydraulicForm').elements.surfacePressure.value = '';
  $('.advanced-fields').open = profile.sphere;
}

function renderHydraulicGraphic(tankArg, resultArg, inputArg) {
  const tank = tankArg || state.tanks.find(item => item.recordId === state.selectedTankId);
  if (!tank) return;
  const input = inputArg || formObject($('#hydraulicForm'));
  const result = resultArg || calculateHydraulic(tank, input);
  const profile = getTankTypeProfile(tank);
  const focus = state.diagramFocus;
  const has = value => value !== '' && value !== null && value !== undefined && Number.isFinite(Number(value));
  const datumText = input.datumMode === 'siteDatum' ? 'Site datum = 0.000 m' : 'ก้นถัง = 0.000 m';
  $('#diagramDatumLabel').textContent = datumText;

  const fullHeight = number(input.fullHeight) || (result.complete && result.litersPerMm > 0 ? number(tank.capacity100) / (result.litersPerMm * 1000) : 0);
  const knownLevels = [input.pumpElevation, input.nozzleTop, input.deadstockLevel, input.mechanicalLimit].filter(has).map(Number);
  if (result.complete) knownLevels.push(result.proposedLsll, result.currentLsll);
  const scaleHeight = Math.max(fullHeight, ...knownLevels.map(value => Math.max(0, value)), 2) * 1.12;
  const levelText = value => Number.isFinite(Number(value)) ? `${fmt(Number(value), 3)} m` : 'ยังไม่กรอก';
  const clamp = (value, min, max) => Math.min(max, Math.max(min, value));
  const marker = `<defs><marker id="arrowHead" markerWidth="8" markerHeight="8" refX="4" refY="4" orient="auto-start-reverse"><path d="M0,0 L8,4 L0,8 z" fill="#ed7f32"/></marker><clipPath id="sphereClip"><circle cx="235" cy="190" r="118"/></clipPath><clipPath id="horizontalClip"><rect x="72" y="130" width="330" height="160" rx="80"/></clipPath></defs>`;
  const pumpClass = focus === 'pump' ? 'focus-pump' : '';
  const suctionClass = focus === 'suction' || focus === 'submergence' ? 'focus-suction' : '';
  const deadClass = focus === 'deadstock' ? 'focus-deadstock' : '';
  const mechanicalClass = focus === 'mechanical' ? 'focus-mechanical' : '';

  let svg;
  if (profile.kind === 'sphere') {
    const bottom = 308, top = 72;
    const y = value => clamp(bottom - number(value) / scaleHeight * (bottom - top), top, bottom);
    const lsllY = result.complete ? y(result.proposedLsll) : 215;
    const currentY = result.complete ? y(result.currentLsll) : 180;
    const deadY = has(input.deadstockLevel) ? y(input.deadstockLevel) : 270;
    const suctionY = has(input.nozzleTop) ? y(input.nozzleTop) : 255;
    const pumpY = has(input.pumpElevation) ? clamp(y(input.pumpElevation), 55, 350) : 325;
    svg = `<svg viewBox="0 0 640 410" aria-hidden="true">${marker}
      <line class="ground" x1="45" y1="340" x2="600" y2="340"/>
      <circle class="tank-shell" cx="235" cy="190" r="120"/>
      <rect class="liquid" x="110" y="${lsllY}" width="250" height="${308-lsllY}" clip-path="url(#sphereClip)"/>
      <line class="level-current" x1="120" y1="${currentY}" x2="350" y2="${currentY}"/>
      <line class="level-lsll" x1="116" y1="${lsllY}" x2="355" y2="${lsllY}"/>
      <line class="level-dead ${deadClass}" x1="130" y1="${deadY}" x2="340" y2="${deadY}"/>
      <line x1="180" y1="300" x2="165" y2="340" stroke="#375f66" stroke-width="6"/><line x1="290" y1="300" x2="305" y2="340" stroke="#375f66" stroke-width="6"/>
      <path class="pipe ${suctionClass}" d="M${235} ${suctionY} L390 ${suctionY} L450 ${pumpY} L495 ${pumpY}"/>
      <g class="${pumpClass}"><circle class="pump-body" cx="520" cy="${pumpY}" r="24"/><rect class="pump-body" x="520" y="${pumpY-15}" width="48" height="30" rx="5"/></g>
      <line class="measure" x1="430" y1="${lsllY}" x2="430" y2="${pumpY}"/>
      <text class="label-teal" x="92" y="${lsllY-8}">ZL · LSLL ${result.complete ? levelText(result.proposedLsll) : ''}</text>
      <text class="label-orange" x="475" y="${pumpY+45}">Zpump ${levelText(input.pumpElevation)}</text>
      <text class="label-small" x="438" y="${(lsllY+pumpY)/2}">ΔZ</text>
      <text class="label-small" x="84" y="365">${datumText}</text>
      <text class="label-main" x="174" y="45">ถังทรงกลม</text>
    </svg>`;
  } else if (profile.kind === 'horizontal' || profile.kind === 'underground') {
    const bottom = 290, top = 130;
    const y = value => clamp(bottom - number(value) / scaleHeight * (bottom - top), top, bottom);
    const lsllY = result.complete ? y(result.proposedLsll) : 215;
    const currentY = result.complete ? y(result.currentLsll) : 180;
    const deadY = has(input.deadstockLevel) ? y(input.deadstockLevel) : 265;
    const suctionY = has(input.nozzleTop) ? y(input.nozzleTop) : 252;
    const pumpY = profile.underground ? 75 : (has(input.pumpElevation) ? clamp(y(input.pumpElevation), 55, 330) : 305);
    const groundY = profile.underground ? 105 : 340;
    svg = `<svg viewBox="0 0 640 410" aria-hidden="true">${marker}
      <line class="ground" x1="35" y1="${groundY}" x2="605" y2="${groundY}"/>
      <rect class="tank-shell" x="72" y="130" width="330" height="160" rx="80"/>
      <rect class="liquid" x="68" y="${lsllY}" width="340" height="${290-lsllY}" clip-path="url(#horizontalClip)"/>
      <line class="level-current" x1="88" y1="${currentY}" x2="386" y2="${currentY}"/>
      <line class="level-lsll" x1="82" y1="${lsllY}" x2="392" y2="${lsllY}"/>
      <line class="level-dead ${deadClass}" x1="105" y1="${deadY}" x2="365" y2="${deadY}"/>
      ${profile.underground ? '' : '<line x1="145" y1="290" x2="145" y2="340" stroke="#375f66" stroke-width="7"/><line x1="330" y1="290" x2="330" y2="340" stroke="#375f66" stroke-width="7"/>'}
      <path class="pipe ${suctionClass}" d="M250 ${suctionY} L420 ${suctionY} L458 ${pumpY} L495 ${pumpY}"/>
      <g class="${pumpClass}"><circle class="pump-body" cx="520" cy="${pumpY}" r="24"/><rect class="pump-body" x="520" y="${pumpY-15}" width="48" height="30" rx="5"/></g>
      <line class="measure" x1="445" y1="${lsllY}" x2="445" y2="${pumpY}"/>
      <text class="label-teal" x="80" y="${lsllY-8}">ZL · LSLL ${result.complete ? levelText(result.proposedLsll) : ''}</text>
      <text class="label-orange" x="472" y="${pumpY + (profile.underground ? -34 : 45)}">Zpump ${levelText(input.pumpElevation)}</text>
      <text class="label-small" x="452" y="${(lsllY+pumpY)/2}">ΔZ</text>
      <text class="label-small" x="76" y="${profile.underground ? 322 : 367}">${datumText}</text>
      <text class="label-main" x="155" y="${profile.underground ? 86 : 95}">${profile.underground ? 'ถังใต้ดิน' : 'ถังนอนเหนือดิน'}</text>
    </svg>`;
  } else {
    const bottom = 330, top = 78;
    const y = value => clamp(bottom - number(value) / scaleHeight * (bottom - top), top, bottom);
    const lsllY = result.complete ? y(result.proposedLsll) : 215;
    const currentY = result.complete ? y(result.currentLsll) : 165;
    const deadY = has(input.deadstockLevel) ? y(input.deadstockLevel) : 302;
    const suctionY = has(input.nozzleTop) ? y(input.nozzleTop) : 280;
    const mechanicalY = has(input.mechanicalLimit) ? y(input.mechanicalLimit) : 185;
    const pumpY = has(input.pumpElevation) ? clamp(y(input.pumpElevation), 55, 365) : 335;
    const roof = profile.externalFloatingRoof
      ? `<rect class="roof" x="108" y="${lsllY-10}" width="276" height="15" rx="4"/>`
      : `<path class="roof" d="M108 78 L245 38 L384 78 Z"/>${profile.internalFloatingRoof ? `<rect class="roof" x="118" y="${lsllY-10}" width="256" height="14" rx="4"/>` : ''}`;
    const suctionPipe = profile.floatingSuction
      ? `<path class="pipe ${suctionClass}" d="M360 295 L330 260 L255 ${lsllY+35} L210 ${lsllY+35}"/><circle cx="210" cy="${lsllY+35}" r="9" fill="#f58a36"/>`
      : `<path class="pipe ${suctionClass}" d="M205 ${suctionY} L360 ${suctionY} L420 ${pumpY} L495 ${pumpY}"/>`;
    svg = `<svg viewBox="0 0 640 410" aria-hidden="true">${marker}
      <line class="ground" x1="40" y1="356" x2="600" y2="356"/>
      <rect class="tank-shell" x="108" y="75" width="276" height="255" rx="5"/>
      ${roof}
      <rect class="liquid" x="111" y="${lsllY}" width="270" height="${330-lsllY}"/>
      <line class="level-current" x1="112" y1="${currentY}" x2="380" y2="${currentY}"/>
      <line class="level-lsll" x1="108" y1="${lsllY}" x2="385" y2="${lsllY}"/>
      <line class="level-dead ${deadClass}" x1="112" y1="${deadY}" x2="380" y2="${deadY}"/>
      ${profile.mechanicalRequired ? `<line class="level-mechanical ${mechanicalClass}" x1="112" y1="${mechanicalY}" x2="380" y2="${mechanicalY}"/><text class="label-small" x="118" y="${mechanicalY-7}">ข้อจำกัดทางกล ${levelText(input.mechanicalLimit)}</text>` : ''}
      ${suctionPipe}
      ${profile.floatingSuction ? `<path class="pipe" d="M360 295 L420 ${pumpY} L495 ${pumpY}"/>` : ''}
      <g class="${pumpClass}"><circle class="pump-body" cx="520" cy="${pumpY}" r="24"/><rect class="pump-body" x="520" y="${pumpY-15}" width="48" height="30" rx="5"/></g>
      <line class="measure" x1="445" y1="${lsllY}" x2="445" y2="${pumpY}"/>
      <line class="datum" x1="80" y1="330" x2="400" y2="330"/>
      <text class="label-teal" x="116" y="${lsllY-8}">ZL · LSLL ${result.complete ? levelText(result.proposedLsll) : ''}</text>
      <text class="label-orange" x="474" y="${pumpY+45}">Zpump ${levelText(input.pumpElevation)}</text>
      <text class="label-small" x="451" y="${(lsllY+pumpY)/2}">ΔZ</text>
      <text class="label-small" x="86" y="350">${datumText}</text>
      <text class="label-main" x="108" y="24">${profile.floatingSuction ? 'Floating suction' : profile.floatingRoof ? 'Floating roof' : 'Fixed suction'}</text>
    </svg>`;
  }
  $('#tankGraphic').innerHTML = svg;
}

function renderHydraulicResult() {
  const tank = state.tanks.find(item => item.recordId === state.selectedTankId);
  if (!tank) return;
  const input = formObject($('#hydraulicForm'));
  const result = calculateHydraulic(tank, input);
  renderHydraulicGraphic(tank, result, input);
  if (!result.complete) {
    $('#resultLsll').textContent = 'กรอกข้อมูล';
    $('#resultLsllUnit').textContent = 'ช่องหลักให้ครบ';
    $('#resultController').textContent = `ขาด ${fmt(result.missing.length)} ค่า`;
    $('#hydraulicResults').innerHTML = `<div class="missing-fields"><strong>ยังขาด</strong><br>${result.missing.map(escapeHtml).join(' · ')}</div><div class="result-row"><span>Unpumpable ปัจจุบัน</span><strong>${fmtCompact(baselineTankUnpumpable(tank))} L</strong></div>`;
    $('#constraintResults').innerHTML = '<div class="missing-fields">เมื่อกรอกครบ ระบบจะแสดงว่าข้อจำกัดใดเป็นตัวกำหนด LSLL</div>';
    return;
  }
  $('#resultLsll').textContent = fmt(result.proposedLsll, 3);
  $('#resultLsllUnit').textContent = `m จาก Datum · ${result.calibrationMode === 'estimate' ? 'ค่าปริมาตรประมาณ' : 'ใช้ Strapping'}`;
  $('#resultController').textContent = `คุมโดย ${result.controller.label}`;
  $('#hydraulicResults').innerHTML = `
    <div class="result-row"><span>Unpumpable ปัจจุบัน</span><strong>${fmt(result.currentTankUnpumpable, 0)} L</strong></div>
    <div class="result-row"><span>Unpumpable หลังปรับ</span><strong>${fmt(result.proposedTankUnpumpable, 0)} L</strong></div>
    <div class="result-row"><span>ลดลง</span><strong class="${result.reduction >= 0 ? 'positive' : 'negative'}">${result.reduction >= 0 ? '' : '+'}${fmt(Math.abs(result.reduction), 0)} L</strong></div>
    <div class="result-row"><span>Suction loss ที่ Flow ใหม่</span><strong>${fmt(result.proposedLoss, 3)} m</strong></div>
    <div class="result-row"><span>NPSHA / ต้องการ</span><strong>${fmt(result.npshaAtFinal, 3)} / ${fmt(result.requiredNpsha, 3)} m</strong></div>`;
  $('#constraintResults').innerHTML = [...result.constraints].sort((a, b) => b.value - a.value).map(item => `
    <div class="constraint-item ${item.key === result.controller.key ? 'is-control' : ''}"><i></i><span>${escapeHtml(item.label)}</span><strong>${fmt(item.value, 3)} m</strong></div>`).join('');
}

function populateQueuePlants() {
  const tankPlants = new Set(state.tanks.map(tank => tank.plant));
  const plants = state.loading.plants.filter(plant => tankPlants.has(plant.code));
  $('#queuePlant').innerHTML = plants.map(plant => `<option value="${escapeHtml(plant.code)}">${escapeHtml(plant.code)} · ${escapeHtml(plant.th || plant.en)}</option>`).join('');
  populateQueueMaterials();
  syncQueueDefaults();
}

function populateQueueMaterials() {
  const plant = $('#queuePlant').value;
  const previous = $('#queueMaterial').value;
  const materials = [...new Map(state.tanks.filter(tank => tank.plant === plant).map(tank => [tank.material, tank.product])).entries()].sort((a, b) => a[0].localeCompare(b[0]));
  $('#queueMaterial').innerHTML = materials.map(([code, product]) => `<option value="${escapeHtml(code)}">${escapeHtml(code)} · ${escapeHtml(product)}</option>`).join('');
  if (materials.some(([code]) => code === previous)) $('#queueMaterial').value = previous;
}

function loadingReference(plantCode, materialCode) {
  const plantIndex = state.loading.plants.findIndex(plant => plant.code === plantCode);
  const materialIndex = state.loading.materials.findIndex(material => material.code === materialCode);
  const material = state.loading.materials[materialIndex];
  if (plantIndex < 0 || materialIndex < 0) return { peakDaily: 0, installedArms: 0, group: null, months: 0 };
  const rows = state.loading.monthly.filter(row => row[0] === plantIndex && row[1] === materialIndex);
  const peakDaily = rows.reduce((peak, row) => Math.max(peak, number(row[4])), 0);
  const installedArms = number(state.loading.channels?.[plantCode]?.data?.[material.group]);
  return { peakDaily, installedArms, group: material.group, months: rows.length, note: state.loading.channels?.[plantCode]?.note || '' };
}

function syncQueueDefaults() {
  const plant = $('#queuePlant').value;
  const material = $('#queueMaterial').value;
  const reference = loadingReference(plant, material);
  if (reference.peakDaily > 0) $('#queueForm').elements.peakDaily.value = Math.round(reference.peakDaily);
  if (reference.installedArms > 0) $('#queueForm').elements.installedArms.value = reference.installedArms;
  $('#queueDataHint').innerHTML = reference.peakDaily > 0
    ? `อ้างอิง Loading Bay: Peak daily สูงสุด <strong>${fmt(reference.peakDaily)} L/day</strong> จาก ${fmt(reference.months)} เดือน · กลุ่ม ${escapeHtml(reference.group)}${reference.installedArms ? ` · ติดตั้ง ${fmt(reference.installedArms)} งวง` : ' · ยังไม่มีจำนวนงวงอ้างอิง'}`
    : 'ไม่พบยอดจ่ายรายเดือนของ Plant/Material นี้ กรุณากรอก Peak daily demand และจำนวนงวงจากข้อมูลหน้างาน';
}

function renderQueue() {
  if (!state.loading || !$('#queueForm')) return;
  const input = formObject($('#queueForm'));
  const result = simulatePumpOptions(input);
  if (!result.valid) {
    $('#maxPumpsRemoved').textContent = '—';
    $('#recommendedPumps').textContent = '—';
    $('#supportedArms').textContent = '—';
    $('#recommendedWait').textContent = '—';
    $('#queueTableBody').innerHTML = `<tr><td colspan="7" class="muted">${escapeHtml(result.reason)}</td></tr>`;
    return;
  }

  const recommended = result.recommended;
  $('#maxPumpsRemoved').textContent = recommended ? fmt(result.maxRemovable) : '0';
  $('#recommendedPumps').textContent = recommended ? fmt(recommended.pumps) : 'ไม่ผ่าน';
  $('#supportedArms').textContent = recommended ? fmt(recommended.supportedArms) : '—';
  $('#recommendedWait').textContent = recommended ? fmt(recommended.waitMinutes, 1) : '∞';
  $('#queueTableBody').innerHTML = [...result.options].reverse().map(option => {
    const wait = Number.isFinite(option.waitMinutes) ? `${fmt(option.waitMinutes, 1)} min` : 'ไม่เสถียร';
    const p90 = Number.isFinite(option.p90WaitMinutes) ? `${fmt(option.p90WaitMinutes, 1)} min` : '∞';
    const status = option.pass ? '<span class="status-pill">ผ่าน</span>' : '<span class="status-pill warn">ไม่ผ่าน</span>';
    return `<tr><td><strong>${fmt(option.pumps)}</strong></td><td>${fmt(option.supportedArms)}</td><td class="num">${fmt(option.totalFlow, 1)} m³/h</td><td class="num ${option.utilization >= .85 ? 'negative' : ''}">${fmt(option.utilization * 100, 1)}%</td><td class="num">${wait}</td><td class="num">${p90}</td><td>${status}</td></tr>`;
  }).join('');
}

function renderDataView() {
  $('#dataSourceName').textContent = state.databaseMeta?.source || 'tank_data.xlsx';
  $('#dataTankCount').textContent = fmt(state.tanks.length);
  $('#dataPlantCount').textContent = fmt(new Set(state.tanks.map(tank => tank.plant)).size);
  $('#dataUpdatedAt').textContent = formatDate(state.databaseMeta?.updatedAt);
  $('#requiredHeaders').innerHTML = Object.keys(FIELD_MAP).map(header => `<span>${escapeHtml(header)}</span>`).join('');
}

function formatDate(value) {
  if (!value) return '—';
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? String(value) : date.toLocaleDateString('th-TH', { year: 'numeric', month: 'short', day: 'numeric' });
}

async function handleTankFile(file) {
  if (!file) return;
  if (!/\.xlsx?$/i.test(file.name)) return toast('รองรับเฉพาะไฟล์ .xlsx หรือ .xls', 'error');
  try {
    const XLSX = await ensureXlsx();
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
    const sheetName = workbook.SheetNames.includes('Tank Data') ? 'Tank Data' : workbook.SheetNames[0];
    const rawRows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: null, raw: true });
    if (!rawRows.length) throw new Error('ไม่พบรายการถังในไฟล์');
    const headers = Object.keys(rawRows[0]).map(value => String(value).trim());
    const missing = Object.keys(FIELD_MAP).filter(header => !headers.includes(header));
    if (missing.length) throw new Error(`คอลัมน์ไม่ครบ: ${missing.join(', ')}`);
    const incoming = normalizeUploadRows(rawRows);
    if (!incoming.length) throw new Error('ไม่พบแถวที่มี Plant, Sloc. และ Material ครบ');
    const mode = document.querySelector('input[name="uploadMode"]:checked').value;
    const result = applyDatabaseUpload(incoming, mode);
    state.databaseMeta = { source: file.name, updatedAt: new Date().toISOString(), mode, sheet: sheetName };
    saveJson(STORAGE.database, state.tanks);
    saveJson(STORAGE.databaseMeta, state.databaseMeta);
    reconcileState();
    populateFilters();
    populateHydraulicPicker();
    populateQueuePlants();
    renderAll();
    const box = $('#uploadResult');
    box.hidden = false;
    box.innerHTML = `<strong>อัปเดตฐานข้อมูลสำเร็จ</strong><br>${mode === 'replace' ? 'แทนที่' : 'รวม'} ${fmt(incoming.length)} แถว · อัปเดต ${fmt(result.updated)} · เพิ่มใหม่ ${fmt(result.inserted)} · ฐานข้อมูลรวม ${fmt(state.tanks.length)} รายการ${result.duplicateKeys ? `<br>พบ key ซ้ำ ${fmt(result.duplicateKeys)} กลุ่ม และเก็บแยกเป็นคนละรายการ` : ''}`;
    toast(`อัปเดตฐานข้อมูลจาก ${file.name} แล้ว`);
  } catch (error) {
    const box = $('#uploadResult');
    box.hidden = false;
    box.innerHTML = `<strong>ไม่สามารถนำเข้าไฟล์ได้</strong><br>${escapeHtml(error.message)}`;
    box.style.color = '#8b3535';
    box.style.background = '#fbe9e9';
    toast(error.message, 'error');
  }
}

function normalizeUploadRows(rawRows) {
  const now = Date.now();
  return rawRows.map((raw, index) => {
    const tank = { sourceRow: index + 2 };
    Object.entries(FIELD_MAP).forEach(([header, field]) => {
      const value = raw[header];
      if (NUMERIC_FIELDS.has(field)) tank[field] = value === null || value === '' || value === undefined ? null : number(value, null);
      else tank[field] = String(value ?? '').trim();
    });
    if (tank.tankUnpumpable === null) tank.tankUnpumpable = Math.max(0, number(tank.unpumpableQuantity) - number(tank.deadStock));
    tank.recordId = `${tankKey(tank)}|upload-${now}-${index}`;
    return tank;
  }).filter(tank => tank.plant && tank.sloc && tank.material);
}

function applyDatabaseUpload(incoming, mode) {
  const keyCounts = incoming.reduce((map, tank) => map.set(tankKey(tank), (map.get(tankKey(tank)) || 0) + 1), new Map());
  const duplicateKeys = [...keyCounts.values()].filter(count => count > 1).length;
  const existingByKey = new Map();
  state.tanks.forEach(tank => {
    const key = tankKey(tank);
    if (!existingByKey.has(key)) existingByKey.set(key, []);
    existingByKey.get(key).push(tank);
  });
  const usedByKey = new Map();
  let updated = 0;
  let inserted = 0;
  const normalizedIncoming = incoming.map(tank => {
    const key = tankKey(tank);
    const used = usedByKey.get(key) || 0;
    const match = existingByKey.get(key)?.[used];
    usedByKey.set(key, used + 1);
    if (match) {
      updated += 1;
      return { ...tank, recordId: match.recordId };
    }
    inserted += 1;
    return tank;
  });

  if (mode === 'replace') {
    state.tanks = normalizedIncoming;
  } else {
    const replacements = new Map(normalizedIncoming.map(tank => [tank.recordId, tank]));
    const retained = state.tanks.map(tank => replacements.get(tank.recordId) || tank);
    const existingIds = new Set(state.tanks.map(tank => tank.recordId));
    state.tanks = retained.concat(normalizedIncoming.filter(tank => !existingIds.has(tank.recordId)));
  }
  return { updated, inserted, duplicateKeys };
}

async function exportDatabase() {
  const XLSX = await ensureXlsx();
  const rows = state.tanks.map(tank => Object.fromEntries(Object.entries(FIELD_EXPORT).map(([field, header]) => [header, tank[field] ?? ''])));
  const workbook = XLSX.utils.book_new();
  const sheet = XLSX.utils.json_to_sheet(rows, { header: Object.keys(FIELD_MAP) });
  sheet['!cols'] = Object.keys(FIELD_MAP).map(header => ({ wch: Math.min(42, Math.max(12, header.length + 2)) }));
  XLSX.utils.book_append_sheet(workbook, sheet, 'Tank Data');
  XLSX.writeFile(workbook, `unpump_tank_data_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

function resetDatabase() {
  if (!window.confirm('กลับไปใช้ tank_data.xlsx ตั้งต้นหรือไม่? ข้อมูลฐานถังที่อัปโหลดในเบราว์เซอร์จะถูกแทนที่')) return;
  state.tanks = state.defaultTanks.map(tank => ({ ...tank }));
  state.databaseMeta = { source: 'tank_data.xlsx', updatedAt: '2026-08-10', mode: 'default' };
  localStorage.removeItem(STORAGE.database);
  saveJson(STORAGE.databaseMeta, state.databaseMeta);
  reconcileState();
  populateFilters();
  populateHydraulicPicker();
  populateQueuePlants();
  renderAll();
  toast('กลับไปใช้ฐานข้อมูลตั้งต้นแล้ว');
}

loadApp();
