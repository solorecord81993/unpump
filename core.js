export const G = 9.80665;

export const number = (value, fallback = 0) => {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
};

export const sum = (items, getter = item => item) =>
  items.reduce((total, item) => total + number(getter(item)), 0);

export const isSourceActive = tank =>
  String(tank.status || '').trim().toLowerCase() === 'active';

export const tankKey = tank =>
  [tank.plant, tank.sloc, tank.material].map(value => String(value ?? '').trim()).join('|');

export const baselineTankUnpumpable = tank => {
  const direct = Number(tank.tankUnpumpable);
  if (Number.isFinite(direct)) return Math.max(0, direct);
  return Math.max(0, number(tank.unpumpableQuantity) - number(tank.deadStock));
};

export function getTankTypeProfile(tank) {
  const type = String(tank?.tankType || 'FIX CONE ROOF').trim().toUpperCase();
  const floatingSuction = type.includes('FLOATING SUCTION');
  const internalFloatingRoof = type.includes('INTERNAL FLOATING ROOF');
  const externalFloatingRoof = type.includes('EXTERNAL FLOATING ROOF');
  const floatingRoof = internalFloatingRoof || externalFloatingRoof;
  const sphere = type.includes('SPHERE');
  const underground = type.includes('UNDERGRAOUND') || type.includes('UNDERGROUND');
  const horizontal = type.includes('HORIZONTAL') || underground;
  const requiresStrapping = sphere || horizontal;

  let kind = 'vertical';
  if (sphere) kind = 'sphere';
  else if (underground) kind = 'underground';
  else if (horizontal) kind = 'horizontal';

  let note = 'ZL คือระดับผิวน้ำมัน และ Zpump คือระดับศูนย์กลางใบพัดปั๊ม โดยวัดจาก Datum เดียวกัน';
  if (sphere) note = 'ถังทรงกลมต้องใช้ L/mm จาก Strapping table และความดันใน vapor space แบบ absolute ที่สภาวะออกแบบ';
  else if (horizontal) note = underground
    ? 'ถังใต้ดินอาจมีปั๊มอยู่สูงกว่าผิวน้ำมัน ค่า ZL − Zpump จึงอาจติดลบ และต้องใช้ Strapping table'
    : 'ถังนอนมี L/mm ไม่คงที่ ต้องใช้ค่าจาก Strapping table ใกล้ LSLL';
  else if (floatingRoof && floatingSuction) note = 'ใช้ระดับจำกัดทางกลที่สูงที่สุดระหว่าง Roof landing และตำแหน่งต่ำสุดที่ Floating suction เดินได้';
  else if (floatingRoof) note = 'ระดับเดินเครื่องขั้นต่ำต้องไม่ต่ำกว่าข้อจำกัดของ Floating roof ที่หน่วยงานอนุมัติ';
  else if (floatingSuction) note = 'ปากท่อดูดเคลื่อนตามระดับน้ำมัน ให้ใช้ตำแหน่งต่ำสุดที่ชุด Floating suction เดินได้จริง';

  let mechanicalLabel = 'ระดับจำกัดทางกล';
  if (floatingRoof && floatingSuction) mechanicalLabel = 'Roof / Floating suction limit';
  else if (floatingRoof) mechanicalLabel = 'Floating roof minimum';
  else if (floatingSuction) mechanicalLabel = 'Floating suction minimum';

  return {
    type,
    kind,
    floatingSuction,
    floatingRoof,
    internalFloatingRoof,
    externalFloatingRoof,
    sphere,
    underground,
    horizontal,
    requiresStrapping,
    mechanicalRequired: floatingRoof || floatingSuction,
    mechanicalLabel,
    note
  };
}

export function calculateHydraulic(tank, input = {}) {
  const profile = getTankTypeProfile(tank);
  const required = [
    ['currentFlow', 'Flow ปัจจุบัน'],
    ['proposedFlow', 'Flow ที่เสนอ'],
    ['currentLoss', 'Suction loss ปัจจุบัน'],
    ['density', 'Density'],
    ['surfacePressure', 'Surface pressure'],
    ['vaporPressure', 'Vapor pressure'],
    ['npshr', 'NPSHR'],
    ['npshMargin', 'NPSH margin'],
    ['pumpElevation', 'Zpump'],
    ['nozzleTop', 'Top suction nozzle'],
    ['minSubmergence', 'Minimum submergence'],
    ['deadstockLevel', 'Dead stock level'],
    ['shutdownTime', 'Shutdown time'],
    ['instrumentMargin', 'Instrument margin']
  ];
  if (profile.mechanicalRequired) required.push(['mechanicalLimit', profile.mechanicalLabel]);

  const missing = required
    .filter(([key]) => input[key] === '' || input[key] === null || input[key] === undefined || !Number.isFinite(Number(input[key])))
    .map(([, label]) => label);

  const calibration = number(input.litersPerMm);
  const fullHeight = number(input.fullHeight);
  const capacity = number(tank?.capacity100);
  let litersPerMm = calibration;
  let calibrationMode = 'strapping';
  if (!(litersPerMm > 0) && !profile.requiresStrapping && fullHeight > 0 && capacity > 0) {
    litersPerMm = capacity / (fullHeight * 1000);
    calibrationMode = 'estimate';
  }
  if (!(litersPerMm > 0)) missing.push(profile.requiresStrapping ? 'L/mm จาก Strapping table ใกล้ LSLL' : 'L/mm หรือความสูงใช้งานของถัง');

  if (missing.length) return { complete: false, missing: [...new Set(missing)] };

  const currentFlow = number(input.currentFlow);
  const proposedFlow = number(input.proposedFlow);
  const density = number(input.density);
  if (!(currentFlow > 0)) missing.push('Flow ปัจจุบันต้องมากกว่า 0');
  if (!(proposedFlow >= 0)) missing.push('Flow ที่เสนอต้องไม่ติดลบ');
  if (!(density > 0)) missing.push('Density ต้องมากกว่า 0');
  if (missing.length) return { complete: false, missing: [...new Set(missing)] };

  const pressureHead = ((number(input.surfacePressure) - number(input.vaporPressure)) * 1000) / (density * G);
  const proposedLoss = number(input.currentLoss) * (proposedFlow / currentFlow) ** 2;
  const hydraulicLimit = number(input.pumpElevation) + number(input.npshr) + number(input.npshMargin) + proposedLoss - pressureHead;
  const submergenceLimit = number(input.nozzleTop) + number(input.minSubmergence);
  const deadstockLimit = number(input.deadstockLevel);

  const constraintSet = [
    { key: 'hydraulic', label: 'NPSH', value: hydraulicLimit },
    { key: 'submergence', label: profile.floatingSuction ? 'Floating suction cover' : 'ระดับคลุมปากท่อดูด', value: submergenceLimit },
    { key: 'deadstock', label: 'Dead stock', value: deadstockLimit }
  ];
  if (profile.mechanicalRequired) constraintSet.push({ key: 'mechanical', label: profile.mechanicalLabel, value: number(input.mechanicalLimit) });
  const constraints = [...constraintSet].sort((a, b) => b.value - a.value);

  const coreMinimumLevel = constraints[0].value;
  const rundownLiters = proposedFlow * (number(input.shutdownTime) / 3600) * 1000;
  const rundownHeight = rundownLiters / (litersPerMm * 1000);
  const instrumentMarginHeight = number(input.instrumentMargin) / 1000;
  const proposedLsll = coreMinimumLevel + rundownHeight + instrumentMarginHeight;
  const finalLevelAfterRundown = proposedLsll - rundownHeight - instrumentMarginHeight;
  const proposedTankUnpumpable = Math.max(0, (proposedLsll - deadstockLimit) * litersPerMm * 1000);
  const currentTankUnpumpable = baselineTankUnpumpable(tank);
  const currentLsll = deadstockLimit + currentTankUnpumpable / (litersPerMm * 1000);
  const npshaAtFinal = pressureHead + (finalLevelAfterRundown - number(input.pumpElevation)) - proposedLoss;
  const requiredNpsha = number(input.npshr) + number(input.npshMargin);

  return {
    complete: true,
    pressureHead,
    proposedLoss,
    hydraulicLimit,
    submergenceLimit,
    deadstockLimit,
    controller: constraints[0],
    coreMinimumLevel,
    rundownLiters,
    rundownHeight,
    instrumentMarginHeight,
    proposedLsll,
    currentLsll,
    proposedTankUnpumpable,
    currentTankUnpumpable,
    reduction: currentTankUnpumpable - proposedTankUnpumpable,
    npshaAtFinal,
    requiredNpsha,
    npshSurplus: npshaAtFinal - requiredNpsha,
    litersPerMm,
    calibrationMode,
    constraints: constraintSet,
    profile
  };
}

export function scenarioValue(tank, scenarioActive, engineeringInput) {
  if (!scenarioActive) return 0;
  const result = calculateHydraulic(tank, engineeringInput);
  return result.complete ? result.proposedTankUnpumpable : baselineTankUnpumpable(tank);
}

export function summarizeTanks(tanks, scenarioState = {}, engineeringState = {}) {
  const currentActive = tanks.filter(isSourceActive);
  const currentUnpumpable = sum(currentActive, baselineTankUnpumpable);
  const currentLegalCapacity = sum(currentActive, tank => tank.legalCapacity);
  const scenarioRows = tanks.filter(tank => scenarioState[tank.recordId] ?? isSourceActive(tank));
  const scenarioUnpumpable = sum(scenarioRows, tank => scenarioValue(tank, true, engineeringState[tank.recordId]));
  const scenarioLegalCapacity = sum(scenarioRows, tank => tank.legalCapacity);
  return {
    currentTanks: currentActive.length,
    scenarioTanks: scenarioRows.length,
    currentUnpumpable,
    scenarioUnpumpable,
    reduction: currentUnpumpable - scenarioUnpumpable,
    reductionPct: currentUnpumpable ? (currentUnpumpable - scenarioUnpumpable) / currentUnpumpable * 100 : 0,
    currentLegalCapacity,
    scenarioLegalCapacity,
    capacityChange: scenarioLegalCapacity - currentLegalCapacity
  };
}

export function groupTankImpact(tanks, groupKey, scenarioState = {}, engineeringState = {}) {
  const grouped = new Map();
  tanks.forEach(tank => {
    const key = typeof groupKey === 'function' ? groupKey(tank) : tank[groupKey];
    if (!grouped.has(key)) grouped.set(key, {
      key,
      current: 0,
      scenario: 0,
      currentLegalCapacity: 0,
      scenarioLegalCapacity: 0,
      currentTanks: 0,
      scenarioTanks: 0,
      sample: tank
    });
    const item = grouped.get(key);
    const sourceActive = isSourceActive(tank);
    const active = scenarioState[tank.recordId] ?? sourceActive;
    if (sourceActive) {
      item.current += baselineTankUnpumpable(tank);
      item.currentLegalCapacity += number(tank.legalCapacity);
      item.currentTanks += 1;
    }
    if (active) {
      item.scenario += scenarioValue(tank, true, engineeringState[tank.recordId]);
      item.scenarioLegalCapacity += number(tank.legalCapacity);
      item.scenarioTanks += 1;
    }
  });
  return [...grouped.values()].map(item => ({ ...item, reduction: item.current - item.scenario }));
}

function factorial(n) {
  let result = 1;
  for (let i = 2; i <= n; i += 1) result *= i;
  return result;
}

export function erlangC({ arrivalRate, serviceRate, servers }) {
  const lambda = number(arrivalRate);
  const mu = number(serviceRate);
  const c = Math.floor(number(servers));
  if (!(lambda >= 0) || !(mu > 0) || !(c > 0)) return { valid: false, reason: 'invalid-input' };
  if (lambda === 0) return { valid: true, stable: true, utilization: 0, probabilityWait: 0, waitMinutes: 0, p90WaitMinutes: 0 };
  const utilization = lambda / (c * mu);
  if (utilization >= 1) return { valid: true, stable: false, utilization, probabilityWait: 1, waitMinutes: Infinity, p90WaitMinutes: Infinity };

  const offeredLoad = lambda / mu;
  let sumTerms = 0;
  for (let n = 0; n < c; n += 1) sumTerms += offeredLoad ** n / factorial(n);
  const tail = offeredLoad ** c / (factorial(c) * (1 - utilization));
  const p0 = 1 / (sumTerms + tail);
  const probabilityWait = tail * p0;
  const queueDecayRate = c * mu - lambda;
  const waitHours = probabilityWait / queueDecayRate;
  const p90Hours = probabilityWait <= 0.1 ? 0 : -Math.log(0.1 / probabilityWait) / queueDecayRate;
  return {
    valid: true,
    stable: true,
    utilization,
    probabilityWait,
    waitMinutes: waitHours * 60,
    p90WaitMinutes: p90Hours * 60
  };
}

export function simulatePumpOptions(input = {}) {
  const currentPumps = Math.max(1, Math.floor(number(input.currentPumps, 1)));
  const installedArms = Math.max(1, Math.floor(number(input.installedArms, 1)));
  const flowPerPump = number(input.flowPerPump);
  const armFlow = number(input.armFlow);
  const peakDaily = number(input.peakDaily);
  const operatingHours = number(input.operatingHours);
  const truckVolume = number(input.truckVolume);
  const setupMinutes = number(input.setupMinutes);
  const peakFactor = number(input.peakFactor, 1);
  const maxWait = number(input.maxWait);

  if (![flowPerPump, armFlow, operatingHours, truckVolume].every(value => value > 0)) {
    return { valid: false, reason: 'กรอก Flow, ชั่วโมงจ่าย และปริมาตรต่อรถให้มากกว่า 0' };
  }

  const trucksPerDay = peakDaily / truckVolume;
  const arrivalRate = (trucksPerDay / operatingHours) * peakFactor;
  const serviceMinutes = setupMinutes + (truckVolume / (armFlow * 1000)) * 60;
  const serviceRate = 60 / serviceMinutes;
  const options = [];

  for (let pumps = 1; pumps <= currentPumps; pumps += 1) {
    const totalFlow = pumps * flowPerPump;
    const supportedArms = Math.min(installedArms, Math.floor(totalFlow / armFlow));
    const queue = erlangC({ arrivalRate, serviceRate, servers: supportedArms });
    const pass = queue.valid && queue.stable && queue.waitMinutes <= maxWait;
    options.push({
      pumps,
      totalFlow,
      supportedArms,
      arrivalRate,
      serviceRate,
      serviceMinutes,
      ...queue,
      pass
    });
  }

  const feasible = options.filter(option => option.pass);
  const recommended = feasible.length ? feasible[0] : null;
  return {
    valid: true,
    trucksPerDay,
    arrivalRate,
    serviceMinutes,
    options,
    recommended,
    maxRemovable: recommended ? currentPumps - recommended.pumps : 0,
    noFeasibleOption: !recommended
  };
}
