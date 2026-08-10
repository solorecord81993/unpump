import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {
  calculateHydraulic, erlangC, getTankTypeProfile, simulatePumpOptions, summarizeTanks
} from '../core.js';

test('default tank dataset reproduces active baseline totals', () => {
  const payload = JSON.parse(fs.readFileSync(new URL('../data/tanks.json', import.meta.url), 'utf8'));
  const summary = summarizeTanks(payload.rows);
  assert.equal(summary.currentTanks, 215);
  assert.ok(Math.abs(summary.currentUnpumpable - 37601957) < 1);
  assert.ok(Math.abs(summary.currentLegalCapacity - 884461909.02) < 1);
});

test('hydraulic LSLL uses quadratic suction loss and controlling constraint', () => {
  const tank = { capacity100: 10_000_000, tankUnpumpable: 1_000_000 };
  const result = calculateHydraulic(tank, {
    currentFlow: 300, proposedFlow: 150, currentLoss: 2,
    density: 750, surfacePressure: 101.325, vaporPressure: 50,
    npshr: 3, npshMargin: 1, pumpElevation: 1,
    nozzleTop: 1.5, minSubmergence: .5, deadstockLevel: 0,
    litersPerMm: 1000, shutdownTime: 10, instrumentMargin: 100
  });
  assert.equal(result.complete, true);
  assert.ok(Math.abs(result.proposedLoss - .5) < 1e-9);
  assert.ok(result.proposedLsll >= result.coreMinimumLevel);
  assert.ok(result.npshSurplus > -1e-9);
});

test('Erlang C identifies unstable and stable queues', () => {
  assert.equal(erlangC({ arrivalRate: 5, serviceRate: 2, servers: 2 }).stable, false);
  const stable = erlangC({ arrivalRate: 2, serviceRate: 2, servers: 2 });
  assert.equal(stable.stable, true);
  assert.ok(stable.waitMinutes > 0);
});

test('pump optimizer finds the smallest pump count passing wait SLA', () => {
  const result = simulatePumpOptions({
    currentPumps: 4, installedArms: 6, flowPerPump: 120, armFlow: 80,
    peakDaily: 500000, operatingHours: 16, truckVolume: 18000,
    setupMinutes: 12, peakFactor: 1.35, maxWait: 20
  });
  assert.equal(result.valid, true);
  assert.ok(result.recommended);
  assert.equal(result.recommended.pass, true);
  assert.equal(result.maxRemovable, 4 - result.recommended.pumps);
});

test('tank type profile applies mechanical and strapping rules', () => {
  const floating = getTankTypeProfile({ tankType: 'INTERNAL FLOATING ROOF, FLOATING SUCTION' });
  assert.equal(floating.mechanicalRequired, true);
  assert.equal(floating.floatingSuction, true);
  const sphere = getTankTypeProfile({ tankType: 'SPHERE TANK' });
  assert.equal(sphere.requiresStrapping, true);
  assert.equal(sphere.kind, 'sphere');
});

test('floating roof requires a mechanical minimum level', () => {
  const result = calculateHydraulic({ tankType: 'EXTERNAL FLOATING ROOF', capacity100: 10_000_000 }, {
    currentFlow: 300, proposedFlow: 200, currentLoss: 1, density: 750,
    surfacePressure: 101.325, vaporPressure: 50, npshr: 3, npshMargin: 1,
    pumpElevation: 1, nozzleTop: 1, minSubmergence: .5, deadstockLevel: 0,
    litersPerMm: 1000, shutdownTime: 5, instrumentMargin: 100
  });
  assert.equal(result.complete, false);
  assert.ok(result.missing.some(label => label.includes('Floating roof')));
});
