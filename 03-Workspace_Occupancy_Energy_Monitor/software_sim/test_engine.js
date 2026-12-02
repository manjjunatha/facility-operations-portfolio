// Unit tests for the software monitor.  Run:  node test_engine.js
const assert = require('assert');
const E = require('./engine.js');

let passed = 0;
function test(name, fn) {
  try { fn(); passed++; console.log('PASS  ' + name); }
  catch (e) { console.log('FAIL  ' + name + '\n      ' + e.message); process.exitCode = 1; }
}
const ROOM = [{ name: 'Test Room', lightW: 200 }];
const LIGHTS_ON = 2600, DARK = 300;

test('CT RMS: 100 mV-peak 50 Hz signal reads 2.12 A (same as firmware test)', () => {
  const amps = 0.1 / Math.SQRT2 * 30;             // 100 mV peak -> 70.7 mV RMS -> 2.121 A
  const a = E.ctRms(E.ctWaveform(amps, E.DEFAULTS, null), 30);
  assert.ok(Math.abs(a - 2.12) < 0.02, 'got ' + a.toFixed(3));
});

test('CT RMS: running 1.5 t AC (6.2 A) reads within 2 % with ADC noise', () => {
  const a = E.ctRms(E.ctWaveform(6.2, E.DEFAULTS, E.rng(1)), 30);
  assert.ok(Math.abs(a - 6.2) / 6.2 < 0.02, 'got ' + a.toFixed(3));
});

test('CT RMS: standby current (0.1 A) stays below the 0.8 A AC_ON threshold', () => {
  const a = E.ctRms(E.ctWaveform(0.1, E.DEFAULTS, E.rng(2)), 30);
  assert.ok(a < 0.8, 'got ' + a.toFixed(3));
});

test('Room reads EMPTY exactly 300 s after the last motion', () => {
  const m = new E.Monitor(ROOM);
  m.sense(0, 10, { pir: true, ldrMv: LIGHTS_ON, ctAmps: 0.1 });
  m.sense(0, 309, { pir: false, ldrMv: LIGHTS_ON, ctAmps: 0.1 });
  assert.strictEqual(m.state[0].occupied, true, 'still occupied at 299 s');
  m.sense(0, 310, { pir: false, ldrMv: LIGHTS_ON, ctAmps: 0.1 });
  assert.strictEqual(m.state[0].occupied, false, 'empty at 300 s');
});

test('Exactly ONE alert, 600 s after the room went empty with lights + AC on', () => {
  const m = new E.Monitor(ROOM);
  const alerts = [];
  for (let t = 1; t <= 3600; t++) {
    const r = { pir: t <= 60, ldrMv: LIGHTS_ON, ctAmps: 6.0 };
    m.sense(0, t, r).forEach((a) => alerts.push(a));
  }
  assert.strictEqual(alerts.length, 1, 'alerts: ' + alerts.length);
  // last motion t=60 -> empty from t=360 -> waste from t=960
  assert.strictEqual(alerts[0].t, 960);
  assert.strictEqual(alerts[0].msg, 'Lights + AC left ON in empty room');
});

test('Someone walking back in cancels the waste state; a new event re-alerts', () => {
  const m = new E.Monitor(ROOM);
  const alerts = [];
  for (let t = 1; t <= 4000; t++) {
    const pir = t <= 10 || t === 1500;            // re-entry at 1500 s
    m.sense(0, t, { pir, ldrMv: LIGHTS_ON, ctAmps: 0.1 }).forEach((a) => alerts.push(a));
    if (t === 1500) assert.strictEqual(m.state[0].waste, false, 'waste cleared on re-entry');
  }
  assert.strictEqual(alerts.length, 2);
  assert.strictEqual(alerts[1].t, 1500 + 300 + 600);
  assert.strictEqual(alerts[0].msg, 'Lights left ON in empty room');
});

test('Daylight alone never reads as lights ON (max ~850 mV < 1500 mV)', () => {
  const v = new E.VirtualRoom({ acRunA: 6 }, E.rng(3));
  let maxMv = 0;
  for (let i = 0; i < 5000; i++) maxMv = Math.max(maxMv, v.read(1, E.DEFAULTS, false).ldrMv);
  assert.ok(maxMv < 1500, 'max ' + maxMv);
});

test('Lights switched off before grace period ends: no alert', () => {
  const m = new E.Monitor(ROOM);
  let n = 0;
  for (let t = 1; t <= 3000; t++)
    n += m.sense(0, t, { pir: t < 5, ldrMv: t < 700 ? LIGHTS_ON : DARK, ctAmps: 0.1 }).length;
  assert.strictEqual(n, 0);
});

test('Analyse(): kWh and Rs match a hand calculation', () => {
  // 60 one-minute rows: 30 occupied, 20 empty+lights, 10 empty+AC at 5 A
  const rows = [];
  for (let i = 0; i < 60; i++) {
    const ts = `2026-11-23 10:${String(i).padStart(2, '0')}:00`;
    if (i < 30) rows.push({ ts, room: 'Test Room', occupied: 1, lightOn: 1, acOn: 1, acAmps: 5, waste: 0 });
    else if (i < 50) rows.push({ ts, room: 'Test Room', occupied: 0, lightOn: 1, acOn: 0, acAmps: 0.1, waste: 1 });
    else rows.push({ ts, room: 'Test Room', occupied: 0, lightOn: 0, acOn: 1, acAmps: 5, waste: 1 });
  }
  const res = E.analyse(rows, ROOM, { logIntervalS: 60 });
  const lights = 20 / 60 * 200 / 1000;            // 0.0667 kWh
  const ac = 10 * 5 * 230 * 0.9 / 60 / 1000;      // 0.1725 kWh
  assert.ok(Math.abs(res.rooms[0].kwh - (lights + ac)) < 1e-9);
  assert.ok(Math.abs(res.rooms[0].cost - (lights + ac) * 7.45) < 1e-9);
  assert.strictEqual(res.rooms[0].utilisation, 0.5);
});

test('CSV round trip keeps every field', () => {
  const rows = [{ ts: '2026-11-23 00:00:00', room: 'Faculty Room', occupied: 0, lightOn: 1, acOn: 0, acAmps: 0.12, waste: 1 }];
  assert.deepStrictEqual(E.parseCsv(E.toCsv(rows)), rows);
});

test('One simulated day: 1440 rows per room, waste flag only when empty and ON', () => {
  const res = E.simulateWeek({ startDate: { y: 2026, m: 11, d: 23 }, days: 1, seed: 7 });
  assert.strictEqual(res.rows.length, 1440 * 3);
  for (const x of res.rows) if (x.waste) assert.ok(!x.occupied && (x.lightOn || x.acOn), JSON.stringify(x));
  assert.ok(res.alerts.length >= 1, 'expected at least one waste alert');
});

console.log(`\n${passed} tests passed` + (process.exitCode ? ' (with failures)' : ''));
