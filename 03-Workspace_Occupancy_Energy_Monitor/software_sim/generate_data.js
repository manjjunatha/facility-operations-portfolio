// Generates the sample week with the software monitor (no hardware needed).
//   node generate_data.js [--start 2026-11-23] [--days 5] [--seed 2026] [--out ../sample_data/occupancy_log_sample.csv]
// Writes the CSV in the same format as tools/serial_logger.py, plus alerts.csv.
const fs = require('fs');
const path = require('path');
const E = require('./engine.js');

const arg = (k, d) => { const i = process.argv.indexOf('--' + k); return i > 0 ? process.argv[i + 1] : d; };
const [y, m, d] = arg('start', '2026-11-23').split('-').map(Number);
const days = +arg('days', 5);
const out = arg('out', path.join(__dirname, '..', 'sample_data', 'occupancy_log_sample.csv'));

const res = E.simulateWeek({
  startDate: { y, m, d }, days, seed: +arg('seed', 2026),
  // Two realistic incidents: the Lab AC is left running after Wednesday's last
  // session until the 23:30 security round, and Room 101's lights stay on
  // after Thursday's last lecture until the 19:30 cleaning round.
  extraEvents: days >= 4 ? [{ day: 2, room: 1, acOffHour: 23.5, lightsOffHour: 19 }, { day: 3, room: 0, lightsOffHour: 19.5 }] : [],
});
fs.writeFileSync(out, E.toCsv(res.rows));
fs.writeFileSync(path.join(path.dirname(out), 'alerts_sample.csv'),
  'Timestamp,Room,Message\n' + res.alerts.map((a) => `${a.ts},${a.room},${a.msg}`).join('\n') + '\n');

const a = E.analyse(res.rows, E.ROOMS, { logIntervalS: 60 });
console.log(`${res.rows.length} rows, ${res.alerts.length} alerts -> ${out}`);
for (const r of a.rooms)
  console.log(`${r.room.padEnd(22)} util ${(r.utilisation * 100).toFixed(1)}%  lightsEmpty ${r.lightsEmptyH.toFixed(2)} h  acEmpty ${r.acEmptyH.toFixed(2)} h  ${r.kwh.toFixed(2)} kWh  Rs ${r.cost.toFixed(0)}  ${r.status}`);
console.log(`TOTAL ${a.total.kwh.toFixed(2)} kWh  Rs ${a.total.cost.toFixed(0)}  projected Rs ${a.total.projected.toFixed(0)}/30 d  util ${(a.total.utilisation * 100).toFixed(1)}%`);
console.log(JSON.stringify(a.byDay));
fs.writeFileSync(path.join(__dirname, 'expected_results.json'), JSON.stringify(a, null, 1));
