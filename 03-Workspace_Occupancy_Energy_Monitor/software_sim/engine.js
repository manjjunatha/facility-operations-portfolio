/*
 * Workspace Occupancy and Energy Monitor - software engine
 * ---------------------------------------------------------------------------
 * A line-by-line port of the ESP32 firmware logic (OccupancyEnergyMonitor.ino)
 * plus a "virtual building" that produces realistic sensor readings, so the
 * whole system can run with no hardware: in the browser (index.html), in
 * Node (generate_data.js) and in the tests (test_engine.js).
 *
 *   Monitor  = the firmware: occupancy timeout, waste grace timer, one alert
 *              per waste event, one DATA row per room per log interval.
 *   Sensors  = PIR (motion pulses), LDR (mV), CT clamp (RMS amps from a
 *              sampled 50 Hz waveform, same maths as readCtAmps()).
 *   World    = people, light switches and AC units in each room.
 *   Analyse  = the Excel Dashboard formulas, for the browser report tab.
 */
(function (root) {
  'use strict';

  const DEFAULTS = {
    occupancyTimeoutS: 300,   // OCCUPANCY_TIMEOUT_MS = 5 min
    wasteGraceS: 600,         // WASTE_GRACE_MS = 10 min
    logIntervalS: 60,         // LOG_INTERVAL_MS = 60 s
    lightOnMv: 1500,          // LIGHT_ON_MV
    acOnAmps: 0.8,            // AC_ON_AMPS
    ctAmpsPerVolt: 30,        // SCT-013-030: 1 V RMS = 30 A
    ctSamples: 400,           // CT_SAMPLES (100 us apart = 40 ms = 2 cycles @50 Hz)
    voltage: 230,
    powerFactor: 0.9,
    tariff: 7.45,             // Rs/kWh: KERC LT-3a Rs 7.10 + P&G surcharge Rs 0.35 (FY 2026-27)
    workStart: 8,
    workEnd: 18,
    underUse: 0.45,
    projectionDays: 30,
  };

  const ROOMS = [
    { name: 'Room 101 - Classroom', lightW: 200, acRunA: 6.2 },
    { name: 'Lab 2 - Electronics', lightW: 240, acRunA: 6.6 },
    { name: 'Faculty Room', lightW: 120, acRunA: 4.4 },
  ];

  // ----------------------------- seeded RNG --------------------------------
  function rng(seed) {             // mulberry32
    let a = seed >>> 0;
    return function () {
      a |= 0; a = (a + 0x6D2B79F5) | 0;
      let t = Math.imul(a ^ (a >>> 15), 1 | a);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }
  function gauss(r) { return Math.sqrt(-2 * Math.log(r() || 1e-9)) * Math.cos(2 * Math.PI * r()); }

  // ------------------------------- sensors ---------------------------------
  // Same two-pass maths as readCtAmps(): mean of samples, then RMS of deviation.
  function ctRms(samplesMv, ampsPerVolt) {
    let sum = 0;
    for (const s of samplesMv) sum += s;
    const mean = sum / samplesMv.length;
    let sq = 0;
    for (const s of samplesMv) { const d = s - mean; sq += d * d; }
    return Math.sqrt(sq / samplesMv.length) / 1000 * ampsPerVolt;
  }
  // Builds the mV waveform the ESP32 ADC would see for a given RMS current.
  function ctWaveform(amps, cfg, r) {
    const n = cfg.ctSamples, out = new Array(n);
    const peakMv = amps / cfg.ctAmpsPerVolt * Math.SQRT2 * 1000;
    const phase = r ? r() * 2 * Math.PI : 0;
    for (let i = 0; i < n; i++) {
      const t = i * 100e-6;
      const noise = r ? gauss(r) * 2 : 0;          // ~2 mV ADC noise
      out[i] = Math.round(1650 + peakMv * Math.sin(2 * Math.PI * 50 * t + phase) + noise);
    }
    return out;
  }

  // ------------------------------- firmware --------------------------------
  class Monitor {
    constructor(rooms, cfg) {
      this.rooms = rooms;
      this.cfg = Object.assign({}, DEFAULTS, cfg || {});
      this.state = rooms.map(() => ({
        lastMotion: 0, everMotion: false, occupied: false, lightOn: false, acOn: false,
        acAmps: 0, wasteStart: 0, waste: false, wasteAlerts: 0, ldrMv: 0,
      }));
      this.lastLog = 0;
    }
    // reading = { pir: bool, ldrMv: number, ctSamplesMv?: number[], ctAmps?: number }
    sense(r, now, reading) {          // now in seconds (millis()/1000)
      const s = this.state[r], c = this.cfg, alerts = [];
      if (reading.pir) { s.lastMotion = now; s.everMotion = true; }
      s.occupied = s.everMotion && (now - s.lastMotion) < c.occupancyTimeoutS;
      s.ldrMv = reading.ldrMv;
      s.lightOn = reading.ldrMv > c.lightOnMv;
      s.acAmps = reading.ctSamplesMv ? ctRms(reading.ctSamplesMv, c.ctAmpsPerVolt) : reading.ctAmps;
      s.acOn = s.acAmps > c.acOnAmps;
      const emptyAndOn = !s.occupied && (s.lightOn || s.acOn);
      if (emptyAndOn) {
        if (s.wasteStart === 0) s.wasteStart = now ? now : 1e-3;
        const nowWaste = (now - s.wasteStart) >= c.wasteGraceS;
        if (nowWaste && !s.waste) {
          s.wasteAlerts++;
          const what = (s.lightOn ? 'Lights' : '') + (s.acOn ? (s.lightOn ? ' + AC' : 'AC') : '');
          alerts.push({ t: now, room: this.rooms[r].name, msg: what + ' left ON in empty room' });
        }
        s.waste = nowWaste;
      } else {
        s.wasteStart = 0;
        s.waste = false;
      }
      return alerts;
    }
    // One DATA row per room, exactly the firmware's serial format fields.
    logRows() {
      return this.state.map((s, r) => ({
        room: this.rooms[r].name, occupied: s.occupied ? 1 : 0, lightOn: s.lightOn ? 1 : 0,
        acOn: s.acOn ? 1 : 0, acAmps: Math.round(s.acAmps * 100) / 100, waste: s.waste ? 1 : 0,
      }));
    }
    serialLine(uptimeS, row) {
      return `DATA,${Math.floor(uptimeS)},${row.room},${row.occupied},${row.lightOn},${row.acOn},${row.acAmps.toFixed(2)},${row.waste}`;
    }
  }

  // ------------------------------ virtual room -----------------------------
  // Physical state of one room; produces sensor readings each second.
  class VirtualRoom {
    constructor(spec, r) {
      this.spec = spec; this.r = r;
      this.people = 0; this.lights = false; this.ac = false;
      this.compressor = 1;      // inverter AC load factor 0.45..1
      this.pirHigh = 0;         // seconds of PIR pulse left (HC-SR501 ~2.5 s at min delay)
    }
    read(daylight, cfg, fullCt) {
      const r = this.r;
      // PIR: each person moves visibly every ~40 s on average.
      if (this.pirHigh > 0) this.pirHigh--;
      else if (this.people > 0 && r() < 1 - Math.pow(1 - 1 / 40, this.people)) this.pirHigh = 3;
      else if (r() < 1 / 36000) this.pirHigh = 3;          // rare false trigger (~1 per 10 h)
      // LDR: tube lights give ~2300 mV, window daylight leaks in up to ~600 mV.
      const ldrMv = Math.max(0, Math.round(250 + daylight * 600 + (this.lights ? 2300 : 0) + gauss(r) * 40));
      // CT: running AC draws acRunA x compressor load; standby ~0.1 A.
      if (this.ac && r() < 0.01) this.compressor = 0.45 + 0.55 * r();
      const amps = this.ac ? this.spec.acRunA * this.compressor : 0.06 + 0.05 * r();
      const reading = { pir: this.pirHigh > 0, ldrMv };
      if (fullCt) reading.ctSamplesMv = ctWaveform(amps, cfg, r);
      else reading.ctAmps = Math.abs(amps + gauss(r) * 0.03);
      return reading;
    }
  }

  function daylightAt(hour) {        // 0 at night, 1 at noon (Mangalore ~6:30-18:15 in Nov)
    if (hour < 6.5 || hour > 18.25) return 0;
    return Math.sin(Math.PI * (hour - 6.5) / 11.75);
  }

  // ---------------------- weekly behaviour (data generator) ----------------
  // Builds per-room event lists for one weekday: sessions where people are in,
  // and how long lights/AC are left on afterwards (forgetfulness).
  function daySchedule(roomIdx, weekday, r) {
    const ev = [];   // {start,end,people,lights,ac,leaveLightsMin,leaveAcMin} hours
    if (roomIdx === 0) {            // classroom: lecture blocks
      const blocks = [[9, 10], [10, 11], [11.25, 12.25], [12.25, 13.25], [14, 15], [15, 16], [16, 17]];
      for (const [a, b] of blocks) if (r() < 0.78) ev.push({ start: a, end: b - 0.05, people: 40 });
    } else if (roomIdx === 1) {     // lab: two long practical sessions, sometimes one
      if (r() < 0.75) ev.push({ start: 9.5, end: 12.5, people: 25 });
      if (r() < 0.55) ev.push({ start: 14, end: 16.75, people: 22 });
    } else {                        // faculty room: people drift in and out all day
      let t = 8.5;
      while (t < 17.5) {
        const len = 0.5 + r() * 1.5;
        if (r() < 0.85) ev.push({ start: t, end: Math.min(t + len, 18), people: 1 + Math.floor(r() * 4) });
        t += len + r() * 0.5;
      }
    }
    // merge overlapping/adjacent sessions
    ev.sort((a, b) => a.start - b.start);
    const merged = [];
    for (const e of ev) {
      const last = merged[merged.length - 1];
      if (last && e.start - last.end < 0.2) last.end = Math.max(last.end, e.end);
      else merged.push(Object.assign({}, e));
    }
    for (const e of merged) {
      e.lights = true; e.ac = true;
      // after each session lights/AC are sometimes left on
      e.leaveLightsMin = r() < 0.30 ? 5 + r() * 60 : 0;
      e.leaveAcMin = r() < 0.18 ? 5 + r() * 45 : 0;
    }
    return merged;
  }

  // What the timetable says a room looks like at a given hour.
  function scheduleState(sched, hour) {
    let people = 0, lights = false, ac = false;
    for (const e of sched) {
      if (hour >= e.start && hour < e.end) { people = e.people; lights = true; ac = true; }
      else if (hour >= e.end) {
        if (hour < e.end + e.leaveLightsMin / 60) lights = true;
        if (hour < e.end + e.leaveAcMin / 60) ac = true;
      }
    }
    return { people, lights, ac };
  }

  /**
   * Simulates `days` days starting at startDate (local midnight) at 1 s steps,
   * running the firmware Monitor on the virtual sensors. Returns the CSV rows
   * (same columns as serial_logger.py) and alerts.
   * extraEvents: [{day, room, lightsOffHour, acOffHour}] forced "left on" events.
   * onDay(dayIndex): optional progress callback after each simulated day.
   */
  function simulateWeek(opts) {
    const cfg = Object.assign({}, DEFAULTS, opts.cfg || {});
    const r = rng(opts.seed || 2026);
    const rooms = opts.rooms || ROOMS;
    const days = opts.days || 5;
    const vr = rooms.map((s) => new VirtualRoom(s, r));
    const mon = new Monitor(rooms, cfg);
    const rows = [], alerts = [];
    const start = opts.startDate;           // {y,m,d}
    const t0 = Date.UTC(start.y, start.m - 1, start.d) / 1000;  // treat as local clock
    const fmt = (sec) => new Date(sec * 1000).toISOString().replace('T', ' ').slice(0, 19);
    const sched = [];
    for (let d = 0; d < days; d++) sched.push(rooms.map((_, i) => daySchedule(i, d, r)));
    for (const x of (opts.extraEvents || [])) {
      const list = sched[x.day][x.room];
      const last = list[list.length - 1];
      if (x.lightsOffHour !== undefined) last.leaveLightsMin = (x.lightsOffHour - last.end) * 60;
      if (x.acOffHour !== undefined) last.leaveAcMin = (x.acOffHour - last.end) * 60;
    }
    const total = days * 86400;
    for (let t = 0; t < total; t++) {
      const day = Math.floor(t / 86400), hour = (t % 86400) / 3600;
      for (let i = 0; i < rooms.length; i++) {
        const v = vr[i], st = scheduleState(sched[day][i], hour);
        v.people = st.people; v.lights = st.lights; v.ac = st.ac;
        mon.sense(i, t + 1, v.read(daylightAt(hour), cfg, false)).forEach((a) =>
          alerts.push({ ts: fmt(t0 + t), room: a.room, msg: a.msg }));
      }
      if ((t + 1) % cfg.logIntervalS === 0) {
        const ts = fmt(t0 + t + 1 - cfg.logIntervalS);   // stamp at interval start, like the sample data
        for (const row of mon.logRows()) rows.push(Object.assign({ ts }, row));
      }
      if ((t + 1) % 86400 === 0 && opts.onDay) opts.onDay(day);
    }
    return { rows, alerts, cfg };
  }

  // ------------------------------- analysis --------------------------------
  // Same formulas as the Excel Dashboard sheet.
  function analyse(rows, rooms, cfg) {
    cfg = Object.assign({}, DEFAULTS, cfg || {});
    const iv = cfg.logIntervalS / 60;                // minutes per row
    const per = rooms.map((rm) => ({ room: rm.name, lightW: rm.lightW, n: 0, occ: 0, whN: 0, whOcc: 0,
      lightsEmpty: 0, acEmpty: 0, wasteRows: 0, acAmpSum: 0 }));
    const idx = Object.fromEntries(rooms.map((rm, i) => [rm.name, i]));
    const byDay = {};
    let tmin = Infinity, tmax = -Infinity;
    const hourOcc = rooms.map(() => Array.from({ length: 24 }, () => [0, 0]));
    const hourWaste = rooms.map(() => Array.from({ length: 24 }, () => [0, 0]));
    for (const x of rows) {
      const i = idx[x.room]; if (i === undefined) continue;
      const p = per[i], hr = +x.ts.slice(11, 13), t = Date.parse(x.ts.replace(' ', 'T') + 'Z');
      tmin = Math.min(tmin, t); tmax = Math.max(tmax, t);
      p.n++; if (x.occupied) p.occ++;
      if (hr >= cfg.workStart && hr < cfg.workEnd) { p.whN++; if (x.occupied) p.whOcc++; }
      const emptyL = !x.occupied && x.lightOn, emptyA = !x.occupied && x.acOn;
      if (emptyL) p.lightsEmpty++;
      if (emptyA) { p.acEmpty++; p.acAmpSum += x.acAmps; }
      if (x.waste) p.wasteRows++;
      hourOcc[i][hr][1]++; if (x.occupied) hourOcc[i][hr][0]++;
      hourWaste[i][hr][1]++; if (emptyL || emptyA) hourWaste[i][hr][0]++;
      const d = x.ts.slice(0, 10);
      byDay[d] = byDay[d] || rooms.map(() => 0);
      byDay[d][i] += (emptyL ? iv / 60 * p.lightW / 1000 : 0) +
        (emptyA ? x.acAmps * cfg.voltage * cfg.powerFactor * iv / 60 / 1000 : 0);
    }
    const daysLogged = rows.length ? (tmax - tmin) / 86400000 + iv / 1440 : 0;
    const out = per.map((p) => {
      const lightsKwh = p.lightsEmpty * iv / 60 * p.lightW / 1000;
      const acKwh = p.acAmpSum * cfg.voltage * cfg.powerFactor * iv / 60 / 1000;
      const kwh = lightsKwh + acKwh, cost = kwh * cfg.tariff;
      const util = p.whN ? p.whOcc / p.whN : 0;
      let status = 'OK';
      if (!p.n) status = 'No data';
      else if (util < cfg.underUse && kwh > 0) status = 'Under-used + Waste';
      else if (util < cfg.underUse) status = 'Under-used';
      else if (kwh > 0) status = 'Energy waste';
      return {
        room: p.room, loggedH: p.n * iv / 60, occupiedH: p.occ * iv / 60, utilisation: util,
        lightsEmptyH: p.lightsEmpty * iv / 60, acEmptyH: p.acEmpty * iv / 60, wasteAlertH: p.wasteRows * iv / 60,
        lightsKwh, acKwh, kwh, cost, projected: daysLogged ? cost / daysLogged * cfg.projectionDays : 0, status,
      };
    });
    let whN = 0, whOcc = 0; per.forEach((p) => { whN += p.whN; whOcc += p.whOcc; });
    const total = {
      kwh: out.reduce((a, b) => a + b.kwh, 0), cost: out.reduce((a, b) => a + b.cost, 0),
      projected: out.reduce((a, b) => a + b.projected, 0), utilisation: whN ? whOcc / whN : 0,
      wasteAlertH: out.reduce((a, b) => a + b.wasteAlertH, 0), daysLogged,
    };
    return { rooms: out, total, byDay, hourOcc, hourWaste };
  }

  function toCsv(rows) {
    const lines = ['Timestamp,Room,Occupied,Light_On,AC_On,AC_Amps,Waste_Flag'];
    for (const x of rows) lines.push(`${x.ts},${x.room},${x.occupied},${x.lightOn},${x.acOn},${x.acAmps.toFixed(2)},${x.waste}`);
    return lines.join('\n') + '\n';
  }
  function parseCsv(text) {
    const rows = [];
    for (const line of text.replace(/^﻿/, '').split(/\r?\n/).slice(1)) {
      const p = line.split(',');
      if (p.length < 7 || !p[0]) continue;
      const ts = p[0].trim().replace('T', ' ');
      if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}/.test(ts)) continue;
      rows.push({ ts: ts.length === 16 ? ts + ':00' : ts.slice(0, 19), room: p[1].trim(), occupied: +p[2], lightOn: +p[3], acOn: +p[4], acAmps: +p[5], waste: +p[6] });
    }
    return rows;
  }

  const api = { DEFAULTS, ROOMS, rng, gauss, ctRms, ctWaveform, Monitor, VirtualRoom, daylightAt,
    daySchedule, scheduleState, simulateWeek, analyse, toCsv, parseCsv };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.OccEngine = api;
})(typeof window !== 'undefined' ? window : globalThis);
