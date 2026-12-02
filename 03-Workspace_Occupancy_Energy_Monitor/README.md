# Workspace Occupancy and Energy Monitor
**ESP32 · PIR / LDR / CT-clamp sensors · Python logger · MS Excel**

> **Runs with or without hardware.** The `software_sim/` folder is a complete software version: open `software_sim/index.html` in any browser (no install) to run three virtual rooms with virtual PIR, LDR and CT-clamp sensors through the same logic as the firmware, with live alerts, a serial monitor, CSV download and an energy report. `wokwi/` runs the real C++ firmware on the free online ESP32 simulator at wokwi.com.

## Try it online (no hardware needed)
- **Wokwi: the real ESP32 firmware on a simulated board:** https://wokwi.com/projects/482093147095088129
  Press ▶, drag the top light sensor's lux slider to 500 and wait about 60 s: the red LED and buzzer fire and the Serial Monitor prints
  `ALERT,...,Room 101 - Classroom,Lights left ON in empty room`.
- **Browser simulator:** download this repo and open `software_sim/index.html` in Chrome or Edge, then press **Demo**.

An ESP32 watches up to three rooms. A PIR sensor detects whether each room is occupied, an LDR detects whether its lights are on, and a non-invasive CT clamp measures whether its AC is drawing current. If a room stays **empty with lights or AC on for more than 10 minutes**, the ESP32 sounds a buzzer, lights an LED, and logs an alert. Every minute it logs each room's state over USB; a Python script saves this to CSV, and an Excel report turns it into utilisation %, hours of waste, kWh and ₹ lost per room.

## Folder layout
```
software_sim/index.html            SOFTWARE VERSION: open in a browser (self-contained, works offline)
software_sim/engine.js             firmware logic ported to JavaScript + virtual sensors + report maths
software_sim/test_engine.js        11 unit tests            (node test_engine.js)
software_sim/generate_data.js      makes the sample week    (node generate_data.js)
software_sim/app.src.html, build.js  page source; build.js inlines engine.js into index.html
wokwi/sketch.ino, diagram.json     firmware + circuit for the wokwi.com online ESP32 simulator
firmware/OccupancyEnergyMonitor/OccupancyEnergyMonitor.ino   ESP32 sketch for real hardware
tools/serial_logger.py             saves the ESP32's serial output to CSV
excel/Occupancy_Energy_Report.xlsx dashboard (paste CSV into Raw_Data)
sample_data/occupancy_log_sample.csv   5-day log, 23-27 Nov 2026, 1-minute interval (from the software version)
sample_data/alerts_sample.csv          the 14 waste alerts raised that week
docs/                              presentation (.pptx) and demo video (.mp4)
```

## Software version (no hardware)
### Option A: browser simulator (`software_sim/index.html`)
Double-click `index.html`. Nothing to install, and it works offline.
- **Live monitor:** three room cards show the people inside, light and AC state, raw sensor readings (PIR HIGH/LOW, LDR mV, CT amps), time since last motion and a countdown to the waste alert. When the alert fires, the card turns red, a three-beep buzzer sounds, and an `ALERT` line appears in the serial monitor, exactly as the ESP32 prints it.
- **Auto mode** follows a weekday timetable (lectures, lab sessions, faculty coming and going) where people sometimes forget to switch things off. **Manual mode** lets you add or remove people and flip switches. **Demo** button: a class leaves Room 101 with the lights and AC on, and the alert fires 15 simulated minutes after the last motion.
- Speed: pause, 1×, 10×, 60×, 300×. At 1× and 10× the CT clamp is simulated as a 400-sample 50 Hz waveform and its RMS is computed like `readCtAmps()`.
- **Download log CSV** gives the same columns as `serial_logger.py`, ready to paste into the Excel report.
- **Energy report** tab: the Excel dashboard formulas in the browser, for this session's log, the sample week, or any uploaded CSV.
- **Settings** tab: every firmware constant (timeouts, thresholds), tariff, lighting loads.

### Option B: Wokwi online simulator (`wokwi/`)
Ready-made project: https://wokwi.com/projects/482093147095088129 (just press ▶). To build it yourself:

1. Go to https://wokwi.com/projects/new/esp32.
2. Replace the editor's `sketch.ino` with `wokwi/sketch.ino`, and `diagram.json` with `wokwi/diagram.json`. Press ▶.
3. Click a PIR sensor and press *Simulate motion*; drag a photoresistor's lux slider up (lights on) and turn a potentiometer (AC current, 0–3.3 V = 0–10 A).

The Wokwi build is the same firmware with three changes, all marked in the code: a potentiometer replaces the CT clamp, the Wokwi photoresistor module's output is inverted (voltage falls as light rises), and timers are shortened to 30 s / 60 s / 10 s so a full waste event takes about 1.5 minutes.

## Bill of materials (per 3 rooms)
| Qty | Part | Approx. price (Rs) |
|---|---|---|
| 1 | ESP32 DevKit V1 (38-pin) | 400 |
| 3 | HC-SR501 PIR motion sensor | 3 × 70 |
| 3 | LDR (5 mm) + 10 kΩ resistor | 3 × 10 |
| 3 | SCT-013-030 CT clamp (30 A / 1 V, built-in burden) | 3 × 450 |
| 3 | 3.5 mm audio jack breakout (for CT plug) | 3 × 30 |
| 6 | 10 kΩ resistors (CT bias divider) + 3 × 10 µF capacitors | 30 |
| 1 | Active buzzer 5 V | 20 |
| 1 | Breadboard / perfboard, jumper wires, USB cable | 150 |

*Prices are rough Robu.in / local-market estimates; check current listings. None of this is needed for the software version.*

## Wiring
| Room | PIR OUT | LDR (analog) | CT clamp (analog) |
|---|---|---|---|
| Room 101 - Classroom | GPIO 27 | GPIO 32 | GPIO 33 |
| Lab 2 - Electronics | GPIO 26 | GPIO 34 | GPIO 35 |
| Faculty Room | GPIO 25 | GPIO 36 (VP) | GPIO 39 (VN) |

Buzzer + → GPIO 14 (– to GND). Status LED = on-board GPIO 2.

- **PIR (HC-SR501):** VCC → 5 V (VIN), GND → GND, OUT → GPIO. Output is 3.3 V, safe for the ESP32. Set the module's time-delay pot to minimum; the firmware handles the 5-minute hold.
- **LDR:** 3.3 V → LDR → GPIO → 10 kΩ → GND. More light = higher voltage. Mount it facing the room's tube lights, away from windows.
- **CT clamp (SCT-013-030):** clip it around **one** wire (live only) of the AC's supply. *It is non-invasive, so no mains wiring is opened.* Make a 1.65 V bias point with two 10 kΩ resistors in series between 3.3 V and GND, plus 10 µF from the midpoint to GND. Connect one lead of the clamp's 3.5 mm plug to this bias point and the other lead to the room's CT GPIO. The GPIO then sees 1.65 V ± the AC signal.

> ⚠️ Only clip the CT clamp around an insulated wire, for example inside the AC's isolator box with an electrician's help. Never open live mains wiring yourself.

Only ADC1 pins (32–39) are used, so Wi-Fi can be switched on without breaking analog reads.

## Firmware
1. Arduino IDE → Boards Manager → install **esp32 by Espressif**. Select **ESP32 Dev Module**.
2. Open `firmware/OccupancyEnergyMonitor/OccupancyEnergyMonitor.ino` and upload.
3. Open the Serial Monitor at **115200** baud. After a 30 s PIR warm-up you will see lines like:
```
DATA,90,Room 101 - Classroom,1,1,1,6.12,0
ALERT,1512,Room 101 - Classroom,Lights + AC left ON in empty room
```
`DATA,uptime_s,room,occupied,light_on,ac_on,ac_amps,waste`

**Settings at the top of the sketch:**
| Constant | Default | Meaning |
|---|---|---|
| `OCCUPANCY_TIMEOUT_MS` | 5 min | no motion this long ⇒ room empty |
| `WASTE_GRACE_MS` | 10 min | empty + ON this long ⇒ waste alert |
| `LOG_INTERVAL_MS` | 60 s | logging interval (set the same in Excel Settings) |
| `LIGHT_ON_MV` | 1500 mV | LDR threshold, calibrate on site |
| `AC_ON_AMPS` | 0.8 A | CT threshold, calibrate on site |
| `ENABLE_WIFI` | 0 | 1 = live status web page at `http://<ip>/` and `/csv` |

### Calibration (10 minutes)
1. Temporarily add `Serial.println(analogReadMilliVolts(32));` in `loop()`. Note the mV reading with lights OFF and ON. Set `LIGHT_ON_MV` midway between them.
2. With the AC off, then running, read `ac_amps` in the DATA lines. Idle/standby is usually under 0.3 A and a running 1.5-ton split AC 5–7 A. Keep `AC_ON_AMPS` at about 0.8 A or set it midway.

## Logging to CSV
```
pip install pyserial
python tools/serial_logger.py --port COM5 --out occupancy_log.csv
```
Each DATA line is saved with the PC's date-time; alerts go to `alerts.csv`. Leave it running for a week.

## Excel report
1. Open `excel/Occupancy_Energy_Report.xlsx`, delete the sample rows in **Raw_Data**, and paste your CSV rows from A5.
2. In **Settings**, set *Log interval* = 1 (minute) and check the room names, lighting loads (W), tariff (₹/kWh) and working hours.
3. **Dashboard** shows, per room: occupied hours, working-hours utilisation %, hours lights/AC ran in an empty room, kWh and ₹ wasted, 30-day projection, and an *Under-used* / *Energy waste* status. Hour-by-hour heatmaps show when rooms are used and when energy is wasted, and a daily chart shows the trend.

**Energy formulas:** lights kWh = empty-and-lights-on hours × lighting load ÷ 1000; AC kWh = Σ measured amps while empty × 230 V × 0.9 PF × interval ÷ 1000.

### Tariff
Settings uses **₹7.45/kWh**: the KERC FY 2026-27 LT-3(a) commercial energy charge of ₹7.10 per unit plus the ₹0.35 per-unit pension & gratuity surcharge for FY 2026-27 (MESCOM area). Fixed/demand charges are not included because they do not change with wasted energy. Replace it with the per-unit rate on your own bill; HT and educational-institution tariffs differ.

### Sample results (software-generated week, Mon 23 – Fri 27 Nov 2026)
21,600 one-minute readings for 3 rooms, made by `generate_data.js` with the software version of the monitor.

| Room | Working-hrs utilisation | Lights on, empty (h) | AC on, empty (h) | Wasted (kWh) | Cost (₹) | ₹ per 30 days | Status |
|---|---|---|---|---|---|---|---|
| Room 101 - Classroom | 55.3% | 3.10 | 0.83 | 1.46 | 10.86 | 65 | Energy waste |
| Lab 2 - Electronics | 36.2% | 7.05 | 11.15 | 12.83 | 95.61 | 574 | Under-used + Waste |
| Faculty Room | 69.0% | 3.18 | 1.10 | 1.08 | 8.04 | 48 | Energy waste |
| **Total** | **53.5%** | | | **15.37** | **114.50** | **687** | |

14 waste alerts were raised. **83% of the waste is one room**: on Wednesday the Lab's AC kept running after the last practical until the 23:30 security round (12.4 kWh that day). The Lab is also used only 36% of working hours. **Recommended actions:** (1) add *AC off* to the lab assistant's closing checklist, or fit a timer/relay that cuts the Lab AC when the monitor reports waste for 30 minutes; (2) merge the Lab's afternoon sessions to free it two afternoons a week; (3) the classroom and faculty room waste mostly comes from lights left on for 5–60 minutes after a session, where an occupancy-linked light switch would pay for itself.

## Testing done
| Test | Result |
|---|---|
| `node software_sim/test_engine.js`: 11 unit tests (CT RMS maths, 5-min empty timeout, exactly one alert at the 10-min grace, re-entry resets waste, daylight never reads as lights ON, standby current below AC threshold, energy maths vs hand calculation, CSV round trip, 1-day run) | 11/11 pass |
| **Firmware vs software:** the real `.ino` compiled on a PC against stub Arduino headers and fed the same random 3-hour, 3-room sensor trace as the JavaScript engine | 544 log lines, **0 mismatches** in occupied/light/AC/waste/alerts; AC amps within 0.01 A |
| Real firmware: room left with lights + AC on, 100 mV-peak CT signal | empty 5 min after last motion, one alert 10 min later, 2.12 A reported (as calculated) |
| Wokwi sketch compiled and run on a PC with stubs | empty 30 s after motion stops, one alert 60 s later, pot at 60% reads 6.00 A |
| Browser page (headless Chrome): demo scenario, manual switch-off, CSV log format, report tab, CSV upload, 300× run | alert after exactly 17 simulated minutes, waste clears when switched off, report equals Node and Excel, no page errors |
| Excel (recalculated in LibreOffice) vs independent pandas calculation vs JavaScript report on the sample week | all rooms match to 6 decimals; 30,246 formulas, 0 errors |
| Logger parser on firmware output | 117 data lines, 1 alert, bad lines ignored |

The Wokwi project was also run on wokwi.com (30 Nov 2026): with Room 101 empty and lights on, it raised `ALERT,126,Room 101 - Classroom,Lights left ON in empty room`, as expected.
