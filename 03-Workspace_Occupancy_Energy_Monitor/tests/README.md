# Firmware vs software cross-check
Compiles the real ESP32 sketch on a PC against stub Arduino headers and compares it with the JavaScript engine.
```
cd tests
node mktrace.js                                   # random 3-hour sensor trace + JS output (js_out.txt)
cp ../firmware/OccupancyEnergyMonitor/OccupancyEnergyMonitor.ino fw.h && sed -i 's/#include <Arduino.h>/#include "Arduino.h"/' fw.h
g++ -std=c++17 -O2 -w -I. run_trace.cpp -o run_trace && ./run_trace | grep -v '^#' > fw_out.txt
```
Compare fw_out.txt with js_out.txt ignoring the uptime field (the firmware's beep() delay shifts millis by 0.9 s). Result: 544 lines, 0 mismatches.
`run_fw.cpp` and `run_wokwi.cpp` run single scenarios for the real and Wokwi sketches (for run_wokwi, copy wokwi/sketch.ino to wk.h the same way and compile with -DSKETCH='"wk.h"').
