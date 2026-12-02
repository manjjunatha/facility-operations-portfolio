#include "Arduino.h"
uint32_t g_ms=0; int g_pir[40]={0}; int g_adc[40]={0}; int g_mv[40]={0}; SerialStub Serial;
uint32_t analogReadMilliVolts(int p){ return (uint32_t)g_adc[p]*3300/4095; }
#include SKETCH
int main(){
  // Room 101: lights on (bright -> low AO ~0.6 V), AC pot at 60% (6 A), motion until t=20 s, then leaves.
  g_adc[32]=745; g_adc[33]=2457; g_adc[34]=3500; g_adc[35]=0; g_adc[36]=3500; g_adc[39]=0;
  setup();
  uint32_t start=g_ms;
  while(g_ms-start < 150000){ g_pir[27] = (g_ms-start) < 20000 ? 1:0; loop(); g_ms += 50; }
}
