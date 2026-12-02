#include "Arduino.h"
uint32_t g_ms=0; int g_pir[40]={0}; int g_adc[40]={0}; int g_mv[40]={0}; SerialStub Serial;
static uint32_t us=0;
uint32_t analogReadMilliVolts(int p){
  if(p==33){ us+=100; return (uint32_t)lround(1650 + 100*sin(2*M_PI*50*us/1e6)); }   // 100 mV peak CT signal
  if(p==32) return 2600; return p==35||p==39 ? 1650 : 300; }
#include "fw.h"
int main(){ setup(); uint32_t s=g_ms; while(g_ms-s < 20UL*60*1000){ g_pir[27]=(g_ms-s)<60000; loop(); g_ms+=1000; } }
