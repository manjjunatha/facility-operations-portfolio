#include "Arduino.h"
#include <vector>
uint32_t g_ms=0; int g_pir[40]={0}; int g_adc[40]={0}; int g_mv[40]={0}; SerialStub Serial;
static std::vector<std::vector<double>> T; static size_t k=0; static int smp=0;
static const int LDR[3]={32,34,36}, CT[3]={33,35,39}, PIR[3]={27,26,25};
uint32_t analogReadMilliVolts(int p){
  for(int i=0;i<3;i++){ if(p==LDR[i]) return (uint32_t)T[k][i*3+1];
    if(p==CT[i]){ double a=T[k][i*3+2]; double pk=a/30.0*sqrt(2.0)*1000; smp++; return (uint32_t)lround(1650+pk*sin(2*M_PI*50*(smp*100e-6))); } }
  return 0; }
#include "fw.h"
int main(){ FILE*f=fopen("trace.txt","r"); double a,b,c,d,e,g,h,i2,j;
  while(fscanf(f,"%lf %lf %lf %lf %lf %lf %lf %lf %lf",&a,&b,&c,&d,&e,&g,&h,&i2,&j)==9) T.push_back({a,b,c,d,e,g,h,i2,j});
  setup();
  for(k=0;k<T.size();k++){ for(int i=0;i<3;i++) g_pir[PIR[i]]=(int)T[k][i*3]; loop(); g_ms+=1000; } }
