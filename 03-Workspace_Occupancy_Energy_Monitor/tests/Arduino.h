// Minimal Arduino/ESP32 stubs to compile and run the sketches on a PC.
#pragma once
#include <cstdio>
#include <cstdint>
#include <cmath>
#include <cstdarg>
#include <string>
#define HIGH 1
#define LOW 0
#define INPUT 0
#define OUTPUT 1
#define ADC_11db 3
#define F(x) x
extern uint32_t g_ms; extern int g_pir[40]; extern int g_adc[40]; extern int g_mv[40];
inline uint32_t millis(){ return g_ms; }
inline void delay(uint32_t ms){ g_ms += ms; }
inline void delayMicroseconds(uint32_t){}
inline void pinMode(int,int){}
inline void digitalWrite(int,int){}
inline int digitalRead(int p){ return g_pir[p]; }
inline int analogRead(int p){ return g_adc[p]; }
uint32_t analogReadMilliVolts(int p);
inline void analogSetPinAttenuation(int,int){}
struct SerialStub{ void begin(int){} void println(const char*s){printf("%s\n",s);} void print(const char*s){printf("%s",s);}
  int printf(const char*f,...){va_list a;va_start(a,f);int n=vprintf(f,a);va_end(a);return n;} };
extern SerialStub Serial;
