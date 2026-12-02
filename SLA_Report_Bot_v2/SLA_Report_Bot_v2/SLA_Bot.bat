@echo off
setlocal
title SLA Report Bot v2
set "PY=%USERPROFILE%\anaconda3\python.exe"
if not exist "%PY%" set "PY=%LOCALAPPDATA%\anaconda3\python.exe"
if not exist "%PY%" set "PY=%ProgramData%\anaconda3\python.exe"
if not exist "%PY%" set "PY=python"
if "%~1"=="" (
  echo Drag one or more CSV / Excel ticket files onto SLA_Bot.bat - or paste a path below.
  "%PY%" "%~dp0sla_bot.py"
  goto end
)
:loop
if "%~1"=="" goto end
"%PY%" "%~dp0sla_bot.py" "%~1"
echo.
shift
goto loop
:end
echo.
pause
