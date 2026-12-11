@echo off
rem Doppelklick-Installation fuer Ideacon Tools (keine Adminrechte noetig)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1"
pause
