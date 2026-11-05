@echo off
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0refresh.ps1" %*
pause
