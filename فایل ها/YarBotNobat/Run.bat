@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title Yar Bot Nobat - Run

if not exist "%~dp0Output\YarBotNobat.exe" (
  echo The application has not been built yet. Starting Build.bat...
  call "%~dp0Build.bat"
  if errorlevel 1 exit /b 1
)

if not exist "%~dp0Output\YarBotNobat.exe" (
  echo [ERROR] Output\YarBotNobat.exe was not created.
  pause
  exit /b 1
)

start "Yar Bot Nobat" "%~dp0Output\YarBotNobat.exe"
exit /b 0
