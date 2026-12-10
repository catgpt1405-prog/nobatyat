@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title Yar Bot Nobat - Build

echo ============================================
echo          YAR BOT NOBAT - BUILD
echo ============================================

where dotnet >nul 2>nul
if errorlevel 1 (
  echo [ERROR] .NET SDK is not installed or not in PATH.
  echo Install .NET 10 SDK, then reopen CMD.
  pause
  exit /b 1
)

echo [1/2] Restoring NuGet packages...
dotnet restore "%~dp0Source\YarBotNobat.csproj"
if errorlevel 1 goto build_failed

echo [2/2] Building Windows x64 application...
if not exist "%~dp0Output" mkdir "%~dp0Output"
dotnet publish "%~dp0Source\YarBotNobat.csproj" -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -o "%~dp0Output"
if errorlevel 1 goto build_failed

if exist "%~dp0Run.vbs" (
  copy /Y "%~dp0Run.vbs" "%~dp0Output\Run.vbs" >nul
  if errorlevel 1 (
    echo [WARNING] Run.vbs could not be copied to Output.
  ) else (
    echo [INFO] Run.vbs copied to Output.
  )
) else (
  echo [WARNING] Run.vbs is not in the project root. You can select another .vbs file in Settings.
)
if exist "%~dp0Templates\YarBotNobat-Excel-Template-Modern-2.3.4.xlsx" (
  if not exist "%~dp0Output\Templates" mkdir "%~dp0Output\Templates"
  copy /Y "%~dp0Templates\YarBotNobat-Excel-Template-Modern-2.3.4.xlsx" "%~dp0Output\Templates\YarBotNobat-Excel-Template-Modern-2.3.4.xlsx" >nul
  echo [INFO] Modern Excel template copied to Output\Templates.
)

echo.
echo [SUCCESS] Build completed.
echo Output: %~dp0Output\YarBotNobat.exe
echo Run Run.bat to start the application.
pause
exit /b 0

:build_failed
echo.
echo [FAILED] Build did not complete. Read the error above.
pause
exit /b 1
