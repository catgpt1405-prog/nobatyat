@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title NET YAR MOHAJER - Build

echo ==================================================
echo   NET YAR MOHAJER - Windows EXE Builder
echo ==================================================
echo.

where dotnet >nul 2>&1
if errorlevel 1 goto NO_DOTNET

dotnet --list-sdks | findstr /R "^10\." >nul
if errorlevel 1 goto NO_SDK10

echo [1/2] Restoring project packages...
dotnet restore "NetYarMohajer.csproj"
if errorlevel 1 goto BUILD_FAILED

echo.
echo [2/2] Publishing standalone Windows x64 EXE...
dotnet publish "NetYarMohajer.csproj" -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:EnableCompressionInSingleFile=true -o "%~dp0publish"
if errorlevel 1 goto BUILD_FAILED

echo.
echo BUILD SUCCESSFUL
echo EXE: %~dp0publish\NetYarMohajer.exe
echo.
start "" "%~dp0publish\NetYarMohajer.exe"
goto END

:NO_DOTNET
echo .NET SDK 10 is not installed.
echo Install the official Windows x64 .NET 10 SDK:
start "" "https://dotnet.microsoft.com/en-us/download/dotnet/10.0"
echo After installation, close and reopen CMD, then run BUILD.cmd again.
goto END

:NO_SDK10
echo .NET 10 SDK was not found. This project targets .NET 10.
start "" "https://dotnet.microsoft.com/en-us/download/dotnet/10.0"
echo Install the Windows x64 SDK, then run BUILD.cmd again.
goto END

:BUILD_FAILED
echo.
echo BUILD FAILED. Review the error messages above.
echo Check your internet connection and SDK installation.

:END
echo.
pause
endlocal
