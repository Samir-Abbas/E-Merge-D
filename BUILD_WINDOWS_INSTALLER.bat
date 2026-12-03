@echo off
setlocal
cd /d "%~dp0"
title E-merge-D Windows Installer Builder

echo.
echo ============================================
echo       E-merge-D Installer Builder
echo ============================================
echo.

where node >nul 2>nul
if errorlevel 1 (
  echo Node.js is not installed.
  echo Install the current Node.js LTS release from https://nodejs.org/
  echo and then run this file again.
  echo.
  pause
  exit /b 1
)

echo Installing required packages...
call npm install
if errorlevel 1 goto :failed

echo.
echo Building the Windows installer...
call npm run build:windows
if errorlevel 1 goto :failed

echo.
echo Build complete.
echo The installer is inside the release folder:
echo %~dp0release\E-merge-D-Setup-1.0.0.exe
echo.
start "" "%~dp0release"
pause
exit /b 0

:failed
echo.
echo The installer could not be built. Review the error shown above.
echo.
pause
exit /b 1
