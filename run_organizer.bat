@echo off
setlocal
cd /d "%~dp0"
title Desktop File Organizer

if not exist "%~dp0DesktopFileOrganizer.ps1" (
  echo [ERROR] DesktopFileOrganizer.ps1 not found.
  echo Please extract the ZIP file first.
  pause
  exit /b 1
)

where powershell.exe >nul 2>nul
if errorlevel 1 (
  echo [ERROR] Windows PowerShell was not found.
  pause
  exit /b 1
)

echo Starting Desktop File Organizer...
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Normal -File "%~dp0DesktopFileOrganizer.ps1"
set ERR=%ERRORLEVEL%

if not "%ERR%"=="0" (
  echo.
  echo [ERROR] The program ended with error code %ERR%.
  echo If Windows blocked the script, right-click the ZIP or file, open Properties,
  echo and check Unblock if you see that option.
  pause
  exit /b %ERR%
)

endlocal
