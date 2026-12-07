@echo off
title Masar
chcp 65001 >nul 2>nul
cd /d "%~dp0"

echo.
echo   Masar - starting...
echo.

where node >nul 2>nul
if errorlevel 1 goto nonode

if not exist "server.js" goto nofiles

start "" cmd /c "timeout /t 4 >nul & start http://localhost:3000"

node --disable-warning=ExperimentalWarning server.js
echo.
echo The server stopped. If you see an error above, send it to us.
pause
exit /b 0

:nonode
echo   Node.js is not installed on this computer.
echo.
echo   1. Go to  https://nodejs.org/en/download
echo   2. Download the LTS installer and run it (Next, Next, Finish).
echo   3. Close this window, then double-click start-masar.bat again.
echo.
pause
exit /b 1

:nofiles
echo   server.js is not next to this file.
echo   Extract the whole zip first, then double-click start-masar.bat inside the folder.
echo.
pause
exit /b 1
