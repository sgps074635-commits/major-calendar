@echo off
chcp 65001 >nul
cd /d "%~dp0"

netstat -ano | findstr ":5173 " | findstr "LISTENING" >nul
if %errorlevel%==0 (
    start http://localhost:5173/
    exit
)

echo Starting server on http://localhost:5173/ ...
start /b powershell -NoProfile -Command "Start-Sleep -Seconds 2; Start-Process 'http://localhost:5173/'"
call npm.cmd run dev
pause
