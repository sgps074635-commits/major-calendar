@echo off
chcp 65001 >nul
title 重大行事曆系統 (Localhost:5173)
cd /d "%~dp0"

netstat -ano | findstr ":5173 " | findstr "LISTENING" >nul
if %errorlevel%==0 (
    echo ✅ 重大行事曆系統已在運行中，正在為您開啟瀏覽器...
    start "" "http://localhost:5173/"
    timeout /t 2 >nul
    exit
)

echo 🚀 正在啟動重大行事曆系統 (Port 5173)...
start "" cmd /c "timeout /t 2 >nul && start "" "http://localhost:5173/""
call npm.cmd run dev
pause
