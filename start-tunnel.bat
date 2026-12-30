@echo off
cd /d "%~dp0"

start "SVPP Portal Server" cmd /k "node server.js"
timeout /t 3 /nobreak >nul

npx.cmd -y localtunnel --port 3000 --local-host 127.0.0.1 --subdomain svpp-student-portal
