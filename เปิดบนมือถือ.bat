@echo off
chcp 65001 > nul
title ระบบเบิก-จ่ายยาน้ำ - Mobile Server
cd /d "%~dp0"
where node > nul 2>&1
if errorlevel 1 (
  echo ไม่พบ Node.js ในเครื่อง กรุณาติดตั้ง Node.js หรือนำไฟล์ไปอัปโหลดบน GitHub Pages / Netlify
  pause
  exit /b 1
)
node server.js
pause
