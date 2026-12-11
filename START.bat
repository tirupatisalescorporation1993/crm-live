@echo off
echo Installing dependencies...
call npm install
echo.
echo Starting CRM server...
echo Admin login: admin / admin123
echo Open http://localhost:3000 in your browser
echo.
node server.js
pause
