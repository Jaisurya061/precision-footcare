@echo off
title Precision Server
echo Starting Precision Shop Management Server...
echo.
cd /d "%~dp0"
node server.js
pause
