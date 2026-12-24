@echo off
title Formulir Kebutuhan Tamu - AI Scanner
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0server.ps1"
pause
