@echo off
title Dashboard de Estoque - Ambiental Ceara
cd /d "%~dp0"
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0Monitorar-Estoque.ps1"
pause
