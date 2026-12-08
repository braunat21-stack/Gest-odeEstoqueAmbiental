@echo off
title Dashboard de Estoque - Thiago
cd /d "%~dp0"
echo Iniciando Dashboard de Gestao de Estoque...
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Atualizar_Dashboard.ps1"
pause
