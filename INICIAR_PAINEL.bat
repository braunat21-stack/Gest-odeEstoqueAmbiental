@echo off
chcp 65001 >nul
title Dashboard Estoque Ambiental CE
cd /d "%~dp0"
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0Atualizar_e_abrir.ps1"
echo.
pause
