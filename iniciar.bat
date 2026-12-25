@echo off
title BB Fundos Analytics - Comparador
echo Iniciando o Comparador de Fundos Banco do Brasil...
powershell -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0server.ps1" -Port 8787 -OpenBrowser
if errorlevel 1 pause
