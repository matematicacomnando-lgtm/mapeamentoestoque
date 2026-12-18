@echo off
title Dashboard - Mapeamento Almoxarifado
cd /d "%~dp0"
echo Iniciando servidor local do Dashboard...
echo Se houver erro, ele aparecera nesta janela.
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0Servidor.ps1"
echo.
echo O servidor foi encerrado. Pressione qualquer tecla para fechar.
pause >nul
