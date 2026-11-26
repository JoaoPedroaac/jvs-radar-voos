@echo off
chcp 65001 >nul
title Configurar Bot Telegram 24/7 - JVS Alerta de Voos
cd /d "%~dp0"
echo Abrindo Assistente de Conexao com o Telegram no navegador (http://127.0.0.1:5088)...
"c:\Users\Syspro\Desktop\JVS\.venv\Scripts\python.exe" "%~dp0configurar_telegram.py"
pause
