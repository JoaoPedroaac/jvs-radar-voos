@echo off
chcp 65001 >nul
title JVS Alerta de Voos v3.0 - RP Litoral / Europa Nightlife / Asia Hacks
cd /d "%~dp0"

echo ========================================================================
echo   JVS ALERTA DE VOOS v3.0 (Formato Direto + Milhas/Avios + Asia Hacks)
echo ========================================================================
echo.
echo  [1] RP (RAO) -^> Rio, Jericoacoara e Cidades Litoraneas
echo  [2] SP (GRU) -^> Italia, Espanha (Ibiza/BCN/MAD) e Vida Noturna Jovem
echo  [3] Asia     -^> Tailandia, Japao, Bali e China (Combos Intermedio)
echo.
"c:\Users\Syspro\Desktop\JVS\.venv\Scripts\python.exe" "%~dp0scanner.py"
echo.
pause
