@echo off
rem Separar as faturas da Coverflex (empresa / pessoas / duvidas / lixo).
rem Arraste o zip da Coverflex (ou a pasta) para cima deste ficheiro.
chcp 65001 >nul
"%~dp0python\python.exe" -E -s -B -X utf8 "%~dp0programa\separar.py" %*
echo.
pause
