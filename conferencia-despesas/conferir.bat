@echo off
rem Conferencia de despesas Revolut.
rem Arraste a pasta do mes (ex.: dados.2026-10) para cima deste ficheiro.
chcp 65001 >nul
"%~dp0python\python.exe" -E -s -B -X utf8 "%~dp0programa\conferir.py" %*
echo.
pause
