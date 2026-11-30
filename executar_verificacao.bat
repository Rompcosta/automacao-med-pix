@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist logs mkdir logs
".venv\Scripts\python.exe" main.py --tarefa verificacao %* 2>> "logs\bat_erros_verificacao.txt"
