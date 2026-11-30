@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist logs mkdir logs
".venv\Scripts\python.exe" main.py --tarefa relatorio-d1 2>> "logs\bat_erros_relatorio-d1.txt"
