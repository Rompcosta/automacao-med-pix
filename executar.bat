@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem mantido por compatibilidade: roda so a recusa
".venv\Scripts\python.exe" main.py --tarefa recusa
