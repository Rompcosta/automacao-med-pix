@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion
cd /d "%~dp0"
if not exist config.ini copy config.exemplo.ini config.ini >nul
echo === Instalando a automacao de MED ===
set "PY="

rem 0) caminho informado manualmente em python_caminho.txt (1 linha com o caminho do python.exe)
if exist "python_caminho.txt" set /p PY=<python_caminho.txt
if defined PY if not exist "!PY!" set "PY="

rem 1) launcher "py"
if not defined PY (
  for /f "delims=" %%i in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%i"
)
rem 2) python no PATH (ignora o atalho falso da Microsoft Store em WindowsApps)
if not defined PY (
  for /f "delims=" %%i in ('where python 2^>nul ^| findstr /v /i "WindowsApps"') do if not defined PY set "PY=%%i"
)
rem 3) pastas comuns de instalacao
if not defined PY (
  for %%d in ("%LOCALAPPDATA%\Programs\Python" "%ProgramFiles%" "%ProgramFiles(x86)%" "C:\") do (
    for /d %%p in ("%%~d\Python3*") do if exist "%%p\python.exe" set "PY=%%p\python.exe"
  )
)
rem 4) Anaconda / Miniconda
if not defined PY (
  for %%a in ("%USERPROFILE%\anaconda3" "%USERPROFILE%\miniconda3" "%LOCALAPPDATA%\anaconda3" "%ProgramData%\anaconda3" "%ProgramData%\miniconda3") do (
    if exist "%%~a\python.exe" if not defined PY set "PY=%%~a\python.exe"
  )
)

if not defined PY (
  echo.
  echo Nao achei o Python automaticamente.
  echo Cole aqui o caminho completo do python.exe ^(ex.: C:\Users\voce\AppData\Local\Programs\Python\Python312\python.exe^)
  set /p PY=Caminho: 
  set "PY=!PY:"=!"
)
if not exist "!PY!" (echo ERRO: python.exe nao encontrado em "!PY!". & pause & exit /b 1)

echo Usando Python: !PY!
"!PY!" --version
> python_caminho.txt echo !PY!

"!PY!" -m venv .venv
if not exist ".venv\Scripts\python.exe" (echo ERRO ao criar o ambiente .venv & pause & exit /b 1)
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (echo ERRO na instalacao das bibliotecas - mande o print. & pause & exit /b 1)
rem O Edge ja vem no Windows. So precisa baixar navegador se mudar canal para chromium no config.ini:
rem ".venv\Scripts\python.exe" -m playwright install chromium
echo.
echo Instalacao concluida. Agora rode configurar.bat
pause
