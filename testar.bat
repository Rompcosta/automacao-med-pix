@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PY=".venv\Scripts\python.exe"
set VIS=--visivel --pausar
:menu
echo.
echo === TESTES com o navegador NA TELA (para ver tudo acontecendo) ===
echo  Cada teste para no fim e espera ENTER: confira a tela e aperte ENTER.
echo  Nao demore: enquanto um teste esta aberto, as tarefas agendadas esperam.
echo.
echo  1 - Em qual conta o robo esta (Outlook, Teams e Backoffice)
echo  2 - Outlook: abrir a pasta do codigo e ler o ultimo codigo
echo  3 - Backoffice: login completo (le o codigo no e-mail)
echo  4 - Recusa em SIMULACAO (exporta a base e percorre a fila; NAO recusa nada)
echo  5 - Ler os detalhes de 3 MEDs de ontem
echo  6 - WhatsApp: mensagem de teste no grupo padrao do config
echo  7 - Teams: mensagem de teste para o "teste" do config
echo  8 - Dash: gerar e mandar SO para o "teste" do config
echo  T - Todos em sequencia (1 a 8)
echo  0 - Sair
set op=
set /p op=Opcao: 
if "%op%"=="1" %PY% main.py --teste-contas %VIS%
if "%op%"=="2" %PY% main.py --teste-outlook %VIS%
if "%op%"=="3" %PY% main.py --teste-login %VIS%
if "%op%"=="4" %PY% main.py --tarefa recusa --dry-run %VIS%
if "%op%"=="5" %PY% main.py --teste-detalhes 3 %VIS%
if "%op%"=="6" %PY% main.py --teste-whatsapp %VIS%
if "%op%"=="7" %PY% main.py --teste-teams %VIS%
if "%op%"=="8" %PY% main.py --teste-dash %VIS%
if /I "%op%"=="T" goto todos
if "%op%"=="0" goto fim
goto menu
:todos
echo [1/8] Contas & %PY% main.py --teste-contas %VIS%
echo [2/8] Outlook & %PY% main.py --teste-outlook %VIS%
echo [3/8] Backoffice & %PY% main.py --teste-login %VIS%
echo [4/8] Recusa em simulacao & %PY% main.py --tarefa recusa --dry-run %VIS%
echo [5/8] Detalhes & %PY% main.py --teste-detalhes 3 %VIS%
echo [6/8] WhatsApp & %PY% main.py --teste-whatsapp %VIS%
echo [7/8] Teams & %PY% main.py --teste-teams %VIS%
echo [8/8] Dash & %PY% main.py --teste-dash %VIS%
echo.
echo Testes concluidos. Os registros ficam em logs\teste_*.log e logs\recusa_*.log
goto menu
:fim
