@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem tira o bloqueio "arquivo baixado da internet" dos arquivos da pasta (evita o aviso de seguranca ao rodar os .bat)
powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -Path '%~dp0*' -File | Unblock-File" >nul 2>&1
:menu
echo.
echo === Configuracao da automacao de MED ===
echo  1 - Salvar e-mail e senha do Backoffice
echo  2 - Login no Outlook Web (uma vez)
echo  3 - Testar leitura do codigo na pasta autent
echo  4 - Testar login completo no Backoffice
echo  5 - Rodar uma vez em SIMULACAO (nao recusa nada)
echo  ---
echo  6 - Conectar o WhatsApp Web (ler QR Code, uma vez)
echo  7 - Login no Teams Web (uma vez)
echo  8 - Testar WhatsApp (manda mensagem de teste no grupo)
echo  9 - Testar Teams (manda teste para o email_teste do config)
echo 10 - Gerar o dash e mandar no Teams AGORA
echo 11 - Mandar o alerta do WhatsApp AGORA
echo  ---
echo 12 - Testar leitura dos detalhes (abre 5 MEDs de ontem)
echo 13 - Gerar e enviar o relatorio D-1 AGORA
echo 14 - Gerar e enviar a parcial de hoje AGORA
echo 15 - Criar/atualizar o cadastro de clientes (clientes.csv)
echo 16 - Descobrir a API da tela de MED (para acelerar a coleta)
echo 17 - Mandar o resumo geral AGORA
echo 18 - MED consolidado AGORA (casos novos desde o ultimo envio)
echo 19 - MED consolidado do mes atual AGORA
echo 20 - MED consolidado AGORA so de um cliente (pergunta o nome)
echo 21 - Controle: ver, encerrar, pausar ou reiniciar a automacao
echo  ---
echo 22 - Mapa de envios: o que vai para qual canal (MAPA_DE_ENVIOS.txt)
echo 23 - Verificar a automacao AGORA (so mostra na tela, nao envia)
echo 24 - Verificar a automacao AGORA e enviar no Teams/WhatsApp
echo 25 - Limpar arquivos antigos AGORA
echo 26 - Aceitar o export mais recente como base de referencia (so se o Backoffice encolheu a base)
echo 27 - Liberar o login automatico suspenso (depois de conferir a senha)
echo 28 - Ver conta e situacao do login automatico
echo 29 - Deslogar do Outlook e do Teams (para entrar com outra conta, ex.: conta de servico)
echo 35 - Ativar o monitor (avisa no WhatsApp quando a automacao parar, a cada 5 min)
echo  --- SEGURANCA ---
echo 30 - Autorizar ESTA maquina (1a vez; cria a senha de aprovacao)
echo 31 - Aprovar alteracoes (depois de atualizar arquivos ou mudar config/clientes)
echo 32 - Ver status de seguranca
echo 33 - Proteger a pasta (so o seu usuario acessa)
echo 34 - Revogar a autorizacao desta maquina
echo  0 - Sair
set op=
set /p op=Opcao: 
if "%op%"=="1" ".venv\Scripts\python.exe" main.py --configurar
if "%op%"=="2" ".venv\Scripts\python.exe" main.py --login-outlook
if "%op%"=="3" ".venv\Scripts\python.exe" main.py --teste-outlook
if "%op%"=="4" ".venv\Scripts\python.exe" main.py --teste-login
if "%op%"=="5" ".venv\Scripts\python.exe" main.py --tarefa recusa --dry-run
if "%op%"=="6" ".venv\Scripts\python.exe" main.py --login-whatsapp
if "%op%"=="7" ".venv\Scripts\python.exe" main.py --login-teams
if "%op%"=="8" ".venv\Scripts\python.exe" main.py --teste-whatsapp
if "%op%"=="9" ".venv\Scripts\python.exe" main.py --teste-teams
if "%op%"=="10" ".venv\Scripts\python.exe" main.py --tarefa dash
if "%op%"=="11" ".venv\Scripts\python.exe" main.py --tarefa alerta
if "%op%"=="12" ".venv\Scripts\python.exe" main.py --teste-detalhes 5
if "%op%"=="13" ".venv\Scripts\python.exe" main.py --tarefa relatorio-d1
if "%op%"=="14" ".venv\Scripts\python.exe" main.py --tarefa relatorio-parcial
if "%op%"=="15" ".venv\Scripts\python.exe" main.py --gerar-grupos
if "%op%"=="16" ".venv\Scripts\python.exe" main.py --descobrir-api
if "%op%"=="17" ".venv\Scripts\python.exe" main.py --tarefa resumo
if "%op%"=="18" ".venv\Scripts\python.exe" main.py --tarefa consolidado
if "%op%"=="19" ".venv\Scripts\python.exe" main.py --tarefa consolidado --periodo mes
if "%op%"=="20" goto cliente
if "%op%"=="21" call controle.bat
if "%op%"=="22" ".venv\Scripts\python.exe" main.py --mapa
if "%op%"=="22" start "" notepad "MAPA_DE_ENVIOS.txt"
if "%op%"=="23" ".venv\Scripts\python.exe" main.py --tarefa verificacao --sem-envio
if "%op%"=="24" ".venv\Scripts\python.exe" main.py --tarefa verificacao
if "%op%"=="25" ".venv\Scripts\python.exe" main.py --tarefa limpeza
if "%op%"=="26" ".venv\Scripts\python.exe" main.py --aceitar-base
if "%op%"=="27" ".venv\Scripts\python.exe" main.py --liberar-login
if "%op%"=="28" ".venv\Scripts\python.exe" main.py --status-login
if "%op%"=="29" ".venv\Scripts\python.exe" main.py --deslogar-microsoft
if "%op%"=="35" ".venv\Scripts\python.exe" main.py --agendar-monitor
if "%op%"=="30" ".venv\Scripts\python.exe" main.py --seg autorizar
if "%op%"=="31" ".venv\Scripts\python.exe" main.py --seg aprovar
if "%op%"=="32" ".venv\Scripts\python.exe" main.py --seg status
if "%op%"=="33" call proteger_pasta.bat
if "%op%"=="34" ".venv\Scripts\python.exe" main.py --seg revogar
if "%op%"=="0" exit /b 0
goto menu

:cliente
set cli=
set /p cli=Nome do cliente (parte do nome basta, ex.: SAFE; varios separados por ;): 
if "%cli%"=="" goto menu
".venv\Scripts\python.exe" main.py --tarefa consolidado --cliente "%cli%"
goto menu
