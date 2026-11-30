@echo off
chcp 65001 >nul
cd /d "%~dp0"
set BASE=%~dp0
if not exist logs mkdir logs
set LOG=logs\agendar.txt
echo Agendamento em %date% %time% > "%LOG%"

echo.
echo As tarefas devem rodar escondidas (sem abrir a janela preta)?
set /p OCULTO=Digite S para escondidas ou N para visiveis [S]: 
set PRE=wscript.exe \"%BASE%oculto.vbs\" 
if /I "%OCULTO%"=="N" set PRE=
echo Modo escondido: %OCULTO% >> "%LOG%"

echo.
echo A recusa deve rodar o dia todo (de hora em hora)?
set /p RDIA=Digite S para o dia todo ou N para escolher a janela [N]: 
set RINI=00:00
set RFIM=05:30
if /I "%RDIA%"=="S" goto recusa_ok
set /p RINI=Hora de inicio da recusa (HH:MM) [00:00]: 
set /p RFIM=Hora de fim da recusa (HH:MM) [05:30]: 
if "%RINI%"=="" set RINI=00:00
if "%RFIM%"=="" set RFIM=05:30
if "%RINI:~1,1%"==":" set RINI=0%RINI%
if "%RFIM:~1,1%"==":" set RFIM=0%RFIM%
for /f "tokens=1,2 delims=:" %%a in ("%RINI%") do set /a MI=1%%a*60+1%%b-6100
for /f "tokens=1,2 delims=:" %%a in ("%RFIM%") do set /a MF=1%%a*60+1%%b-6100
set /a DUR=(MF-MI+1440) %% 1440
if %DUR%==0 set DUR=1440
set /a DH=DUR/60
set /a DM=DUR%%60
set DHP=000%DH%
set DMP=0%DM%
set RDUR=%DHP:~-4%:%DMP:~-2%
:recusa_ok
echo Recusa: dia todo=%RDIA% inicio=%RINI% fim=%RFIM% duracao=%RDUR% >> "%LOG%"

echo Removendo versoes antigas...
schtasks /Delete /TN "Empresa_MED_Recusa" /F >nul 2>&1
schtasks /Delete /TN "Empresa_MED\01 Recusa (1h)" /F >nul 2>&1
schtasks /Delete /TN "Empresa_MED\02 Coleta detalhes (30min)" /F >nul 2>&1
schtasks /Delete /TN "Empresa_MED\03 Alerta WhatsApp (1h)" /F >nul 2>&1
schtasks /Delete /TN "Empresa_MED\04 Parcial 08h" /F >nul 2>&1
schtasks /Delete /TN "Empresa_MED\04 Parcial 12h" /F >nul 2>&1
schtasks /Delete /TN "Empresa_MED\04 Parcial 19h" /F >nul 2>&1
schtasks /Delete /TN "Empresa_MED\05 Dash 08h05" /F >nul 2>&1
schtasks /Delete /TN "Empresa_MED\06 Resumo geral (4h)" /F >nul 2>&1
schtasks /Delete /TN "Empresa_MED\07 Relatorio D-1 08h30" /F >nul 2>&1

echo Criando as tarefas...
echo. >> "%LOG%"
echo [01 Recusa] >> "%LOG%"
if /I "%RDIA%"=="S" schtasks /Create /TN "Empresa_MED 01 Recusa 1h" /TR "%PRE%\"%BASE%executar_recusa.bat\"" /SC HOURLY /MO 1 /ST 00:00 /F >> "%LOG%" 2>&1
if /I not "%RDIA%"=="S" schtasks /Create /TN "Empresa_MED 01 Recusa 1h" /TR "%PRE%\"%BASE%executar_recusa.bat\"" /SC DAILY /ST %RINI% /RI 60 /DU %RDUR% /F >> "%LOG%" 2>&1
echo [02 Coleta - a cada 30 min] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 02 Coleta detalhes 30min" /TR "%PRE%\"%BASE%executar_coleta.bat\"" /SC MINUTE /MO 30 /ST 00:15 /F >> "%LOG%" 2>&1
echo [03 Alerta WhatsApp - de hora em hora] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 03 Alerta WhatsApp 1h" /TR "%PRE%\"%BASE%executar_alerta.bat\"" /SC HOURLY /MO 1 /ST 00:05 /F >> "%LOG%" 2>&1
echo [04 Parcial 08h] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 04 Parcial 08h" /TR "%PRE%\"%BASE%executar_relatorio_parcial.bat\"" /SC DAILY /ST 08:00 /F >> "%LOG%" 2>&1
echo [04 Parcial 12h] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 04 Parcial 12h" /TR "%PRE%\"%BASE%executar_relatorio_parcial.bat\"" /SC DAILY /ST 12:00 /F >> "%LOG%" 2>&1
echo [04 Parcial 19h] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 04 Parcial 19h" /TR "%PRE%\"%BASE%executar_relatorio_parcial.bat\"" /SC DAILY /ST 19:00 /F >> "%LOG%" 2>&1
echo [05 Dash 08h05] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 05 Dash 08h05" /TR "%PRE%\"%BASE%executar_dash.bat\"" /SC DAILY /ST 08:05 /F >> "%LOG%" 2>&1
echo [06 Resumo geral - 08h10 12h10 16h10 20h10] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 06 Resumo geral 4h" /TR "%PRE%\"%BASE%executar_resumo.bat\"" /SC DAILY /ST 08:10 /RI 240 /DU 0012:01 /F >> "%LOG%" 2>&1
echo [07 Relatorio D-1 08h30] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 07 Relatorio D-1 08h30" /TR "%PRE%\"%BASE%executar_relatorio_d1.bat\"" /SC DAILY /ST 08:30 /F >> "%LOG%" 2>&1

schtasks /Delete /TN "Empresa_MED 08 MED consolidado 08h40" /F >nul 2>&1
echo [08 MED consolidado 08h03] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 08 MED consolidado 08h03" /TR "%PRE%\"%BASE%executar_med_consolidado.bat\"" /SC DAILY /ST 08:03 /F >> "%LOG%" 2>&1
echo [08 MED consolidado 12h07] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 08 MED consolidado 12h07" /TR "%PRE%\"%BASE%executar_med_consolidado.bat\"" /SC DAILY /ST 12:07 /F >> "%LOG%" 2>&1
echo [08 MED consolidado 16h31] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 08 MED consolidado 16h31" /TR "%PRE%\"%BASE%executar_med_consolidado.bat\"" /SC DAILY /ST 16:31 /F >> "%LOG%" 2>&1
echo [08 MED consolidado 18h07] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 08 MED consolidado 18h07" /TR "%PRE%\"%BASE%executar_med_consolidado.bat\"" /SC DAILY /ST 18:07 /F >> "%LOG%" 2>&1
echo [08 MED consolidado 20h03] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 08 MED consolidado 20h03" /TR "%PRE%\"%BASE%executar_med_consolidado.bat\"" /SC DAILY /ST 20:03 /F >> "%LOG%" 2>&1
echo [08 MED consolidado 22h32] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 08 MED consolidado 22h32" /TR "%PRE%\"%BASE%executar_med_consolidado.bat\"" /SC DAILY /ST 22:32 /F >> "%LOG%" 2>&1

echo [09 Verificacao 05h50 12h00 18h50] >> "%LOG%"
schtasks /Create /TN "Empresa_MED 09 Verificacao 05h50" /TR "%PRE%\"%BASE%executar_verificacao.bat\"" /SC DAILY /ST 05:50 /F >> "%LOG%" 2>&1
schtasks /Create /TN "Empresa_MED 09 Verificacao 12h00" /TR "%PRE%\"%BASE%executar_verificacao.bat\"" /SC DAILY /ST 12:00 /F >> "%LOG%" 2>&1
schtasks /Create /TN "Empresa_MED 09 Verificacao 18h50" /TR "%PRE%\"%BASE%executar_verificacao.bat\"" /SC DAILY /ST 18:50 /F >> "%LOG%" 2>&1
schtasks /Create /TN "Empresa_MED 10 Monitor 5min" /TR "%PRE%\"%BASE%executar_monitor.bat\"" /SC MINUTE /MO 5 /F >> "%LOG%" 2>&1

echo Ajustando: rodar na bateria, rodar ao voltar da suspensao, nao abrir 2 copias da mesma tarefa... >> "%LOG%"
powershell -NoProfile -Command "$s = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Hours 3); Get-ScheduledTask | Where-Object { $_.TaskName -like 'Empresa_MED*' } | ForEach-Object { Set-ScheduledTask -TaskName $_.TaskName -TaskPath $_.TaskPath -Settings $s | Out-Null; Write-Output ('Ajustada: ' + $_.TaskName) }" >> "%LOG%" 2>&1

echo. >> "%LOG%"
echo ===== Tarefas Empresa_MED encontradas no Agendador ===== >> "%LOG%"
schtasks /Query /FO LIST | findstr /I /C:"Empresa_MED" >> "%LOG%" 2>&1

echo.
type "%LOG%"
echo.
echo O resultado ficou salvo em %LOG%
echo No Agendador, clique em "Biblioteca do Agendador de Tarefas" e aperte F5.
pause
