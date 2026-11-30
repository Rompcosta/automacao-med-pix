@echo off
chcp 65001 >nul
cd /d "%~dp0"
set BASE=%~dp0
:menu
echo.
echo === Controle da automacao de MED ===
echo  1 - Ver o que esta rodando agora
echo  2 - Encerrar tudo que esta rodando agora (automacao e navegadores dela)
echo  3 - Pausar todas as tarefas agendadas
echo  4 - Retomar todas as tarefas agendadas
echo  5 - Reiniciar tudo (encerra, limpa travas e retoma os agendamentos)
echo  0 - Sair
set op=
set /p op=Opcao: 
if "%op%"=="1" goto ver
if "%op%"=="2" goto encerrar
if "%op%"=="3" goto pausar
if "%op%"=="4" goto retomar
if "%op%"=="5" goto reiniciar
if "%op%"=="0" exit /b 0
goto menu

:ver
echo.
echo --- Processos da automacao ---
powershell -NoProfile -Command "$b='%BASE%'.ToLower(); $l = Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -and $_.CommandLine.ToLower().Contains($b) -and $_.CommandLine -notmatch 'controle\.bat|configurar\.bat|agendar\.bat' -and @('python.exe','pythonw.exe','msedge.exe','chrome.exe','node.exe','cmd.exe','wscript.exe') -contains $_.Name.ToLower() -and $_.CommandLine -notmatch '--type=' }; if ($l) { $l | Select-Object ProcessId, Name, @{n='Inicio';e={$_.CreationDate}} | Format-Table -AutoSize } else { Write-Host 'Nada rodando agora.' }"
echo --- Tarefas agendadas ---
powershell -NoProfile -Command "Get-ScheduledTask | Where-Object { $_.TaskName -like 'Empresa_MED*' } | Select-Object TaskName, State | Format-Table -AutoSize"
echo --- Travas ---
if exist "estado\trava_*.lock" (dir /b "estado\trava_*.lock") else (echo Nenhuma trava.)
goto menu

:encerrar
call :matar
goto menu

:pausar
powershell -NoProfile -Command "Get-ScheduledTask | Where-Object { $_.TaskName -like 'Empresa_MED*' } | ForEach-Object { Disable-ScheduledTask -TaskName $_.TaskName -TaskPath $_.TaskPath | Out-Null; Write-Host ('Pausada: ' + $_.TaskName) }"
goto menu

:retomar
powershell -NoProfile -Command "Get-ScheduledTask | Where-Object { $_.TaskName -like 'Empresa_MED*' } | ForEach-Object { Enable-ScheduledTask -TaskName $_.TaskName -TaskPath $_.TaskPath | Out-Null; Write-Host ('Retomada: ' + $_.TaskName) }"
goto menu

:reiniciar
call :matar
powershell -NoProfile -Command "Get-ScheduledTask | Where-Object { $_.TaskName -like 'Empresa_MED*' } | ForEach-Object { Enable-ScheduledTask -TaskName $_.TaskName -TaskPath $_.TaskPath | Out-Null }"
if exist PARAR.txt del /q PARAR.txt
echo Tudo reiniciado. As tarefas voltam a rodar nos proximos horarios.
goto menu

:matar
echo Encerrando tarefas em execucao no Agendador...
powershell -NoProfile -Command "Get-ScheduledTask | Where-Object { $_.TaskName -like 'Empresa_MED*' -and $_.State -eq 'Running' } | ForEach-Object { Stop-ScheduledTask -TaskName $_.TaskName -TaskPath $_.TaskPath; Write-Host ('Parada: ' + $_.TaskName) }"
echo Encerrando processos da automacao (Python, Edge da automacao, janelas escondidas)...
powershell -NoProfile -Command "$b='%BASE%'.ToLower(); Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -and $_.CommandLine.ToLower().Contains($b) -and $_.CommandLine -notmatch 'controle\.bat|configurar\.bat|agendar\.bat' -and @('python.exe','pythonw.exe','msedge.exe','chrome.exe','node.exe','cmd.exe','wscript.exe') -contains $_.Name.ToLower() } | Sort-Object { if ($_.Name -eq 'msedge.exe') {1} else {0} } | ForEach-Object { Write-Host ('Encerrando ' + $_.Name + ' (' + $_.ProcessId + ')'); Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
echo Limpando travas...
if exist "estado\trava_*.lock" del /q "estado\trava_*.lock"
echo Pronto. O seu Edge pessoal nao e afetado, so o da automacao.
exit /b 0
