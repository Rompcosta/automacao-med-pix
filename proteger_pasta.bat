@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "BASE=%~dp0"
set "PASTA=%BASE:~0,-1%"
echo.
echo === Proteger a pasta da automacao ===
echo Deixa a pasta %PASTA% acessivel SOMENTE para o seu usuario, o sistema do Windows e os administradores.
echo Se algo der errado, a protecao e desfeita na hora.
echo.
set op=
set /p op=Digite P para proteger, D para desfazer (voltar ao normal), ou Enter para sair: 
if /I "%op%"=="P" goto proteger
if /I "%op%"=="D" goto desfazer
exit /b 0

:proteger
rem pega o SID do usuario atual (funciona com conta local, de dominio ou Microsoft/Entra)
set "SID="
for /f "tokens=2 delims=," %%s in ('whoami /user /fo csv /nh') do set "SID=%%~s"
if "%SID%"=="" echo Nao consegui identificar o seu usuario. Nada foi alterado. & pause & exit /b 1
echo Seu usuario: %SID%
rem 1) primeiro GARANTE o acesso do usuario, do sistema e dos administradores
icacls "%PASTA%" /grant *%SID%:(OI)(CI)F *S-1-5-18:(OI)(CI)F *S-1-5-32-544:(OI)(CI)F /C /Q
if errorlevel 1 echo Falhou ao dar acesso ao seu usuario. Nada mais foi alterado. & pause & exit /b 1
rem 2) so depois remove as permissoes herdadas (outros usuarios)
icacls "%PASTA%" /inheritance:r /C /Q
rem 3) confere se voce continua com acesso; se nao, desfaz na hora
dir "%PASTA%" >nul 2>&1
if errorlevel 1 goto desfazer_auto
type "%PASTA%\config.ini" >nul 2>&1
if errorlevel 1 goto desfazer_auto
echo Pronto: so o seu usuario, o sistema e os administradores acessam a pasta.
icacls "%PASTA%"
pause
exit /b 0

:desfazer_auto
echo O acesso ficou bloqueado para voce. Desfazendo...
:desfazer
icacls "%PASTA%" /reset /C /Q
icacls "%PASTA%" /reset /T /C /Q
echo Permissoes voltaram ao normal (herdadas da pasta de cima).
pause
exit /b 0
