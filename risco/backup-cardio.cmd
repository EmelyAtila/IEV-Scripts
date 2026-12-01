@echo off
chcp 65001 >nul
rem Controle de Retorno da Cardiologia - BACKUP: baixa as 5 planilhas Google (Geral + 4 dos polos) em xlsx para
rem planilhas\consultas\cardio\robo\backup\<dd-mm>\<rotulo>\. Fazer ANTES de atualizar, de colar ou de mexer nas abas.
rem Precisa do Chrome do robo aberto e logado na conta Google (..\acesso-google\abrir-chrome.cmd).
set /p ROTULO=Rotulo do backup (Enter = antes-atualizar):
if "%ROTULO%"=="" set ROTULO=antes-atualizar
node "%~dp0..\acesso-google\cdp.mjs" chrome
node "%~dp0cardio-retorno.mjs" backup %ROTULO%
pause