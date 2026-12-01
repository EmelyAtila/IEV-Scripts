@echo off
chcp 65001 >nul
rem Controle de Retorno da Cardiologia - PACIENTES DA 1a CONSULTA: pergunta a data, le as planilhas de consulta do dia
rem (Samambaia/Cardiologia e Sobradinho/Cardiologia no Drive), ve no Klingo quem veio e poe no controle (NAO APTOS).
rem Precisa do Chrome do robo aberto e logado no Klingo (..\acesso-google\abrir-chrome.cmd).
set /p DATA=Data da 1a consulta (dd/mm/aaaa):
if "%DATA%"=="" goto :eof
node "%~dp0..\acesso-google\cdp.mjs" chrome klingo
node "%~dp0cardio-retorno.mjs" consultas %DATA%
pause
