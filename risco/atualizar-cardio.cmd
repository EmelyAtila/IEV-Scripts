@echo off
chcp 65001 >nul
rem Controle de Retorno da Cardiologia: confere no Klingo quem nao esta em JA REALIZOU, pega os pacientes novos da
rem agenda, rele as planilhas do dia e as Envios (AGENDADOS/TENTATIVAS/A TRATAR), grava robo\klingo-robo.xlsx (o Excel
rem importa ao abrir) e a CONFERIR local, e cola nas 4 planilhas Google dos polos (a Geral junta sozinha).
rem Precisa do Chrome do robo aberto e logado no Klingo (..\acesso-google\abrir-chrome.cmd).
node "%~dp0..\acesso-google\cdp.mjs" chrome klingo
node "%~dp0cardio-retorno.mjs" atualizar
pause
