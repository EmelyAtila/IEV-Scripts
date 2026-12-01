@echo off
chcp 65001 >nul
rem Controle de Retorno da Cardiologia - so as AGENDAS (rapido, sem Klingo): rele as planilhas do dia (pasta Retorno
rem Cardiologia no Drive) e as Envios dos disparos, e cola nas 4 planilhas dos polos (AGENDADOS, TENTATIVAS, A TRATAR).
rem Grava tambem planilhas\consultas\cardio\CONFERIR - Controle Cardiologia.xlsx. Precisa do Chrome do robo aberto.
node "%~dp0..\acesso-google\cdp.mjs" chrome
node "%~dp0cardio-retorno.mjs" agendas
pause
