@echo off
rem Abre o Chrome de depuracao (porta 9222, perfil %USERPROFILE%\chrome-cdp) com Klingo e SISREG.
rem Se ja estiver aberto, so abre as abas que faltam. Depois faca o login nas abas (e na conta Google, na 1a vez).
node "%~dp0cdp.mjs" chrome klingo sisreg
if errorlevel 1 (
  start "" "C:\Program Files\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9222 --user-data-dir="%USERPROFILE%\chrome-cdp" --no-first-run --disable-backgrounding-occluded-windows --disable-renderer-backgrounding --disable-background-timer-throttling https://iev.klingo.app/#/ https://sisregiii.saude.gov.br/cgi-bin/index
)
pause