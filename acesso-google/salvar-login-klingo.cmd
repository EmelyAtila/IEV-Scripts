@echo off
chcp 65001 >nul
rem Guarda o usuario e a senha do Klingo para o robo entrar sozinho quando a sessao cair (pedido de 10/11/2026).
rem A senha fica criptografada pelo Windows (DPAPI): so o seu usuario do Windows, neste computador, consegue abrir.
rem Arquivo: %LOCALAPPDATA%\iev-navegador\klingo-login.xml  (para apagar: apague esse arquivo)
powershell -NoProfile -ExecutionPolicy Bypass -Command "$u = Read-Host 'Usuario do Klingo'; $s = Read-Host 'Senha do Klingo (nao aparece na tela)' -AsSecureString; $d = Join-Path $env:LOCALAPPDATA 'iev-navegador'; New-Item -ItemType Directory -Force $d | Out-Null; New-Object System.Management.Automation.PSCredential($u, $s) | Export-Clixml (Join-Path $d 'klingo-login.xml'); Write-Host ''; Write-Host 'Login do Klingo guardado (criptografado para o seu usuario do Windows).'"
pause
