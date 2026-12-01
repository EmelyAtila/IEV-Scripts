@echo off
chcp 65001 >nul
rem Prepara este computador para usar o otools. Rode 1 vez (dois cliques) e de novo se o pyproject.toml mudar.
rem   1. confere o Node.js (versao 24 ou mais nova)
rem   2. confere o uv (instalador do Python) e cria o ambiente otools\.venv com "uv sync"
rem   3. cria a pasta de dados ..\planilhas, se ainda nao existir
rem   4. mostra os caminhos que os scripts vao usar
cd /d "%~dp0"
echo.
echo === 1. Node.js
where node >nul 2>nul
if errorlevel 1 goto semnode
node -e "process.exit(Number(process.versions.node.split('.')[0]) >= 24 ? 0 : 1)"
if errorlevel 1 goto nodevelho
node --version
echo.
echo === 2. uv e ambiente Python
where uv >nul 2>nul
if errorlevel 1 goto semuv
uv sync
if errorlevel 1 goto falhauv
echo.
echo === 3. Pasta de dados
if defined IEV_PLANILHAS (
  if not exist "%IEV_PLANILHAS%" mkdir "%IEV_PLANILHAS%"
) else (
  if not exist "..\planilhas" mkdir "..\planilhas"
)
echo.
echo === 4. Caminhos
node -e "import('./caminhos.mjs').then(c => { for (const [k, v] of Object.entries(c)) console.log('  ' + k.padEnd(10) + v) })"
echo.
echo Pronto. Proximo passo: acesso-google\abrir-chrome.cmd e o README.md desta pasta.
pause
exit /b 0

:semnode
echo [ERRO] Node.js nao encontrado. Instale o Node.js 24 LTS em https://nodejs.org e rode este arquivo de novo.
pause
exit /b 1
:nodevelho
echo [ERRO] O Node.js instalado e anterior ao 24. Instale o Node.js 24 LTS em https://nodejs.org e rode de novo.
node --version
pause
exit /b 1
:semuv
echo [ERRO] uv nao encontrado. Instale abrindo o PowerShell e colando:
echo     powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
echo Depois feche esta janela e rode este arquivo de novo.
pause
exit /b 1
:falhauv
echo [ERRO] o "uv sync" falhou. Confira a internet e rode de novo. Se continuar, veja o README.md, secao Instalar.
pause
exit /b 1