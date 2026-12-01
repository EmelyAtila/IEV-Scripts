---
name: google-apps-script
description: Código das 5 planilhas (ControleCardio.gs) — instalação, gatilhos, ACESSOS, posse da conta, armadilhas do Google e incidentes
type: reference
---

**Código:** `apps-script\ControleCardio.gs` é o mesmo nas 5 planilhas; cada uma tem a sua cópia.
- **Instalar:** `node ..\acesso-google\sheets.mjs script <id> apps-script\ControleCardio.gs --projeto <id do projeto>`.
  Os ids `script` e `geralScript` estão no `google.json`. O `script` confere o código reabrindo o editor, porque o
  "Salvar" já fingiu que salvou.
- **Rodar uma função:** `sheets.mjs executar <projeto> <função>`. Ele passa pelas telas de autorização do Google
  ("Selecionar tudo", "Continuar").
- **Montagem e formato:** escreva na célula A1 do PAINEL.
  - `CONFIGURAR CONTROLE CARDIO` (repetir até "Abas prontas"), depois `CONFIGURAR PAINEL`.
  - Na Geral: `CONFIGURAR GERAL <4 ids>`, na ordem Sam-Risco, Sam-Adulto, Sob-Risco, Sob-Adulto, e "Permitir acesso"
    no IMPORTRANGE.

**Gatilhos e ACESSOS (13/11):**
- **`aoEditar` instalável:** roda como a **conta dona**. Por isso os botões funcionam para quem só edita uma aba, e o
  limite passa de 30 s para 6 min.
- **`instalarGatilhos`:**
  - Rode uma vez por planilha, **com a conta dona**.
  - Ele apaga só os gatilhos de quem roda; com outra conta, ficariam dois `aoEditar`.
  - Ele tranca HISTÓRICO, ROBÔ e ACESSOS só para admins.
- **ACESSOS:** fica só na Geral (E-MAIL | NOME | PLANILHA | ADMIN | abas…). ✔ APLICAR cria as proteções nas 5.
  - Só vale para quem está compartilhado **pelo e-mail**. Quem edita pelo link perde a edição das abas protegidas até
    entrar na ACESSOS.
  - O robô precisa de ADMIN para colar na ROBÔ.
  - Desde 17/11 a aplicação é feita em partes, porque passava dos 6 minutos do Google. Pelo robô:
    `executar <geralScript> aplicarAcessosAgora`. Colar "TRUE" não marca a caixinha.

**Posse (16/11):**
- As planilhas dos polos foram **movidas** (mesmos ids e links) para o Drive da empresa, numa pasta aberta pelo link.
- A Geral ficou numa pasta **privada**, com um atalho na pasta da empresa. Foi decisão da equipe, porque o Google não
  deixa restringir um arquivo dentro de uma pasta aberta.
- A dona continua a conta do robô; o robô e os gatilhos dependem disso.
- A "senha para a Geral" não existe no Google. A equipe decidiu deixar como está (13/11).
- **Mexer em pastas:** use o projeto avulso `apps-script\ControleCardioDrive.gs` (`driveScript` no `google.json`). Ele
  fica fora das 5 planilhas porque a permissão "Drive" derrubaria os gatilhos até alguém autorizar de novo.

**Armadilhas do Google:**
- **Planilha em pt-BR:** as fórmulas usam ";". Pelo Apps Script, passe por `F_()` e use `setFormula`, nunca
  `setValues`.
- O intervalo nomeado precisa existir antes da fórmula que usa ele.
- **Filtro com critério na Geral** faz o Google descartar a fórmula de matriz da A2 sem dar erro (a APTOS da Geral já
  ficou vazia assim). Use `gravarJuncao_` ou `diagnosticoGeral`.
- **O editor não salva** código com dados embutidos (~240 mil caracteres). Para restaurar dados: aba RESTAURAR +
  `prepararRestauracao` + o robô cola + `restaurar…`.
- **Erro de gatilho:** script.google.com → projeto → Execuções → linha "Falha".

**Incidentes (não repetir):**
- **16/11:** alguém apagou uma coluna da JÁ REALIZOU, a validação ficou deslocada e a reorganização foi recusada. A
  aba foi restaurada do backup. O `gravarTab_` agora refaz o cabeçalho e as validações quando a estrutura muda.
- **17/11, 11:23:** com o filtro do polo ligado, a validação nova foi só para as linhas **visíveis**. A reorganização
  falhou com a aba já limpa (ficou com 9 de 388), e a aba foi restaurada do backup. O `semFiltro_` agora tira e põe o
  filtro em toda gravação.
  - **Antes de mudar validação ou layout:** confira os filtros, faça backup e teste numa **cópia com filtro ligado**.
- **Testes:**
  - Use uma cópia: `/copy`, depois `sheets.mjs script <cópia>` (sem `--projeto`) e `executar configurarMenu` /
    `instalarGatilhos`.
  - No fim, use `lixeiraCopiasTeste` do `ControleCardioDrive.gs`, que recusa a Geral e os polos.
  - O polo **já usa** as planilhas desde 12/11: nunca teste ações em paciente real.

**Why:** as 5 planilhas são usadas ao vivo pelo polo. Um erro de código esvazia uma aba na frente de todo mundo.
**How to apply:** toda mudança no `.gs` passa por backup → cópia com filtro → instalar nas 5 → conferir uma por uma.
