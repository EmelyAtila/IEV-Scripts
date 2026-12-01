---
name: casos-especiais
description: Correções pontuais numa linha de paciente (óbito, agendamento errado do polo, FALTOU falso) — sempre com backup e conferindo o CPF
type: feedback
---

**Correções numa linha** (sempre assim):
1. Backup da planilha em `robo\backup\<dd-mm>\antes-<assunto>`.
2. Releia a aba e ache a linha **pelo CPF**. Confira a coluna A (nome) antes de escrever.
3. Escreva uma única célula com `escreverCelula(id, aba, celula, texto)` do `..\acesso-google\sheets.mjs`.
4. Releia e confira.

**Óbito** (18/11/2026; o aviso chegou por print do ChatFast):
- No DESFECHO da linha, acrescente `OCI ENCERRADA dd/mm (ÓBITO EM dd/mm/aaaa — AVISADO POR <quem> NO WHATSAPP)`.
- O prefixo de óbito/encerrada faz o robô **nunca** tirar o paciente de JÁ REALIZOU, e a SITUAÇÃO mostra o texto.
- Editar o DESFECHO não gera linha no HISTÓRICO.

**Polo agendou a data errada pelo 📅** (19/11: escolheu sem querer a data do próprio dia; chegou como "esse paciente
não está agendado", com print):
- O HISTÓRICO mostra "Polo (agendou)".
- Correção: `escreverCelula` com "➜ MOVER P/ APTOS" na coluna C da linha (é a lista ▾ MOVER P/).
- O DESFECHO fica "APTO PELO POLO … (tirou da agenda de …)", sem FALTOU.

**FALTOU falso** (25/11: remarcados com "CONFIRMADO DIA 01/12" ganharam "FALTOU 23/11"):
- O bug foi corrigido no `cardio-agendas.mjs`.
- O FALTOU **já colado** não sai na recolagem: tire a entrada da coluna DISPAROS da linha com `escreverCelula`.
- Leia a linha pelo **xlsx baixado**, porque a leitura gviz acha que a coluna é de data e devolve vazio.
- Depois rode `agendas`.

**Paciente no programa errado** (01/12/2026: "paciente de risco está em cardio adulto"):
- Veja no Klingo o texto das consultas e os pedidos: `node cardio-retorno.mjs paciente <cpf>` mostra o programa e o
  "Programa mudou…" da CONFERIR.
- Se o texto do médico diz Risco e a regra não pegou, corrija a regra (visao-geral, "Programa").
- Antes de trocar o paciente de planilha, confira se o polo marcou algo na linha dele (exame, DESFECHO, MOVER), porque
  isso não vai junto para a outra planilha. Faça o backup.
- Rode `paciente <cpf>` (grava) e depois `agendas --so "<polo>"`. Ele sai de uma planilha (o HISTÓRICO registra
  "saiu desta planilha") e entra na outra.

**Paciente "sumido"** de uma aba: antes de mexer, veja se é filtro do polo (rotina-atualizar). Avise o polo e não tire o
filtro.

**Why:** essas correções mexem na planilha que o polo está usando. Um erro de linha muda o paciente errado.
**How to apply:** sempre backup → achar pelo CPF → uma célula → reler. Caso novo: registre aqui com a data.
