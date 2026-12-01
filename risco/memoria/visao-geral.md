---
name: visao-geral
description: O que é o Controle de Retorno da Cardiologia, as 5 planilhas, as regras de exame e quem manda (Klingo × polo)
type: project
---

**Origem (10/11/2026):** substituir a conferência manual do polo, que olhava paciente por paciente se os exames
estavam anexados e válidos e se o retorno já tinha acontecido. O pedido foi uma planilha "tecnológica e automática".
- Migração: 1.755 pacientes (1.360 da planilha antiga + 395 novos da agenda).
- A planilha antiga marcava SIM sem anexo no Klingo em ~242 casos.

**Planilhas** (ids em `planilhas\consultas\cardio\robo\google.json`):

| Planilha | Onde fica | Quem usa |
|---|---|---|
| Geral | Pasta privada; só abre por convite | Só junta as 4 (IMPORTRANGE) e é só leitura |
| Samambaia Risco, Samambaia Adulto | Drive da empresa, `Samambaia\Cardiologia\Retorno` | O polo, cada um na sua |
| Sobradinho Risco, Sobradinho Adulto | Drive da empresa, `Sobradinho\Cardiologia\Retorno` | O polo, cada um na sua |

- As planilhas dos polos não têm as colunas POLO/PROGRAMA. "A DEFINIR" vai para a de Risco.
- Abas: PAINEL · NÃO APTOS · APTOS · AGENDADOS · A TRATAR · JÁ REALIZOU · HISTÓRICO · ROBÔ (oculta, onde o robô cola).
- Os casos para olho humano saíram das planilhas Google em 12/11 e foram para a planilha local
  `planilhas\consultas\cardio\CONFERIR - Controle Cardiologia.xlsx`.
- NÃO APTOS e APTOS ficam em ordem de 1ª consulta, com os mais antigos no topo (pedido de 13/11).

**Klingo:**
- Unidades: 5 = Samambaia, 3 = Sobradinho, 4 = Gama. As unidades 1, 2 e 6 são mutirões e tendas e ficam fora.
- Anexos ficam em `marcacoes[].arquivos`. O link temporário vale 1 hora.
- O documento "RISCO CIRÚRGICO" é a conclusão e vale também na 1ª consulta.

**Exames:**

| Programa | Exames |
|---|---|
| Risco Cirúrgico | RX de tórax + ECG + LAB |
| Cardio Adulto | ECG + LAB + ECTT + HOLTER + ERGOMÉTRICO. **Sem RX desde 13/11** (a coluna RX fica oculta nas de Adulto) |

- **HOLTER/ERGOMÉTRICO:** 0 de 1.755 no Klingo, nem em PDF nem na agenda. Quem marca é o polo, por isso quase nenhum
  adulto fica APTO sozinho.
- **LAB:**
  - É o PDF com HEMOGRAMA no texto, normalmente "NOME DO PACIENTE.pdf" do laboratório.
  - Vale **6 meses** a partir de "Coletado em".
  - Um PDF "LABORATORIAIS…" pode ter só bioquímica. Nesse caso LAB NÃO está certo.
- **✅ APTO\* (13/11):** quando só falta o ECG, o paciente já é APTO ("FAZER ECG NO DIA"). O ECG é feito no dia do
  retorno, nos dois programas.
- **Datas confiáveis:** coleta do hemograma, marcação do RX e data no nome do anexo. A data de envio do ECG
  (`…_DATEC000…`) pode ser meses depois do exame e não serve para dizer se o retorno veio depois dos exames.
- **PAINEL "Exame NÃO PEDIDO conta como feito?":** o padrão é NÃO. Com SIM, a APTOS cresceria de 148 para 204 na
  migração.

**Programa (17/11/2026):** "RX de tórax não necessariamente é risco cirúrgico — é o que o Klingo definir".
- Vale o começo da HDA:
  - "#HDA: RISCO CIRÚRGICO…", "PRÉ-OP…" ou "PRE OP…" (ex.: "PRE OP CATARATA") = Risco;
  - "#HDA: CARDIOLOGIA…" = Adulto.
- Os exames pedidos só valem quando a HDA não diz.
- **01/12/2026** ("paciente de risco cir. está em cardio adulto, corrija e diga por quê"): um paciente de Sobradinho
  sem "#HDA:" tinha RX pedido na 1ª consulta e TESTE ERGOMÉTRICO pedido no retorno (ECG alterado). Com os dois tipos
  de pedido, o desempate só procurava "RISCO CIR" no texto; o médico escreveu "PRE OP CATARATA" no meio do texto →
  caiu em Adulto. Agora "PRE OP"/"PRÉ-OP" em qualquer parte do texto também = Risco. Mudou mais 1 paciente (PRE OP
  LAQUEADURA). Foi classificado em 10/11 e nunca reconferido, porque o `atualizar` pula JÁ REALIZOU.
- **Em aberto (perguntar à equipe):** médicos de Sobradinho e Samambaia começam o texto pelo nome da cirurgia
  ("CATARATA .", "FACOEMULSIFICAÇÃO", "FACECTOMIA") ou escrevem "NECESSITA RISCO PARA COLONO/EDA", sem "PRE OP".
  Com eco/holter/ergométrico pedido, esses ~9 ainda caem em Adulto (lista em 01/12: scratchpad `ensaio-preop.mjs`).

**JÁ REALIZOU** em qualquer um destes casos:
- Documento com a conclusão. Um médico põe "CONCLUSÃO: BAIXO RISCO PARA COMPLICAÇÕES…" num documento "Novo"; outro
  escreve "#CONDUTA: FORNEÇO RISCO CIRÚRGICO" (e "NÃO FORNEÇO… E SOLICITO EXAMES" quando não fornece).
- Retorno (RETORNO… ou 2ª consulta) finalizado **depois** das datas confiáveis dos exames.
- 1ª consulta sem pedido e com "CIRURGIA JÁ FEITA" ou "JÁ TEM RISCO" = encerrado.

Algumas consultas finalizadas são "PACIENTE NÃO COMPARECEU" e vão para a CONFERIR.

**Reavaliação da JÁ REALIZOU (01/12/2026, "reavalie os pacientes que já realizaram, corrigindo os erros"):** 462
reconferidos no Klingo com as regras do dia (o `atualizar` nunca reconfere JÁ REALIZOU).
- 6 trocaram de Adulto para Risco, pela regra da HDA de 17/11 (classificados em 10/11 e nunca reconferidos).
- 1 voltou porque a consulta foi antes de os exames ficarem prontos.
- **33 não estavam liberados:**
  - 30 tinham retorno com os exames completos, mas o médico pediu MAPA, eco, holter, ergométrico, US, parecer de
    endócrino ou pneumo, ou escreveu "NÃO LIBERADO" (FE 25%, encaminhado para angioplastia ou cirurgia cardíaca);
  - 3 tinham "NÃO/ FORNEÇO RISCO… E SOLICITO EXAMES" lido como "FORNEÇO".
  - Regra nova: NÃO LIBERADO NO RETORNO → A TRATAR (README 8).
- Médico que escreve a conclusão na evolução: "RISCO CARDIOLÓGICO BAIXO PARA O PROCEDIMENTO PROPOSTO". Parecer em
  documento "Novo": "RISCO CARDIOVASCULAR LEVE/MODERADO".
- **Ficaram em JÁ REALIZOU sem conclusão escrita** (retorno com exames completos, evolução de uma linha e sem
  documento). Conferir com o polo, porque um deles tem documento só com "ENDOCRINOLOGISTA…".
- Para repetir: lista de CPFs da JÁ REALIZOU → `paciente <cpfs…>` (grava) → `agendas`. Antes, um ensaio sem gravar
  (scratchpad `ensaio-classificar.mjs`, que importa `classificar` e compara com `resultados.jsonl`).

**Quem manda:**
- **O Klingo é a verdade (10/11):** "se o robô atualizar de acordo com o sistema não precisa voltar e validar". A
  mudança vai para o HISTÓRICO. Exceções:
  - HOLTER/ERGO marcados pelo polo;
  - exame NÃO PEDIDO que o polo marcou SIM.
- **O que o polo move pela lista ▾ MOVER P/ fica (17/11).** A decisão vai para o DESFECHO e o robô não desfaz. Só muda
  se aparecer no Klingo um retorno ou uma conclusão com data **depois** da decisão, um agendamento novo ou outro mover.
- O robô só aplica o Klingo quando a conferência é mais nova que VERIFICADO EM **e** que a coluna oculta
  MARCADO PELO POLO EM.

**Why:** são as regras combinadas com a equipe. Mudar qualquer uma muda quem aparece como APTO.
**How to apply:** antes de explicar por que um paciente está numa aba, rode `node cardio-retorno.mjs paciente <cpf>`
(evidências) e compare com estas regras. Regra nova: escreva aqui com a data.
