---
name: disparo-retorno
description: Disparo de RETORNO Risco Cirúrgico — Envios e OCI "HORÁRIO A DEFINIR" pelo retorno_cardio.py, complementares, registro (envio) e colagem na planilha do dia do polo
type: feedback
---

**Formato** (desde 17/10/2026; o retorno não tem horário na hora do disparo):

| Item | Valor |
|---|---|
| Nome da Envios | `dd-mm-aaaa-RETORNO-CARDIOLOGIA-RISCO-CIRURGICO-<POLO>-Envios.xlsx` (com `-COMPLEMENTO`, `-COMPLEMENTO-2`… nos complementares) |
| [especialidade] | "Retorno Cardiologia – Risco Cirúrgico" |
| [horario] | "HORÁRIO A DEFINIR" |
| [data] | A data do retorno, ou "DATA A DEFINIR" se pedirem sem data |
| Etiqueta | `<aaaa-mm-dd>, Automação, Cardiologia, <Polo>, Retorno` |
| Local | Endereço do polo em `..\disparos\oci\config.json` |

- **OCI:** `OCI-RETORNO RISCO CIRÚRGICO <POLO> dd_mm_aaaa.xlsx`.
  - COMUNICADO: um bloco "HORÁRIO A DEFINIR", com todos os telefones e MSG WPP = SIM.
  - CONFIRMADOS: grade do Risco, 15 horários de 07:30 a 15:30.
- **Telefone:**
  - O celular é o principal; os outros vão em Notas Internas.
  - "NÚMERO DE OUTRA PESSOA" ou "NÚMERO ERRADO" na coluna DISPAROS: esse número sai e o próximo celular vira o
    principal (24/11).
  - Paciente só com fixo: nota "SÓ TEM TELEFONE FIXO — LIGAR" na coluna I.

**Fonte:** sempre a aba **APTOS** da planilha do polo, baixada na hora (desde 17/11).
- Pega os N mais antigos que têm telefone.
- Quem já tem TENTATIVAS vai **na frente**, em bloco próprio na COMUNICADO ("HORÁRIO A DEFINIR — 2ª TENTATIVA…", em
  laranja). A 3ª tentativa é a ÚLTIMA.
- O título de bloco começa com "HORÁRIO" porque o robô ignora essas linhas.
- O `controle.xlsx` baixado vai para a pasta temporária, nunca para a pasta de disparo.

**Vagas:** `--vagas` com as vagas **livres** da CONFIRMADOS da planilha do dia que o polo montou. Ela pode ter 3 vagas
por horário, e não 2. Sem planilha do polo, vale a grade com 2 por horário.

**Complementares** (18 e 19/11): "mais N para completar o dia".
- Baixe a APTOS de novo.
- Use `--excluir` com **todas** as Envios anteriores do mesmo dia.
- Use `--sufixo COMPLEMENTO`, depois `COMPLEMENTO-2` e assim por diante.
- Decisão de 19/11 ("me dê uma de OCI só desses disparos de agora"): **cada complementar tem a sua OCI**, com `--vagas`
  = livres no polo. Não use `--acrescentar`. Para fazer só a OCI de uma Envios que já existe: `--da-envios`.

**Sem número** (26/11): "faça uma lista de disparos de aptos" = todos da APTOS.
- Mostre quantos são e quantos estão na 3ª tentativa.
- Ela pode escolher depois. Ex.: "19 no total = os 4 da 3ª tentativa + 15 novos". A lista substituída vai para o backup.

**Depois do disparo:**
- **"coloque no agendados":** `node cardio-retorno.mjs envio <Envios>`. Isso dá +1 tentativa e AGENDADOS "DISPARO
  (HORÁRIO A DEFINIR)". Sem isso a tentativa não conta.
- **"passe para o dia":** cole as linhas da COMUNICADO no **fim** da aba COMUNICADOS da planilha do dia do polo.
  - Abaixo do que o polo já escreveu, sem apagar nada.
  - Antes: backup da planilha, reler e conferir que a faixa está vazia e que ninguém da lista já está lá.
  - Depois: reler e conferir.
  - Confirmados em verde, com "CONFIRMADO DIA dd/mm ÀS hh:mm"; notas (2ª tentativa, número errado) na coluna I.
  - Pelo Claude: `colarFaixa(id, aba, celula, linhas, { fundos })` do `..\acesso-google\sheets.mjs`.
  - Nos próximos disparos de retorno, **ofereça** esse passo.

**Pastas:** as pastas `planilhas\disparos\<dd-mm>` são limpas depois. Por isso o `envio` guarda uma cópia em
`robo\envios`. Use uma Envios de lá como modelo (6º argumento do `retorno_cardio.py`).

**Mutirão de exames** (LAB/ECG dos NÃO APTOS) **não é disparo de retorno**: não registre com `envio`. Ver
planilhas-do-polo.

**Why:** a equipe repete o pedido com frases curtas e corrige quando o formato muda (OCI separada por complementar,
tentativas na frente).
**How to apply:** siga a seção 3 do README. Confirme polo, data e quantidade antes de gerar.
