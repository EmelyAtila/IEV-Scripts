---
name: agendados-tentativas
description: Regras de AGENDADOS, TENTATIVAS, FALTOU e A TRATAR (o que o robô e a planilha consideram em cada caso)
type: project
---

Decididas com a equipe entre 12/11 e 26/11/2026. O código está em `cardio-agendas.mjs` (leitura) e no
`apps-script\ControleCardio.gs`.

**TENTATIVA** (12/11): cada entrada da coluna DISPAROS conta uma tentativa.
- Cada disparo da Envios registrada: sem tentativa → 1, 1 → 2, 2 → 3.
- Cada falta ao retorno ("FALTOU dd/mm").
- Cada marcação à mão na lista TENTATIVAS ("À MÃO dd/mm").
- O `.gs` junta o que está na linha com o que o robô manda e não conta duas vezes. Se uma Envios sumir da pasta, as
  tentativas já coladas não se perdem.

**AGENDADO:**
- Está na CONFIRMADOS da planilha do dia, ou tem "CONFIRMADO" na COMUNICADOS.
- O polo agendou pelo 📅 (coluna AGENDAMENTO da APTOS): "AGENDADO PELO POLO em dd/mm".
- **Disparo (26/11/2026):** "todos os disparados são agendados e contam como 1 tentativa, não só os confirmados".
  - Quem está numa Envios com data que ainda não chegou fica em AGENDADOS: "dd/mm · DISPARO (HORÁRIO A DEFINIR) ·
    aguardando confirmação".
  - Passada a data, quem não confirmou e não veio volta **sem** FALTOU, porque o disparo já foi a tentativa.
- **"CONFIRMADO DIA 01/12"** na COMUNICADOS de **outro** dia (23/11) = agendado em 01/12.
  - Antes de 25/11 isso virava FALTOU no dia antigo para os remarcados (bug corrigido).
  - Se a vaga ficou esquecida na CONFIRMADOS do dia antigo, ela não conta.
- **Paciente de Sobradinho com retorno marcado em Samambaia** vai para a AGENDADOS da planilha de **Sobradinho**. O polo
  é o do cadastro e da 1ª consulta.

**FALTOU:**
- O Klingo foi conferido **2 ou mais dias** depois da data e não tem consulta nem retorno de cardiologia a partir dela.
- O paciente volta para APTOS ou NÃO APTOS com +1 tentativa.
- Antes desses 2 dias ele fica em AGENDADOS com "já passou: aguardando conferir no Klingo", e isso não é erro.
- **Um FALTOU já colado não sai sozinho** na recolagem (o `.gs` mantém o que está na linha). Correção: veja
  casos-especiais.

**A TRATAR** (o polo decide: ✔ ENCERRAR OCI ou volta para APTOS):
- Vem da planilha do dia: "JA FEZ A CIRURGIA", "CANCELADA", óbito, desistência ou texto com "ENCERRAR".
- **"JA FEZ O RETORNO"** → "DIZ QUE JÁ FEZ O RETORNO (CONFERIR NO KLINGO)" (18/11).
- O médico anotou no Klingo que a cirurgia ou o risco já foi feito.
- **NÃO LIBERADO NO RETORNO** (01/12/2026): retorno sem conclusão em que o médico pediu exame novo, encaminhou ou
  escreveu "NÃO LIBERADO". O polo vê se o exame foi feito: volta para APTOS (novo retorno) ou ✔ ENCERRAR OCI.
- Agendado com conclusão no Klingo ("desmarcar?").
- **3 ou mais tentativas**, mas **só se não estiver agendado** (23/11: quem agendou justamente na 3ª tentativa fica em
  AGENDADOS; se faltar, conta a 4ª e aí vai para A TRATAR).
- **"LIGAÇÃO / RECUSADA / CAIXA POSTAL"** = chamada recusada, **não** desistência (23/11).

**Ordem das regras:** OCI encerrada → JÁ REALIZOU · agendado com conclusão → A TRATAR · Klingo JÁ REALIZOU →
JÁ REALIZOU · motivo pendente → A TRATAR · agendado → AGENDADOS · exames → APTOS / NÃO APTOS.

**Why:** a equipe mede o esforço por tentativa e encerra a OCI na 3ª sem sucesso.
**How to apply:** para explicar por que alguém está numa aba, olhe AGENDAMENTO, DISPAROS e DESFECHO da linha e o
HISTÓRICO. Simulação sem colar: `node cardio-retorno.mjs agendas --sem-google --hoje dd/mm/aaaa --detalhe`.
