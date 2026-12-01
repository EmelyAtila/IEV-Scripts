---
name: planilhas-do-polo
description: Planilhas do dia que o polo preenche no Drive, o que cadastrar ou não, revisão das confirmações, 1ª consulta e mutirão de exames
type: project
---

**Planilha do dia** (desde 18/11/2026) é a que o **polo** preenche no Drive, e **não** a OCI local que geramos.
- Nome: "OCI RETORNO CARDIO RISCO CIR. SAMAMBAIA - dd/mm".
- Abas: COMUNICADOS (quem foi chamado e o resultado) e CONFIRMADOS (horário de quem confirmou).
- Pasta: `<Polo>\Cardiologia\Retorno` no Drive da empresa. O robô acha sozinho; fora dessa pasta, cadastre com `dia`.
- **Dia novo:** o polo pode abrir uma planilha nova para um dia remarcado (aconteceu com 01/12 e 07/12). Procure a cada
  atualização.
- **Respostas:** o polo nem sempre lança as respostas na COMUNICADOS do dia (25/11: só os remarcados estavam lá). Por
  isso quem foi disparado conta como agendado (ver agendados-tentativas).

**Não cadastrar com `dia`:** "OCI-LAB E ECG RISCO CIRÚRGICO SOBRADINHO EM SAMAMBAIA dd/mm" são planilhas de **exames**,
não de retorno.
- O Klingo traz os exames.
- O polo do paciente é o da 1ª consulta: quem é de Sobradinho fica no controle de Sobradinho, mesmo fazendo exame em
  Samambaia.

**Revisar as confirmações** ("revise as confirmações de hoje nas planilhas do drive", 24/11): **só leitura**. Responda
no chat e não mexa nas planilhas do polo. Pontos a conferir:
- COMUNICADOS × CONFIRMADOS: confirmado sem vaga, vaga sem confirmação, INFORMAÇÕES contraditórias, horário mudado;
- pacientes repetidos entre dias (por nome ou telefone);
- retorno × controle: exame faltando, ou já fez o retorno;
- Envios × controle: quem já fez o retorno.

**Casar nomes:**
- Vale nome igual, semelhança ≥ 0,93 ou nome contido, sempre com o mesmo 1º nome.
- Regra frouxa como "MARIA … DA SILVA" casa todo mundo.
- Homônimo se separa pelo telefone ou pelo CPF.

**1ª consulta:** `consultas <data>` lê as planilhas de consulta do dia em `<Polo>\Cardiologia` e põe no controle quem
veio.
- Quem confirmou e não tem marcação no Klingo naquele dia não veio. Normalmente não tem cadastro, ou é só um homônimo.
- **26/11/2026:** "não precisa a OCI de consulta inicial, foque nos retornos". Não revise nem cadastre planilhas de 1ª
  consulta sem pedido.

**Mutirão de exames dos NÃO APTOS** (16/11; exemplo de pedido parecido):
- Pedido: "Envios de não aptos da planilha de risco cirúrgico de Sobradinho", com exames em Samambaia.
- Fonte: aba NÃO APTOS do polo, já em ordem de 1ª consulta.
- Combinado: 180 = 60 por dia em 3 dias; OCI de cada dia com 50 vagas (25/25); horários da grade da cardio 07:30–15:30,
  4 por horário.
- "Só LAB e ECG": [especialidade] "Exames Laboratoriais – Risco Cirúrgico", etiqueta
  `aaaa-mm-dd, Automação, Laboratório, Samambaia, AgendaHHhMM`.
- COMUNICADO com a coluna **FALTA ECG?** (SIM/NÃO) **logo depois do nome**. Uma coluna no fim não foi vista. Também CPF,
  1ª CONSULTA e OBS. EXAMES.
- **Não é tentativa:** não registre com `envio`.

**Planilhas de outras pessoas:** mexa só na coluna pedida. Filtro, ordem e o resto são de quem está editando ao vivo.

**Why:** o robô só sabe o que está nas planilhas do polo e nas Envios cadastradas. Planilha errada cadastrada vira
agendamento falso.
**How to apply:** antes de cadastrar uma planilha, confira pelo nome se é RETORNO (cadastra) ou exames/consulta (não
cadastra).
