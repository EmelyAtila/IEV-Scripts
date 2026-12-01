# Disparos — Envios de WhatsApp e planilhas de controle (OCI)

O dia a dia dos disparos funciona assim:

1. A agenda do SISREG chega, numa planilha `nao_consultados_*.xlsx` por polo e especialidade.
2. Geramos a **Envios**, a planilha que se importa no ChatFast para disparar o WhatsApp.
3. Geramos uma **OCI** por polo e especialidade, a planilha onde a equipe marca quem foi avisado e quem confirmou.

Os comandos desta página rodam na **pasta de trabalho**, a que tem `otools\` e `planilhas\` lado a lado. Para abrir o
terminal nela: abra a pasta no Explorador, clique na barra de endereço, digite `powershell` e Enter. Antes da 1ª vez,
rode `otools\instalar.cmd`.

> O disparo de **retorno da Cardiologia (Risco Cirúrgico)** tem passo a passo próprio, em
> [`otools\risco\README.md`](../risco/README.md).

---

## 1. Disparo do dia (o mais frequente)

Pedido típico: "faça os envios do dia 10-11 e as OCIs".

1. Ponha as `nao_consultados_*.xlsx` do dia em `planilhas\disparos\<dd-mm>\`.
2. Rode:
   ```
   uv run --project otools python otools/disparos/oci/oci.py planilhas/disparos/10-11 --geral-unica
   ```
3. Saem na mesma pasta:

| Arquivo | O que é |
|---|---|
| `dd-mm-aaaa-Geral-Envios.xlsx` | **Uma Envios geral** com todos os polos, por horário, no formato de importação do ChatFast |
| `OCI-<ESPECIALIDADE> <POLO> dd_mm_aaaa.xlsx` | Uma OCI por polo e especialidade, com manhã e tarde juntas |

**Envios geral:**
- Etiquetas: `aaaa-mm-dd, Automação, <Esp>, <Polo>, AgendaHHhMM`. A hora da etiqueta é a mesma do [horario].
- Também traz as variáveis da mensagem e o endereço e o link do mapa do polo.
- **Telefone:** fica só o 1º número; os outros vão em Notas Internas, "Outros telefones: …". Se o principal for fixo e
  houver celular, o **celular vira o principal**, porque tem mais chance de ter WhatsApp.
- **Paciente sem telefone** fica na Envios com o telefone vazio. Avise quem são.

**OCI:**
- **COMUNICADO:** os pacientes por horário. A coluna MEIO DE COMUNICAÇÃO tem a lista WHATSAPP/LIGAÇÃO.
- **CONFIRMADOS:** a grade completa 07:30→16:00, mesmo nos horários sem paciente, com o CONTROLE DE VAGAS por turno.
  PREENCHIDAS conta as vagas que têm nome de paciente.

**Regras já automáticas** (`otools\disparos\oci\config.json`):

| Regra | Como funciona |
|---|---|
| **Vagas por turno** na CONFIRMADOS | Cardiologia adulto 20/20 · Risco Cirúrgico 30/30 · Ortopedia Samambaia 30/60 · demais 30/30 |
| **Cardiologia** | É redistribuída nos 15 horários padrão (07:30 … 11:00, 12:30 … 15:30). "Cardiologia - Risco Cirurgico" vira uma OCI própria, "Risco Cirúrgico" |
| **Vagas "só desta vez"** (ex.: 34/34) | Copie o `config.json`, mude e rode com `--config <cópia>`. Não mexa no original |

**Variações que já foram pedidas:**
- **Por turno** (MANHÃ/TARDE): rode sem `--geral-unica`.
- **Só alguns arquivos** (ex.: "sem o eco, os eco já fiz"): passe as `nao_consultados_*.xlsx` como argumentos no
  lugar da pasta.
- **Pacientes novos depois do disparo** ("Faltantes N"): faça a Envios e as OCIs só com quem não estava nas Envios
  anteriores, sem mexer nas que já existem.
- **Modelo de OCI vazio:**
  ```
  uv run --project otools python otools/disparos/oci/oci.py --modelo --out-dir planilhas/modelos
  ```
- **Na dúvida se a Cardiologia do dia é adulto (20/20) ou risco cirúrgico (30/30):** pergunte.

**Mensagem para o grupo**, depois do disparo e sem emojis:

```
*Pacientes Disparados dd/mm/aaaa*
*Ortopedia*
• Gama: N
• Samambaia: N
*Cardiologia – Risco Cirúrgico*
• Samambaia: N
*Total Disparados: N*
*Falta Disparar: N*
*Sem telefone no cadastro: N* (nome — polo, horário)
```

**Totais de referência:** Ortopedia Gama e Sobradinho 110, Samambaia 160, Cardiologia 80. Confirme se mudou.

**"Alterações na Agenda dd/mm"**, quando chega uma `nao_consultados` nova de um dia já disparado:
- Compare com tudo que já foi disparado (Geral + Faltantes) e liste:
  - Pacientes **ADICIONADOS**: horário da agenda e todos os telefones;
  - Pacientes que foram **REMOVIDOS**: horário em que foram disparados;
  - a **Situação atual** por polo (ex.: `Samambaia/Ortopedia: 145/160`).
- A mesma pessoa com o nome abreviado (mesmo telefone e horário) não é troca.

---

## 2. Envios a partir da CONFIRMADOS (lembrete para quem confirmou)

```
uv run --project otools python otools/disparos/oci/confirmados_envios.py saida-Envios.xlsx "OCI-ORTOPEDIA GAMA 28_10_2026.xlsx:Gama" "OCI-ORTOPEDIA SOBRADINHO 28_10_2026.xlsx:Sobradinho"
```

- **Fica de fora:** vaga vazia, paciente repetido no mesmo polo e quem tem CANCELADO ou CONSULTOU na observação.
- **Telefone:** celular antigo de 8 dígitos ganha o 9, e o celular vira o principal.

---

## 3. Recaptação

**Redistribuir quem não respondeu** em novos horários (`recaptacao\`):

```
uv run --project otools python otools/disparos/recaptacao/envios.py --inputs <pasta ou planilha> --datas 2026-12-10 --out-dir <saida>
```

- **Regras** (horários, mínimo por horário, endereços): ficam em `recaptacao\config.json`.
- **Saídas:** Pacientes + Envios, com relatório de excedentes.

**Limpar a lista de não consultados do SISREG**, para tirar quem já consultou na OCI (Klingo). É preciso o Chrome do
robô logado no Klingo (ver [acesso-google](../acesso-google/README.md)). Rode dentro de `otools\disparos\recaptacao`:

```
node ..\..\acesso-google\klingo.mjs agenda 01/08/2026 07/12/2026 --saida agenda.json
..\..\.venv\Scripts\python.exe recaptacao-klingo.py <planilha SISREG.xlsx> agenda.json <saida.xlsx> --anotacoes anot.json
node ..\..\acesso-google\anotacoes-lote.mjs anot.json.pedido.json anot.json
..\..\.venv\Scripts\python.exe recaptacao-klingo.py <planilha SISREG.xlsx> agenda.json <saida.xlsx> --anotacoes anot.json
```

1. O 1º comando baixa a agenda do período. Leva uns 10 minutos.
2. A 1ª vez do `.py` grava a lista de consultas cujo texto precisa ser lido.
3. O `anotacoes-lote` lê esses textos.
4. A 2ª vez do `.py` gera a planilha com as abas RESUMO, JÁ CONSULTOU, NÃO CONSULTOU por polo, CONFERIR e 2 CHAVES.

**Como ele decide:**
- O Klingo não guarda o CNS, então o paciente é reconhecido por nome + nascimento.
- Uma consulta no dia da chave conta sempre. Depois do dia, só conta se o prontuário falar da mesma região do corpo.
- Paciente com 2 chaves: cada chave é avaliada à parte.

---

## 4. Telefones de uma lista

Klingo é o principal e SISREG o 2º número. Ver [acesso-google, seção 5](../acesso-google/README.md):
`node otools\acesso-google\telefones.mjs <lista.xlsx>`.

Numa planilha Google compartilhada, cole **só** na coluna TELEFONE e não mexa no filtro.

---

## 5. Documentação da OCI por telemedicina (Klingo × ChatFast)

Quem atendeu a teleconsulta precisa receber pelo WhatsApp primeiro a mensagem da **LGPD** e depois os **documentos**.

```
node otools\disparos\documentacao-oci.mjs 03/11/2026 06/11/2026 [--ensaio] [--detalhe]
```

- **Klingo:** marcações `TELEMEDICINA-OCI-*` do período com sinalizador de chamada atendida (ícone **$**, 2ª chamada),
  ou com anotação do médico dizendo que atendeu.
- **ChatFast:** acha o contato pelo nome e pelos telefones do Klingo e lê a conversa.
- **Saídas** (`planilhas\disparos\documentacao-oci\`):

| Arquivo | Quem está nele |
|---|---|
| `… - SEM LGPD - Envios Geral.xlsx` | Etiquetas "Telemedicina, OCI Encerrada" |
| `… - LGPD SEM DOCUMENTOS - Envios.xlsx` | Recebeu a LGPD e ainda não os documentos |
| `… - Conferencia.xlsx` | Todos, com as evidências |

- **A equipe manda LGPD ao longo do dia:** rode de novo logo antes do disparo.

---

## 6. Ultrassonografia e outros exames (sob demanda)

**Fonte:** a pendência de USG (`Pendencia_USG_OCI_*.xlsx`). Entram só as linhas com conduta_qualificacao **FALSO ou
vazio**.

**Envios:**
- **Uma linha por exame.** A equipe conta pedidos, não pacientes.
- Blocos de **25 por hora a partir das 08h**.
- Etiqueta `<data>, Automação, Ultrassonografia, <Polo>, AgendaHHh`.

**Telefone:** o do Klingo é o principal; o do SISREG vai em "Outros telefones".

---

## 7. APTOS × NÃO APTOS de cardiologia pelo SISREG (eco)

Separa, para cada CPF, quem tem consulta de **Cardiologia Adulto** (Aptos) e quem tem **Risco Cirúrgico** (Não aptos).
Para isso abre as solicitações no SISREG.

```
node otools\disparos\aptos-cardio.mjs a.xls b.xls --saida aptos.xlsx --esperar
```

- **Ritmo:** cerca de 150 pacientes por hora, dentro do limite do SISREG.
- **Retomar:** rodar de novo continua de onde parou.
- **Sem coluna CPF?** Antes, rode `node otools\acesso-google\klingo.mjs cpf-nome <planilha> --gravar`.

---

## Onde salvar

| Tipo | Pasta |
|---|---|
| Disparo de um dia | `planilhas\disparos\<dd-mm>\` |
| USG, recaptação, documentação | `planilhas\disparos\usg\`, `recaptacao\`, `documentacao-oci\` |
| Modelos | `planilhas\modelos\` |

- Na pasta do disparo ficam **só** as originais e as Envios/OCI. Listas de conferência e arquivos auxiliares vão para a
  pasta temporária.
- Antes de regravar uma planilha, **feche o Excel** (senão dá `PermissionError`).
