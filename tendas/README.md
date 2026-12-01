# Tendas e mutirões de saúde

Ferramentas dos eventos: Saúde da Gente, Saúde nos Bairros (Águas Lindas) e Mais Saúde. Cada evento tem regras próprias
de vagas, dias e mensagem.

- **Uso:** os scripts servem de **base para a próxima edição**. Leia o começo de cada arquivo (o "Uso") antes de rodar
  e ajuste as opções ou o arquivo de configuração da edição.
- **Onde rodar:** na **pasta de trabalho**, a que tem `otools\` e `planilhas\` lado a lado.
- **Onde salvar:** os dados de cada evento ficam em `planilhas\tendas\<evento>\`, nunca dentro do `otools`.

**Regras comuns a todos:**
- **Telefone:**
  - números colados no mesmo campo são separados;
  - celular antigo de 8 dígitos ganha o 9;
  - o **celular é o principal**;
  - número incompleto não vai para o disparo e fica marcado.
- **Mesma pessoa** (telefone + nome parecido) no mesmo dia vira **uma mensagem só**.
- **Na pasta do evento** ficam só a lista original e a Envios. A lista de conferência só é gravada com
  `--conferencia sim`.

---

## Saúde da Gente (`saude-da-gente\`)

O evento teve 8 especialidades em 4 dias, com as agendas em planilhas Google de uma pasta do Drive.

1. **Ids das planilhas:** crie `planilhas\tendas\<edição>\planilhas-drive.json` no formato
   `{"DERMATOLOGIA": "<link ou id>", ...}`. O da 13ª edição está em `planilhas\tendas\13-saudeDaGente\`.
2. **Baixar:** abra o Chrome do robô (`otools\acesso-google\abrir-chrome.cmd`), logado numa conta com acesso às
   planilhas, e rode:
   ```
   node otools/tendas/saude-da-gente/baixar.mjs planilhas/tendas/13-saudeDaGente/planilhas-drive.json planilhas/tendas/13-saudeDaGente/originais
   ```
3. **Gerar:**
   ```
   uv run --project otools python otools/tendas/saude-da-gente/gerar.py planilhas/tendas/13-saudeDaGente/originais planilhas/tendas/13-saudeDaGente
   ```
   - **Envios:** Telefone, [PACIENTE], [DATA_ATENDIMENTO], [PROCEDIMENTO], [NOME_EVENTO], [INFO_EVENTO], [LOCAL_EVENTO].
   - **Uma OCI por especialidade:** uma aba COMUNICADO por dia. Quem está sem telefone fica no topo, em vermelho,
     "NÃO DISPARADO - MOTIVO: SEM TELEFONE".
   - **Uma especialidade ou dia só:** acrescente `--esp LABORATORIO --dia 2910`.
4. **Comparar duas versões** (novos, retirados, telefone alterado):
   ```
   uv run --project otools python otools/tendas/saude-da-gente/comparar.py antes-Envios.xlsx depois-Envios.xlsx
   ```

---

## Saúde nos Bairros – Águas Lindas (`aguas-lindas\`)

- **`gerar.py`** monta a Envios de uma lista (ex.: ressonância, laboratório) com telefones colados.
  - Distribui por dia: `--datas … --por-dia 400`.
  - O [PROCEDIMENTO] é exatamente o texto pedido, ex.: "Ressonância" ou "Exames laboratoriais".
  - Também recebe o local (`--local`) e o link do mapa (`--link`).
- **`nao-disparados.py`** cruza a base unificada com as Envios já disparadas, sem eliminar ninguém por engano:
  - nome sem acento;
  - telefone + 1º nome.

  Também faz **sorteio reprodutível** das vagas por lote (`--sorteio <semente> --lote "dd/mm/aaaa:N,…" --lote-num 1`),
  com numeração para continuar no próximo lote.

---

## Mais Saúde (`mais-saude\`)

As regras de cada edição ficam num `.json` (ex.: `mais-saude-6.json`):
- dias do evento;
- vagas por dia e especialidade;
- especialidades seguradas (TC, RM, Espirometria);
- local.

| Script | O que faz |
|---|---|
| `gerar.py` | Distribui a base nas vagas (pedido mais antigo primeiro) e junta a mesma pessoa num dia e numa mensagem só. USG com vários exames ocupa uma vaga por exame. Opções: `--sobras sim` (lista para o próximo lote), `--lote2 sim`, `--oci sim` / `--so-oci sim` (OCI da tenda com RESUMO), `--correcoes <divergencias.xlsx>` (correção pela regulação: o procedimento fica igual ao texto da regulação) |
| `envios_com_data.py` | Listas que já vêm com a data (ex.: ressonância por área): respeita o dia e põe as áreas juntas por pessoa. Precisa de `--with xlrd` para `.xls` |
| `laboratorio.py` | Laboratório da SMS: todos os pacientes nos dias do evento. Quem já foi convocado vai no mesmo dia, e a família (mesmo telefone) vai junta. `--geral` junta com outra Envios |
| `tel.py` | Funções de telefone usadas pelos outros |

**Após gerar:** mande um "mini relatório" por especialidade e dia (convocados × vagas).

---

## Relatório de disparos em PDF (`relatorio-disparos\`)

Relatório para a gestão, com a identidade visual do instituto. Mostra:
- funil;
- desfecho por especialidade e por dia;
- motivos;
- comparecimento;
- comparativo entre edições.

| Script | O que faz |
|---|---|
| `calcular.py` | Gera as métricas (`metricas.json`). Cruza a consolidada das campanhas com a lista de atendidos da prestação de contas |
| `gerar_html.py` | Monta o HTML, que é impresso em PDF pelo Chrome: `python gerar_html.py metricas.json logo-iev.png saida.html` |
| `gerar_consolidado.py` | Relatório só a partir da consolidada (ex.: Saúde da Gente 13ª): `python gerar_consolidado.py <consolidada.xlsx> logo-iev.png saida.html sg13.json` |

**Conferência:** os números precisam bater com a consolidada.

---

## Respostas do ChatFast → plataforma Agendas (`agendas-chatfast\`)

Lança na plataforma Agendas a resposta que o paciente deu no WhatsApp (confirmou, não pode, não é o paciente…), para
as métricas de comparecimento saírem certas.

**Requisitos:**
- Chrome do robô com o ChatFast e a plataforma logados.
- Os dados (respostas de pacientes) vão para `planilhas\tendas\agendas-chatfast\`. Para usar outra pasta, defina a
  variável `AGENDAS_DADOS`.

**Ordem:**
1. `coletar-chatfast.mjs` (lê as campanhas). Antes, ajuste no começo do arquivo os ids das campanhas da edição.
2. `plataforma.mjs` (lê a plataforma).
3. `cruzar.mjs`.
4. `plano.mjs`.
5. `executar.mjs` — **ESCREVE**: só grava em quem ainda está "Não alcançado".
6. `resumo.mjs` / `resumo.py` / `relatorio.py`: planilhas de registro.

**"Revisar":** quem foi marcado "Revisar" volta a "Não alcançado".
