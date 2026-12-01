# otools — ferramentas de agendamento, disparos e controle de pacientes (IEV)

Scripts para montar as planilhas de disparo de WhatsApp (Envios) e as planilhas de controle (OCI), consultar o Klingo, o
SISREG e o Google Planilhas pelo Chrome e manter o Controle de Retorno da Cardiologia.

Cada seção tem o seu README com o passo a passo:

| Seção | Pasta | Para quê |
|---|---|---|
| **Acesso ao Google e aos sistemas** | [`acesso-google\`](acesso-google/README.md) | Chrome do robô, login no Google, Klingo, SISREG e ChatFast; baixar e colar em planilhas Google; telefones por CPF. **Comece por aqui** |
| **Disparos** | [`disparos\`](disparos/README.md) | Envios e OCI do dia, lembrete dos confirmados, recaptação, documentação da OCI, USG |
| **Risco** | [`risco\`](risco/README.md) | Controle de Retorno da Cardiologia (Risco Cirúrgico e Adulto) e disparos de retorno. Tem memória própria do Claude Code |
| **Tendas** | [`tendas\`](tendas/README.md) | Mutirões (Saúde da Gente, Saúde nos Bairros, Mais Saúde), relatório de disparos, respostas do ChatFast |
| **Utilitários** | `utilitarios\` | Comparar listas (`csv-diff\diff.html`, abre no navegador), juntar CSVs (`merge-csvs`), xlsx → csv (`xlsx-to-csv`), extensão do Chrome para o SISREG (`extensao\`) |
| Legacy | `Legacy\` | Primeiras versões, guardadas como histórico. Não estão em uso |

---

## 1. Começar aqui (instalar)

**1. Onde pôr as pastas.** Crie uma pasta de trabalho, por exemplo `Documentos\IEV`, com duas pastas dentro:

```
IEV\
  otools\       ← esta pasta (código; pode ser compartilhada)
  planilhas\    ← os dados (pacientes): NUNCA vão junto com o otools
```

Os scripts acham a `planilhas` sozinhos quando ela está ao lado da `otools`. Se a sua estiver em outro lugar, rode uma
vez no PowerShell `setx IEV_PLANILHAS "D:\caminho\da\pasta\planilhas"` e abra o terminal de novo.

**2. Instale os programas** (uma vez):
- **Google Chrome.**
- **Node.js 24 LTS** (https://nodejs.org).
- **uv**, que instala o Python sozinho. No PowerShell, cole:
  ```
  powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
  ```
- **Excel**, para abrir as planilhas.

**3. Prepare o otools:** dois cliques em **`instalar.cmd`**. Ele faz quatro coisas:
- confere o Node;
- cria o ambiente Python (`otools\.venv`);
- cria a pasta `planilhas`, se faltar;
- mostra os caminhos que serão usados.

Rode de novo se alguém mudar o `pyproject.toml`.

**4. Abra o Chrome do robô e faça os logins:** dois cliques em `acesso-google\abrir-chrome.cmd`. Detalhes no
[README do acesso-google](acesso-google/README.md).

**Como rodar os comandos.** Cada README diz em que pasta rodar. Para abrir o terminal numa pasta:
1. Abra a pasta no Explorador.
2. Clique na barra de endereço.
3. Digite `powershell` e Enter.

| Tipo de comando | Como chamar |
|---|---|
| Python | `uv run --project otools python otools/<pasta>/<script>.py …` (rodando na pasta de trabalho) |
| Node | `node <script>.mjs …` |
| Atalhos `.cmd` | Dois cliques |

---

## 2. Regras (valem para tudo)

- **Dados de pacientes** (nome, CPF, telefone, prontuário) ficam só em `planilhas\`.
  - Nunca dentro do `otools`, nunca por WhatsApp ou e-mail pessoal.
  - O `.gitignore` já impede xlsx, csv, jsonl e pdf no repositório.
- **Klingo e SISREG:** só leitura.
  - O SISREG bloqueia acima de ~500 consultas por hora por operador. Os scripts param em 450.
- **Logins:** cada pessoa usa o **seu** login (Klingo, SISREG, conta Google), digitado por ela na janela do robô.
  - Nenhum script guarda senha em texto.
  - O `salvar-login-klingo.cmd` criptografa pelo Windows, para o seu usuário.
- **Planilhas Google compartilhadas:** outras pessoas editam ao vivo.
  - Mexa só na coluna pedida, nunca no filtro ou na ordem.
  - Faça backup antes de colar.
- **Pasta de cada disparo:** só a lista original, a Envios e a OCI. Arquivos de conferência vão para a pasta temporária.
- **Feche o Excel** antes de um script regravar a planilha (senão dá `PermissionError`).

---

## 3. Usando com o Claude Code

- **Pasta de trabalho:** dá para pedir em português ("faça os envios do dia 10-11 e as OCIs") abrindo o Claude Code
  nela. Os READMEs de cada seção dizem o que ele deve rodar.
- **Risco:** abra o Claude Code **dentro de `otools\risco`**.
  - Lá há um `CLAUDE.md` e uma pasta `memoria\` só com o que o Claude precisa saber do Controle de Retorno da Cardiologia.
  - Quem abrir ali já começa sabendo o passo a passo, e o que ele aprender fica nessa pasta, compartilhado com a equipe.

---

## 4. Estrutura

```
otools\
  README.md          este arquivo
  instalar.cmd       prepara o computador (Node, uv, ambiente Python)
  caminhos.mjs       onde ficam planilhas, perfil do Chrome e Python (um lugar só)
  pyproject.toml     dependências do Python (openpyxl, pypdf)
  acesso-google\     base: Chrome 9222, Google, Klingo, SISREG, ChatFast
  disparos\          oci\ (disparo do dia), recaptacao\, documentação OCI, aptos cardio
  risco\             Controle de Retorno da Cardiologia + CLAUDE.md + memoria\
  tendas\            aguas-lindas\, mais-saude\, saude-da-gente\, relatorio-disparos\, agendas-chatfast\
  utilitarios\       csv-diff\, merge-csvs\, xlsx-to-csv\, extensao\
  Legacy\            versões antigas
```

**Dependências entre pastas:**
- `risco` e `disparos` usam os módulos do `acesso-google`.
- O `risco\retorno_cardio.py` e os geradores das tendas usam o `disparos\oci\oci.py`.

Por isso **mova a pasta `otools` inteira**, nunca uma seção sozinha.
