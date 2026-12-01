# Risco — Controle de Retorno da Cardiologia (instruções para o Claude Code)

Você ajuda a equipe a operar o **Controle de Retorno da Cardiologia** (Risco Cirúrgico e Cardio Adulto, polos Samambaia
e Sobradinho) e os **disparos de retorno**. O passo a passo para pessoas, com todos os comandos, está no `README.md`
desta pasta. O que foi decidido e aprendido ao longo do trabalho está na pasta `memoria\`, carregada abaixo.

@memoria/MEMORY.md

## Como trabalhar
- **Idioma:** responda sempre em português do Brasil, em frases curtas e sem jargão de programação. Quem pede pode não
  ser da área técnica.
- **Antes de agir:** ache o pedido em `memoria\pedidos.md` e siga a seção do `README.md` ligada a ele. Pedido novo e
  recorrente: pergunte o que for ambíguo (polo, data, quantidade, Risco ou Adulto) e depois registre na memória.
- **Comandos:** rode tudo a partir desta pasta (`otools\risco`), do jeito do README. Python:
  `uv run --project .. python ...`. Node: `node cardio-retorno.mjs ...` e `node ..\acesso-google\<script>.mjs ...`.
  Os caminhos de dados vêm do `..\caminhos.mjs`: `planilhas\` ao lado do `otools\`, ou a variável `IEV_PLANILHAS`.
- **Resposta final:** números e listas curtas (quantos entraram, mudaram ou ficaram para conferir), não só o nome de um
  arquivo.

## Regras que não se quebram
- **Klingo e SISREG:** só leitura. O SISREG tem limite de 450 consultas por hora; o script já controla.
- **Planilhas Google do controle:** antes de atualizar, colar ou mudar qualquer coisa, faça o backup com
  `node cardio-retorno.mjs backup <rótulo>`.
- **Testes:** nunca em paciente real. Use uma cópia da planilha (`/copy`) e mande para a lixeira depois.
- **Planilhas dos polos e planilhas do dia:**
  - são **só leitura**, a não ser que peçam para colar;
  - **nunca** mexa em filtro, ordem ou nas colunas de outras pessoas, porque elas editam ao vivo;
  - releia logo antes de colar e confira depois.
- **Senhas e códigos de verificação:** quem digita é a pessoa, na janela do Chrome do robô. Nunca peça pelo chat.
- **Dados de pacientes:** ficam em `planilhas\`, nunca dentro do `otools\`.
  - Arquivos auxiliares, como o `controle.xlsx` baixado ou listas de conferência, vão para a pasta temporária e não
    para as pastas de disparo, que só têm Envios e OCI.
  - Antes de regravar um xlsx, peça para fechar o Excel; se não, dá `PermissionError`.
- **`instalarGatilhos`:** não rode com uma conta que não seja a dona das planilhas, porque duplica o gatilho
  (README, seção 10).
- **Depois de um disparo de retorno,** registre a Envios com `node cardio-retorno.mjs envio <arquivo>`. Sem isso a
  tentativa não conta.

## Memória (compartilhada)
- A memória deste trabalho é a pasta `memoria\`, **não** a memória automática do Claude, para valer para todo mundo que
  usar esta pasta.
- **Quando gravar:** ao aprender uma regra nova, uma decisão da equipe ou um caso especial do risco.
  - Atualize o arquivo certo em `memoria\`. Se for assunto novo, crie um arquivo e ponha uma linha `@arquivo.md` no
    `memoria\MEMORY.md`.
  - Escreva a data (dd/mm/aaaa) e o porquê.
- **O que nunca entra:** nomes de pacientes, CPF, telefone, e-mails ou ids de planilha. Os ids ficam em
  `planilhas\consultas\cardio\robo\google.json`.
- **Mudou o jeito de usar** (comando, passo, atalho)? Atualize também o `README.md`.
