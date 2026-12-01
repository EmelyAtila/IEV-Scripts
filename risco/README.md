# Risco — Controle de Retorno da Cardiologia

Acompanha os pacientes de cardiologia (**Risco Cirúrgico** e **Cardio Adulto**) de Samambaia e Sobradinho desde a
1ª consulta até o retorno. Hoje são cerca de 1.700 pacientes.

- Um **robô** lê o prontuário de cada paciente no Klingo, incluindo os exames, os anexos e o que o médico escreveu.
  Depois ele cola o resultado nas planilhas Google.
- São **5 planilhas Google**: uma **Geral**, que só junta e é só leitura, e uma para cada polo e programa:
  - Samambaia Risco;
  - Samambaia Adulto;
  - Sobradinho Risco;
  - Sobradinho Adulto.
- Cada polo trabalha na sua planilha. As abas são estas:

| Aba | Quem está nela |
|---|---|
| NÃO APTOS | Falta algum exame. Ordem pela 1ª consulta, mais antigos no topo |
| APTOS | Exames completos, falta marcar o retorno. Mesma ordem |
| AGENDADOS | Tem data de retorno: confirmou, o polo agendou ou recebeu o disparo e a data ainda não chegou |
| A TRATAR | O polo precisa decidir: 3 tentativas sem agendar, já fez a cirurgia, cancelou, óbito… |
| JÁ REALIZOU | Retorno feito ou OCI encerrada |

> **Dados de pacientes:** a pasta `planilhas\consultas\cardio\robo\` tem CPF, telefone e prontuário resumido. Ela
> **não** vai junto com o otools. Quem assumir recebe essa pasta pelo OneDrive da empresa. Nunca mande essa pasta por
> WhatsApp ou e-mail.

---

## Comandos: onde rodar

Todos os comandos desta página rodam **dentro da pasta `otools\risco`**. Para abrir o terminal nela:

1. Abra a pasta no Explorador de Arquivos.
2. Clique na barra de endereço.
3. Digite `powershell` e aperte Enter.

Os arquivos `.cmd` abrem com dois cliques.

| Atalho | O que faz |
|---|---|
| `backup-cardio.cmd` | Baixa as 5 planilhas Google em xlsx (backup) |
| `atualizar-cardio.cmd` | Atualização completa: Klingo + planilhas do dia + Envios → cola nas 4 planilhas dos polos |
| `atualizar-agendas.cmd` | Atualização rápida, sem Klingo: só as planilhas do dia e as Envios |
| `consultas-cardio.cmd` | Põe no controle quem foi à 1ª consulta num dia (pergunta a data) |

---

## 1. Antes da primeira vez (uma vez só)

1. **Instalar:** dois cliques em `otools\instalar.cmd` (ver o [README do otools](../README.md)).
2. **Pasta de dados do robô:**
   - Confirme que existe `planilhas\consultas\cardio\robo\google.json`, com os ids das 5 planilhas, das pastas e das
     Envios.
   - O padrão é a pasta `planilhas` ficar ao lado da `otools`. Se a sua estiver em outro lugar, rode uma vez
     `setx IEV_PLANILHAS "D:\caminho\da\pasta\planilhas"` e abra o terminal de novo.
3. **Acessos que você precisa pedir:**
   - **Klingo:** um usuário que abra o prontuário das unidades de Samambaia e Sobradinho.
   - **Conta Google**, com:
     - edição nas 4 planilhas dos polos, que ficam no Drive da empresa, pasta `<Polo>\Cardiologia\Retorno`;
     - convite por e-mail para a **Geral**, que fica numa pasta privada;
     - **ADMIN na aba ACESSOS da Geral.** Um administrador põe o seu e-mail com ADMIN marcado e clica em **✔ APLICAR**.
       Sem isso o robô não consegue colar na aba ROBÔ, que é protegida.
     - acesso aos **projetos do Apps Script** das 5 planilhas, só para instalar código novo (seção 7).
4. **Chrome do robô:**
   1. Dois cliques em `..\acesso-google\abrir-chrome.cmd`.
   2. Nessa janela, entre no Klingo e na sua conta Google. O perfil guarda o login do Google.
   3. Opcional: rode `..\acesso-google\salvar-login-klingo.cmd`, para o robô entrar sozinho no Klingo quando a sessão
      cair. O login fica criptografado pelo Windows e só o seu usuário consegue ler.
   4. Mais detalhes no [README do acesso-google](../acesso-google/README.md).
5. **Teste:**
   ```
   node ..\acesso-google\klingo.mjs status
   node cardio-retorno.mjs ajuda
   ```
   O primeiro deve responder `"logado": true`.

---

## 2. Rotina (todo dia, ou quando pedirem "atualize o controle")

1. Abra o Chrome do robô (`..\acesso-google\abrir-chrome.cmd`) e confira se o Klingo está logado.
2. **Backup:** dois cliques em `backup-cardio.cmd` e Enter.
   ```
   node cardio-retorno.mjs backup antes-atualizar
   ```
   As 5 planilhas vão para `robo\backup\<dd-mm>\antes-atualizar\`: `geral.xlsx`, `samambaia-risco.xlsx` etc.
3. **Atualizar:** dois cliques em `atualizar-cardio.cmd`.
   ```
   node cardio-retorno.mjs atualizar
   ```
   - O robô confere de novo no Klingo todo mundo que não está em JÁ REALIZOU, pega os pacientes novos da agenda e relê
     as planilhas do dia e as Envios.
   - Depois ele cola nas 4 planilhas dos polos. A Geral se atualiza sozinha.
   - Demora alguns minutos. **Não minimize a janela do Chrome do robô e não clique nas planilhas enquanto ele cola.**
4. **CONFERIR:** abra `planilhas\consultas\cardio\CONFERIR - Controle Cardiologia.xlsx`.
   - São os casos que o robô não sabe decidir, agrupados por motivo.
   - A coluna NOTA continua de uma rodada para a outra.
   - **Feche o arquivo antes da próxima rodada**, senão ele não grava.
5. **Opcional, depois de um dia de consulta ou de retorno.** É só leitura:
   ```
   node coesao-cardio.mjs 01/12/2026
   ```
   Mostra a Geral × a soma dos 4 polos, os CPFs repetidos e cada consulta do Klingo naquele dia × a aba onde o
   paciente está. Cada ⚠ é uma incoerência.

**Klingo deslogado, ou só mudou planilha do dia ou Envios?** Use `atualizar-agendas.cmd`
(`node cardio-retorno.mjs agendas`). É rápido e não usa o Klingo.

Opções úteis:

| Opção | O que faz |
|---|---|
| `--so "samambaia risco"` | Cola só numa planilha |
| `--sem-google` | Não cola nada |
| `--detalhe` | Mostra o cruzamento paciente a paciente |
| `agendas --hoje 19/11/2026 --sem-google` | Simula outra data e não cola |

---

## 3. Disparo de retorno

Pedido típico: "prepare 45 de Samambaia risco para 01/12, horário a definir".

O retorno é disparado **sem horário**: a mensagem diz "HORÁRIO A DEFINIR" e o polo marca o horário quando o paciente
confirma.

1. **Atualize as agendas** (`atualizar-agendas.cmd`) para a APTOS estar em dia.
2. **Baixe a planilha do polo.** Pode colar o link da planilha no lugar do id; o id também está no `google.json`, em
   `polos`.
   ```
   node ..\acesso-google\sheets.mjs baixar <link da planilha Samambaia - Risco Cirúrgico> $env:TEMP controle.xlsx
   ```
3. **Vagas:** se o polo já abriu a planilha do dia, abra a aba CONFIRMADOS e conte as vagas livres por horário. Exemplo:
   `13:00=1,13:30=3,14:00=2`. Sem planilha do dia, use a grade padrão do Risco: 15 horários de 07:30 a 15:30, 2 vagas
   em cada.
4. **Gere a Envios e a OCI:**
   ```
   uv run --project .. python retorno_cardio.py $env:TEMP\controle.xlsx Samambaia 01/12/2026 45 ..\..\planilhas\disparos\01-12 ..\..\planilhas\consultas\cardio\robo\envios\<uma Envios de retorno anterior>.xlsx --vagas "13:00=1,13:30=3"
   ```
   - **Entra:** os 45 primeiros da APTOS que têm telefone. A APTOS já vem com os mais antigos primeiro.
   - **Tentativas:** quem já foi chamado antes (2ª ou 3ª tentativa) vai **na frente**, em bloco próprio na COMUNICADO
     e com nota nas Notas Internas.
   - **Telefone:** o celular vira o principal. Se o histórico diz "NÚMERO DE OUTRA PESSOA", esse número sai e o
     próximo celular vira o principal. Paciente só com fixo ganha a nota "SÓ TEM TELEFONE FIXO — LIGAR".
   - **Saída:** `01-12-2026-RETORNO-CARDIOLOGIA-RISCO-CIRURGICO-SAMAMBAIA-Envios.xlsx` e
     `OCI-RETORNO RISCO CIRÚRGICO SAMAMBAIA 01_12_2026.xlsx`.
   - O script nunca sobrescreve uma Envios ou OCI que já existe.
5. **Confira** o número de pacientes, os telefones e se nenhum deles já está em AGENDADOS ou na planilha do dia.
6. **Dispare** pelo ChatFast, importando a Envios.
7. **Depois do disparo, registre a tentativa.** Sem este passo a tentativa não conta.
   ```
   node cardio-retorno.mjs envio ..\..\planilhas\disparos\01-12\01-12-2026-RETORNO-CARDIOLOGIA-RISCO-CIRURGICO-SAMAMBAIA-Envios.xlsx
   ```
   - Cada paciente ganha +1 tentativa e vai para AGENDADOS como "DISPARO (HORÁRIO A DEFINIR) · aguardando confirmação".
   - O robô guarda uma cópia da Envios em `robo\envios`, porque as pastas de disparo são limpas depois.
8. **Passe para a planilha do dia do polo:**
   1. Faça o backup.
   2. Copie as linhas da COMUNICADO da OCI gerada para o **fim** da aba COMUNICADOS da planilha do dia do polo. Não
      apague nada do que o polo já escreveu.
   3. Deixe MSG WPP = SIM.
   4. Os títulos de bloco começam com "HORÁRIO", e o robô não lê essas linhas como paciente.

### Mais pacientes para o mesmo dia (complementar)

Pedido típico: "mais 20 de Samambaia risco para completar o dia 01/12".

1. Baixe a planilha do polo de novo (passo 2), para a APTOS vir atualizada.
2. Rode a geração com `--excluir` para cada Envios anterior desse dia, `--sufixo COMPLEMENTO` e `--vagas` com as vagas
   livres da CONFIRMADOS da planilha do polo:
   ```
   uv run --project .. python retorno_cardio.py $env:TEMP\controle.xlsx Samambaia 01/12/2026 20 ..\..\planilhas\disparos\01-12 <modelo> --excluir <Envios anterior> --sufixo COMPLEMENTO --vagas "14:00=2,14:30=3"
   ```
   Isso gera uma **OCI própria do complemento**. É o formato que o polo prefere: não acrescente blocos na OCI do dia.
3. Para fazer só a OCI de uma Envios que já existe:
   ```
   uv run --project .. python retorno_cardio.py --da-envios <Envios.xlsx> Samambaia 01/12/2026 <pasta> --sufixo COMPLEMENTO-2 --vagas "…"
   ```
4. Depois do disparo: `node cardio-retorno.mjs envio <Envios do complemento>`.

---

## 4. Planilha do dia do polo

- **Onde fica:** o polo cria a planilha do retorno (ex.: "OCI RETORNO CARDIO RISCO CIR. SAMAMBAIA - 01/12") na pasta
  `<Polo>\Cardiologia\Retorno` do Drive da empresa. **O robô acha sozinho** as planilhas dessa pasta.
- **Como o robô lê:**
  - CONFIRMADOS = horário de quem confirmou;
  - COMUNICADOS = quem foi chamado e o resultado ("JÁ FEZ A CIRURGIA", "CANCELADA", "CONFIRMADO DIA 07/12"…).
- **Planilha em outro lugar:** cadastre com `node cardio-retorno.mjs dia <link>`. Para uma pasta inteira, use
  `node cardio-retorno.mjs pasta <link>`.
- **A cada atualização,** veja se o polo abriu planilha nova, por exemplo para um dia remarcado.
- **"OCI-LAB E ECG RISCO CIRÚRGICO …"** são planilhas de **exames**, não de retorno. **Não cadastre** com `dia`.
- **Revisar as confirmações** a pedido é **só leitura**. Responda com a lista, sem mexer na planilha do polo. Pontos a
  conferir:
  - confirmado sem vaga, ou vaga sem confirmação;
  - horário que mudou;
  - paciente repetido entre dias;
  - paciente que já fez o retorno.

---

## 5. Depois do dia do retorno

Rode a rotina (seção 2) a partir de **2 dias depois** da data. O robô confere no Klingo:

| Situação | O que acontece |
|---|---|
| Veio | Vai para **JÁ REALIZOU** |
| Confirmou e não veio | **FALTOU dd/mm**, +1 tentativa, volta para APTOS |
| Recebeu o disparo, não confirmou e não veio | Volta para APTOS **sem** FALTOU (o disparo já contou como tentativa) |
| 3 ou mais tentativas e não está agendado | Vai para **A TRATAR**. O polo encerra a OCI (▾ MOVER P/ → ✔ ENCERRAR OCI) ou devolve para APTOS |

---

## 6. 1ª consulta (só quando pedirem)

Pedido típico: "roda o robô para a consulta do dia 13/11". Use `consultas-cardio.cmd`, que pergunta a data. Por linha
de comando:

```
node cardio-retorno.mjs consultas 13/11/2026 --ensaio
node cardio-retorno.mjs consultas 13/11/2026
```

1. **Primeiro com `--ensaio`:** só mostra quem veio, quem faltou e quem não foi achado.
2. **Depois sem `--ensaio`:** grava e cola.

O robô lê as planilhas de consulta do dia nas pastas `<Polo>\Cardiologia` e põe no controle quem teve a consulta
finalizada no Klingo. Desde 26/11/2026 o foco é o **retorno**: não revise as planilhas de 1ª consulta sem pedido.

---

## 7. Mudar o código das planilhas (Apps Script, raro)

O código fica em `apps-script\ControleCardio.gs` e é **o mesmo nas 5 planilhas**. Cada planilha tem uma cópia dele.

1. Rode `backup-cardio.cmd`.
2. Teste numa **cópia** e nunca em paciente real:
   - abra `https://docs.google.com/spreadsheets/d/<id>/copy`, de preferência com um filtro ligado numa aba, como o
     polo costuma deixar;
   - depois mande a cópia para a lixeira.
3. Instale nas 5. Os ids `script` de cada polo e `geralScript` estão no `google.json`.
   ```
   node ..\acesso-google\sheets.mjs script <id da planilha> apps-script\ControleCardio.gs --projeto <id do projeto>
   ```
4. Se mudou a formatação (constante FORMATO no `.gs`), escreva `CONFIGURAR CONTROLE CARDIO` na célula A1 do PAINEL de
   cada planilha e repita até aparecer "Abas prontas".
5. Funções avulsas, pelo editor:
   ```
   node ..\acesso-google\sheets.mjs executar <id do projeto> <função>
   ```
   | Função | Para quê |
   |---|---|
   | `diagnosticoGeral` | Diagnóstico da Geral |
   | `aplicarAcessosAgora` | Aplicar a aba ACESSOS |
   | `atualizarUltimaGeral` | Refazer a "Última atualização" da Geral |

   - **Erro de um gatilho:** abra o projeto em script.google.com, vá em Execuções e clique na linha "Falha".
   - **Não rode `instalarGatilhos` com outra conta:** ele cria um segundo gatilho `aoEditar`. Ver a seção 10.

---

## 8. Regras do robô

**Programa (Risco ou Adulto)**
- Vale o que o médico escreve no começo da HDA:
  - "#HDA: RISCO CIRÚRGICO…", "PRÉ-OP…" ou "PRE OP…" = **Risco**;
  - "#HDA: CARDIOLOGIA…" = **Adulto**.
- Sem isso, valem os exames pedidos: RX de tórax = Risco; Holter, ergométrico ou eco = Adulto.
- Pedidos dos dois tipos (RX **e** Holter/ergométrico/eco): decide o texto das consultas. "RISCO CIR" ou "PRE OP" /
  "PRÉ-OP" em qualquer parte do texto = **Risco**; senão, Adulto. O "PRE OP" no meio do texto conta desde 01/12/2026.
- Mudou a regra? O `atualizar` não reconfere quem está em JÁ REALIZOU. Para um paciente:
  `node cardio-retorno.mjs paciente <cpf>` (grava o resultado novo), depois `agendas --so "<polo>"`.

**Exames exigidos**

| Programa | Exames |
|---|---|
| Risco Cirúrgico | RX de tórax, ECG e LAB (hemograma) |
| Cardio Adulto | ECG, LAB, ECTT, HOLTER e ERGOMÉTRICO (sem RX) |

- **LAB:** PDF com HEMOGRAMA no texto. Vale **6 meses** a partir da data "Coletado em". Mais velho = VENCIDO.
- **HOLTER/ERGOMÉTRICO:** quase nunca estão no Klingo, e quem marca é o polo.
- **✅ APTO\*:** quando só falta o ECG, o paciente já é APTO ("FAZER ECG NO DIA"), porque o ECG é feito no dia do
  retorno.

**JÁ REALIZOU** quando uma destas acontece:
- um documento com a conclusão do risco ("Risco BAIXO…", "APTA…", "FORNEÇO RISCO CIRÚRGICO", "RISCO CARDIOVASCULAR
  LEVE/MODERADO") ou a conclusão na evolução ("RISCO CARDIOLÓGICO BAIXO PARA O PROCEDIMENTO PROPOSTO");
- um retorno finalizado **depois** dos exames completos, **se o médico não deixou de liberar** (ver abaixo);
- nenhum exame pedido e o médico anotou "CIRURGIA JÁ FEITA" ou "JÁ TEM RISCO".

**NÃO LIBERADO NO RETORNO** (desde 01/12/2026), que vai para **A TRATAR** e não para JÁ REALIZOU:
- O retorno não tem conclusão e o médico escreveu "NÃO LIBERADO", "NÃO FORNEÇO RISCO", "SOLICITO MAPA/ECO/HOLTER/…",
  "ENCAMINHO…", "AGUARDO…" ou "REFORÇO A NECESSIDADE…", ou pediu exame novo (pedido de ECG não conta).
- Vale só o texto do próprio retorno. Muitos médicos copiam a 1ª consulta no começo da evolução, então o robô usa o que
  vem depois da data do retorno ("09/11/26 PRE OP CATARATA RETORNA COM EXAMES…").
- O polo vê o exame ou o encaminhamento e decide: ↩ VOLTAR P/ APTOS (fez o exame e precisa de novo retorno) ou
  ✔ ENCERRAR OCI.
- "NÃO/ FORNEÇO" ou "NÃO / FORNEÇO" (com barra) também é "não forneço".

**Quem manda:**
- **O Klingo é a verdade:** o robô pode trocar a marcação do polo, e a mudança fica no HISTÓRICO.
- **O que o polo move pela lista ▾ MOVER P/ fica.** Só muda se o Klingo mostrar um retorno ou uma conclusão
  **depois** da decisão do polo, se vier um agendamento novo ou se o polo mover de novo.

**Tentativas e agendamentos:**
- **Tentativa:** cada disparo (registrado com `envio`), cada falta e cada marcação à mão na coluna TENTATIVAS.
- **Disparo:** quem recebeu disparo para uma data que ainda não chegou fica em AGENDADOS, mesmo sem confirmar.
- **"CONFIRMADO DIA 07/12"** na COMUNICADOS de outro dia vale como agendado em 07/12, sem falta no dia antigo.
- **"LIGAÇÃO RECUSADA" ou "CAIXA POSTAL"** é chamada recusada, não desistência.
- **"JA FEZ O RETORNO"** vai para A TRATAR, para conferir no Klingo.
- **Paciente de Sobradinho com retorno marcado em Samambaia** continua na planilha de Sobradinho, porque o polo é o
  da 1ª consulta.

---

## 9. Cuidados para não quebrar as planilhas

- **Backup antes** de atualizar, colar ou mudar qualquer coisa (`backup-cardio.cmd`).
- **Nunca teste em paciente real.** Use uma cópia (`/copy`) e mande para a lixeira depois.
- **Não mexa em filtro, ordem nem nas colunas do polo.** Outras pessoas editam ao vivo. Se uma aba estiver com filtro
  e o polo reclamar que "sumiram pacientes", avise o polo; não tire o filtro.
- **Mudança de validação ou de layout com filtro ligado** já esvaziou uma aba (17/11/2026). O código agora tira e põe
  o filtro sozinho, mas teste numa cópia **com filtro ligado**.
- **Janela do Chrome do robô:** pode ficar atrás de outras janelas, mas **não minimizada**.
- **Planilha CONFERIR aberta no Excel** = o robô não grava. Feche antes de rodar.

---

## 10. O que depende da conta dona das planilhas

- As 5 planilhas, os gatilhos `aoEditar` (que fazem os botões funcionarem para o polo) e os projetos do Apps Script
  pertencem à **conta dona (a conta do robô)**. Essa conta precisa continuar existindo e dona das planilhas.
- **Quem assumir com a própria conta Google** precisa de:
  - edição nas planilhas;
  - ADMIN na ACESSOS;
  - acesso aos projetos.

  **Não rode `instalarGatilhos`:** os gatilhos da conta dona continuam valendo, e rodar criaria um gatilho duplicado.
- **Transferir a posse** para outra conta exige instalar os gatilhos de novo, com `instalarGatilhos` na conta nova e
  apagando os da antiga. Combine com a dona antes.
- **Pessoa nova no polo:** um admin põe uma linha na ACESSOS da Geral (e-mail, nome, planilha, abas) e clica em
  ✔ APLICAR.

---

## 11. Problemas comuns

| Mensagem ou sintoma | O que fazer |
|---|---|
| `o Chrome de depuração está fechado` | `..\acesso-google\abrir-chrome.cmd` |
| `Klingo não está logado` | Entre no Klingo na janela do robô e rode de novo. Se for só a parte das agendas, use `atualizar-agendas.cmd` |
| `não consegui selecionar A1 da ROBÔ` / `da PAINEL` | Rode o mesmo comando de novo. O `agendas` cola de novo nas 4 |
| `download não terminou … a conta Google do Chrome tem acesso?` | A conta logada no Chrome do robô não abre a planilha: peça acesso |
| `CONFERIR … NÃO gravado (está aberta no Excel)` | Feche o arquivo e rode `atualizar-agendas.cmd` |
| Paciente com FALTOU errado | Na planilha, a entrada FALTOU fica na coluna DISPAROS da linha e não sai sozinha. Tire essa entrada (com backup) e rode `agendas` |
| Polo agendou a data errada pelo 📅 | Mova o paciente de volta para APTOS pela lista ▾ MOVER P/ (com backup) |
| Óbito avisado | No DESFECHO da linha: `OCI ENCERRADA dd/mm (ÓBITO EM dd/mm/aaaa — AVISADO POR …)`. O robô não tira o paciente de JÁ REALIZOU |
| `Python do otools não encontrado` | Rode `otools\instalar.cmd` |

---

## 12. Referência

**Arquivos desta pasta**

| Arquivo | O que é |
|---|---|
| `cardio-retorno.mjs` | O robô. Comandos: `ajuda`, `backup`, `atualizar`, `agendas`, `envio`, `dia`, `pasta`, `consultas`, `paciente`, `migrar` |
| `cardio-agendas.mjs` | Lê as planilhas do dia e as Envios (AGENDADOS, TENTATIVAS, A TRATAR). Só leitura |
| `coesao-cardio.mjs` | Teste de coesão planilhas × Klingo. Só leitura |
| `retorno_cardio.py` | Gera a Envios e a OCI do disparo de retorno. Usa o `..\disparos\oci\oci.py` |
| `apps-script\ControleCardio.gs` | Código das 5 planilhas Google |
| `apps-script\ControleCardioDrive.gs` | Projeto avulso para mexer nas pastas do Drive. Os ids estão com marcadores; a versão preenchida fica nos dados do robô |
| `excel\` | Primeira versão, em Excel (.xlsm com VBA). Não está em uso |
| `CLAUDE.md`, `memoria\` | Instruções e memória do Claude Code para este trabalho (ver abaixo) |

**Dados (`planilhas\consultas\cardio\robo\`)**

| Arquivo ou pasta | O que é |
|---|---|
| `google.json` | Ids das planilhas, dos projetos do Apps Script e das pastas; planilhas do dia (`dias`) e Envios (`envios`) cadastradas |
| `resultados.jsonl` | Última conferência de cada CPF |
| `pacientes.jsonl` | Cadastro do robô |
| `anexos.jsonl` | O que foi lido de cada PDF |
| `estado.json` | Última execução e planilha padrão |
| `envios\` | Cópia de cada Envios registrada |
| `backup\` | Backups |

`..\CONFERIR - Controle Cardiologia.xlsx` são os casos para olho humano.

**Paciente específico:**
- `node cardio-retorno.mjs paciente <cpf>` mostra o que o robô vê, com as evidências.
- `node ..\acesso-google\klingo.mjs prontuario <cpf>` mostra o prontuário resumido.

---

## Usando com o Claude Code

Abra o Claude Code **nesta pasta** (`otools\risco`).

- Ele lê o `CLAUDE.md` e a `memoria\` e já sabe este passo a passo. Pode pedir em português, do jeito de sempre: "atualize
  o controle", "prepare 30 de Samambaia risco para 08/12", "registre o disparo de hoje".
- O que ele aprender de novo sobre o risco vai para `memoria\`, que é compartilhada com quem usar esta pasta.
