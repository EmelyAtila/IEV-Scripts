# Acesso ao Google, Klingo, SISREG e ChatFast (pelo Chrome)

Esta pasta é a **base** de tudo que acessa sistemas web: Google Planilhas e Drive, Klingo, SISREG e ChatFast.

- Os scripts usam um **Chrome separado**, aberto com a "porta de depuração" 9222 e um perfil próprio
  (`%USERPROFILE%\chrome-cdp`).
- **Você** faz os logins nessa janela; os scripts só usam a sessão aberta.
- Senhas e códigos de verificação quem digita é sempre você, nunca um script ou o chat.
- **No Klingo e no SISREG tudo é só leitura.** No Google, só escrevem os comandos marcados com **ESCREVE**.

> Por que não a extensão Claude in Chrome: nas máquinas do trabalho ela responde "This site is blocked by your site
> permissions". O Chrome com porta de depuração funciona sempre.

Rode os comandos **dentro desta pasta** (`otools\acesso-google`). Para abrir o terminal nela: abra a pasta no Explorador,
clique na barra de endereço, digite `powershell` e Enter.

---

## 1. Abrir o Chrome do robô e fazer os logins

1. Dois cliques em **`abrir-chrome.cmd`**. Pelo terminal: `node cdp.mjs chrome klingo sisreg`.
2. Na janela que abrir, entre:
   - na **conta Google**, só na 1ª vez: o perfil guarda o login. Abra https://docs.google.com e entre com a conta que
     tem acesso às planilhas;
   - no **Klingo** (iev.klingo.app);
   - no **SISREG**, com o **seu** operador, se for usar o SISREG.
3. Confira os logins:
   ```
   node klingo.mjs status
   node sisreg.mjs status
   ```
   Os dois devem responder `"logado": true`.
4. **Opcional** (para o robô entrar sozinho no Klingo quando a sessão cair): dois cliques em `salvar-login-klingo.cmd`.
   - Ele pede usuário e senha e guarda criptografado pelo Windows em `%LOCALAPPDATA%\iev-navegador\klingo-login.xml`.
   - Só o seu usuário do Windows, neste computador, consegue ler esse arquivo. Para apagar, apague o arquivo.

**Cuidados com a janela do robô:**
- **Pode ficar atrás de outras janelas, mas não minimizada.** Minimizada, o Google não desenha os menus e as
  colagens falham.
- **Não clique nas planilhas** enquanto um script cola dados nelas.
- Para ver uma planilha, abra pela janela normal do seu Chrome.

---

## 2. Acesso ao Google (o que pedir e como funciona)

**Acesso:** os scripts **não** usam senha nem chave de API do Google. Eles usam a conta logada na janela do robô. Ou
seja: **o que essa conta abre, o script abre**. Peça acesso à planilha ou à pasta para essa conta.

| Para | Precisa |
|---|---|
| Baixar ou ler uma planilha | Ver ou editar a planilha |
| Colar numa planilha (ESCREVE) | Editar a planilha (e a aba, se ela for protegida) |
| Controle da Cardiologia | Ver o [README do Risco](../risco/README.md), seção 1: edição nas 4 planilhas dos polos, convite para a Geral, ADMIN na aba ACESSOS |
| Trocar o código do Apps Script | Ser editora do projeto do Apps Script |

**Comandos (`sheets.mjs`):**

| O que | Comando |
|---|---|
| Baixar a planilha inteira em xlsx | `node sheets.mjs baixar <link ou id> <pasta> [nome.xlsx]` |
| Ler uma aba em CSV | `node sheets.mjs csv <link com #gid=…> [saida.csv]`. Traz só as linhas **visíveis**: com filtro ligado, as escondidas não vêm |
| Colar uma coluna (**ESCREVE**) | `node sheets.mjs colar <link ou id> D2 coluna.txt --confirmar` |
| Trocar o código do Apps Script (**ESCREVE**) | `node sheets.mjs script <link ou id> <arquivo.gs> [--projeto <id do projeto>]`. Confere reabrindo o editor |
| Rodar uma função do Apps Script | `node sheets.mjs executar <id do projeto> <função>`. Passa pelas telas de autorização do Google |

**Regras para planilhas compartilhadas**, que outras pessoas editam ao vivo:
- Mexa **só na coluna pedida**. Nunca em filtro, ordem ou outras colunas.
- Releia logo antes de colar e confira depois.
- Com filtro ligado, o colar **pula as linhas escondidas**. Não tire o filtro de ninguém: avise e entregue os dados à
  parte.

---

## 3. Klingo

| O que | Comando |
|---|---|
| Está logado? | `node klingo.mjs status` |
| Telefones por CPF | `node klingo.mjs cpf lista.xlsx` ou `node klingo.mjs cpf 12345678900 98765432100` |
| Paciente pelo nome | `node klingo.mjs nome "MARIA DA SILVA"` (se não achar, tire o último sobrenome) |
| Pôr a coluna CPF numa planilha só com nomes | `node klingo.mjs cpf-nome planilha.xls` (só mostra) · `... --gravar` (grava) |
| Cadastro completo | `node klingo.mjs paciente <id_pessoa>` |
| Marcações de um dia ou período (traz CPF e nascimento) | `node klingo.mjs agenda 21/08/2026 [30/08/2026] [--proc TELEMEDICINA] [--saida agenda.xlsx]` |
| Anotações do prontuário | `node klingo.mjs anotacoes <id_paciente> [id_atendimento]` |
| Prontuário resumido | `node klingo.mjs prontuario <cpf>` |
| Quem atendeu as ligações (TELEMEDICINA-OCI) | `node klingo.mjs ligacoes 21/08/2026 [06/11/2026] [--saida arquivo.xlsx] [--todos]` |
| Texto de muitas consultas de uma vez | `node anotacoes-lote.mjs <pedido.json> <saida.json>` (retoma de onde parou) |

**`cpf-nome`:** busca cada nome da coluna Paciente no Klingo.
- Nome com um só CPF: usa esse CPF.
- Homônimo ou nome não achado: procura o paciente na agenda do dia da coluna "Data…", aceitando grafia parecida.
- O que sobrar vai escrito na célula: `VERIFICAR (2 homônimos)`, `NÃO ENCONTRADO` ou `SEM CPF NO KLINGO`.
- `--gravar` põe a coluna CPF logo depois do nome: no próprio `.xls` do Klingo (com backup em `backup\`) ou num novo
  `<nome> com CPF.xlsx`.

**Ligações atendidas:** "atendeu" = anotação com "atendeu" ou "atendido", sem "não atendeu". Status `concluido` sem
anotação = ligação ainda não registrada.

---

## 4. SISREG

| O que | Comando |
|---|---|
| Está logado? | `node sisreg.mjs status` |
| Telefones por CPF | `node sisreg.mjs cpf lista.xlsx [--esperar]` |

- **Limite:** acima de ~500 consultas por hora por operador, o SISREG bloqueia e pede verificação humana.
  - O script espera 8 segundos entre consultas e **não passa de 450 por hora**, somando todas as execuções. O contador
    fica em `%LOCALAPPDATA%\iev-navegador\sisreg-consultas.json`.
  - Para listas grandes, use `--esperar`. Se o aviso aparecer, o script para: resolva na aba e espere cerca de 1 hora.
- **"Erro inesperado recuperando dados do banco local"** é um erro passageiro do próprio SISREG. Nada é gravado
  errado. Espere, faça uma busca à mão e rode o mesmo comando.

---

## 5. Telefones de uma lista (Klingo + SISREG)

```
node telefones.mjs lista.xlsx [--saida saida.xlsx] [--coluna CPF] [--aba NOME] [--so-klingo | --sisreg-faltantes] [--esperar]
```

- **Ordem:** o Klingo é o principal; o SISREG entra como 2º, 3º número… Celular vem antes de fixo.
- **Celular antigo** de 8 dígitos ganha o 9 e fica anotado em OBS para conferir.
- **Saídas:**
  - `<saida>.xlsx`: TELEFONE (1º celular), OUTROS TELEFONES, origem e OBS;
  - `<saida>.txt`: só os números, na ordem da lista, para colar na coluna TELEFONE de uma planilha;
  - `.jsonl`: o que já foi consultado. Rodar de novo continua de onde parou.
- **Entradas aceitas:**
  - `.xlsx`;
  - `.xls` exportado do Klingo;
  - `.csv` / `.tsv`;
  - `.txt` (um CPF por linha);
  - `.json`.

  A coluna de CPF é achada pelo cabeçalho "CPF" (ou `--coluna`). O CPF salvo como número no Excel, sem os zeros da
  frente, é corrigido.

---

## 6. ChatFast

| O que | Comando |
|---|---|
| Está logado? | `node chatfast.mjs status` |
| Contato pelo nome / telefone | `node chatfast.mjs contato "NOME"` · `node chatfast.mjs telefone 61999999999` |
| Mensagens de um contato | `node chatfast.mjs mensagens <id do contato>` |

- **Token:** é lido da própria aba do ChatFast aberta na janela do robô. Fica só na memória; nunca é impresso nem
  gravado.
- **Só leitura.** A exclusão de etiquetas pede um código por e-mail, que é sempre a pessoa quem digita.

---

## 7. Ferramentas para descobrir coisas novas

| O que | Comando |
|---|---|
| Abas abertas / abrir uma aba | `node cdp.mjs abas` · `node cdp.mjs abrir klingo` |
| Rodar JavaScript numa aba / print | `node cdp.mjs eval klingo -e "return document.title"` · `node cdp.mjs print klingo tela.png` |
| Descobrir a API de uma tela | `node cdp.mjs rede klingo 20 rede.json` (use a tela enquanto ele escuta) |

**Faltou um endpoint?** Descubra com `cdp.mjs rede` e acrescente no `klingo.mjs` (e neste README), não num script
solto.

**Detalhes técnicos que custaram para descobrir:**
- **Klingo:** usa o axios do próprio app (`api.klingo.app/api`, já autenticado).
  - Telefones ficam em `cadastro.telefone_cadastros[].telefone`. O `endereco.st_numero` é o número da casa.
  - Endpoints: `GET aql/pacientes.index?search=`, `POST /aql?a=pacientes.show`, `/aql?a=agendas.index`,
    `/aql?a=pep.load` (`marcacoes.index`).
- **SISREG:**
  - Telefones: `POST /cgi-bin/cadweb50?url=/cgi-bin/marcar` com `nu_cns=<CPF>` e `etapa=DETALHAR`.
  - Solicitações: `gerenciador_solicitacao?etapa=LISTAR_SOLICITACOES&cns_paciente=<CNS>` e
    `?etapa=VISUALIZAR_FICHA&co_seq_solicitacao=<código>`.
- **Download de Sheets:** só funciona com `Browser.setDownloadBehavior` (o fetch dá CORS). O script devolve os
  downloads ao normal depois.

---

## 8. Problemas comuns

| Mensagem | O que fazer |
|---|---|
| `o Chrome de depuração está fechado` | `abrir-chrome.cmd` |
| `a porta 9222 não respondeu` | Feche as janelas do Chrome do perfil chrome-cdp e abra pelo `abrir-chrome.cmd` |
| `nenhuma aba com "iev.klingo.app"` | `node cdp.mjs abrir klingo` (o mesmo para `sisreg`) |
| `Klingo não está logado` / `sessão expirou` | Entre de novo na aba do Klingo e rode o mesmo comando |
| `SISREG não está logado` / `a sessão do SISREG caiu` | Entre de novo na aba do SISREG e rode o mesmo comando |
| `o SISREG pediu verificação humana` | Resolva na aba e espere cerca de 1 hora |
| `download não terminou … a conta Google do Chrome tem acesso?` | A conta logada na janela do robô não abre essa planilha: peça acesso |
| `Python do otools não encontrado` | Rode `..\instalar.cmd` |
| `PermissionError` ao gravar xlsx | A planilha está aberta no Excel: feche |

---

## 9. Arquivos

| Arquivo | O que é |
|---|---|
| `cdp.mjs` | Conexão com o Chrome (abas, rodar JS, print, escutar a rede). Base de todos os outros |
| `klingo.mjs` | Klingo |
| `sisreg.mjs` | SISREG |
| `sheets.mjs` | Google Planilhas e Drive |
| `chatfast.mjs` | ChatFast |
| `telefones.mjs` | Junta Klingo + SISREG para uma lista |
| `anotacoes-lote.mjs` | Texto de muitas consultas do Klingo |
| `tabela.mjs` + `planilha.py` | Leitura de listas e gravação de xlsx, com o Python do `otools\.venv`; normalização de telefone |
| `abrir-chrome.cmd`, `salvar-login-klingo.cmd` | Atalhos |

Os caminhos (perfil do Chrome, pasta de planilhas, Python) vêm do `..\caminhos.mjs`.
