---
name: rotina-atualizar
description: Como rodar a atualização do controle (backup, atualizar/agendas, CONFERIR, coesão) e as lições das rodadas reais
type: project
---

**Ordem:**
1. Backup: `node cardio-retorno.mjs backup antes-atualizar`. Antes de 01/12/2026 eram 5 `sheets.mjs baixar` à mão.
2. `node cardio-retorno.mjs atualizar`, que usa Klingo + planilhas do dia + Envios.
3. Ler o resumo e a CONFERIR local.
4. Opcional: `node coesao-cardio.mjs <data>`, só leitura.

**Quando usar o `agendas`:** é rápido e não usa o Klingo.
- Quando só mudaram planilhas do dia ou Envios.
- Quando o Klingo do robô está deslogado. Ele já amanheceu deslogado algumas vezes; quem usa entra à mão na janela do
  robô, porque nem sempre há login salvo.

**Antes de toda atualização:**
- Cadastre as Envios dos disparos novos (`envio`).
- Procure uma planilha do dia nova na pasta Retorno de cada polo. O robô acha sozinho as que estão lá; as que estão
  fora, cadastre com `dia <link>`.

**Lições:**
- **12/11:** o `agendas` recolava a conferência antiga do Klingo e desfez 2 marcações que o polo tinha feito de manhã.
  Corrigido: o Klingo só é aplicado quando a conferência é mais nova que VERIFICADO EM e que MARCADO PELO POLO EM. As
  marcações foram restauradas pelo HISTÓRICO.
- **17/11, teste de coesão:**
  - Nomes com DE/DA/DOS não casavam.
  - **Filtro deixado pelo polo numa aba esconde linhas da leitura gviz.** Num caso o polo inteiro via 3 linhas de 388.
    O robô agora compara com o CSV da aba. Avise o polo; **não tire o filtro**.
  - Paciente de JÁ REALIZOU agendado de novo não era reconferido.
  - Colagem com o Chrome recém-aberto falhava.
- **"não consegui selecionar A1 da ROBÔ/PAINEL"** numa planilha: o robô reabre e tenta de novo. Se ainda falhar, rode
  `agendas` (ou o próximo `envio`), que cola de novo nas 4.
- **CONFERIR aberta no Excel** = não grava. Peça para fechar e rode `agendas`.
- **Chrome do robô:** pode ficar coberto por outras janelas (abre com `--disable-backgrounding-occluded-windows`), mas
  **minimizado não**. O editor do Apps Script não desenha e a planilha não mostra a ROBÔ reexibida.
- **Aba da planilha atrás da aba do Klingo** também conta como "oculta". O `sheets.mjs` já traz a aba para a frente
  (`paraFrente`) antes de colar.
- **01/12/2026:** a CONFERIR trouxe "Não consegui ler a planilha do dia… conexão com o Chrome fechada" e "Planilha do
  dia sem as abas… Arquivo não disponível off-line". As duas falhas foram passageiras. `agendas --sem-google` (não cola)
  leu as mesmas planilhas e deu os mesmos números (agendados, faltaram, tentativas). Números iguais = a colagem estava
  completa e não precisa colar de novo. Se mudarem, rode `agendas`.

**Resposta:** quantos pacientes em cada aba e o que mudou, os principais motivos da CONFERIR e qualquer planilha que não
recebeu a colagem.
- **Para saber o que mudou:** rode `backup depois-atualizar` e compare com o `antes-atualizar` do mesmo dia. Conte os
  CPFs (coluna H) por aba nas 4 planilhas dos polos e diga quantos mudaram de aba. Foi assim em 01/12/2026.

**Why:** cada rodada real ensinou algo que quebrava em silêncio.
**How to apply:** siga a ordem. Diante de um erro novo, registre aqui o sintoma e a saída.
