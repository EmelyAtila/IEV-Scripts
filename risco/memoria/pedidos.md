---
name: pedidos
description: Frases curtas que a equipe usa para o risco e o que fazer em cada uma (com a seção do README)
type: feedback
---

A equipe pede com frases curtas e espera o mesmo formato das outras vezes.

| Pedido (exemplos) | O que fazer | README |
|---|---|---|
| "atualize o controle", "atualize a planilha de cardiologia" | `backup antes-atualizar` → `atualizar` → resumo + principais motivos da CONFERIR. Procure também uma planilha do dia nova na pasta Retorno do polo | 2 |
| "atualize com os agendados", "atualize com as 2ªs tentativas" | Cadastre as Envios novas (`envio`) e as planilhas do dia novas (`dia`, se não estiverem na pasta Retorno), depois `atualizar` (ou `agendas`, se o Klingo estiver deslogado) | 2, 4 |
| "prepare N de Samambaia risco para dd/mm, horário a definir" | Disparo de retorno: `agendas` → baixar a planilha do polo → `retorno_cardio.py` com `--vagas` = vagas livres da planilha do dia do polo | 3 |
| "faça uma lista de disparos de aptos para dd/mm" (sem número) | Todos da APTOS (mostre quantos são e quantos estão na 3ª tentativa). Ela pode escolher um número depois | 3 |
| "mais N para completar o dia dd/mm" | Complementar: `--excluir` **todas** as Envios anteriores do dia, `--sufixo COMPLEMENTO` (ou `-2`, `-3`…), OCI própria | 3 |
| "me dê a OCI desses disparos" | `retorno_cardio.py --da-envios <Envios> … --sufixo … --vagas …` | 3 |
| "passe para o dia" | Colar as linhas da COMUNICADO no **fim** da aba COMUNICADOS da planilha do dia do polo (com backup) | 3, passo 8 |
| "lista com 80 pacientes de risco de eletrocardiograma, mais antigos, priorize Samambaia e complete com Sobradinho" (01/12/2026) | Aba NÃO APTOS das planilhas de Risco (backup do dia), só ECG = NÃO, com telefone, ordem de 1ª consulta; 1º o polo pedido inteiro, depois o outro até N. ECG "NÃO PEDIDO"/"?" e APTO\* (APTOS, ECG no dia do retorno) ficam fora — diga quantos são. Saída em `planilhas\consultas\cardio\LISTA ECG RISCO…xlsx`. Não é tentativa: sem `envio` | planilhas-do-polo |
| "coloque no agendados", "fiz o disparo" | `node cardio-retorno.mjs envio <Envios>` | 3, passo 7 |
| "revise as confirmações de hoje" | Só leitura nas planilhas do dia do polo; responder com a lista no chat | 4 |
| "roda o robô para a consulta do dia X" | `consultas X --ensaio`, mostrar, depois sem `--ensaio` | 6 |
| "esse paciente não está agendado" (com print) | Achar a linha pelo CPF, ver o HISTÓRICO e corrigir com backup | casos-especiais |
| "o paciente faleceu" (print do ChatFast) | DESFECHO de óbito | casos-especiais |
| "reavalie os pacientes que já realizaram, corrigindo os erros" | `backup` → CPFs da JÁ REALIZOU (robô + abas) → `paciente <cpfs>` → comparar antes × depois → ler as condutas dos retornos sem conclusão → corrigir a regra → ensaio → `paciente` dos que mudam → `agendas` | visao-geral, 8 |
| "paciente de risco está em cardio adulto, corrija e diga por quê" (nome + CPF) | `paciente <cpf>` → texto e pedidos do Klingo → corrigir a regra se for o caso → `paciente <cpf>` + `agendas --so "<polo>"` | casos-especiais, 8 |

**Confirme antes de gerar:**
- **Polo.** Já trocaram Sobradinho por Samambaia num pedido ("se atente à 2ª tentativa").
- **Data.**
- **Quantidade.**
- **Programa:** Risco ou Adulto.

**Why:** pedidos repetidos com frases curtas desde 10/11/2026. Errar o polo ou o formato custa um disparo.
**How to apply:** ache a linha aqui, abra a seção do README e o arquivo de memória ligado. Pedido novo e recorrente:
acrescente uma linha.
