/**
 * Controle de Retorno da Cardiologia — Apps Script das planilhas Google (Geral + 4 dos polos). Pedidos de 10, 11 e 12/11/2026.
 *
 * Instalação (na pasta otools\risco): node ..\acesso-google\sheets.mjs script <id> apps-script\ControleCardio.gs --projeto <id do projeto> e, 1 vez em cada planilha,
 * rodar instalarGatilhos() no editor (pede autorização da conta dona): cria o gatilho instalável aoEditar, que roda como a
 * conta dona — os botões funcionam mesmo para quem só pode editar uma aba (tabela ACESSOS na Geral, 13/11/2026).
 * Montagem: escrever o comando na célula A1 do PAINEL:
 *   CONFIGURAR ACESSOS          (Geral) cria/completa a tabela de quem edita o quê; aplicar = caixinha ✔ APLICAR
 *   CONFIGURAR CONTROLE CARDIO  abas, colunas e formatação (passa as linhas antigas para o layout novo pelo nome do
 *                               cabeçalho; se o gatilho de 30 s não der conta, ele avisa: é só escrever de novo)
 *   CONFIGURAR PAINEL           refaz o PAINEL
 *   CONFIGURAR POLO <SAMAMBAIA|SOBRADINHO> <RISCO|ADULTO> <id da Geral>   ·   CONFIGURAR GERAL <4 ids>
 *   ABRIR ROBÔ                  mostra a aba ROBÔ (oculta) para o robô colar
 * Abas: PAINEL · NÃO APTOS · APTOS · AGENDADOS · A TRATAR · JÁ REALIZOU · HISTÓRICO (+ ROBÔ, oculta).
 * Tudo funciona com gatilhos simples (onEdit/onOpen), que valem para todos do polo SEM pedir autorização:
 *   - lista "▾ MOVER P/" (coluna C de todas as abas, 17/11/2026): ✔ ENCERRAR OCI · ➜ MOVER P/ APTOS · ➜ MOVER P/ NÃO APTOS ·
 *     ➜ MOVER P/ JÁ REALIZOU. A decisão do polo fica no DESFECHO ("APTO PELO POLO 17/11/2026"…) e o robô NÃO desfaz: só
 *     sai dali se o Klingo mostrar o retorno feito depois dela (→ JÁ REALIZOU), se for agendado de novo, ou se o polo mover
 *     de novo. Os motivos pendentes do A TRATAR ficam resolvidos. (Substituiu a caixinha "MOVER P/ APTOS" da NÃO APTOS e o
 *     "▾ RESOLVER" do A TRATAR, que continuam funcionando nas abas que ainda não foram reconfiguradas.)
 *   - 📅 AGENDAR P/ (DATA) na aba APTOS (coluna AGENDAMENTO, dois cliques = calendário): vai para AGENDADOS;
 *   - lista TENTATIVAS: o polo marca tentativa à mão (na 3ª o paciente vai para A TRATAR);
 *   - caixinha "⟳ Reorganizar agora" (PAINEL) e a colagem do robô na aba ROBÔ: reorganizam tudo.
 * Regras: o Klingo é a verdade (o robô pode trocar a marcação do polo; fica no HISTÓRICO). AGENDADOS = planilha do dia
 * (CONFIRMADOS). TENTATIVAS = nº de entradas da coluna DISPAROS (cada disparo da Envios, cada falta ao retorno, cada
 * marcação à mão); 3 tentativas → A TRATAR. A TRATAR = motivos do robô (já fez a cirurgia, cancelou, médico anotou…) que o
 * polo ainda não resolveu (os resolvidos ficam no DESFECHO).
 * Código-fonte versionado em otools\risco\apps-script\ControleCardio.gs.
 */
const ABA = { PAINEL: 'PAINEL', NAO: 'NÃO APTOS', APTO: 'APTOS', AGEND: 'AGENDADOS', TRATAR: 'A TRATAR', REAL: 'JÁ REALIZOU',
  HIST: 'HISTÓRICO DE MUDANÇAS', ROBO: 'ROBÔ' };
const ANTIGA = { CONF: 'CONFERIR', KLINGO: 'KLINGO' }; // saíram em 12/11/2026 (a CONFERIR virou planilha local do robô)
const PACIENTES = [ABA.NAO, ABA.APTO, ABA.AGEND, ABA.TRATAR, ABA.REAL];
const COLS = ['PACIENTE', 'SITUAÇÃO', 'AÇÃO', 'TENTATIVAS', 'TELEFONE', 'AGENDAMENTO', 'DISPAROS', 'CPF', 'POLO', 'PROGRAMA', '1ª CONSULTA',
  'RX', 'ECG', 'LAB', 'ECTT', 'HOLTER', 'ERGOMÉTRICO', 'RETORNO', 'OBSERVAÇÃO', 'A TRATAR', 'DESFECHO', 'EVIDÊNCIAS NO KLINGO', 'VERIFICADO EM',
  'MARCADO PELO POLO EM'];
// MARC (oculta): quando o polo mexeu num exame/programa ou usou o botão MOVER — o robô só troca a marcação do polo com
// uma conferência do Klingo feita DEPOIS disso (12/11/2026: o "agendas" recolou a conferência de 11/11 e desfez marcações
// que o polo tinha feito em 12/11)
const C = { NOME: 0, SIT: 1, ACAO: 2, TENT: 3, TEL: 4, AGEND: 5, DISP: 6, CPF: 7, POLO: 8, PROG: 9, CONS: 10, RET: 17, OBS: 18, TRATAR: 19,
  DESF: 20, EVID: 21, VERIF: 22, MARC: 23 };
const COL_NOTA = 23; // coluna do cabeçalho que guarda a nota FORMATO (VERIFICADO EM)
const NCOL = COLS.length;
const EXAMES = ['RX', 'ECG', 'LAB', 'ECTT', 'HOLTER', 'ERGOMÉTRICO'];
const IDX = { RX: 11, ECG: 12, LAB: 13, ECTT: 14, HOLTER: 15, 'ERGOMÉTRICO': 16 };
// Cardio Adulto não exige RX (pedido de 13/11/2026); nas planilhas de Adulto a coluna RX fica oculta
const EXIGIDOS = { 'RISCO CIRÚRGICO': ['RX', 'ECG', 'LAB'], 'ADULTO': ['ECG', 'LAB', 'ECTT', 'HOLTER', 'ERGOMÉTRICO'] };
// NÃO APTOS e APTOS em ordem de 1ª CONSULTA (mais antigos no topo, 13/11/2026); as outras abas em ordem alfabética
const POR_DATA = ['NÃO APTOS', 'APTOS'];
const SEM_FONTE = ['HOLTER', 'ERGOMÉTRICO'];
const L_ = n => String.fromCharCode(64 + n); // letra da coluna (1 = A … 26 = Z)
// cabeçalhos antigos (até 11/11/2026) que mudaram de nome
const ALIAS = { 'MOVER P/ APTOS': 'AÇÃO', '☑ MOVER P/ APTOS': 'AÇÃO', '—': 'AÇÃO', '▾ RESOLVER': 'AÇÃO', '📅 AGENDAR P/': 'AÇÃO',
  '▾ MOVER P/': 'AÇÃO', '📅 AGENDAR P/ (DATA)': 'AGENDAMENTO' };
// lista ▾ MOVER P/ (17/11/2026) e as decisões do polo que ela grava no DESFECHO (vale a mais nova)
const ACAO_CAB = '▾ MOVER P/';
const AGENDAR_CAB = '📅 AGENDAR P/ (DATA)'; // na aba APTOS, a coluna AGENDAMENTO (sempre vazia lá) vira o calendário
const MOVER = { ENC: '✔ ENCERRAR OCI', APTO: '➜ MOVER P/ APTOS', NAO: '➜ MOVER P/ NÃO APTOS', REAL: '➜ MOVER P/ JÁ REALIZOU' };
const DEC = { ENC: 'OCI ENCERRADA', REAL: 'JÁ REALIZOU PELO POLO', NAO: 'NÃO APTO PELO POLO', APTO: 'APTO PELO POLO' };
function opcoesMover_(aba) {
  if (aba === ABA.NAO) return [MOVER.ENC, MOVER.APTO, MOVER.REAL];
  if (aba === ABA.APTO) return [MOVER.ENC, MOVER.NAO, MOVER.REAL];
  if (aba === ABA.REAL) return [MOVER.ENC, MOVER.APTO, MOVER.NAO];
  return [MOVER.ENC, MOVER.APTO, MOVER.NAO, MOVER.REAL]; // AGENDADOS e A TRATAR
}
// APTOS → AGENDADOS pelo polo (13/11/2026): data escolhida na coluna AÇÃO da aba APTOS (calendário); fica no AGENDAMENTO
// como "dd/mm/aaaa · AGENDADO PELO POLO …" até a planilha do dia trazer o agendamento dela (que passa a valer)
const PELO_POLO = 'AGENDADO PELO POLO';
const LARG = [300, 270, 150, 125, 210, 260, 300, 115, 95, 140, 100, 100, 100, 100, 100, 100, 112, 240, 260, 340, 260, 520, 120, 130];
// colunas ocultas em cada aba (no modo POLO somem também POLO/PROGRAMA e, no Risco, ECTT/HOLTER/ERGO)
const OCULTAS = { [ABA.NAO]: ['AGEND', 'TRATAR', 'DESF', 'MARC'], [ABA.APTO]: ['TRATAR', 'DESF', 'MARC'], [ABA.AGEND]: ['TRATAR', 'DESF', 'MARC'],
  [ABA.TRATAR]: ['MARC'], [ABA.REAL]: ['TENT', 'AGEND', 'DISP', 'TRATAR', 'MARC'] };
const ACAO_TRATAR = ['✔ ENCERRAR OCI', '↩ VOLTAR P/ APTOS'];
const TENT_LISTA = ['1 TENTATIVA', '2 TENTATIVAS', '3 TENTATIVAS'];
const SEP_DISP = ' · ';   // entradas da coluna DISPAROS (cada uma = 1 tentativa)
const SEP_TRATAR = ' ¦ '; // motivos da coluna A TRATAR (a chave do motivo é o texto antes de " — ")
// aba ROBÔ (colada pelo robô, lida pelo nome do cabeçalho; a KLINGO antiga também serve)
const R_COLS = { CPF: 'CPF', NOME: 'PACIENTE', TEL: 'TELEFONE', POLO: 'POLO', PROG: 'PROGRAMA', CONS: '1ª CONSULTA', JA: 'JÁ REALIZOU', RET: 'RETORNO',
  EVID: 'EVIDÊNCIAS NO KLINGO', VERIF: 'VERIFICADO EM', OBSANT: 'OBS. PLANILHA ANTIGA', AGEND: 'AGENDAMENTO', DISP: 'DISPAROS', TRATAR: 'A TRATAR',
  CONSK: 'CONSULTAS NO KLINGO' };
const HIST_COLS = ['DATA/HORA', 'PACIENTE', 'CPF', 'DE', 'PARA', 'QUEM', 'DETALHE'];
const PAINEL_REORG = 'B3';      // caixinha-botão ⟳ Reorganizar agora
const PAINEL_ULTIMA = 'D2';     // última reorganização
const NOME_CFG = 'CfgNaoPedido'; // intervalo nomeado: "Exame NÃO PEDIDO pelo médico conta como feito?" SIM/NÃO
const MAX_LINHAS = 4000; const MAX_LINHAS_POLO = 2000;
const FORMATO = 'formato v4 (17/11/2026)'; // nota no cabeçalho VERIFICADO EM de cada aba já formatada (o configurar pula)
// cores de cada aba (cabeçalho, botões e cartões do PAINEL): [forte, clara]
const COR = { [ABA.NAO]: ['#c62828', '#ffebee'], [ABA.APTO]: ['#2e7d32', '#e8f5e9'], [ABA.AGEND]: ['#6a1b9a', '#f3e5f5'],
  [ABA.TRATAR]: ['#ef6c00', '#fff3e0'], [ABA.REAL]: ['#1565c0', '#e3f2fd'], [ABA.HIST]: ['#5d4037', '#efebe9'], [ABA.ROBO]: ['#616161', '#f5f5f5'],
  [ABA.PAINEL]: ['#1f4e78', '#eaf1f8'] };

// ---------------------------------------------------------------- modo da planilha (11/11/2026)
// Uma Geral + 4 planilhas de polo (Samambaia/Sobradinho × Risco Cirúrgico/Cardio Adulto). O polo trabalha na planilha
// dele; o robô atualiza as 4; a Geral JUNTA as 4 sozinha (IMPORTRANGE) e é só para ver (PAINEL, busca, totais).
// O modo fica no PAINEL!P30 (coluna oculta, nome ModoPlanilha):
//   'POLO|Samambaia|RISCO CIRÚRGICO|<id da Geral>'  ·  'GERAL|<id1>,<id2>,<id3>,<id4>'  ·  vazio = planilha única
const NOME_MODO = 'ModoPlanilha';
const CEL_MODO = 'P30';
const PLANILHAS_POLO = [['Samambaia', 'RISCO CIRÚRGICO'], ['Samambaia', 'ADULTO'], ['Sobradinho', 'RISCO CIRÚRGICO'], ['Sobradinho', 'ADULTO']];
const nomeProg_ = p => (p === 'ADULTO' ? 'Cardio Adulto' : 'Risco Cirúrgico');
function modo_(ss) {
  const r = ss.getRangeByName(NOME_MODO); const v = r ? String(r.getValue() || '') : '';
  let m = v.match(/^POLO\|([^|]+)\|([^|]+)\|?(.*)$/);
  if (m) return { tipo: 'POLO', polo: m[1], prog: m[2], geral: m[3] || '', txt: v };
  m = v.match(/^GERAL\|(.*)$/);
  if (m) return { tipo: 'GERAL', ids: m[1].split(',').filter(Boolean), txt: v };
  return { tipo: 'UNICA', txt: '' };
}
function gravarModo_(ss, txt) { const r = ss.getSheetByName(ABA.PAINEL).getRange(CEL_MODO); r.setValue(txt); ss.setNamedRange(NOME_MODO, r); }

// ---------------------------------------------------------------- gatilhos simples
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Controle Cardio')
    .addItem('⟳ Reorganizar e ordenar agora', 'reorganizarMenu')
    .addSeparator()
    .addItem('Configurar planilha (1ª vez / refazer formatação)', 'configurarMenu')
    .addItem('Refazer o PAINEL', 'refazerPainel')
    .addSeparator()
    .addItem('Instalar o gatilho (conta dona, 1 vez)', 'instalarGatilhos')
    .addToUi();
}

// ---------------------------------------------------------------- gatilho instalável (13/11/2026)
// Com as permissões de verdade (tabela ACESSOS), quem clica num botão pode não ter direito de gravar em outras abas (APTOS,
// HISTÓRICO…). Por isso o trabalho é feito por aoEditar num GATILHO INSTALÁVEL, que roda como a conta dona das planilhas
// (a do robô). instalarGatilhos() é rodada 1 vez em cada planilha pelo editor do Apps Script (pede autorização).
// O onEdit simples só trabalha enquanto o gatilho instalável não existe (assim nada roda duas vezes).
const PROP_GATILHO = 'gatilhoInstalavel';
let EDITOR_ = '';          // e-mail de quem editou (quando o Google informa), vai junto no HISTÓRICO
let LIMITE_MS_ = 15000;    // tempo do configurar por chamada: 15 s no gatilho simples (30 s), 5 min no instalável (6 min)
function onEdit(e) {
  let instalado = false;
  try { instalado = PropertiesService.getDocumentProperties().getProperty(PROP_GATILHO) === 'sim'; } catch (err) { instalado = false; }
  if (!instalado) aoEditar(e);
}

function instalarGatilhos() {
  const ss = SpreadsheetApp.getActive();
  for (const t of ScriptApp.getProjectTriggers()) if (t.getHandlerFunction() === 'aoEditar') ScriptApp.deleteTrigger(t);
  ScriptApp.newTrigger('aoEditar').forSpreadsheet(ss).onEdit().create();
  PropertiesService.getDocumentProperties().setProperty(PROP_GATILHO, 'sim');
  const n = protegerFixas_(ss, adminsDe_(ss));
  const msg = `Gatilho instalado em ${ss.getName()}; ${n} abas travadas só para administradores (HISTÓRICO/ROBÔ/ACESSOS).`;
  Logger.log(msg); try { toast_(msg); } catch (err) { /* rodando pelo editor */ }
  return msg;
}

function aoEditar(e) {
  if (!e || !e.range) return;
  if (e.triggerUid) LIMITE_MS_ = 300000;
  try { EDITOR_ = (e.user && e.user.getEmail && e.user.getEmail()) || ''; } catch (err) { EDITOR_ = ''; }
  const sh = e.range.getSheet(); const nome = sh.getName(); const ss = sh.getParent();
  const r = e.range.getRow(); const c = e.range.getColumn();
  const umaCelula = e.range.getNumRows() === 1 && e.range.getNumColumns() === 1;
  const geral = modo_(ss).tipo === 'GERAL';
  // o polo mexeu em exame ou programa (uma célula ou várias): guarda quando, para o robô não desfazer com dado mais velho
  if (!geral && r > 1 && PACIENTES.indexOf(nome) >= 0) {
    const c2 = c + e.range.getNumColumns() - 1;
    if ((c <= IDX['ERGOMÉTRICO'] + 1 && c2 >= IDX.RX + 1) || (c <= C.PROG + 1 && c2 >= C.PROG + 1)) marcarPolo_(sh, r, e.range.getNumRows());
  }
  if (!geral && r > 1 && umaCelula) {
    const valor = e.value != null ? e.value : e.range.getValue(); // colar não traz e.value
    if (c === C.ACAO + 1 && PACIENTES.indexOf(nome) >= 0) {
      const v = e.range.getValue();
      if (nome === ABA.NAO && v === true) return moverParaAptos_(sh, r);                        // caixinha antiga (aba ainda não reconfigurada)
      if (nome === ABA.APTO && (v instanceof Date || /^\d{1,2}\/\d{1,2}/.test(texto_(v)))) return agendarPeloPolo_(sh, r, v, e.range); // 📅 antigo
      const esc = texto_(v); if (!esc) return;
      if (/VOLTAR P\/ APTOS/.test(norm_(esc))) return resolverTratar_(sh, r, esc);                // ▾ RESOLVER antigo
      return moverPolo_(sh, r, esc);
    }
    if (nome === ABA.APTO && c === C.AGEND + 1 && texto_(e.range.getValue()) && cabDe_(sh, C.AGEND) === AGENDAR_CAB) return agendarPeloPolo_(sh, r, e.range.getValue(), e.range);
    if (c === C.TENT + 1 && [ABA.NAO, ABA.APTO, ABA.AGEND].indexOf(nome) >= 0) return tentativaMao_(sh, r, valor, e.oldValue, e.range);
  }
  if (!geral && nome === ABA.PAINEL && e.range.getA1Notation() === PAINEL_REORG && e.range.getValue() === true) {
    e.range.setValue(false);
    return reorganizar('Polo (⟳ Painel)');
  }
  if ((nome === ABA.ROBO || nome === ANTIGA.KLINGO) && r === 1 && c === 1 && e.range.getNumRows() > 1) return geral ? null : reorganizar('Robô do Klingo');
  // Geral: caixinha "✔ APLICAR ACESSOS" da tabela ACESSOS (só admin edita a aba)
  if (geral && nome === ACESSOS && e.range.getA1Notation() === AC_APLICAR && e.range.getValue() === true) {
    e.range.setValue(false);
    return aplicarAcessos_(ss);
  }
  // montagem: escrever o comando na A1 de qualquer aba
  if (r === 1 && c === 1 && umaCelula) {
    const bruto = String(e.range.getValue() || '').trim(); const cmd = norm_(bruto);
    if (cmd === 'ABRIR ROBO') return abrirRobo_(ss);
    if (cmd === 'CONFIGURAR CONTROLE CARDIO') return configurar(true);
    if (cmd === 'CONFIGURAR PAINEL') return refazerPainel();
    if (cmd === 'CONFIGURAR ACESSOS') return configurarAcessos_(ss);
    let m = bruto.match(/^CONFIGURAR POLO (SAMAMBAIA|SOBRADINHO) (RISCO|ADULTO)(?:\s+(\S+))?$/i);
    if (m) return configurarPolo(m[1][0].toUpperCase() + m[1].slice(1).toLowerCase(), /^ADULTO$/i.test(m[2]) ? 'ADULTO' : 'RISCO CIRÚRGICO', m[3] || '');
    m = bruto.match(/^CONFIGURAR GERAL\s+(.+)$/i);
    if (m) return configurarGeral(m[1].split(/[\s,;]+/).filter(Boolean));
  }
}

function reorganizarMenu() { reorganizar('Menu'); }

// grava a hora da marcação do polo (coluna MARCADO PELO POLO EM) nas linhas editadas
function marcarPolo_(sh, row, n) {
  if (sh.getRange(1, C.MARC + 1).getValue() !== COLS[C.MARC]) return; // aba ainda no layout antigo
  const agora = agora_();
  const nomes = sh.getRange(row, 1, n, 1).getValues();
  sh.getRange(row, C.MARC + 1, n, 1).setValues(nomes.map(x => [texto_(x[0]) ? agora : '']));
}

// ---------------------------------------------------------------- utilidades
function norm_(s) { return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim(); }
function cpfDig_(s) { const d = String(s == null ? '' : s).replace(/\D/g, ''); return d ? ('00000000000' + d).slice(-11) : ''; }
function agora_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm'); }
function hojeBr_() { return agora_().slice(0, 5); }
function toast_(msg) { SpreadsheetApp.getActive().toast(msg, 'Controle Cardio', 6); }
function cfgNaoPedido_(ss) { const r = ss.getRangeByName(NOME_CFG); return r ? norm_(r.getValue()) === 'SIM' : false; }
// data vira texto dd/MM/yyyy (com a hora quando tem: VERIFICADO EM "11/11/2026 10:33" precisa da hora para comparar)
function texto_(v) {
  if (!(v instanceof Date)) return String(v == null ? '' : v).trim();
  const tz = Session.getScriptTimeZone() || 'America/Sao_Paulo';
  const h = Utilities.formatDate(v, tz, 'HH:mm');
  return Utilities.formatDate(v, tz, 'dd/MM/yyyy') + (h !== '00:00' ? ' ' + h : '');
}
// "dd/mm/aaaa hh:mm" → "aaaammddhhmm" (para comparar qual conferência do Klingo é mais nova)
function chaveDH_(s) { const m = texto_(s).match(/(\d{2})\/(\d{2})\/(\d{4})(?:\s+(\d{2}):(\d{2}))?/); return m ? m[3] + m[2] + m[1] + (m[4] || '00') + (m[5] || '00') : ''; }
function juntarTexto_(a, b) { return [texto_(a), b].filter(Boolean).join(SEP_DISP); }

// DISPAROS: cada entrada é uma tentativa ("16/11 GRAVE RECADO (3 lig.)", "FALTOU 16/11", "À MÃO 12/11"); a chave é o começo
function entradas_(txt) { return texto_(txt).split(SEP_DISP).map(s => s.trim()).filter(Boolean); }
function chaveEntrada_(s) { const m = String(s).match(/^(FALTOU \d{2}\/\d{2}|À MÃO \d{2}\/\d{2}(?: \(\d+\))?|\d{2}\/\d{2})/); return m ? m[1] : String(s); }
function juntarDisparos_(daLinha, doRobo) {
  const mapa = new Map(); // o texto mais novo (do robô) fica; o que só está na linha (à mão, disparo antigo) continua
  for (const s of entradas_(doRobo)) mapa.set(chaveEntrada_(s), s);
  for (const s of entradas_(daLinha)) if (!mapa.has(chaveEntrada_(s))) mapa.set(chaveEntrada_(s), s);
  return [...mapa.values()].join(SEP_DISP);
}
function rotuloTent_(n) { return n <= 0 ? '' : n === 1 ? '1 TENTATIVA' : `${n} TENTATIVAS`; }
function chaveMotivo_(m) { return String(m).split(' — ')[0].trim(); }
function motivosDe_(txt) { return texto_(txt).split(SEP_TRATAR).map(s => s.trim()).filter(Boolean); }

// mesma regra da fórmula SITUAÇÃO
function status_(linha, cfg) {
  const prog = norm_(linha[C.PROG]);
  if (!prog || prog === 'A DEFINIR') return { apto: false, definir: true, faltas: ['PROGRAMA'] };
  const exig = EXIGIDOS[prog === 'ADULTO' ? 'ADULTO' : 'RISCO CIRÚRGICO'];
  const ok = v => { const t = norm_(v); return t.indexOf('SIM') === 0 || (t === 'NAO PEDIDO' && cfg); };
  const faltas = exig.filter(e => !ok(linha[IDX[e]]));
  // só falta o ECG: APTO* — o ECG é feito no dia do retorno (pedido de 13/11/2026)
  const ecgNoDia = faltas.length === 1 && faltas[0] === 'ECG';
  return { apto: faltas.length === 0 || ecgNoDia, ecgNoDia: ecgNoDia, definir: false, faltas: faltas };
}

// Planilha em português (pt_BR) exige ";" entre os argumentos também no Apps Script: troca as vírgulas fora das aspas.
let SEP_ = null;
function F_(f) {
  if (SEP_ === null) { const loc = String(SpreadsheetApp.getActive().getSpreadsheetLocale() || 'en_US'); SEP_ = /^(en|ja|zh|ko|th|he|hi|ms|fil|sw)/i.test(loc) ? ',' : ';'; }
  if (SEP_ === ',') return f;
  let out = ''; let aspas = false;
  for (const ch of f) { if (ch === '"') aspas = !aspas; out += (!aspas && ch === ',') ? SEP_ : ch; }
  return out;
}

// ---------------------------------------------------------------- SITUAÇÃO (fórmula de cada aba)
const RC_ = n => `R[0]C${n}`;
function faltaExames_() { // exames que faltam, separados por vírgula (mesma regra do status_)
  const ok = c => `OR(LEFT(${RC_(c)},3)="SIM",AND(${RC_(c)}="NÃO PEDIDO",${NOME_CFG}="SIM"))`;
  const pc = C.PROG + 1;
  // so: 'A' = só no Adulto (ECTT/HOLTER/ERGO), 'R' = só no Risco (RX)
  const item = (e, so) => { const c = IDX[e] + 1; const x = `IF(${ok(c)},"","${e}")`;
    return so === 'A' ? `IF(${RC_(pc)}="ADULTO",${x},"")` : so === 'R' ? `IF(${RC_(pc)}="ADULTO","",${x})` : x; };
  return `TEXTJOIN(", ",TRUE,${item('RX', 'R')},${item('ECG')},${item('LAB')},${item('ECTT', 'A')},${item('HOLTER', 'A')},${item('ERGOMÉTRICO', 'A')})`;
}
function formulaDaAba_(aba) {
  const n = RC_(1); const pc = RC_(C.PROG + 1);
  // última decisão do polo no DESFECHO (entradas separadas por " · "): o grupo começa no início ou logo depois de um " · "
  const d = RC_(C.DESF + 1);
  // ".*· " antes do "^": a alternativa gulosa vem primeiro para pegar a decisão MAIS NOVA (a última da lista)
  const ultDec = tipos => `IFERROR(TRIM(REGEXEXTRACT(${d}&"","(?:.*· |^)((?:${tipos})[^·]*)")),"")`;
  if (aba === ABA.REAL) { const ret = RC_(C.RET + 1);
    return F_(`=IF(${n}="","","✔ "&LET(dec,${ultDec(`${DEC.ENC}|${DEC.REAL}`)},IF(dec<>"",dec,IF(${ret}="","JÁ REALIZOU",${ret}))))`); }
  if (aba === ABA.TRATAR) return F_(`=IF(${n}="","","⚠ "&${RC_(C.TRATAR + 1)})`);
  const f = faltaExames_();
  // só falta o ECG = APTO* (o ECG é feito no dia do retorno) — mesma regra do status_
  if (aba === ABA.AGEND) { const a = RC_(C.AGEND + 1);
    return F_(`=IF(${n}="","","📅 "&REGEXREPLACE(${a}&"","^(\\d{2}/\\d{2})/\\d{4}( \\d{2}:\\d{2})?.*$","$1$2")&IF(OR(${pc}="",${pc}="A DEFINIR"),"",` +
      `LET(falta,${f},IF(falta="","",IF(falta="ECG"," · ✱ FAZER ECG NO DIA"," · ⚠ FALTA "&falta)))))`); }
  // NÃO APTOS / APTOS: decisão do polo (✋) na frente; senão a regra dos exames
  const dec = ultDec(`${DEC.ENC}|${DEC.REAL}|${DEC.NAO}|${DEC.APTO}`);
  return F_(`=IF(${n}="","",LET(dec,${dec},falta,${f},` +
    `IF(OR(LEFT(dec,${DEC.NAO.length})="${DEC.NAO}",LEFT(dec,${DEC.APTO.length})="${DEC.APTO}"),"✋ "&dec&IF(falta="",""," · falta "&falta),` +
    `IF(OR(${pc}="",${pc}="A DEFINIR"),"⚠ DEFINIR PROGRAMA",` +
    `IF(falta="","✅ APTO",IF(falta="ECG","✅ APTO* — FAZER ECG NO DIA","❌ FALTA: "&falta))))))`);
}

// ---------------------------------------------------------------- leitura e gravação das abas (pelo nome do cabeçalho)
function cabDaAba_(n, geral) {
  const cab = COLS.slice();
  cab[C.ACAO] = geral ? '—' : ACAO_CAB;
  if (!geral && n === ABA.APTO) cab[C.AGEND] = AGENDAR_CAB;
  return cab;
}
function cabDe_(sh, j) { return String(sh.getRange(1, j + 1).getValue() || '').trim(); }
// a coluna AÇÃO ainda é a caixinha antiga (aba não reconfigurada): gravar FALSE em vez de vazio
function acaoEhCaixinha_(sh) {
  try { const v = sh.getRange(2, C.ACAO + 1).getDataValidation(); return !!v && v.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX; }
  catch (err) { return false; }
}
function mapaCab_(sh) {
  const nc = Math.max(sh.getLastColumn(), 1);
  const cab = sh.getRange(1, 1, 1, nc).getValues()[0].map(v => String(v == null ? '' : v).trim());
  const pos = {}; cab.forEach((h, i) => { const k = ALIAS[h] || h; if (k && pos[k] == null) pos[k] = i; });
  return { nc: nc, idx: COLS.map(n => (pos[n] == null ? -1 : pos[n])) };
}
function linhaNova_(v, m) { return m.idx.map(i => (i < 0 ? '' : (v[i] instanceof Date ? texto_(v[i]) : v[i]))); }
function lerTab_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const m = mapaCab_(sh);
  return sh.getRange(2, 1, n, m.nc).getValues().map(v => linhaNova_(v, m)).filter(l => texto_(l[C.NOME]) || cpfDig_(l[C.CPF]));
}
function lerLinha_(sh, row) { const m = mapaCab_(sh); return linhaNova_(sh.getRange(row, 1, 1, m.nc).getValues()[0], m); }
function layoutNovo_(sh) { return mapaCab_(sh).idx.every((v, j) => v === j); }

// ordem das linhas: NÃO APTOS/APTOS pela 1ª CONSULTA (mais antiga primeiro; sem data no fim), empate e demais abas A–Z
function chaveData_(v) { const m = texto_(v).match(/(\d{2})\/(\d{2})\/(\d{4})/); return m ? m[3] + m[2] + m[1] : '99999999'; }
function chaveOrdem_(l, aba) { return (POR_DATA.indexOf(aba) >= 0 ? chaveData_(l[C.CONS]) + '|' : '') + norm_(l[C.NOME]); }

// grava a aba inteira (ordenada, layout novo) e põe a fórmula da SITUAÇÃO; limpa o que sobrar
// ---------------------------------------------------------------- filtro do polo numa aba (17/11/2026)
// Com um filtro ligado (a Sobradinho Risco pôs um na NÃO APTOS, coluna LAB), o Google aplica validações e caixinhas só nas
// linhas VISÍVEIS: as escondidas ficaram com a caixinha antiga, a gravação escreveu FALSE nelas e parou na 1ª linha com a
// lista nova ("viola a validação") — a aba ficou com 9 de 404 pacientes. Agora: tira o filtro, grava/valida e põe o mesmo
// filtro de volta, com os mesmos critérios (o polo continua vendo o que filtrou).
function semFiltro_(sh, fn) {
  const f = sh && sh.getFilter ? sh.getFilter() : null;
  if (!f) return fn();
  const rg = f.getRange(); const r1 = rg.getRow(); const c1 = rg.getColumn(); const nl = rg.getNumRows(); const nc = rg.getNumColumns();
  const crit = [];
  for (let j = c1; j < c1 + nc; j++) { const cr = f.getColumnFilterCriteria(j); if (cr) crit.push([j, cr.copy().build()]); }
  f.remove();
  try { return fn(); }
  finally {
    const q = Math.min(nc, sh.getMaxColumns() - c1 + 1);
    const nova = sh.getRange(r1, c1, Math.max(Math.min(nl, sh.getMaxRows() - r1 + 1), 2), q).createFilter();
    crit.forEach(([j, cr]) => { if (j < c1 + q) nova.setColumnFilterCriteria(j, cr); });
  }
}

function gravarTab_(sh, linhas, aba) { return semFiltro_(sh, () => gravarTabCorpo_(sh, linhas, aba)); }
function gravarTabCorpo_(sh, linhas, aba) {
  linhas.sort((a, b) => { const x = chaveOrdem_(a, aba); const y = chaveOrdem_(b, aba); return x < y ? -1 : x > y ? 1 : 0; });
  const geral = modo_(sh.getParent()).tipo === 'GERAL';
  if (!layoutNovo_(sh)) {
    // as linhas vão no layout novo. Se alguém apagou/inseriu coluna, as validações ficaram no lugar errado e o Google
    // recusa a gravação (16/11/2026: coluna apagada na JÁ REALIZOU → "I2 viola a validação" e a aba ficou vazia):
    // refaz o cabeçalho E as validações antes de gravar
    if (sh.getMaxColumns() < NCOL) sh.insertColumnsAfter(sh.getMaxColumns(), NCOL - sh.getMaxColumns());
    sh.getRange(1, 1, 1, NCOL).setValues([cabDaAba_(aba, geral)]);
    if (!geral) validacoesAba_(sh, aba);
  }
  const antes = Math.max(sh.getLastRow() - 1, 0);
  if (antes > 0) sh.getRange(2, 1, antes, Math.max(sh.getLastColumn(), NCOL)).clearContent();
  if (!linhas.length) return;
  // caixinha só no layout antigo da NÃO APTOS (cabeçalho ainda não é "▾ MOVER P/")
  const caixa = aba === ABA.NAO && !geral && cabDe_(sh, C.ACAO) !== ACAO_CAB && acaoEhCaixinha_(sh);
  const vals = linhas.map(l => l.map((v, j) => (j === C.SIT ? '' : j === C.ACAO ? (caixa ? false : '') : (v instanceof Date ? texto_(v) : v))));
  const escrever = () => sh.getRange(2, 1, vals.length, NCOL).setValues(vals);
  try { escrever(); } catch (err) {
    // validação fora do lugar (coluna mexida, filtro…): refaz as validações da aba e grava de novo — a aba já foi
    // limpa acima, então desistir aqui a deixaria vazia (16/11 e 17/11/2026)
    if (geral) throw err;
    console.warn(`${aba}: gravação recusada (${err.message}) — refazendo as validações e gravando de novo`);
    vals.forEach(v => { v[C.ACAO] = ''; });
    validacoesAba_(sh, aba);
    escrever();
  }
  sh.getRange(2, C.SIT + 1, vals.length, 1).setFormulaR1C1(formulaDaAba_(aba));
}

// validações das abas de pacientes (planilha de polo): limpa as da área de dados e põe as do layout atual
function validacoesAba_(s, n) { return semFiltro_(s, () => validacoesAbaCorpo_(s, n)); }
function validacoesAbaCorpo_(s, n) {
  const lin = s.getMaxRows() - 1; if (lin < 1) return;
  s.getRange(2, 1, lin, s.getMaxColumns()).clearDataValidations();
  s.getRange(2, C.PROG + 1, lin, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['RISCO CIRÚRGICO', 'ADULTO', 'A DEFINIR'], true).setAllowInvalid(false).build());
  s.getRange(2, IDX.RX + 1, lin, 6).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['SIM', 'NÃO', 'VENCIDO', 'NÃO PEDIDO', '?'], true).setAllowInvalid(true).build());
  // ▾ MOVER P/ (17/11/2026) em todas as abas; na APTOS o 📅 AGENDAR P/ (DATA) fica na coluna AGENDAMENTO
  s.getRange(2, C.ACAO + 1, lin, 1).setNumberFormat('@').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(opcoesMover_(n), true)
    .setAllowInvalid(false).setHelpText('Escolha para onde o paciente vai. O que o polo move fica (o robô não desfaz).').build());
  // aceita o texto "dd/mm/aaaa · AGENDADO PELO POLO…" que o script grava antes de levar o paciente para AGENDADOS
  if (n === ABA.APTO) s.getRange(2, C.AGEND + 1, lin, 1).setNumberFormat('dd/mm/yyyy').setDataValidation(SpreadsheetApp.newDataValidation().requireDate()
    .setAllowInvalid(true).setHelpText('Data do retorno: dois cliques abrem o calendário. O paciente vai para AGENDADOS.').build());
  if ([ABA.NAO, ABA.APTO, ABA.AGEND].indexOf(n) >= 0) s.getRange(2, C.TENT + 1, lin, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TENT_LISTA, true).setAllowInvalid(true).build());
}

function historico_(ss, itens) {
  if (!itens.length) return;
  if (EDITOR_) itens = itens.map(l => (/^Polo/.test(String(l[5])) ? l.slice(0, 5).concat([`${l[5]} · ${EDITOR_}`], l.slice(6)) : l));
  const h = ss.getSheetByName(ABA.HIST);
  h.getRange(h.getLastRow() + 1, 1, itens.length, HIST_COLS.length).setValues(itens);
}

// ---------------------------------------------------------------- aba ROBÔ (oculta; colada pelo robô)
function lerRobo_(ss) {
  const sh = ss.getSheetByName(ABA.ROBO) || ss.getSheetByName(ANTIGA.KLINGO);
  const kl = new Map(); if (!sh || sh.getLastRow() < 2) return kl;
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const cab = v[0].map(x => String(x == null ? '' : x).trim());
  const ix = {}; Object.keys(R_COLS).forEach(k => { ix[k] = cab.indexOf(R_COLS[k]); });
  const iex = {}; EXAMES.forEach(e => { iex[e] = cab.indexOf(e); });
  const temAgenda = ix.AGEND >= 0;
  for (const l of v.slice(1)) {
    const t = j => (j >= 0 ? texto_(l[j]) : '');
    const cpf = cpfDig_(t(ix.CPF)); if (!cpf) continue;
    const ex = {}; EXAMES.forEach(e => { ex[e] = t(iex[e]); });
    kl.set(cpf, { cpf: t(ix.CPF), nome: t(ix.NOME), tel: t(ix.TEL), polo: t(ix.POLO), prog: t(ix.PROG), cons: t(ix.CONS), ex: ex, ja: t(ix.JA) === 'SIM',
      ret: t(ix.RET), evid: t(ix.EVID), verif: t(ix.VERIF), obsant: t(ix.OBSANT), temAgenda: temAgenda, agend: t(ix.AGEND), disp: t(ix.DISP),
      tratar: motivosDe_(t(ix.TRATAR)),
      // datas (aaaa-mm-dd) das consultas/retornos de cardiologia finalizados; "-" = conferido e nenhuma; vazio = não se sabe
      consk: t(ix.CONSK).split(/\s+/).filter(x => /^\d{4}-\d{2}-\d{2}$/.test(x)), conskSabe: !!t(ix.CONSK) });
  }
  return kl;
}
function abrirRobo_(ss) {
  let rb = ss.getSheetByName(ABA.ROBO);
  if (!rb) { const kl = ss.getSheetByName(ANTIGA.KLINGO); if (kl) { kl.setName(ABA.ROBO); rb = kl; } else rb = ss.insertSheet(ABA.ROBO); }
  if (rb.isSheetHidden()) rb.showSheet();
  limparComando_(ss);
}
function esconderRobo_(ss) {
  const rb = ss.getSheetByName(ABA.ROBO);
  if (rb && !rb.isSheetHidden()) { if (ss.getActiveSheet().getName() === ABA.ROBO) ss.setActiveSheet(ss.getSheetByName(ABA.PAINEL)); rb.hideSheet(); }
}

// ---------------------------------------------------------------- botão MOVER P/ APTOS
function moverParaAptos_(sh, row) {
  const ss = sh.getParent();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(15000)) { sh.getRange(row, C.ACAO + 1).setValue(false); toast_('Outra atualização está rodando. Tente de novo em instantes.'); return; }
  try {
    const linha = lerLinha_(sh, row);
    const st = status_(linha, cfgNaoPedido_(ss));
    if (!st.apto) {
      sh.getRange(row, C.ACAO + 1).setValue(false);
      toast_(`${linha[C.NOME]}: ${st.definir ? 'defina o PROGRAMA antes de mover.' : 'ainda falta ' + st.faltas.join(', ') + '.'}`);
      return;
    }
    const apt = ss.getSheetByName(ABA.APTO);
    if (!layoutNovo_(apt)) { sh.getRange(row, C.ACAO + 1).setValue(false); toast_('A planilha está sendo atualizada (CONFIGURAR CONTROLE CARDIO): tente de novo em instantes.'); return; }
    const ult = apt.getLastRow();
    // posição na ordem da aba APTOS (1ª CONSULTA mais antiga primeiro, depois nome)
    const chaves = ult > 1 ? apt.getRange(2, 1, ult - 1, NCOL).getValues().map(x => (texto_(x[C.NOME]) ? chaveOrdem_(x, ABA.APTO) : '')) : [];
    const alvo = chaveOrdem_(linha, ABA.APTO);
    let i = chaves.findIndex(n => n && n > alvo);
    let destino;
    if (i < 0) { destino = ult + 1; } else { destino = i + 2; apt.insertRowBefore(destino); }
    const vals = linha.map((v, j) => (j === C.SIT || j === C.ACAO ? '' : j === C.MARC ? agora_() : v)); // o botão confirma as marcações
    apt.getRange(destino, 1, 1, NCOL).setValues([vals]);
    apt.getRange(destino, C.SIT + 1).setFormulaR1C1(formulaDaAba_(ABA.APTO));
    sh.deleteRow(row);
    historico_(ss, [[agora_(), linha[C.NOME], linha[C.CPF], ABA.NAO, ABA.APTO, 'Polo (botão)', 'exames: ' + EXAMES.filter(e => linha[IDX[e]] !== '').map(e => e + ' ' + linha[IDX[e]]).join(', ')]]);
    toast_(`${linha[C.NOME]} foi para APTOS (linha ${destino}).`);
  } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------- A TRATAR: ▾ RESOLVER
// ✔ ENCERRAR OCI → DESFECHO "OCI ENCERRADA dd/mm (motivos)" → JÁ REALIZOU. ↩ VOLTAR P/ APTOS → DESFECHO "RESOLVIDO dd/mm:
// motivos" (esses motivos não voltam) → a linha vai para onde as regras mandarem (APTOS, NÃO APTOS, AGENDADOS ou JÁ REALIZOU).
function resolverTratar_(sh, row, escolha) {
  const ss = sh.getParent();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(15000)) { sh.getRange(row, C.ACAO + 1).setValue(''); toast_('Outra atualização está rodando. Tente de novo em instantes.'); return; }
  let nome = '';
  try {
    const m = mapaCab_(sh); const l = lerLinha_(sh, row); nome = l[C.NOME];
    if (!texto_(nome) || m.idx[C.DESF] < 0) { sh.getRange(row, C.ACAO + 1).setValue(''); return; }
    const pend = motivosDe_(l[C.TRATAR]); const chaves = pend.map(chaveMotivo_);
    const encerrar = /ENCERRAR/.test(norm_(escolha));
    const novo = encerrar ? `OCI ENCERRADA ${hojeBr_()} (${chaves.join('; ') || 'pelo polo'})` : `RESOLVIDO ${hojeBr_()}: ${chaves.join('; ') || '—'}`;
    sh.getRange(row, m.idx[C.DESF] + 1).setValue(juntarTexto_(l[C.DESF], novo));
    sh.getRange(row, C.ACAO + 1).setValue('');
    historico_(ss, [[agora_(), nome, l[C.CPF], ABA.TRATAR, encerrar ? '✔ OCI ENCERRADA' : '↩ RESOLVIDO', 'Polo (A TRATAR)', pend.join(' · ') || '—']]);
  } finally { lock.releaseLock(); }
  reorganizar('Polo (A TRATAR)');
}

// ---------------------------------------------------------------- ▾ MOVER P/ (17/11/2026)
// Grava a decisão do polo no DESFECHO e reorganiza. Os motivos pendentes do A TRATAR viram "RESOLVIDO dd/mm: …" (não voltam).
// Saindo de AGENDADOS para APTOS/NÃO APTOS, o agendamento vigente fica marcado como tirado ("tirou da agenda de dd/mm/aaaa")
// para a planilha do dia não puxar o paciente de volta. Quem decide a aba é o decidir_ (vale a decisão mais nova).
function moverPolo_(sh, row, escolha) {
  const ss = sh.getParent(); const cel = sh.getRange(row, C.ACAO + 1);
  const k = norm_(escolha);
  const tipo = /ENCERRAR/.test(k) ? 'ENC' : /JA REALIZOU/.test(k) ? 'REAL' : /NAO APTO/.test(k) ? 'NAO' : /APTO/.test(k) ? 'APTO' : '';
  if (!tipo) { cel.setValue(''); return; }
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(15000)) { cel.setValue(''); toast_('Outra atualização está rodando. Tente de novo em instantes.'); return; }
  let nome = '';
  try {
    const m = mapaCab_(sh); const l = lerLinha_(sh, row); nome = texto_(l[C.NOME]);
    cel.setValue('');
    if (!nome || m.idx[C.DESF] < 0) { nome = ''; return; }
    const desf = texto_(l[C.DESF]);
    const chaves = motivosDe_(l[C.TRATAR]).map(chaveMotivo_).filter(ch => desf.indexOf(ch) < 0);
    const hoje = agora_().slice(0, 10);
    const partes = [];
    if (tipo === 'ENC') partes.push(`${DEC.ENC} ${hojeBr_()} (${chaves.join('; ') || 'pelo polo'})`);
    else {
      if (chaves.length) partes.push(`RESOLVIDO ${hojeBr_()}: ${chaves.join('; ')}`);
      const agd = (texto_(l[C.AGEND]).match(/\d{2}\/\d{2}\/\d{4}/) || [])[0];
      partes.push(`${DEC[tipo]} ${hoje}` + (agd && tipo !== 'REAL' ? ` (tirou da agenda de ${agd})` : ''));
    }
    sh.getRange(row, m.idx[C.DESF] + 1).setValue(partes.reduce((acc, p) => juntarTexto_(acc, p), l[C.DESF]));
    if (m.idx[C.MARC] >= 0) sh.getRange(row, m.idx[C.MARC] + 1).setValue(agora_()); // o polo decidiu agora
    if (tipo === 'APTO' || tipo === 'NAO') {
      const st = status_(l, cfgNaoPedido_(ss));
      if (tipo === 'APTO' && !st.apto) toast_(`${nome} vai para APTOS pela decisão do polo (falta ${st.faltas.join(', ')}).`);
      if (tipo === 'NAO' && st.apto) toast_(`${nome} vai para NÃO APTOS pela decisão do polo (os exames estão completos).`);
    }
  } finally { lock.releaseLock(); }
  if (nome) reorganizar('Polo (▾ MOVER)');
}

// última decisão do polo no DESFECHO ("OCI ENCERRADA 16/11 (…)", "APTO PELO POLO 17/11/2026 (…)"…): {tipo, txt, data aaaammdd}
function decisaoPolo_(desf) {
  const ent = texto_(desf).split(SEP_DISP).map(s => s.trim()).filter(Boolean);
  for (let i = ent.length - 1; i >= 0; i--) {
    const s = ent[i];
    for (const tipo of ['ENC', 'REAL', 'NAO', 'APTO']) if (s.indexOf(DEC[tipo]) === 0) return { tipo: tipo, txt: s, data: chaveData_(s) };
  }
  return null;
}
// datas de agendamento que o polo tirou da agenda (mover para APTOS/NÃO APTOS a partir de AGENDADOS)
function tiradosDaAgenda_(desf) { return (texto_(desf).match(/tirou da agenda de \d{2}\/\d{2}\/\d{4}/g) || []).map(s => s.slice(-10)); }

// ---------------------------------------------------------------- APTOS → AGENDADOS pelo polo (13/11/2026)
// O polo escolhe a data do retorno na coluna "📅 AGENDAR P/" (dois cliques abrem o calendário): o AGENDAMENTO vira
// "dd/mm/aaaa · AGENDADO PELO POLO em dd/mm" e o paciente vai para AGENDADOS. Se faltar, volta com +1 tentativa.
function agendarPeloPolo_(sh, row, v, celula) {
  const ss = sh.getParent(); const cel = celula || sh.getRange(row, C.ACAO + 1);
  const tz = Session.getScriptTimeZone() || 'America/Sao_Paulo';
  let data = '';
  if (v instanceof Date) data = Utilities.formatDate(v, tz, 'dd/MM/yyyy');
  else { const m = String(v).match(/(\d{1,2})\/(\d{1,2})(?:\/(\d{4}))?/); if (m) data = `${('0' + m[1]).slice(-2)}/${('0' + m[2]).slice(-2)}/${m[3] || Utilities.formatDate(new Date(), tz, 'yyyy')}`; }
  if (!data) { cel.setValue(''); toast_('Escolha a data do retorno (dois cliques na célula abrem o calendário).'); return; }
  if (chaveData_(data) < Utilities.formatDate(new Date(), tz, 'yyyyMMdd')) { cel.setValue(''); toast_(`${data} já passou: escolha a data do retorno (hoje ou depois).`); return; }
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(15000)) { cel.setValue(''); toast_('Outra atualização está rodando. Tente de novo em instantes.'); return; }
  let nome = '';
  try {
    const l = lerLinha_(sh, row); nome = texto_(l[C.NOME]);
    cel.setValue('');
    if (!nome) return;
    sh.getRange(row, C.AGEND + 1).setValue(`${data} · ${PELO_POLO} em ${hojeBr_()}`); // o reorganizar registra a mudança de aba
  } finally { lock.releaseLock(); }
  if (nome) reorganizar('Polo (agendou)');
}

// agendamento feito pelo polo: fica até a planilha do dia trazer o dela; depois da data, se o Klingo (conferido 2+ dias
// depois) não tem consulta/retorno de cardiologia a partir dela, conta FALTOU (+1 tentativa) e o paciente volta para a lista
function agendaDoPolo_(l, k) {
  const ag = texto_(l[C.AGEND]); if (ag.indexOf(PELO_POLO) < 0) return;
  const tz = Session.getScriptTimeZone() || 'America/Sao_Paulo';
  const d = chaveData_(ag); if (d === '99999999' || d >= Utilities.formatDate(new Date(), tz, 'yyyyMMdd')) return;
  if (k.ja || k.consk.some(x => x.replace(/-/g, '') >= d)) { l[C.AGEND] = ''; return; } // veio: o Klingo decide
  const mais2 = Utilities.formatDate(new Date(+d.slice(0, 4), +d.slice(4, 6) - 1, +d.slice(6, 8) + 2), tz, 'yyyyMMdd');
  if (k.conskSabe && chaveDH_(k.verif).slice(0, 8) >= mais2) { l[C.AGEND] = ''; l[C.DISP] = juntarDisparos_(l[C.DISP], `FALTOU ${d.slice(6, 8)}/${d.slice(4, 6)}`); }
}

// ---------------------------------------------------------------- TENTATIVAS à mão
// O polo escolhe 1/2/3 na lista: o script acrescenta (ou tira) entradas "À MÃO dd/mm" na coluna DISPAROS, para a conta
// continuar = nº de entradas (a próxima Envios soma +1 em cima). As dos disparos e faltas não saem por aqui.
function tentativaMao_(sh, row, valor, antigo, cel) {
  const ss = sh.getParent();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(15000)) { cel.setValue(antigo || ''); toast_('Outra atualização está rodando. Tente de novo em instantes.'); return; }
  let vaiTratar = false;
  try {
    const m = mapaCab_(sh); const l = lerLinha_(sh, row);
    if (!texto_(l[C.NOME]) || m.idx[C.DISP] < 0) return;
    const ent = entradas_(l[C.DISP]);
    const novo = parseInt(String(valor || '0'), 10) || 0;
    const base = `À MÃO ${hojeBr_()}`;
    while (ent.length < novo) { let k = base; let i = 2; while (ent.some(s => chaveEntrada_(s) === k)) k = `${base} (${i++})`; ent.push(k); }
    let aviso = '';
    for (let i = ent.length - 1; i >= 0 && ent.length > novo; i--) if (/^À MÃO /.test(ent[i])) ent.splice(i, 1);
    if (ent.length > novo) aviso = 'As tentativas dos disparos e faltas não saem pela lista (só as marcadas à mão).';
    sh.getRange(row, m.idx[C.DISP] + 1).setValue(ent.join(SEP_DISP));
    sh.getRange(row, C.TENT + 1).setValue(rotuloTent_(ent.length));
    historico_(ss, [[agora_(), l[C.NOME], l[C.CPF], 'TENTATIVAS: ' + (antigo || rotuloTent_(entradas_(l[C.DISP]).length) || '0'), 'TENTATIVAS: ' + (rotuloTent_(ent.length) || '0'), 'Polo (à mão)', ent.join(SEP_DISP)]]);
    if (aviso) toast_(aviso);
    vaiTratar = ent.length >= 3;
  } finally { lock.releaseLock(); }
  if (vaiTratar) reorganizar('Polo (3ª tentativa)');
}

// ---------------------------------------------------------------- reorganizar (robô / painel / menu / botões)
// Aba de cada paciente, nesta ordem: OCI encerrada pelo polo → JÁ REALIZOU · agendado com conclusão no Klingo → A TRATAR ·
// Klingo JÁ REALIZOU → JÁ REALIZOU · motivo pendente (ou 3+ tentativas) → A TRATAR · agendado → AGENDADOS · exames → APTOS/NÃO APTOS
function decidir_(a, cfg) {
  const l = a.linha;
  const ent = entradas_(l[C.DISP]);
  l[C.TENT] = rotuloTent_(ent.length);
  const desf = texto_(l[C.DESF]);
  // agendamento que o polo tirou da agenda (moveu de AGENDADOS para APTOS/NÃO APTOS) não puxa o paciente de volta
  const agd = (texto_(l[C.AGEND]).match(/\d{2}\/\d{2}\/\d{4}/) || [])[0];
  if (agd && tiradosDaAgenda_(desf).indexOf(agd) >= 0) l[C.AGEND] = '';
  const motivos = (a.motivos || motivosDe_(l[C.TRATAR]).filter(s => !/^\d+ TENTATIVAS: /.test(s))).slice();
  // 3+ tentativas: o polo encerra a OCI — menos quem está agendado (a última tentativa deu certo; 23/11/2026). Se faltar,
  // o FALTOU tira o agendamento e conta mais uma: aí vai para A TRATAR.
  if (ent.length >= 3 && !texto_(l[C.AGEND])) motivos.push(`${ent.length} TENTATIVAS: ENCERRAR A OCI`);
  const pend = motivos.filter(mt => desf.indexOf(chaveMotivo_(mt)) < 0);
  l[C.TRATAR] = pend.join(SEP_TRATAR);
  const ja = a.temRobo ? a.ja : a.aba === ABA.REAL;
  // decisão do polo (▾ MOVER P/, 17/11/2026): vale a mais nova
  const dec = decisaoPolo_(desf);
  if (dec && (dec.tipo === 'ENC' || dec.tipo === 'REAL')) return ABA.REAL;
  if (pend.some(mt => /^AGENDADO /.test(mt))) return ABA.TRATAR;
  // Klingo JÁ REALIZOU vale — a não ser que o polo tenha tirado o paciente de lá DEPOIS da conclusão/retorno
  const porPolo = dec && (dec.tipo === 'APTO' || dec.tipo === 'NAO');
  const dRet = chaveData_(l[C.RET]); // '99999999' = sem data
  if (ja && !(porPolo && (dRet === '99999999' || dRet <= dec.data))) return ABA.REAL;
  if (pend.length) return ABA.TRATAR;
  if (texto_(l[C.AGEND])) return ABA.AGEND;
  if (porPolo) return dec.tipo === 'APTO' ? ABA.APTO : ABA.NAO;
  return status_(l, cfg).apto ? ABA.APTO : ABA.NAO;
}

function reorganizar(quem) {
  const ss = SpreadsheetApp.getActive();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) { toast_('Outra atualização está rodando. Tente de novo em instantes.'); return; }
  try {
    const md = modo_(ss);
    if (md.tipo === 'GERAL') { toast_('A Geral junta as planilhas dos polos sozinha: não precisa reorganizar.'); return; }
    const faltam = PACIENTES.filter(n => !ss.getSheetByName(n));
    if (faltam.length) { toast_(`Falta a aba ${faltam.join(', ')}: escreva CONFIGURAR CONTROLE CARDIO na A1 do PAINEL.`); return; }
    const cfg = cfgNaoPedido_(ss);
    const agora = agora_();
    const kl = lerRobo_(ss);
    const sh = {}; const lidas = {};
    for (const n of PACIENTES) { sh[n] = ss.getSheetByName(n); lidas[n] = lerTab_(sh[n]); }
    const porCpf = new Map(); const semCpf = {}; PACIENTES.forEach(n => { semCpf[n] = []; });
    const hist = [];
    for (const n of PACIENTES) for (const l of lidas[n]) {
      const cpf = cpfDig_(l[C.CPF]);
      if (!cpf) { semCpf[n].push(l); continue; }
      if (porCpf.has(cpf)) { hist.push([agora, l[C.NOME], l[C.CPF], n, '(removida)', quem, 'linha repetida do mesmo CPF — ficou a de ' + porCpf.get(cpf).aba]); continue; }
      porCpf.set(cpf, { linha: l, aba: n, antes: n });
    }
    // 1) dados do robô
    let novos = 0; const novosNomes = [];
    for (const [cpf, k] of kl) {
      let a = porCpf.get(cpf);
      if (!a) {
        const l = new Array(NCOL).fill('');
        l[C.NOME] = k.nome; l[C.CPF] = k.cpf;
        l[C.OBS] = k.obsant ? 'Planilha anterior: ' + k.obsant : '';
        a = { linha: l, aba: null, antes: null };
        porCpf.set(cpf, a); novos++; novosNomes.push(k.nome);
      }
      const l = a.linha;
      if (!texto_(l[C.TEL]) && k.tel) l[C.TEL] = k.tel;
      if (k.polo) l[C.POLO] = k.polo;
      // O Klingo só manda nas marcações quando a conferência do robô é MAIS NOVA que a última já aplicada (VERIFICADO EM)
      // e que a última marcação do polo (MARCADO PELO POLO EM). A rodada "agendas" (12/11/2026) cola de novo a conferência
      // antiga: aí fica o que o polo marcou depois dela.
      const ultimo = [chaveDH_(l[C.VERIF]), chaveDH_(l[C.MARC])].sort().pop();
      const klNovo = !a.antes || !ultimo || chaveDH_(k.verif) > ultimo;
      if (!klNovo) { /* exames e programa ficam como estão */ }
      else if (k.prog && k.prog !== 'A DEFINIR') {
        if (a.antes && texto_(l[C.PROG]) && texto_(l[C.PROG]) !== k.prog) hist.push([agora, l[C.NOME], l[C.CPF], 'PROGRAMA: ' + l[C.PROG], 'PROGRAMA: ' + k.prog, quem, 'pelos exames pedidos no Klingo']);
        l[C.PROG] = k.prog;
      } else if (!texto_(l[C.PROG])) l[C.PROG] = 'A DEFINIR';
      if (k.cons) l[C.CONS] = k.cons;
      if (klNovo) EXAMES.forEach(e => {
        const rv = k.ex[e]; const cur = texto_(l[IDX[e]]);
        if (rv === '?') { if (!cur) l[IDX[e]] = '?'; return; }
        if (rv === '') return;                                                     // robô sem informação: fica o do polo
        if (rv === 'NÃO PEDIDO' && norm_(cur).indexOf('SIM') === 0) return;         // médico não pediu e o polo marcou SIM: fica
        if (SEM_FONTE.indexOf(e) >= 0 && rv !== 'SIM' && cur && cur !== '?') return; // HOLTER/ERGO: marcação do polo fica
        if (cur !== rv) {
          if (a.antes && cur) hist.push([agora, l[C.NOME], l[C.CPF], e + ': ' + cur, e + ': ' + rv, quem, 'conforme o Klingo']);
          l[IDX[e]] = rv;
        }
      });
      l[C.RET] = k.ret; l[C.EVID] = k.evid; l[C.VERIF] = k.verif;
      if (k.temAgenda) { // a ROBÔ traz agenda, disparos e motivos (a KLINGO antiga não trazia)
        // agendamento da planilha do dia vale; sem ele, o agendado à mão pelo polo continua (até faltar/vir)
        if (k.agend || texto_(l[C.AGEND]).indexOf(PELO_POLO) < 0) l[C.AGEND] = k.agend; else agendaDoPolo_(l, k);
        l[C.DISP] = juntarDisparos_(l[C.DISP], k.disp);
        a.motivos = k.tratar;
      }
      a.ja = k.ja;
      a.temRobo = true;
    }
    // 2) aba de cada paciente. Planilha de polo, rodada do robô: quem não veio do robô saiu deste polo/programa no Klingo
    //    (foi para outra planilha) e sai daqui — nunca no ⟳ manual nem com a aba ROBÔ vazia.
    const escopo = md.tipo === 'POLO' && quem === 'Robô do Klingo' && kl.size > 0;
    for (const [cpf, a] of porCpf) {
      if (escopo && !a.temRobo) {
        hist.push([agora, a.linha[C.NOME], a.linha[C.CPF], a.antes, '(saiu desta planilha)', quem, 'no Klingo não é mais deste polo/programa']);
        a.aba = null; continue;
      }
      const l = a.linha;
      const tentAntes = texto_(l[C.TENT]);
      const destino = decidir_(a, cfg);
      if (a.antes && tentAntes !== l[C.TENT]) hist.push([agora, l[C.NOME], l[C.CPF], 'TENTATIVAS: ' + (tentAntes || '0'), 'TENTATIVAS: ' + (l[C.TENT] || '0'), quem, texto_(l[C.DISP])]);
      if (a.antes && destino !== a.antes) {
        const st = status_(l, cfg);
        const dec = decisaoPolo_(l[C.DESF]);
        const daDecisao = dec && (dec.tipo === 'APTO' ? destino === ABA.APTO : dec.tipo === 'NAO' ? destino === ABA.NAO : destino === ABA.REAL);
        const det = daDecisao ? dec.txt + (dec.tipo === 'APTO' && !st.apto ? ' · falta ' + st.faltas.join(', ') : '')
          : destino === ABA.REAL ? texto_(l[C.RET]) || 'JÁ REALIZOU'
          : destino === ABA.TRATAR ? l[C.TRATAR] : destino === ABA.AGEND ? l[C.AGEND]
          : (a.antes === ABA.AGEND ? 'saiu da agenda · ' : '') + (st.ecgNoDia ? 'APTO* — só falta o ECG (fazer no dia do retorno)' : st.apto ? 'exames completos' : 'falta ' + st.faltas.join(', '));
        hist.push([agora, l[C.NOME], l[C.CPF], a.antes, destino, quem, det]);
      }
      a.aba = destino;
    }
    if (novos) hist.push([agora, novos === 1 ? novosNomes[0] : novos + ' pacientes', '', '', 'entraram na planilha', quem,
      novos <= 30 ? novosNomes.join(', ') : 'carga do robô do Klingo']);
    // 3) regrava as 5 abas
    const fim = {}; PACIENTES.forEach(n => { fim[n] = semCpf[n].slice(); });
    for (const a of porCpf.values()) if (a.aba) fim[a.aba].push(a.linha);
    PACIENTES.forEach(n => gravarTab_(sh[n], fim[n], n));
    historico_(ss, hist);
    const p = ss.getSheetByName(ABA.PAINEL);
    if (p) p.getRange(PAINEL_ULTIMA).setValue(`${agora} — ${quem} (${kl.size} pacientes do robô; ${hist.length} registros no histórico)`);
    esconderRobo_(ss);
    toast_(`Reorganizado: NÃO APTOS ${fim[ABA.NAO].length} · APTOS ${fim[ABA.APTO].length} · AGENDADOS ${fim[ABA.AGEND].length} · A TRATAR ${fim[ABA.TRATAR].length} · JÁ REALIZOU ${fim[ABA.REAL].length}`);
  } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------- configurar
function configurarMenu() { configurar(false); }

// Fase A (rápida): cria/apaga abas e passa as linhas de cada aba para o layout novo (lê pelo nome do cabeçalho).
// Fase B (lenta): formata cada aba; cada aba pronta ganha a nota FORMATO e é pulada da próxima vez. Pelo gatilho simples
// (A1) há só 30 s: se o tempo acabar, avisa para escrever o comando de novo (continua de onde parou).
function configurar(soAbas) {
  const t0 = Date.now();
  const ss = SpreadsheetApp.getActive();
  if (/^(Planilha sem título|Untitled spreadsheet)/i.test(ss.getName())) ss.rename('Controle Retorno Cardiologia');
  const existentes = ss.getSheets();
  if (existentes.length === 1 && !ss.getSheetByName(ABA.PAINEL) && /^(P[aá]gina|Sheet|Planilha)\s*\d*$/i.test(existentes[0].getName())) existentes[0].setName(ABA.PAINEL);
  if (!ss.getSheetByName(ABA.PAINEL)) ss.insertSheet(ABA.PAINEL, 0);
  const md = modo_(ss); const geral = md.tipo === 'GERAL';
  // marcações do polo já registradas no HISTÓRICO (botão MOVER, A TRATAR, tentativa à mão): a mais recente de cada CPF
  // preenche a coluna MARCADO PELO POLO EM de quem ainda não tem
  const doPolo = new Map(); const hiA = ss.getSheetByName(ABA.HIST);
  if (!geral && hiA && hiA.getLastRow() > 1) for (const h of hiA.getRange(2, 1, hiA.getLastRow() - 1, HIST_COLS.length).getValues()) {
    const cpf = cpfDig_(h[2]); const quando = texto_(h[0]);
    if (cpf && /^Polo/.test(String(h[5])) && chaveDH_(quando) > chaveDH_(doPolo.get(cpf) || '')) doPolo.set(cpf, quando);
  }
  // fase A (só as abas que ainda não estão no layout novo: a 2ª chamada pula direto para a formatação)
  for (const n of PACIENTES) {
    let s = ss.getSheetByName(n);
    if (s && layoutNovo_(s)) continue;
    const linhas = s && !geral ? lerTab_(s) : [];
    for (const l of linhas) { const q = doPolo.get(cpfDig_(l[C.CPF])); if (q && !texto_(l[C.MARC])) l[C.MARC] = q; }
    if (!s) s = ss.insertSheet(n);
    if (s.getFilter()) s.getFilter().remove();
    if (s.getMaxColumns() < NCOL) s.insertColumnsAfter(s.getMaxColumns(), NCOL - s.getMaxColumns());
    s.getRange(1, 1, 1, s.getMaxColumns()).clearContent();
    s.getRange(1, 1, 1, NCOL).setValues([cabDaAba_(n, geral)]);
    if (!geral) gravarTab_(s, linhas, n);
  }
  const conf = ss.getSheetByName(ANTIGA.CONF); if (conf) ss.deleteSheet(conf);
  let rb = ss.getSheetByName(ABA.ROBO); const kl = ss.getSheetByName(ANTIGA.KLINGO);
  if (geral) { if (rb) ss.deleteSheet(rb); if (kl) ss.deleteSheet(kl); rb = null; }
  else { if (!rb && kl) { kl.setName(ABA.ROBO); rb = kl; } else if (kl) ss.deleteSheet(kl); if (!rb) rb = ss.insertSheet(ABA.ROBO); }
  let hi = ss.getSheetByName(ABA.HIST); if (!hi) hi = ss.insertSheet(ABA.HIST);
  const ordem = [ABA.PAINEL].concat(PACIENTES, [ABA.HIST]);
  const atual = ss.getSheets().map(s => s.getName());
  if (ordem.some((n, i) => atual[i] !== n)) ordem.forEach((n, i) => { const s = ss.getSheetByName(n); ss.setActiveSheet(s); ss.moveActiveSheet(i + 1); });
  if (rb && ss.getSheets().map(s => s.getName()).pop() !== ABA.ROBO) {
    if (rb.isSheetHidden()) rb.showSheet();
    ss.setActiveSheet(rb); ss.moveActiveSheet(ss.getSheets().length);
  }
  if (rb) { desproteger_(rb); rb.getBandings().forEach(b => b.remove()); if (rb.getFilter()) rb.getFilter().remove(); rb.setTabColor(COR[ABA.ROBO][0]); }
  ss.getSheetByName(ABA.PAINEL).setTabColor(COR[ABA.PAINEL][0]);
  // fase B (lenta): HISTÓRICO e as 5 abas; cada uma pronta ganha a nota FORMATO
  const tarefas = [[ABA.HIST, () => formatarHist_(hi), () => hi.getRange(1, 7).getNote() === FORMATO]]
    .concat(PACIENTES.map(n => [n, () => formatarAba_(ss, n, md), () => ss.getSheetByName(n).getRange(1, COL_NOTA).getNote() === FORMATO]));
  for (const [n, fazer, pronta] of tarefas) {
    if (soAbas && pronta()) continue;
    if (soAbas && Date.now() - t0 > LIMITE_MS_) {
      colunasDoModo_(ss); limparComando_(ss); esconderRobo_(ss);
      const falta = tarefas.filter(x => !x[2]()).map(x => x[0]);
      toast_(`Linhas no lugar. Falta formatar: ${falta.join(', ')}. Escreva CONFIGURAR CONTROLE CARDIO de novo na A1.`); return;
    }
    fazer();
  }
  colunasDoModo_(ss);
  esconderRobo_(ss);
  // pelo gatilho simples (A1) há só 30 s: o PAINEL vem num 2º passo (CONFIGURAR PAINEL); pelo menu faz tudo de uma vez
  if (soAbas) { limparComando_(ss); toast_('Abas prontas. Agora escreva CONFIGURAR PAINEL na célula A1 para montar o PAINEL.'); return; }
  painel_(ss.getSheetByName(ABA.PAINEL));
  toast_('Planilha configurada.');
}

function formatarHist_(hi) {
  cabecalho_(hi, HIST_COLS, [130, 280, 120, 170, 170, 150, 500], COR[ABA.HIST][0]); protegerAviso_(hi, 'Histórico automático');
  if (hi.getMaxRows() < MAX_LINHAS) hi.insertRowsAfter(hi.getMaxRows(), MAX_LINHAS - hi.getMaxRows());
  hi.setTabColor(COR[ABA.HIST][0]); hi.getBandings().forEach(b => b.remove());
  hi.getRange(1, 1, MAX_LINHAS, HIST_COLS.length).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false)
    .setHeaderRowColor(COR[ABA.HIST][0]).setFirstRowColor('#ffffff').setSecondRowColor('#f4f7fb');
  hi.getRange(1, 7).setNote(FORMATO);
}

function formatarAba_(ss, n, md) { return semFiltro_(ss.getSheetByName(n), () => formatarAbaCorpo_(ss, n, md)); }
function formatarAbaCorpo_(ss, n, md) {
  const s = ss.getSheetByName(n); const geral = md.tipo === 'GERAL';
  const max = md.tipo === 'POLO' ? MAX_LINHAS_POLO : MAX_LINHAS;
  if (s.getMaxRows() < max) s.insertRowsAfter(s.getMaxRows(), max - s.getMaxRows());
  if (md.tipo === 'POLO' && s.getMaxRows() > max && s.getLastRow() <= max) s.deleteRows(max + 1, s.getMaxRows() - max); // linhas vazias da cópia da Geral
  if (s.getMaxColumns() > NCOL) s.deleteColumns(NCOL + 1, s.getMaxColumns() - NCOL);
  cabecalho_(s, cabDaAba_(n, geral), LARG, COR[n][0]);
  s.setFrozenColumns(3); s.setTabColor(COR[n][0]);
  const lin = max - 1;
  // linhas zebradas + altura maior + nome em negrito (as cores dos exames continuam por cima)
  s.getBandings().forEach(b => b.remove());
  s.getRange(2, 1, lin, NCOL).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false).setFirstRowColor('#ffffff').setSecondRowColor('#f4f7fb');
  s.setRowHeights(2, lin, 26);
  s.getRange(2, 1, lin, NCOL).setVerticalAlignment('middle').clearDataValidations();
  s.getRange(2, 1, lin, 1).setFontWeight('bold').setFontColor('#263238');
  s.getRange(2, C.SIT + 1, lin, 1).setFontWeight('bold');
  if (!geral) s.getRange(2, C.ACAO + 1, lin, 1).clearContent().removeCheckboxes(); // caixinha antiga → lista ▾ MOVER P/ (17/11/2026)
  if (!geral) validacoesAba_(s, n);
  s.getRange(2, C.EVID + 1, lin, 1).setWrap(false);
  s.getRange(2, C.CONS + 1, lin, 1).setNumberFormat('dd/mm/yyyy');
  s.getRange(2, C.VERIF + 1, lin, 2).setNumberFormat('dd/mm/yyyy hh:mm');
  s.getRange(2, C.ACAO + 1, lin, 2).setHorizontalAlignment('center');
  s.getRange(2, IDX.RX + 1, lin, 6).setHorizontalAlignment('center').setFontSize(9);
  s.getRange(2, C.AGEND + 1, lin, 2).setFontSize(9);
  s.getRange(2, C.TRATAR + 1, lin, 2).setFontSize(9);
  // cores
  const P = L_(C.PROG + 1); const B = L_(C.SIT + 1); const D = L_(C.TENT + 1);
  const ex = s.getRange(2, IDX.RX + 1, lin, 6); const sit = s.getRange(2, C.SIT + 1, lin, 1); const acao = s.getRange(2, C.ACAO + 1, lin, 1);
  const tent = s.getRange(2, C.TENT + 1, lin, 1); const cinza = s.getRange(2, IDX.ECTT + 1, lin, 3);
  const cf = () => SpreadsheetApp.newConditionalFormatRule();
  const regras = [
    cf().whenFormulaSatisfied(F_(`=AND($${P}2="RISCO CIRÚRGICO",$A2<>"")`)).setBackground('#eeeeee').setFontColor('#999999').setRanges([cinza]).build(),
    cf().whenFormulaSatisfied(F_(`=AND($${P}2="ADULTO",$A2<>"")`)).setBackground('#eeeeee').setFontColor('#999999').setRanges([s.getRange(2, IDX.RX + 1, lin, 1)]).build(),
    cf().whenTextStartsWith('SIM').setBackground('#c8e6c9').setFontColor('#1b5e20').setRanges([ex]).build(),
    cf().whenTextEqualTo('NÃO PEDIDO').setBackground('#f3e5f5').setFontColor('#6a1b9a').setRanges([ex]).build(),
    cf().whenTextEqualTo('NÃO').setBackground('#ffcdd2').setFontColor('#b71c1c').setRanges([ex]).build(),
    cf().whenTextEqualTo('VENCIDO').setBackground('#ffccbc').setFontColor('#bf360c').setRanges([ex]).build(),
    cf().whenTextEqualTo('?').setBackground('#fff59d').setFontColor('#5d4037').setRanges([ex]).build(),
    cf().whenTextStartsWith('✅').setBackground('#a5d6a7').setBold(true).setRanges([sit]).build(),
    cf().whenTextStartsWith('❌').setFontColor('#b71c1c').setRanges([sit]).build(),
    cf().whenTextStartsWith('⚠').setBackground('#ffe0b2').setFontColor('#e65100').setRanges([sit]).build(),
    cf().whenTextStartsWith('✔').setBackground('#bbdefb').setFontColor('#0d47a1').setRanges([sit]).build(),
    cf().whenTextStartsWith('✋').setBackground('#fff9c4').setFontColor('#6d4c41').setBold(true).setRanges([sit]).build(),
    cf().whenTextStartsWith('📅').setBackground('#e1bee7').setFontColor('#4a148c').setRanges([sit]).build(),
    cf().whenTextStartsWith('1 ').setBackground('#fff9c4').setFontColor('#5d4037').setRanges([tent]).build(),
    cf().whenTextStartsWith('2 ').setBackground('#ffe0b2').setFontColor('#e65100').setRanges([tent]).build(),
    cf().whenFormulaSatisfied(F_(`=IFERROR(VALUE(LEFT($${D}2,FIND(" ",$${D}2&" ")-1))>=3,FALSE)`)).setBackground('#ffcdd2').setFontColor('#b71c1c').setBold(true).setRanges([tent]).build(),
  ];
  // ▾ MOVER P/ (todas as abas) com a cor clara da aba; na APTOS, o 📅 AGENDAR P/ (DATA) em lilás
  if (!geral) regras.unshift(cf().whenFormulaSatisfied(F_('=$A2<>""')).setBackground(COR[n][1]).setRanges([acao]).build());
  if (n === ABA.APTO && !geral) regras.unshift(cf().whenFormulaSatisfied(F_('=$A2<>""')).setBackground('#f3e5f5').setRanges([s.getRange(2, C.AGEND + 1, lin, 1)]).build());
  s.setConditionalFormatRules(regras);
  tirarAvisos_(s);
  if (!geral && !temCadeado_(s)) {
    protegerAviso_(s.getRange(2, C.SIT + 1, lin, 1), 'SITUAÇÃO é calculada sozinha');
    if (n === ABA.APTO) protegerAviso_(s.getRange(2, C.DISP + 1, lin, 1), 'DISPAROS vêm das Envios (robô)'); // AGENDAMENTO = 📅 AGENDAR P/ na APTOS
    else protegerAviso_(s.getRange(2, C.AGEND + 1, lin, 2), 'AGENDAMENTO e DISPAROS vêm das planilhas do dia e das Envios (robô)');
    protegerAviso_(s.getRange(2, C.TRATAR + 1, lin, 2), 'A TRATAR e DESFECHO: robô e lista ▾ MOVER P/');
    protegerAviso_(s.getRange(2, C.EVID + 1, lin, 2), 'Coluna do robô do Klingo');
  }
  s.getRange(1, COL_NOTA).setNote(FORMATO);
}

// refaz só o PAINEL (escrever CONFIGURAR PAINEL na A1 de qualquer aba, ou pelo menu)
function refazerPainel() {
  painel_(SpreadsheetApp.getActive().getSheetByName(ABA.PAINEL));
  toast_('PAINEL pronto.');
}

// ---------------------------------------------------------------- planilha de POLO (cópia da Geral)
// Fica só com os pacientes daquele polo e programa ("A DEFINIR" vai para a de Risco) e esconde as colunas que sobram.
function configurarPolo(polo, prog, geralId) {
  const ss = SpreadsheetApp.getActive();
  gravarModo_(ss, `POLO|${polo}|${prog}|${geralId || ''}`);
  ss.rename(`${polo} - ${nomeProg_(prog)}`);
  const daqui = l => norm_(l[C.POLO]) === norm_(polo) &&
    (norm_(l[C.PROG]) === norm_(prog) || (prog !== 'ADULTO' && (!texto_(l[C.PROG]) || norm_(l[C.PROG]) === 'A DEFINIR')));
  const cpfs = new Set();
  for (const n of PACIENTES) {
    const sh = ss.getSheetByName(n); if (!sh) continue;
    const ficam = lerTab_(sh).filter(daqui);
    ficam.forEach(l => cpfs.add(cpfDig_(l[C.CPF])));
    gravarTab_(sh, ficam, n);
  }
  const rb = ss.getSheetByName(ABA.ROBO) || ss.getSheetByName(ANTIGA.KLINGO);
  if (rb && rb.getLastRow() > 1) { const iCpf = rb.getRange(1, 1, 1, rb.getLastColumn()).getValues()[0].indexOf('CPF'); if (iCpf >= 0) filtrarAba_(rb, rb.getLastColumn(), l => cpfs.has(cpfDig_(l[iCpf]))); }
  const h = ss.getSheetByName(ABA.HIST); if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, HIST_COLS.length).clearContent();
  historico_(ss, [[agora_(), `${cpfs.size} pacientes`, '', '', 'planilha do polo', 'Montagem', `${polo} · ${nomeProg_(prog)} (separada da Geral)`]]);
  colunasDoModo_(ss);
  limparComando_(ss);
  toast_(`Planilha de ${polo} · ${nomeProg_(prog)}: ${cpfs.size} pacientes. Agora escreva CONFIGURAR PAINEL na A1.`);
}

// ---------------------------------------------------------------- GERAL: junta as 4 planilhas dos polos (só leitura)
function configurarGeral(ids) {
  const ss = SpreadsheetApp.getActive();
  if (ids.length !== 4) { toast_('CONFIGURAR GERAL precisa dos 4 ids: Samambaia Risco, Samambaia Adulto, Sobradinho Risco, Sobradinho Adulto.'); return; }
  gravarModo_(ss, 'GERAL|' + ids.join(','));
  for (const nome of [ANTIGA.CONF, ANTIGA.KLINGO, ABA.ROBO]) { const s = ss.getSheetByName(nome); if (s) ss.deleteSheet(s); }
  for (const n of PACIENTES) {
    let s = ss.getSheetByName(n); if (!s) s = ss.insertSheet(n);
    if (s.getMaxColumns() < NCOL) s.insertColumnsAfter(s.getMaxColumns(), NCOL - s.getMaxColumns());
    s.getRange(2, 1, s.getMaxRows() - 1, s.getMaxColumns()).clearContent().clearDataValidations();
    s.getRange(1, 1, 1, NCOL).setValues([cabDaAba_(n, true)]);
    gravarJuncao_(s, formulaJunta_(ids, n, `A2:${L_(NCOL)}3000`, NCOL));
    // na Geral ninguém digita: escrever por cima quebraria a junção (aviso "Pense bem!")
    tirarAvisos_(s);
    protegerAviso_(s.getRange(2, 1, s.getMaxRows() - 1, NCOL), 'Geral: só leitura — edite na planilha do polo');
  }
  const h = ss.getSheetByName(ABA.HIST);
  h.getRange(2, 1, h.getMaxRows() - 1, HIST_COLS.length).clearContent();
  h.getRange('A2').setFormula(formulaJunta_(ids, ABA.HIST, 'A2:G5000', 7));
  colunasDoModo_(ss);
  limparComando_(ss);
  toast_('Geral ligada às 4 planilhas dos polos. Se aparecer "Permitir acesso" nas abas, clique uma vez. Depois: CONFIGURAR PAINEL.');
}

// diagnóstico (rodar pelo editor da Geral): fórmula da A2, filtro e proteções de cada aba; refaz a junção que faltar
function diagnosticoGeral() {
  const ss = SpreadsheetApp.getActive(); const md = modo_(ss); const out = [`modo ${md.tipo} · ids ${(md.ids || []).length}`];
  for (const n of PACIENTES) {
    const s = ss.getSheetByName(n); if (!s) { out.push(`${n}: SEM ABA`); continue; }
    const f = s.getRange('A2').getFormula(); const fl = s.getFilter();
    const crit = fl ? Array.from({ length: NCOL }, (_, i) => fl.getColumnFilterCriteria(i + 1) ? L_(i + 1) : '').filter(Boolean).join(',') : '';
    out.push(`${n}: A2 ${f ? f.length + ' car.' : 'SEM FÓRMULA'} · últ. linha ${s.getLastRow()} · filtro ${fl ? fl.getRange().getA1Notation() + (crit ? ' critérios em ' + crit : ' sem critério') : 'não'} · proteções ${s.getProtections(SpreadsheetApp.ProtectionType.SHEET).length}+${s.getProtections(SpreadsheetApp.ProtectionType.RANGE).length}`);
    if (md.tipo === 'GERAL' && !f) {
      try { gravarJuncao_(s, formulaJunta_(md.ids, n, `A2:${L_(NCOL)}3000`, NCOL)); SpreadsheetApp.flush(); out.push(`   regravada: ${s.getRange('A2').getFormula().length} car. · últ. linha ${s.getLastRow()}`); }
      catch (err) { out.push(`   ERRO ao regravar: ${err.message}`); }
    }
  }
  Logger.log(out.join('\n'));
}

// diagnóstico (rodar pelo editor): em cada aba, quais colunas da linha 2 têm validação e com que valores; e os
// PROGRAMAS que o robô colou na ROBÔ (valor fora da lista quebra a gravação das abas)
function diagnosticoValidacao() {
  const ss = SpreadsheetApp.getActive(); const out = [];
  for (const s of ss.getSheets()) {
    const n = Math.min(s.getMaxColumns(), 30);
    const v = s.getRange(2, 1, 1, n).getDataValidations()[0];
    const com = v.map((r, i) => r ? `${L_(i + 1)}:${r.getCriteriaType()}${r.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST ? '[' + r.getCriteriaValues()[0].join('/') + ']' : ''}` : '').filter(Boolean);
    out.push(`${s.getName()} (${s.getMaxRows()}×${s.getMaxColumns()}, últ. ${s.getLastRow()}): ${com.join(' ') || 'sem validação na linha 2'}`);
  }
  const rb = ss.getSheetByName(ABA.ROBO);
  if (rb && rb.getLastRow() > 1) {
    const cab = rb.getRange(1, 1, 1, rb.getLastColumn()).getValues()[0]; const ip = cab.indexOf(R_COLS.PROG);
    if (ip >= 0) { const cont = {}; rb.getRange(2, ip + 1, rb.getLastRow() - 1, 1).getValues().forEach(x => { const k = JSON.stringify(x[0]); cont[k] = (cont[k] || 0) + 1; }); out.push('ROBÔ PROGRAMA: ' + JSON.stringify(cont)); }
  }
  Logger.log(out.join('\n'));
}

// ---- restauração de uma aba de pacientes (administração, pelo editor): 1) prepararRestauracao cria a aba RESTAURAR
// com o cabeçalho; 2) o robô cola as linhas nela (colar fora das abas de pacientes não dispara nada); 3) restaurarJaRealizou
// passa as linhas para a JÁ REALIZOU (as que já estão lá com outro CPF ficam), apaga a RESTAURAR e reorganiza.
// Usado em 16/11/2026: a JÁ REALIZOU da Samambaia Risco ficou vazia (coluna apagada → validação no lugar errado).
const ABA_RESTAURAR = 'RESTAURAR';
function prepararRestauracao() {
  const ss = SpreadsheetApp.getActive(); let s = ss.getSheetByName(ABA_RESTAURAR);
  if (!s) s = ss.insertSheet(ABA_RESTAURAR, ss.getSheets().length);
  s.clear(); if (s.getMaxColumns() < NCOL) s.insertColumnsAfter(s.getMaxColumns(), NCOL - s.getMaxColumns());
  s.getRange(1, 1, 1, NCOL).setValues([COLS]);
  Logger.log('aba RESTAURAR pronta em ' + ss.getName());
}
// 16/11/2026: JÁ REALIZOU da Samambaia Risco (backup de 13/11 08:42). 17/11/2026: NÃO APTOS da Sobradinho Risco (backup
// de 17/11 10:11; a gravação de 11:23 parou no meio por causa do filtro na aba). O código com as linhas embutidas
// (240 mil caracteres) o editor não salvou: as linhas vão sempre pela aba RESTAURAR.
function restaurarJaRealizou() { restaurarAba_(ABA.REAL, 'Restauração JÁ REALIZOU'); }
// 'Robô do Klingo': reorganiza com a ROBÔ já colada (quem não está nela sai desta planilha, como na rodada do robô)
function restaurarNaoAptos() { restaurarAba_(ABA.NAO, 'Robô do Klingo'); }
function restaurarAba_(aba, quem) {
  const ss = SpreadsheetApp.getActive(); const src = ss.getSheetByName(ABA_RESTAURAR);
  if (!src) throw new Error('sem a aba RESTAURAR (rode prepararRestauracao e cole as linhas)');
  const novas = lerTab_(src); if (!novas.length) throw new Error('a aba RESTAURAR está vazia');
  const sh = ss.getSheetByName(aba);
  const lock = LockService.getDocumentLock(); lock.waitLock(30000);
  try {
    validacoesAba_(sh, aba);
    // ficam as linhas que estão na aba hoje e não vieram do backup (ex.: paciente que entrou depois dele)
    const cpfs = new Set(novas.map(l => cpfDig_(l[C.CPF])));
    const ficam = lerTab_(sh).filter(l => cpfDig_(l[C.CPF]) && !cpfs.has(cpfDig_(l[C.CPF])) && texto_(l[C.POLO]));
    gravarTab_(sh, ficam.concat(novas), aba);
    historico_(ss, [[agora_(), novas.length + ' pacientes', '', '', aba + ' restaurada', 'Admin (restauração)',
      `linhas do backup coladas na aba RESTAURAR (+${ficam.length} que já estavam na aba e não estavam no backup)`]]);
  } finally { lock.releaseLock(); }
  ss.deleteSheet(src); SpreadsheetApp.flush();
  Logger.log(`restauradas ${novas.length} linhas; ${aba} com ${sh.getLastRow() - 1} · filtro: ${sh.getFilter() ? 'sim' : 'não'}`);
  reorganizar(quem);
  Logger.log('reorganizado: ' + ss.getSheetByName(ABA.PAINEL).getRange(PAINEL_ULTIMA).getDisplayValue() + ` · ${aba} ${sh.getLastRow() - 1} · filtro: ${sh.getFilter() ? 'sim' : 'não'}`);
}

// Geral: grava a fórmula de junção na A2. Filtro com critério escondendo a linha 2 impede a fórmula de matriz (o Google
// descarta a fórmula sem erro: a aba APTOS da Geral ficou vazia assim em 13/11/2026). Tira o filtro e recria sem critério.
function gravarJuncao_(s, formula) {
  if (s.getFilter()) s.getFilter().remove();
  s.getRange('A2').setFormula(formula);
  s.getRange(1, 1, s.getMaxRows(), NCOL).createFilter();
}

// VSTACK das 4 planilhas (IMPORTRANGE), sem linhas vazias. Abas de pacientes sem a coluna AÇÃO, em ordem A–Z (NÃO APTOS
// e APTOS: 1ª CONSULTA mais antiga primeiro, depois nome); histórico: mais recente primeiro.
function formulaJunta_(ids, aba, faixa, ncol) {
  const imp = ids.map(id => `IMPORTRANGE("${id}","'${aba}'!${faixa}")`).join(',');
  if (aba === ABA.HIST) return F_(`=IFERROR(LET(x,VSTACK(${imp}),SORT(FILTER(x,INDEX(x,0,1)<>""),1,FALSE)),"")`);
  const resto = Array.from({ length: ncol - 3 }, (_, i) => i + 4).join(',');
  const ordem = POR_DATA.indexOf(aba) >= 0 ? `${C.CONS + 1},TRUE,1,TRUE` : '1,TRUE';
  return F_(`=IFERROR(ARRAYFORMULA(LET(x,VSTACK(${imp}),f,FILTER(x,INDEX(x,0,1)<>""),` +
    `SORT(HSTACK(CHOOSECOLS(f,1,2),IF(INDEX(f,0,1)="","",""),CHOOSECOLS(f,${resto})),${ordem}))),"")`);
}

// colunas visíveis conforme a aba e o modo
function colunasDoModo_(ss) {
  const md = modo_(ss);
  for (const n of PACIENTES) {
    const s = ss.getSheetByName(n); if (!s) continue;
    s.showColumns(1, Math.min(s.getMaxColumns(), NCOL));
    const ocultas = OCULTAS[n].slice(); if (md.tipo === 'GERAL' && ocultas.indexOf('ACAO') < 0) ocultas.push('ACAO');
    for (const k of ocultas) s.hideColumns(C[k] + 1);
    if (md.tipo === 'POLO') { s.hideColumns(C.POLO + 1, 2); if (md.prog !== 'ADULTO') s.hideColumns(IDX.ECTT + 1, 3); else s.hideColumns(IDX.RX + 1); }
  }
}

function filtrarAba_(sh, ncol, fica) {
  const n = sh.getLastRow() - 1; if (n < 1) return;
  const v = sh.getRange(2, 1, n, ncol).getValues(); const f = v.filter(fica);
  sh.getRange(2, 1, n, ncol).clearContent();
  if (f.length) sh.getRange(2, 1, f.length, ncol).setValues(f);
}

// apaga o comando escrito na A1 do PAINEL (as outras abas têm o cabeçalho na A1 e o configurar o reescreve)
function limparComando_(ss) { const a1 = ss.getSheetByName(ABA.PAINEL).getRange('A1'); if (/CONFIGURAR|ABRIR ROB/i.test(String(a1.getValue()))) a1.setValue(''); }

// regrava a fórmula da SITUAÇÃO nas linhas que já existem (ex.: depois de mudar o lugar da configuração)
function formulasSituacao_(ss) {
  if (modo_(ss).tipo === 'GERAL') return; // na Geral as abas vêm prontas das planilhas dos polos
  for (const n of PACIENTES) {
    const s = ss.getSheetByName(n); if (!s) continue; const q = s.getLastRow() - 1;
    if (q > 0) s.getRange(2, C.SIT + 1, q, 1).setFormulaR1C1(formulaDaAba_(n));
  }
}

function cabecalho_(s, cab, larg, cor) {
  s.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setFontColor('#ffffff').setBackground(cor || '#1f4e78')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  s.setFrozenRows(1); s.setRowHeight(1, 36);
  (larg || []).forEach((w, i) => s.setColumnWidth(i + 1, w));
  if (s.getFilter() && s.getFilter().getRange().getNumColumns() !== cab.length) s.getFilter().remove();
  if (!s.getFilter()) s.getRange(1, 1, Math.max(s.getMaxRows(), 2), cab.length).createFilter();
}

// as proteções de verdade (tabela ACESSOS) têm a descrição começando com o cadeado: o configurar não mexe nelas
function desproteger_(s) {
  for (const tipo of [SpreadsheetApp.ProtectionType.RANGE, SpreadsheetApp.ProtectionType.SHEET])
    for (const p of s.getProtections(tipo)) if (p.canEdit() && p.getDescription().indexOf(CADEADO) !== 0) p.remove();
}
function tirarAvisos_(s) { for (const p of s.getProtections(SpreadsheetApp.ProtectionType.RANGE)) if (p.canEdit() && p.getDescription().indexOf(CADEADO) !== 0) p.remove(); }
function temCadeado_(s) { return s.getProtections(SpreadsheetApp.ProtectionType.SHEET).some(p => p.getDescription().indexOf(CADEADO) === 0); }

// aviso "Pense bem!" (só quando a aba ainda não tem a proteção de verdade)
function protegerAviso_(alvo, descricao) {
  const s = alvo.getSheet ? alvo.getSheet() : alvo;
  if (temCadeado_(s)) return;
  for (const tipo of [SpreadsheetApp.ProtectionType.RANGE, SpreadsheetApp.ProtectionType.SHEET])
    for (const p of s.getProtections(tipo)) if (p.getDescription() === descricao && p.canEdit()) p.remove();
  const prot = alvo.protect(); prot.setDescription(descricao); prot.setWarningOnly(true);
}

// ---------------------------------------------------------------- ACESSOS: quem edita o quê (13/11/2026)
// Proteção de verdade do Google (não é só aviso): cada aba tem a sua lista de quem pode editar. A tabela fica na Geral (aba
// ACESSOS, só administradores); a caixinha "✔ APLICAR" aplica nas 4 planilhas dos polos e na Geral.
//   - administradores (ADMIN marcado + a conta dona) editam tudo;
//   - nas abas de pacientes dos polos: só quem está marcado naquela aba/planilha (PLANILHA = TODAS vale para as 4);
//     as colunas do robô e das fórmulas e o cabeçalho continuam só para administradores;
//   - HISTÓRICO, ROBÔ e ACESSOS: só administradores (ninguém mais edita, apaga linha ou apaga a aba);
//   - PAINEL: só administradores, menos ⟳ (B3), filtros (C5, E5) e busca (C16), liberados para todos.
// Os botões continuam funcionando para quem só edita uma aba porque o gatilho instalável roda como a conta dona.
const ACESSOS = 'ACESSOS';
const CADEADO = '🔒 ';
const AC_APLICAR = 'B2'; const AC_STATUS = 'C2'; const AC_CAB = 4; const AC_LINHAS = 200;
const AC_COLS = ['E-MAIL', 'NOME', 'PLANILHA', 'ADMIN'].concat(PACIENTES, ['OBSERVAÇÃO']);
const AC_PLANILHAS = ['TODAS', 'Samambaia Risco', 'Samambaia Adulto', 'Sobradinho Risco', 'Sobradinho Adulto', 'Geral'];
// colunas do robô/fórmula (1ª coluna, quantas): SITUAÇÃO · AGENDAMENTO..POLO · 1ª CONSULTA · RETORNO · A TRATAR..MARCADO
const BLOCOS_ROBO = [[C.SIT + 1, 1], [C.AGEND + 1, 4], [C.CONS + 1, 1], [C.RET + 1, 1], [C.TRATAR + 1, 5]];
const nomePlanilha_ = (polo, prog) => `${polo} ${prog === 'ADULTO' ? 'Adulto' : 'Risco'}`;

function lerAcessos_(sh) {
  const n = sh.getLastRow() - AC_CAB; if (n < 1) return [];
  return sh.getRange(AC_CAB + 1, 1, n, AC_COLS.length).getValues().map(l => {
    const abas = new Set(PACIENTES.filter((a, i) => l[4 + i] === true));
    return { email: String(l[0] || '').trim().toLowerCase(), nome: texto_(l[1]), planilha: texto_(l[2]) || 'TODAS', admin: l[3] === true, abas: abas };
  }).filter(x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x.email));
}

// administradores: a conta dona + ADMIN marcado na tabela da Geral (na planilha do polo, lida pelo id da Geral)
function adminsDe_(ss) {
  const out = new Set([String(Session.getEffectiveUser().getEmail() || '').toLowerCase()]);
  try {
    const md = modo_(ss);
    const g = md.tipo === 'GERAL' ? ss : md.geral ? SpreadsheetApp.openById(md.geral) : null;
    const sh = g && g.getSheetByName(ACESSOS);
    if (sh) lerAcessos_(sh).filter(x => x.admin).forEach(x => out.add(x.email));
  } catch (err) { /* sem a Geral: só a conta dona */ }
  return [...out].filter(Boolean);
}

// protege o alvo (aba ou faixa) para só "editores" editarem; livres = faixas que qualquer editor do arquivo pode mexer
function travar_(alvo, editores, desc, livres, erros) {
  const p = alvo.protect().setDescription((CADEADO + desc).slice(0, 250));
  if (livres && livres.length) p.setUnprotectedRanges(livres);
  const eu = Session.getEffectiveUser(); const euEm = String(eu.getEmail() || '').toLowerCase();
  p.addEditor(eu);
  p.removeEditors(p.getEditors().map(u => u.getEmail()).filter(em => em && em.toLowerCase() !== euEm));
  if (p.canDomainEdit()) p.setDomainEdit(false);
  const outros = [...new Set(editores)].filter(em => em && em !== euEm);
  if (outros.length) {
    try { p.addEditors(outros); } catch (err) {
      for (const em of outros) { try { p.addEditor(em); } catch (e2) { erros.push(`${em}: ${e2.message}`); } }
    }
  }
  return p;
}

// HISTÓRICO, ROBÔ e ACESSOS só para administradores (na instalação do gatilho, antes de a tabela existir)
function protegerFixas_(ss, admins) {
  let n = 0; const erros = [];
  for (const nome of [ABA.HIST, ABA.ROBO, ACESSOS]) {
    const s = ss.getSheetByName(nome); if (!s) continue;
    for (const tipo of [SpreadsheetApp.ProtectionType.RANGE, SpreadsheetApp.ProtectionType.SHEET]) for (const p of s.getProtections(tipo)) if (p.canEdit()) p.remove();
    travar_(s, admins, `${nome}: só administradores`, null, erros); n++;
  }
  return n;
}

// as 4 planilhas dos polos (pelos ids da Geral) e a própria Geral
function planilhasAlvo_(ss, md) {
  return PLANILHAS_POLO.map(([pl, pg], i) => ({ nome: nomePlanilha_(pl, pg), id: md.ids[i], polo: true }))
    .concat([{ nome: 'Geral', id: ss.getId(), polo: false }])
    .map(a => ({ ...a, ss: a.id === ss.getId() ? ss : SpreadsheetApp.openById(a.id) }));
}

// cria (ou completa) a aba ACESSOS na Geral, com quem hoje é editor de cada planilha (todas as abas marcadas: nada muda
// até um administrador desmarcar e clicar em APLICAR)
function configurarAcessos_(ss) {
  const md = modo_(ss);
  limparComando_(ss);
  if (md.tipo !== 'GERAL') { toast_('A tabela ACESSOS fica na planilha Geral (escreva CONFIGURAR ACESSOS na A1 do PAINEL de lá).'); return; }
  let sh = ss.getSheetByName(ACESSOS);
  if (!sh) sh = ss.insertSheet(ACESSOS, ss.getSheets().length);
  if (sh.getMaxRows() < AC_CAB + AC_LINHAS) sh.insertRowsAfter(sh.getMaxRows(), AC_CAB + AC_LINHAS - sh.getMaxRows());
  if (sh.getMaxColumns() < AC_COLS.length) sh.insertColumnsAfter(sh.getMaxColumns(), AC_COLS.length - sh.getMaxColumns());
  const azul = COR[ABA.PAINEL][0];
  sh.getRange(1, 1, 1, AC_COLS.length).breakApart();
  sh.getRange(1, 1, 1, AC_COLS.length).merge().setValue('🔐  ACESSOS — quem pode editar o quê (só administradores mexem nesta aba)')
    .setBackground(azul).setFontColor('#ffffff').setFontWeight('bold').setFontSize(13);
  sh.setRowHeight(1, 36); sh.setRowHeight(2, 30); sh.setRowHeight(3, 44);
  sh.getRange('A2').setValue('✔ APLICAR ▸').setFontWeight('bold').setHorizontalAlignment('right');
  sh.getRange(AC_APLICAR).insertCheckboxes().setValue(false).setBackground('#fff59d');
  sh.getRange(2, 3, 1, AC_COLS.length - 2).breakApart(); sh.getRange(2, 3, 1, AC_COLS.length - 2).merge().setFontColor('#37474f');
  sh.getRange(3, 1, 1, AC_COLS.length).breakApart();
  sh.getRange(3, 1, 1, AC_COLS.length).merge().setWrap(true).setFontSize(9).setFontColor('#546e7a').setValue(
    'Uma linha por pessoa e planilha. Marque as abas que ela pode editar (PLANILHA = TODAS vale para as 4 dos polos). ADMIN edita tudo e mexe nesta aba. ' +
    'A pessoa precisa estar compartilhada como Editor na planilha/pasta. Depois de mudar, marque ✔ APLICAR (aplica nas 5 planilhas, leva 1–3 min). ' +
    'Colunas do robô, fórmulas, HISTÓRICO e ROBÔ são sempre só dos administradores.');
  [280, 200, 160, 70, 100, 80, 100, 90, 110, 260].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  if (sh.getFilter()) sh.getFilter().remove();
  sh.setFrozenRows(AC_CAB); sh.setTabColor(azul);
  sh.getRange(AC_CAB, 1, 1, AC_COLS.length).setValues([AC_COLS]).setBackground(azul).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(AC_CAB + 1, 3, AC_LINHAS, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(AC_PLANILHAS, true).setAllowInvalid(false).build());
  sh.getRange(AC_CAB + 1, 4, AC_LINHAS, 1 + PACIENTES.length).insertCheckboxes();
  // pré-preenchimento com os editores de hoje
  const ja = new Set(lerAcessos_(sh).map(x => x.email));
  const dono = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  const tudo = PACIENTES.map(() => true); const nada = PACIENTES.map(() => false);
  const novos = []; const erros = [];
  if (dono && !ja.has(dono)) novos.push([dono, 'conta dona (robô)', 'TODAS', true].concat(tudo, ['administradora']));
  const porEmail = new Map();
  for (const a of planilhasAlvo_(ss, md)) {
    try { for (const u of a.ss.getEditors()) { const em = String(u.getEmail() || '').toLowerCase(); if (!em || em === dono) continue; if (!porEmail.has(em)) porEmail.set(em, new Set()); porEmail.get(em).add(a.nome); } }
    catch (err) { erros.push(`${a.nome}: ${err.message}`); }
  }
  for (const [em, pls] of porEmail) {
    if (ja.has(em)) continue;
    const polos = [...pls].filter(n => n !== 'Geral');
    if (polos.length === 4) novos.push([em, '', 'TODAS', false].concat(tudo, ['editor de todas hoje']));
    else if (polos.length) for (const n of polos) novos.push([em, '', n, false].concat(tudo, ['editor hoje']));
    else novos.push([em, '', 'Geral', false].concat(nada, ['só na Geral (lá ninguém edita as abas)']));
  }
  // as caixinhas vazias (FALSE) contam no getLastRow: a tabela é reescrita compacta, das linhas com e-mail para baixo
  // (e recolhe linhas que tenham ficado depois das AC_LINHAS)
  const fim = Math.max(sh.getLastRow(), AC_CAB + AC_LINHAS);
  const todas = sh.getRange(AC_CAB + 1, 1, fim - AC_CAB, AC_COLS.length).getValues().filter(l => texto_(l[0])).concat(novos);
  const vazia = () => ['', '', '', false].concat(nada, ['']);
  const n = Math.max(AC_LINHAS, todas.length);
  sh.getRange(AC_CAB + 1, 1, n, AC_COLS.length).setValues(Array.from({ length: n }, (_, i) => todas[i] || vazia()));
  if (fim > AC_CAB + n) sh.getRange(AC_CAB + n + 1, 1, fim - AC_CAB - n, AC_COLS.length).clearContent().clearDataValidations();
  travar_(sh, adminsDe_(ss), `${ACESSOS}: só administradores`, null, erros);
  sh.getRange(AC_STATUS).setValue(`Tabela montada em ${agora_()} com ${novos.length} linha(s) nova(s). Nada foi aplicado ainda: revise e marque ✔ APLICAR.` + (erros.length ? ' · ' + erros.join('; ') : ''));
  ss.setActiveSheet(sh);
  toast_(`ACESSOS: ${novos.length} linha(s) nova(s). Revise e marque ✔ APLICAR.`);
}

// rodar pelo editor da Geral (node ..\acesso-google\sheets.mjs executar <geralScript> aplicarAcessosAgora): o mesmo que marcar ✔ APLICAR.
// (17/11/2026: colar "TRUE" pelo robô entra como TEXTO e não dispara o APLICAR)
function aplicarAcessosAgora() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(ACESSOS); if (!sh || modo_(ss).tipo !== 'GERAL') throw new Error('rodar só na Geral');
  sh.getRange(AC_APLICAR).setValue(false);
  aplicarAcessos_(ss);
  Logger.log(String(sh.getRange(AC_STATUS).getValue()));
}

// Em partes (17/11/2026): as 5 planilhas passaram dos 6 min do Google. Cada chamada faz as planilhas que cabem em ~4 min,
// guarda a próxima (propriedade PROP_ACESSOS) e pede para marcar ✔ APLICAR de novo (ou rodar aplicarAcessosAgora de novo).
const PROP_ACESSOS = 'acessosProxima';
function aplicarAcessos_(ss) {
  const t0 = Date.now(); const md = modo_(ss);
  const sh = ss.getSheetByName(ACESSOS); if (!sh || md.tipo !== 'GERAL') return;
  const props = PropertiesService.getDocumentProperties();
  const ini = +(props.getProperty(PROP_ACESSOS) || 0);
  sh.getRange(AC_STATUS).setValue(`Aplicando… (${agora_()})${ini ? ' — continuando da planilha ' + (ini + 1) + ' de 5' : ''}`); SpreadsheetApp.flush();
  const tab = lerAcessos_(sh); const admins = adminsDe_(ss); const erros = []; let n = 0;
  const alvos = planilhasAlvo_(ss, md);
  for (let i = ini; i < alvos.length; i++) {
    const a = alvos[i];
    if (i > ini && Date.now() - t0 > 240000) {
      props.setProperty(PROP_ACESSOS, String(i));
      const msg = `PARCIAL em ${agora_()}: feitas ${alvos.slice(0, i).map(x => x.nome).join(', ')}; faltam ${alvos.slice(i).map(x => x.nome).join(', ')}. ` +
        'Marque ✔ APLICAR de novo para continuar (o Google só deixa rodar 6 min por vez).' + (erros.length ? ` · ATENÇÃO: ${[...new Set(erros)].join('; ')}` : '');
      sh.getRange(AC_STATUS).setValue(msg.slice(0, 2000)); toast_('Acessos: parte aplicada — marque ✔ APLICAR de novo para continuar.');
      return;
    }
    const libera = aba => tab.filter(x => !x.admin && (x.planilha === 'TODAS' || x.planilha === a.nome) && x.abas.has(aba)).map(x => x.email);
    try {
      n += protegerPlanilha_(a.ss, a.polo, admins, libera, erros);
      if (a.polo) historico_(a.ss, [[agora_(), '(acessos)', '', '', 'acessos aplicados', `Admin${EDITOR_ ? ' · ' + EDITOR_ : ''}`,
        PACIENTES.map(x => `${x}: ${libera(x).join(', ') || 'só admins'}`).join(' | ').slice(0, 1000)]]);
    } catch (err) { erros.push(`${a.nome}: ${err.message}`); }
  }
  props.deleteProperty(PROP_ACESSOS);
  const msg = `Aplicado em ${agora_()} (${Math.round((Date.now() - t0) / 1000)} s${ini ? ', última parte' : ''}): ${n} proteções · administradores: ${admins.join(', ')}` +
    (erros.length ? ` · ATENÇÃO: ${[...new Set(erros)].join('; ')}` : '');
  sh.getRange(AC_STATUS).setValue(msg.slice(0, 2000));
  toast_(erros.length ? 'Acessos aplicados com avisos (veja a linha 2).' : 'Acessos aplicados nas 5 planilhas.');
}

function protegerPlanilha_(sp, polo, admins, libera, erros) {
  let n = 0;
  for (const s of sp.getSheets()) for (const tipo of [SpreadsheetApp.ProtectionType.RANGE, SpreadsheetApp.ProtectionType.SHEET])
    for (const p of s.getProtections(tipo)) if (p.canEdit()) p.remove();
  const t = (alvo, ed, desc, livres) => { travar_(alvo, ed, desc, livres, erros); n++; };
  for (const nome of PACIENTES) {
    const s = sp.getSheetByName(nome); if (!s) continue;
    if (!polo) { t(s, admins, `${nome}: Geral só leitura`); continue; }
    const lib = libera(nome);
    t(s, admins.concat(lib), `${nome}: ${lib.length ? lib.join(', ') : 'só administradores'}`);
    t(s.getRange(1, 1, 1, NCOL), admins, `${nome}: cabeçalho`);
    // na APTOS a coluna AGENDAMENTO é o 📅 AGENDAR P/ (DATA) do polo (17/11/2026): fica fora do bloco do robô
    const blocos = nome === ABA.APTO ? BLOCOS_ROBO.map(([c1, q]) => (c1 === C.AGEND + 1 ? [c1 + 1, q - 1] : [c1, q])) : BLOCOS_ROBO;
    for (const [c1, q] of blocos) t(s.getRange(2, c1, Math.max(s.getMaxRows() - 1, 1), q), admins, `${nome}: colunas do robô e fórmulas`);
  }
  const p = sp.getSheetByName(ABA.PAINEL);
  if (p) t(p, admins, 'PAINEL (⟳, filtros e busca liberados)', ['B3', 'C5', 'E5:F5', 'C16'].map(a1 => p.getRange(a1)));
  for (const nome of [ABA.HIST, ABA.ROBO, ACESSOS]) { const s = sp.getSheetByName(nome); if (s) t(s, admins, `${nome}: só administradores`); }
  return n;
}

// Geral: "Última atualização" = a de cada planilha dos polos (PAINEL!D2 delas, por IMPORTRANGE). Desde 12/11/2026 o robô
// só cola nas 4 e a D2 da Geral tinha parado em 10/11 (pedido de 16/11/2026).
function formulaUltimaGeral_(md) {
  const nomes = PLANILHAS_POLO.map(([pl, pg]) => nomePlanilha_(pl, pg));
  const partes = md.ids.map((id, i) => `"${nomes[i]}: "&IFERROR(LEFT(IMPORTRANGE("${id}","'${ABA.PAINEL}'!${PAINEL_ULTIMA}"),16),"?")`);
  return F_(`=TEXTJOIN("   ·   ",TRUE,${partes.join(',')})`);
}
// rodar pelo editor da Geral (node ..\acesso-google\sheets.mjs executar <geralScript> atualizarUltimaGeral) — sem refazer o PAINEL
function atualizarUltimaGeral() {
  const ss = SpreadsheetApp.getActive(); const md = modo_(ss);
  if (md.tipo !== 'GERAL') throw new Error('rodar só na Geral');
  const c = ss.getSheetByName(ABA.PAINEL).getRange(PAINEL_ULTIMA);
  c.setFormula(formulaUltimaGeral_(md)); SpreadsheetApp.flush(); Utilities.sleep(5000); SpreadsheetApp.flush();
  Logger.log('D2 da Geral: ' + c.getDisplayValue());
}

// ---------------------------------------------------------------- PAINEL (quadros, botões, busca, gráfico)
// Tudo com fórmulas e gatilho simples: ninguém do polo precisa autorizar nada.
//   1 faixa · 2 última atualização · 3 botões (⟳ e atalhos para as abas) · 5 filtros Polo/Programa · 7–10 cartões ·
//   12–13 barras · 15–32 BUSCAR PACIENTE · 34–43 tabelas / COMO USAR · 45–53 PRÓXIMOS RETORNOS e TENTATIVAS ·
//   55+ gráfico, configuração e ajuda. Colunas: A margem | B..N painel | O margem | P:U apoio (oculto).
function painel_(p) {
  const ss = p.getParent();
  const gid = n => { const s = ss.getSheetByName(n); return s ? s.getSheetId() : 0; };
  const cfgR = ss.getRangeByName(NOME_CFG);
  const cfgAntes = norm_(cfgR ? cfgR.getValue() : '') === 'SIM' ? 'SIM' : 'NÃO';
  const ultimaAntes = p.getRange(PAINEL_ULTIMA).getValue();
  const md = modo_(ss);

  p.getCharts().forEach(c => p.removeChart(c));
  p.getBandings().forEach(b => b.remove());
  if (p.getMaxRows() < 80) p.insertRowsAfter(p.getMaxRows(), 80 - p.getMaxRows());
  if (p.getMaxColumns() < 21) p.insertColumnsAfter(p.getMaxColumns(), 21 - p.getMaxColumns());
  p.showColumns(1, p.getMaxColumns());
  const tudo = p.getRange(1, 1, p.getMaxRows(), p.getMaxColumns());
  tudo.breakApart(); tudo.clearDataValidations(); p.clear(); p.clearConditionalFormatRules();
  if (md.txt) gravarModo_(ss, md.txt); // o clear apagou a célula do modo
  p.setFrozenRows(0); p.setFrozenColumns(0); p.setHiddenGridlines(true);
  [18, 115, 250, 190, 115, 100, 125, 86, 86, 86, 86, 86, 86, 200, 18].forEach((w, i) => p.setColumnWidth(i + 1, w));
  p.getRange(1, 1, 80, 15).setBackground('#f4f6f9').setVerticalAlignment('middle').setFontColor('#263238');
  const R = a1 => p.getRange(a1);
  const azul = COR[ABA.PAINEL][0];
  const gap = r => r.setBorder(true, true, true, true, null, null, '#f4f6f9', SpreadsheetApp.BorderStyle.SOLID_THICK);
  const titulo = (a1, txt) => R(a1).merge().setValue(txt).setBackground(azul).setFontColor('#ffffff').setFontWeight('bold').setFontSize(11);
  const polo = md.tipo === 'POLO'; const ehGeral = md.tipo === 'GERAL';
  const LEG = [
    ['▾ MOVER P/', 'Coluna C de todas as abas: ✔ ENCERRAR OCI (vai para JÁ REALIZOU) · ➜ MOVER P/ APTOS · ➜ MOVER P/ NÃO APTOS · ➜ MOVER P/ JÁ REALIZOU. O que o polo move fica (✋ na SITUAÇÃO, o robô não desfaz); só sai se o Klingo mostrar o retorno feito depois, se for agendado ou se o polo mover de novo. ✅ APTO* = só falta o ECG: pode chamar, o ECG é feito no dia do retorno.'],
    ['📎 Exame trazido', 'Anexe o PDF no Klingo e marque SIM. O robô confirma na rodada seguinte; sem anexo, volta para NÃO.'],
    ['📅 AGENDADOS', 'Quem está na CONFIRMADOS da planilha do dia, ou foi agendado à mão: na aba APTOS, coluna 📅 AGENDAR P/ (DATA), dois cliques e escolha a data. Faltou: volta para APTOS com +1 tentativa.'],
    ['📞 TENTATIVAS', 'Cada disparo (Envios) conta 1 e faltar ao retorno conta 1 (coluna DISPAROS). Na 3ª o paciente vai para A TRATAR. Dá para marcar à mão na lista.'],
    ['⚠ A TRATAR', 'Já fez a cirurgia, cancelou, 3 tentativas… Resolva na coluna ▾ MOVER P/: ✔ ENCERRAR OCI ou mova para a aba certa (o motivo fica resolvido no DESFECHO).'],
    ['SIM · NÃO · VENCIDO', 'SIM = o Klingo tem (ou o polo confirmou) · VENCIDO = hemograma com mais de 6 meses · NÃO PEDIDO = o médico não pediu · ? = anexo que o robô não lê.'],
    ['HOLTER · ERGO', 'Não ficam no Klingo: quem marca é o polo. O robô só escreve SIM quando acha o laudo.'],
    ['✔ JÁ REALIZOU', 'Retorno feito depois dos exames, conclusão do risco/parecer, OCI encerrada ou movida pelo polo (coluna DESFECHO).'],
    [ehGeral ? '🌐 GERAL' : '🕘 HISTÓRICO', ehGeral ? 'Junta as 4 planilhas dos polos sozinha (só para ver): para marcar exame ou mover paciente, abra a planilha do polo.' : 'Tudo que mudou de aba, de exame ou de tentativa: quando e por quem.'],
  ].filter(x => !(polo && md.prog !== 'ADULTO' && x[0] === 'HOLTER · ERGO'));

  // nomes primeiro: fórmula escrita antes do nome existir fica #NAME? para sempre
  R('N56').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['NÃO', 'SIM'], true).setAllowInvalid(false).build())
    .setValue(cfgAntes).setBackground('#fffde7').setFontWeight('bold').setHorizontalAlignment('center')
    .setBorder(true, true, true, true, null, null, '#f9a825', SpreadsheetApp.BorderStyle.SOLID_THICK);
  ss.setNamedRange(NOME_CFG, R('N56'));
  if (polo) { R('P21').setValue('TODOS'); R('P22').setValue('TODOS'); ss.setNamedRange('FiltroPolo', R('P21')); ss.setNamedRange('FiltroProg', R('P22')); }
  else { ss.setNamedRange('FiltroPolo', R('C5')); ss.setNamedRange('FiltroProg', R('E5')); }
  formulasSituacao_(ss);

  // 1–2: faixa e última atualização
  p.setRowHeight(1, 56);
  R('B1:N1').merge().setValue(polo ? `❤  RETORNO CARDIOLOGIA — ${md.polo.toUpperCase()} · ${nomeProg_(md.prog).toUpperCase()}` : ehGeral ? '❤  CONTROLE DE RETORNO — CARDIOLOGIA · GERAL' : '❤  CONTROLE DE RETORNO — CARDIOLOGIA').setBackground(azul).setFontColor('#ffffff').setFontSize(20).setFontWeight('bold');
  p.setRowHeight(2, 24);
  R('B2:C2').merge().setValue('Última atualização ▸').setBackground('#eaf1f8').setFontColor(azul).setFontWeight('bold').setHorizontalAlignment('right');
  R('D2:N2').merge().setValue(ultimaAntes || '').setBackground('#eaf1f8').setFontColor(azul);
  if (ehGeral && md.ids && md.ids.length === 4) R(PAINEL_ULTIMA).setFormula(formulaUltimaGeral_(md));

  // 3: botões — caixinha ⟳ e atalhos (links) para as abas
  p.setRowHeight(3, 40); p.setRowHeight(4, ehGeral ? 36 : 10);
  if (ehGeral) R('B3:C3').merge().setValue('🌐  VISÃO GERAL (junta os 4 polos)').setBackground(azul).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  else {
    R(PAINEL_REORG).insertCheckboxes().setValue(false).setBackground(azul).setFontColor('#ffffff').setHorizontalAlignment('center');
    R('C3').setValue('⟳  REORGANIZAR AGORA  ◂ marque').setBackground(azul).setFontColor('#ffffff').setFontWeight('bold');
  }
  const botoes = [['D3', ABA.NAO, '❌  NÃO APTOS  ➜'], ['E3:F3', ABA.APTO, '✅  APTOS  ➜'], ['G3:H3', ABA.AGEND, '📅  AGENDADOS  ➜'],
    ['I3:J3', ABA.TRATAR, '⚠  A TRATAR  ➜'], ['K3:L3', ABA.REAL, '✔  JÁ REALIZOU  ➜'], ['M3:N3', ABA.HIST, '🕘  HISTÓRICO  ➜']];
  for (const [a1, aba, txt] of botoes) {
    const r = R(a1); if (a1.indexOf(':') > 0) r.merge();
    r.setFormula(F_(`=HYPERLINK("#gid=${gid(aba)}","${txt}")`)).setBackground(COR[aba][0]).setFontColor('#ffffff').setFontWeight('bold')
      .setFontSize(11).setHorizontalAlignment('center').setFontLine('none');
    gap(r);
  }
  gap(R('B3:C3'));
  if (ehGeral) {
    R('B4:C4').merge().setValue('📂  PLANILHAS DOS POLOS ▸').setFontWeight('bold').setFontColor(azul).setHorizontalAlignment('right');
    ['D4:E4', 'F4:H4', 'I4:K4', 'L4:N4'].forEach((a1, i) => {
      const [pl, pg] = PLANILHAS_POLO[i]; const r = R(a1).merge();
      r.setFormula(F_(`=HYPERLINK("https://docs.google.com/spreadsheets/d/${md.ids[i]}/edit","📂  ${pl} · ${nomeProg_(pg)}  ↗")`))
        .setBackground(pl === 'Samambaia' ? '#00796b' : '#5e35b1').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center').setFontLine('none');
      gap(r);
    });
  }

  // 5: filtros do painel
  p.setRowHeight(5, 30); p.setRowHeight(6, 8);
  if (polo) {
    R('B5:J5').merge().setValue(`📍  ${md.polo.toUpperCase()} · ${nomeProg_(md.prog).toUpperCase()} — só os pacientes deste polo e programa`).setFontWeight('bold').setFontColor(azul).setFontSize(11);
    if (md.geral) R('K5:N5').merge().setFormula(F_(`=HYPERLINK("https://docs.google.com/spreadsheets/d/${md.geral}/edit","🌐  abrir a planilha GERAL  ↗")`))
      .setBackground(azul).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center').setFontLine('none');
  } else {
    R('B5').setValue('Polo ▸').setFontWeight('bold').setHorizontalAlignment('right');
    R('C5').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['TODOS', 'Samambaia', 'Sobradinho'], true).setAllowInvalid(false).build())
      .setValue('TODOS').setBackground('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
    R('D5').setValue('Programa ▸').setFontWeight('bold').setHorizontalAlignment('right');
    R('E5:F5').merge().setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['TODOS', 'RISCO CIRÚRGICO', 'ADULTO'], true).setAllowInvalid(false).build())
      .setValue('TODOS').setBackground('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
    for (const a1 of ['C5', 'E5:F5']) R(a1).setBorder(true, true, true, true, null, null, '#90a4ae', SpreadsheetApp.BorderStyle.SOLID);
    R('G5:N5').merge().setValue('◂ escolha para o painel mostrar só um polo ou um programa (cartões, barras e quadros)').setFontColor('#78909c').setFontStyle('italic');
  }

  // 7–10: cartões
  const LP = L_(C.POLO + 1); const LG = L_(C.PROG + 1);
  const lin = (aba, col) => `INDIRECT("'${aba}'!${col}2:${col}")`;
  const filtro = aba => `*(((${lin(aba, LP)}=FiltroPolo)+(FiltroPolo="TODOS"))>0)*(((${lin(aba, LG)}=FiltroProg)+(FiltroProg="TODOS"))>0)`;
  const conta = aba => F_(`=SUMPRODUCT((${lin(aba, 'A')}<>"")${filtro(aba)})`);
  const cartoes = [['B', 'C', ABA.NAO, '❌  NÃO APTOS', '➜ faltam exames'], ['D', 'E', ABA.APTO, '✅  APTOS', '➜ prontos para chamar'],
    ['F', 'H', ABA.AGEND, '📅  AGENDADOS', '➜ retorno marcado'], ['I', 'K', ABA.TRATAR, '⚠  A TRATAR', '➜ o polo resolve'],
    ['L', 'N', ABA.REAL, '✔  JÁ REALIZOU', '➜ retorno feito / encerrado']];
  p.setRowHeight(7, 30); p.setRowHeights(8, 2, 34); p.setRowHeight(10, 24); p.setRowHeight(11, 12);
  for (const [c1, c2, aba, rot, link] of cartoes) {
    const [forte, clara] = COR[aba];
    R(`${c1}7:${c2}7`).merge().setValue(rot).setBackground(forte).setFontColor('#ffffff').setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center');
    R(`${c1}8:${c2}9`).merge().setBackground(clara).setFontColor(forte).setFontWeight('bold').setFontSize(30).setHorizontalAlignment('center').setNumberFormat('#,##0')
      .setFormula(conta(aba));
    R(`${c1}10:${c2}10`).merge().setFormula(F_(`=HYPERLINK("#gid=${gid(aba)}","${link}")`)).setBackground(clara).setFontColor(forte).setFontLine('none').setHorizontalAlignment('center');
    gap(R(`${c1}7:${c2}10`));
  }

  // 12–13: barras de progresso (SPARKLINE com as opções em P:Q, sem chaves {} — a planilha está em português)
  const op = [['charttype', 'bar'], ['max', 1], ['color1', COR[ABA.REAL][0]], ['', ''], ['charttype', 'bar'], ['max', 1], ['color1', COR[ABA.AGEND][0]], ['', ''],
    ['charttype', 'bar'], ['max', 1], ['color1', COR[ABA.NAO][0]]];
  p.getRange(1, 16, op.length, 2).setValues(op);
  R('Q10').setFormula(F_('=MAX(L36:L41,1)')); // fórmula só por setFormula (setValues lê como inglês)
  const barra = (r, rot, val, ops, txt) => {
    p.setRowHeight(r, 28);
    R(`B${r}:C${r}`).merge().setValue(rot).setFontWeight('bold').setHorizontalAlignment('right');
    R(`D${r}:L${r}`).merge().setFormula(F_(`=SPARKLINE(IFERROR(${val},0),${ops})`)).setBackground('#e3e8ef');
    R(`M${r}:N${r}`).merge().setFormula(F_(txt)).setFontWeight('bold').setHorizontalAlignment('left');
  };
  const tot = '(B8+D8+F8+I8+L8)';
  barra(12, '✔ Já realizaram o retorno', `L8/${tot}`, 'P1:Q3', `="  "&TEXT(IFERROR(L8/${tot},0),"0%")&"  ("&L8&" de "&${tot}&")"`);
  barra(13, '📅 Agendados (dos prontos)', 'F8/(D8+F8)', 'P5:Q7', '="  "&TEXT(IFERROR(F8/(D8+F8),0),"0%")&" dos prontos  ("&F8&" de "&(D8+F8)&")"');
  p.setRowHeight(14, 14);

  // 15–32: BUSCAR PACIENTE (nas 5 abas)
  p.setRowHeight(15, 30);
  titulo('B15:N15', '🔎  BUSCAR PACIENTE');
  p.setRowHeight(16, 34);
  R('B16').setValue('Nome ou CPF ▸').setFontWeight('bold').setHorizontalAlignment('right');
  R('C16').setValue('').setBackground('#fffde7').setFontSize(12).setFontWeight('bold')
    .setBorder(true, true, true, true, null, null, '#f9a825', SpreadsheetApp.BorderStyle.SOLID_THICK);
  R('D16:N16').merge().setValue('◂ digite 3 letras ou mais do nome (sem acento) ou parte do CPF: mostra a aba, a situação, as tentativas e os exames (até 15 pacientes)').setFontColor('#78909c').setFontStyle('italic');
  const cabBusca = ['ABA', 'PACIENTE', 'SITUAÇÃO', 'CPF', 'TENTATIVAS', 'TELEFONE', 'RX', 'ECG', 'LAB', 'ECTT', 'HOLTER', 'ERGO', 'RETORNO'];
  p.setRowHeight(17, 26);
  p.getRange(17, 2, 1, 13).setValues([cabBusca]).setBackground('#dfe7f1').setFontColor(azul).setFontWeight('bold').setHorizontalAlignment('center');
  const res = p.getRange(18, 2, 15, 13);
  res.setBackground('#ffffff').setBorder(null, null, true, null, null, true, '#e0e6ee', SpreadsheetApp.BorderStyle.SOLID);
  p.setRowHeights(18, 15, 24);
  p.getRange(18, 6, 15, 1).setFontSize(9);
  p.getRange(18, 8, 15, 6).setHorizontalAlignment('center').setFontSize(9);
  p.getRange(18, 3, 15, 1).setFontWeight('bold');
  const nomesT = ['xna', 'xap', 'xag', 'xtr', 'xre'];
  const defs = PACIENTES.map((aba, i) => `${nomesT[i]},INDIRECT("'${aba}'!A2:${L_(NCOL)}")`).join(',');
  const pilha = PACIENTES.map((aba, i) => `HSTACK(IF(INDEX(${nomesT[i]},0,1)<>"","${aba}",""),${nomesT[i]})`).join(',');
  const k = j => j + 2; // coluna j (0-based) da aba vira j+2 na pilha (a 1ª coluna da pilha é o nome da aba)
  const escolha = [1, 2, 3, k(C.CPF), k(C.TENT), k(C.TEL), k(IDX.RX), k(IDX.ECG), k(IDX.LAB), k(IDX.ECTT), k(IDX.HOLTER), k(IDX['ERGOMÉTRICO']), k(C.RET)].join(',');
  R('B18').setFormula(F_(`=IF(LEN(TRIM(C16))<3,"",IFERROR(ARRAYFORMULA(LET(${defs},` +
    `tb,VSTACK(${pilha}),q,TRIM(C16),d,REGEXREPLACE(q,"\\D",""),nm,INDEX(tb,0,2),cp,REGEXREPLACE(INDEX(tb,0,${k(C.CPF)})&"","\\D",""),` +
    `ok,(nm<>"")*((IFERROR(SEARCH(q,nm),0)>0)+IF(LEN(d)>=3,IFERROR(SEARCH(d,cp),0)>0,FALSE)),` +
    `f,FILTER(CHOOSECOLS(tb,${escolha}),ok>0),` +
    `ARRAY_CONSTRAIN(SORT(f,2,TRUE),15,13))),"nenhum paciente encontrado com esse nome/CPF"))`));
  p.setRowHeight(33, 14);

  // 34–43: COMO USAR (polo) ou tabela por polo e programa; à direita, o que falta nos NÃO APTOS
  p.setRowHeight(34, 30);
  titulo('J34:N34', polo ? '🧪  O QUE FALTA NOS NÃO APTOS' : '🧪  O QUE FALTA NOS NÃO APTOS (com o filtro)');
  if (polo) {
    titulo('B34:H34', '📘  COMO USAR');
    LEG.forEach(([a, b], i) => {
      const r = 35 + i; p.setRowHeight(r, 42);
      R(`B${r}:C${r}`).merge().setValue(a).setFontWeight('bold').setFontColor(azul).setBackground('#ffffff').setWrap(true);
      R(`D${r}:H${r}`).merge().setValue(b).setFontSize(9).setBackground('#ffffff').setWrap(true);
    });
    p.getRange(35, 2, LEG.length, 7).setBorder(null, null, null, null, null, true, '#e0e6ee', SpreadsheetApp.BorderStyle.SOLID);
  } else {
    titulo('B34:H34', '📊  PACIENTES POR POLO E PROGRAMA (todos)');
    p.setRowHeight(35, 26);
    p.getRange(35, 2, 1, 7).setValues([['SITUAÇÃO', 'SAMAMBAIA · RISCO', 'SAMAMBAIA · ADULTO', 'SOBRADINHO · RISCO', 'SOBRADINHO · ADULTO', 'OUTROS', 'TOTAL']])
      .setBackground('#dfe7f1').setFontColor(azul).setFontWeight('bold').setHorizontalAlignment('center').setFontSize(9).setWrap(true);
    const cnt = (aba, pl, pg) => F_(`=COUNTIFS('${aba}'!$${LP}:$${LP},"${pl}",'${aba}'!$${LG}:$${LG},"${pg}")`);
    PACIENTES.forEach((aba, i) => {
      const r = 36 + i;
      R(`B${r}`).setValue(aba).setBackground(COR[aba][1]).setFontColor(COR[aba][0]).setFontWeight('bold');
      p.getRange(r, 3, 1, 6).setFormulas([[cnt(aba, 'Samambaia', 'RISCO CIRÚRGICO'), cnt(aba, 'Samambaia', 'ADULTO'), cnt(aba, 'Sobradinho', 'RISCO CIRÚRGICO'),
        cnt(aba, 'Sobradinho', 'ADULTO'), `=H${r}-SUM(C${r}:F${r})`, F_(`=MAX(COUNTA('${aba}'!$A:$A)-1,0)`)]]);
    });
    R('B41').setValue('TOTAL');
    p.getRange(41, 3, 1, 6).setFormulas([['=SUM(C36:C40)', '=SUM(D36:D40)', '=SUM(E36:E40)', '=SUM(F36:F40)', '=SUM(G36:G40)', '=SUM(H36:H40)']]);
    p.getRange(41, 2, 1, 7).setFontWeight('bold').setBorder(true, null, null, null, null, null, azul, SpreadsheetApp.BorderStyle.SOLID_MEDIUM).setBackground('#ffffff');
    p.getRange(36, 3, 6, 6).setHorizontalAlignment('center').setNumberFormat('#,##0').setBackground('#ffffff');
    p.setRowHeights(36, 6, 26);
  }
  // o que falta (NÃO APTOS, com o filtro do painel)
  R('J35:K35').merge().setValue('EXAME'); R('L35').setValue('FALTA EM'); R('M35:N35').merge().setValue('');
  R('J35:N35').setBackground('#dfe7f1').setFontColor(azul).setFontWeight('bold').setHorizontalAlignment('center').setFontSize(9);
  const N_ = ABA.NAO;
  // so: 'R' = exame só do Risco (RX), 'A' = só do Adulto (ECTT/HOLTER/ERGO), '' = dos dois
  const progs = so => (so === 'A' ? `(${lin(N_, LG)}="ADULTO")` : so === 'R' ? `(${lin(N_, LG)}="RISCO CIRÚRGICO")`
    : `(((${lin(N_, LG)}="RISCO CIRÚRGICO")+(${lin(N_, LG)}="ADULTO"))>0)`);
  const falta = (col, so) => F_(`=SUMPRODUCT((${lin(N_, 'A')}<>"")*(LEFT(${lin(N_, col)},3)<>"SIM")*(((${lin(N_, col)}<>"NÃO PEDIDO")+(${NOME_CFG}<>"SIM"))>0)` +
    `*${progs(so)}${filtro(N_)})`);
  const exs = [['RX (risco)', IDX.RX, 'R'], ['ECG', IDX.ECG, ''], ['LAB (hemograma)', IDX.LAB, ''], ['ECTT (adulto)', IDX.ECTT, 'A'], ['HOLTER (adulto)', IDX.HOLTER, 'A'], ['ERGOMÉTRICO (adulto)', IDX['ERGOMÉTRICO'], 'A']]
    .filter(e => !polo || !e[2] || (e[2] === 'A') === (md.prog === 'ADULTO'));
  exs.forEach(([nome, j, ad], i) => {
    const r = 36 + i;
    R(`J${r}:K${r}`).merge().setValue(nome).setFontWeight('bold').setBackground('#ffffff');
    R(`L${r}`).setFormula(falta(L_(j + 1), ad)).setHorizontalAlignment('center').setFontWeight('bold').setFontColor(COR[ABA.NAO][0]).setBackground('#ffffff').setNumberFormat('#,##0');
    R(`M${r}:N${r}`).merge().setFormula(F_(`=SPARKLINE(L${r},P9:Q11)`)).setBackground('#ffffff');
  });
  if (!polo) p.setRowHeights(42, 2, 26);
  const ra = 36 + exs.length;
  if (!(polo && md.prog === 'ADULTO')) {
    R(`J${ra}:K${ra}`).merge().setValue('⚠ programa a definir').setFontWeight('bold').setBackground('#ffffff');
    R(`L${ra}`).setFormula(F_(`=SUMPRODUCT((${lin(N_, 'A')}<>"")*(${lin(N_, LG)}="A DEFINIR")*(((${lin(N_, LP)}=FiltroPolo)+(FiltroPolo="TODOS"))>0))`))
      .setHorizontalAlignment('center').setFontWeight('bold').setFontColor('#e65100').setBackground('#ffffff');
    R(`M${ra}:N${ra}`).merge().setValue(polo ? 'o programa vem dos exames pedidos no Klingo' : 'defina na coluna PROGRAMA').setFontColor('#78909c').setFontStyle('italic').setBackground('#ffffff');
  }
  p.setRowHeight(44, 14);

  // 45–53: PRÓXIMOS RETORNOS (datas da aba AGENDADOS) e TENTATIVAS (aba APTOS)
  p.setRowHeight(45, 30);
  titulo('B45:H45', '📅  PRÓXIMOS RETORNOS (aba AGENDADOS)');
  titulo('J45:N45', '📞  TENTATIVAS (aba APTOS)');
  p.setRowHeight(46, 24);
  R('B46').setValue('DIA'); R('C46').setValue('PACIENTES'); R('D46:H46').merge().setValue('');
  R('J46:K46').merge().setValue('TENTATIVAS'); R('L46').setValue('PACIENTES'); R('M46:N46').merge().setValue('');
  for (const a1 of ['B46:H46', 'J46:N46']) R(a1).setBackground('#dfe7f1').setFontColor(azul).setFontWeight('bold').setHorizontalAlignment('center').setFontSize(9);
  const AG = ABA.AGEND; const LF = L_(C.AGEND + 1);
  R('B47').setFormula(F_(`=IFERROR(ARRAYFORMULA(LET(f,${lin(AG, LF)},ok,(${lin(AG, 'A')}<>"")${filtro(AG)},d,IFERROR(DATEVALUE(LEFT(f,10)),0),` +
    `IF(SUM(ok*(d>0))=0,"nenhum paciente agendado",LET(u,SORT(UNIQUE(FILTER(d,ok*(d>0)>0))),ARRAY_CONSTRAIN(HSTACK(u,MAP(u,LAMBDA(x,SUM(ok*(d=x))))),7,2))))),"")`));
  p.setRowHeights(47, 7, 24);
  p.getRange(47, 2, 7, 1).setNumberFormat('dd/mm (ddd)').setHorizontalAlignment('center').setFontWeight('bold');
  p.getRange(47, 3, 7, 1).setNumberFormat('#,##0').setHorizontalAlignment('center').setFontWeight('bold').setFontColor(COR[ABA.AGEND][0]);
  p.getRange(24, 16, 3, 2).setValues([['charttype', 'bar'], ['max', 1], ['color1', COR[ABA.AGEND][0]]]);
  R('Q25').setFormula(F_('=MAX(C47:C53,1)'));
  for (let r = 47; r <= 53; r++) R(`D${r}:H${r}`).merge().setFormula(F_(`=IF(N(C${r})=0,"",SPARKLINE(C${r},P24:Q26))`));
  p.getRange(47, 2, 7, 7).setBackground('#ffffff');
  const AP = ABA.APTO; const LD = L_(C.TENT + 1); const TR = ABA.TRATAR;
  const tents = [['sem tentativa', `(${lin(AP, LD)}="")`, AP], ['1 TENTATIVA', `(${lin(AP, LD)}="1 TENTATIVA")`, AP], ['2 TENTATIVAS', `(${lin(AP, LD)}="2 TENTATIVAS")`, AP],
    ['3 ou mais → A TRATAR', `(IFERROR(VALUE(LEFT(${lin(TR, LD)},FIND(" ",${lin(TR, LD)}&" ")-1)),0)>=3)`, TR]];
  tents.forEach(([rot, cond, aba], i) => {
    const r = 47 + i;
    R(`J${r}:K${r}`).merge().setValue(rot).setFontWeight('bold').setBackground('#ffffff');
    R(`L${r}`).setFormula(F_(`=SUMPRODUCT((${lin(aba, 'A')}<>"")*${cond}${filtro(aba)})`)).setHorizontalAlignment('center').setFontWeight('bold')
      .setFontColor(i === 3 ? COR[ABA.TRATAR][0] : '#263238').setBackground('#ffffff').setNumberFormat('#,##0');
    R(`M${r}:N${r}`).merge().setFormula(F_(`=SPARKLINE(L${r},P32:Q34)`)).setBackground('#ffffff');
  });
  p.getRange(32, 16, 3, 2).setValues([['charttype', 'bar'], ['max', 1], ['color1', COR[ABA.TRATAR][0]]]);
  R('Q33').setFormula(F_('=MAX(L47:L50,1)'));
  p.setRowHeight(54, 14);

  // 55+: gráfico, configuração e ajuda
  p.setRowHeight(55, 30);
  if (!polo) titulo('B55:H55', '📈  GRÁFICO — SITUAÇÃO POR POLO E PROGRAMA');
  titulo('J55:N55', polo ? '⚙  CONFIGURAÇÃO' : '⚙  CONFIGURAÇÃO E AJUDA');
  p.setRowHeight(56, 40);
  R('J56:M56').merge().setValue('Exame NÃO PEDIDO pelo médico conta como feito?').setFontWeight('bold').setBackground('#ffffff').setWrap(true);
  p.setRowHeight(57, 10);
  if (!polo) {
    LEG.forEach(([a, b], i) => {
      const r = 58 + i;
      p.setRowHeight(r, 46);
      R(`J${r}:K${r}`).merge().setValue(a).setFontWeight('bold').setFontColor(azul).setBackground('#ffffff').setWrap(true);
      R(`L${r}:N${r}`).merge().setValue(b).setFontSize(9).setBackground('#ffffff').setWrap(true);
    });
    p.getRange(58, 10, LEG.length, 5).setBorder(null, null, null, null, null, true, '#e0e6ee', SpreadsheetApp.BorderStyle.SOLID);
  }

  // cores da busca (mesmas das abas)
  const exR = p.getRange(18, 8, 15, 6); const ab = p.getRange(18, 2, 15, 1); const st = p.getRange(18, 4, 15, 1); const te = p.getRange(18, 6, 15, 1);
  const cf = () => SpreadsheetApp.newConditionalFormatRule();
  p.setConditionalFormatRules([
    cf().whenTextStartsWith('SIM').setBackground('#c8e6c9').setFontColor('#1b5e20').setRanges([exR]).build(),
    cf().whenTextEqualTo('NÃO PEDIDO').setBackground('#f3e5f5').setFontColor('#6a1b9a').setRanges([exR]).build(),
    cf().whenTextEqualTo('NÃO').setBackground('#ffcdd2').setFontColor('#b71c1c').setRanges([exR]).build(),
    cf().whenTextEqualTo('VENCIDO').setBackground('#ffccbc').setFontColor('#bf360c').setRanges([exR]).build(),
    cf().whenTextEqualTo('?').setBackground('#fff59d').setFontColor('#5d4037').setRanges([exR]).build(),
    ...PACIENTES.map(aba => cf().whenTextEqualTo(aba).setBackground(COR[aba][1]).setFontColor(COR[aba][0]).setBold(true).setRanges([ab]).build()),
    cf().whenTextStartsWith('✅').setBackground('#a5d6a7').setRanges([st]).build(),
    cf().whenTextStartsWith('❌').setFontColor('#b71c1c').setRanges([st]).build(),
    cf().whenTextStartsWith('⚠').setBackground('#ffe0b2').setFontColor('#e65100').setRanges([st]).build(),
    cf().whenTextStartsWith('✔').setBackground('#bbdefb').setFontColor('#0d47a1').setRanges([st]).build(),
    cf().whenTextStartsWith('📅').setBackground('#e1bee7').setFontColor('#4a148c').setRanges([st]).build(),
    cf().whenTextStartsWith('1 ').setBackground('#fff9c4').setRanges([te]).build(),
    cf().whenTextStartsWith('2 ').setBackground('#ffe0b2').setRanges([te]).build(),
  ]);
  // dados do gráfico (P14:U18, ocultos): polo·programa × situação
  if (!polo) {
    p.getRange('P14:U14').setValues([['POLO · PROGRAMA'].concat(PACIENTES)]);
    [['C', 'Samambaia · Risco'], ['D', 'Samambaia · Adulto'], ['E', 'Sobradinho · Risco'], ['F', 'Sobradinho · Adulto']].forEach(([col, nome], i) => {
      const r = 15 + i;
      R(`P${r}`).setValue(nome);
      p.getRange(r, 17, 1, 5).setFormulas([[`=${col}36`, `=${col}37`, `=${col}38`, `=${col}39`, `=${col}40`]]);
    });
    // gráfico por último (é o passo mais lento)
    try {
      p.insertChart(p.newChart().setChartType(Charts.ChartType.COLUMN).addRange(R('P14:U18')).setNumHeaders(1)
        .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH)
        .setOption('isStacked', true).setOption('colors', PACIENTES.map(a => COR[a][0]))
        .setOption('legend', { position: 'top' }).setOption('backgroundColor', '#ffffff').setOption('width', 985).setOption('height', 340)
        .setPosition(56, 2, 0, 0).build());
    } catch (e) { R('B56').setValue('(gráfico indisponível: ' + e.message + ')'); }
  }
  p.hideColumns(16, p.getMaxColumns() - 15); // P em diante: apoio (opções das barras, dados do gráfico, modo)
  ss.setActiveSheet(p); p.setActiveSelection('C16');
}
