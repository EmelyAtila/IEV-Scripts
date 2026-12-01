// cardio-retorno.mjs — robô do CONTROLE DE RETORNO DA CARDIOLOGIA (pedido de 10/11/2026). SÓ LEITURA no Klingo.
//
//   node cardio-retorno.mjs paciente <cpf...>       o que o robô vê no Klingo, com as evidências (para conferir uma regra)
//   node cardio-retorno.mjs migrar <Controle_Retorno_Cardiologia.xlsx> [--google <id|url>] [--limite N]
//        carga inicial: lê todas as abas da planilha antiga, procura na agenda do Klingo as consultas de cardiologia
//        desde a 1ª data dela (pacientes novos + CPF de quem não tem) e confere cada paciente no prontuário
//   node cardio-retorno.mjs atualizar [--google <id|url>] [--novos-desde dd/mm/aaaa] [--todos] [--limite N]
//        confere de novo quem não está em JÁ REALIZOU (--todos: todo mundo) e pega os pacientes novos da agenda
//   node cardio-retorno.mjs consultas <dd/mm/aaaa> [--ensaio] [--sem-google]
//        1ª CONSULTA do dia: lê as planilhas do dia nas pastas Cardiologia de Samambaia/Sobradinho (google.json
//        "consultas"), cruza os confirmados com a agenda do Klingo e põe no controle quem veio (consulta finalizada);
//        relatório de quem faltou/cancelou/não foi achado. --ensaio: só o relatório
//   node cardio-retorno.mjs agendas [--sem-google] [--detalhe] [--hoje dd/mm/aaaa] [--so "samambaia risco"]
//        RÁPIDO, sem Klingo: relê as planilhas do dia e as Envios (cardio-agendas.mjs), cruza com o último resultado do
//        Klingo e cola nas 4 planilhas dos polos (AGENDADOS, TENTATIVAS, A TRATAR). --hoje simula outra data (não cola);
//        --so cola só nas planilhas cujo polo/programa tem essas palavras
//   node cardio-retorno.mjs envio <arquivo.xlsx | link>   cadastra a Envios de um disparo (cada paciente: +1 tentativa) e roda "agendas"
//        (arquivo local: guarda uma cópia em robo\envios e cadastra a cópia — a pasta de disparo pode ser apagada depois)
//   node cardio-retorno.mjs dia <link>                    cadastra uma planilha do dia (COMUNICADOS/CONFIRMADOS) e roda "agendas"
//   node cardio-retorno.mjs pasta <link>                  cadastra uma pasta do Drive com planilhas do dia e roda "agendas"
//   node cardio-retorno.mjs saidas                        = agendas (nome antigo)
//   node cardio-retorno.mjs backup [rótulo]               baixa as 5 planilhas Google (Geral + 4 dos polos) em xlsx para
//        robo\backup\<dd-mm>\<rótulo>\ (padrão "antes-atualizar"): geral.xlsx, samambaia-risco.xlsx, … (01/12/2026)
//        Fazer ANTES de atualizar, colar ou mexer nas abas. Atalho: backup-cardio.cmd
//   (a planilha Google do 1º --google fica guardada em robo\estado.json: as próximas rodadas colam; --sem-google não cola)
//   Atalhos: atualizar-cardio.cmd (Klingo + agendas) e atualizar-agendas.cmd (só agendas), dois cliques.
//
// Saídas em planilhas\consultas\cardio\robo\ (OneDrive, para retomar de outro computador):
//   klingo-robo.xlsx   abas KLINGO (1 linha por paciente) e CONFERIR: o Excel importa
//   Google (12/11/2026): aba ROBÔ (oculta) de cada uma das 4 planilhas dos polos = colunas da KLINGO + AGENDAMENTO,
//                      DISPAROS e A TRATAR. O robô escreve "ABRIR ROBÔ" na A1 do PAINEL (o Apps Script mostra a aba), cola,
//                      e a colagem dispara o "reorganizar" (que esconde a aba de novo). A Geral junta as 4 sozinha.
//   ..\CONFERIR - Controle Cardiologia.xlsx   o que precisa de olho humano para melhorar o robô (RESUMO por motivo + ITENS;
//                      as colunas NOTA e DESDE ficam de uma rodada para outra)
//   pacientes.jsonl    cadastro do robô (planilha antiga + novos da agenda)   resultados.jsonl  última conferência por CPF
//   anexos.jsonl       o que foi lido em cada PDF (o PDF é apagado logo depois) agenda.json  consultas de cardiologia/dia
//   google.json        planilhas dos polos (polos) e fontes das agendas (dias, pastas, envios)
//
// Regras (decididas com a usuária em 10/11/2026; detalhes no README):
//   RX  = anexo na marcação "RX TORAX…" ou laudo de RX de tórax (nome do arquivo ou texto "RADIOGRAFIA … TÓRAX")
//   ECG = anexo "ECG…", "…_DATEC000…" ou "ELETROCARDIOGRAMA"
//   LAB = PDF com HEMOGRAMA no texto; vale 6 meses da coleta ("Coletado em (dd/mm/aaaa"); mais velho = VENCIDO
//   ECTT/HOLTER/ERGOMÉTRICO (só adulto) = marcação finalizada ou anexo/laudo com o nome do exame
//   Não achou: NÃO (o médico pediu) | NÃO PEDIDO (não pediu) | ? (há anexo que o robô não lê: foto/escaneado — o polo
//   decide). HOLTER/ERGOMÉTRICO quase nunca estão no Klingo: pedido e não achado fica em branco (o polo preenche).
//   PROGRAMA pelo começo da HDA do médico ("#HDA: RISCO CIRÚRGICO…"/"PRE OP…" = RISCO; "#HDA: CARDIOLOGIA…" = ADULTO, 17/11/2026);
//            sem isso, pelos exames pedidos: RX TÓRAX = RISCO CIRÚRGICO; HOLTER/ERGOMÉTRICO/ECO = ADULTO (os dois: texto decide)
//   JÁ REALIZOU = documento com a conclusão do risco/parecer (Risco BAIXO…, APTA…) OU retorno (RETORNO… ou 2ª consulta
//   de cardiologia) finalizado com os exames pedidos completos. Retorno no futuro = "AGENDADO dd/mm".
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { argumentos, cpf11, ehPrincipal, espera, garantirChrome, hora, so } from '../acesso-google/cdp.mjs';
import { abrirKlingo, agenda, buscarNomes, dias, N, parecido, prontuarios, resolverNome } from '../acesso-google/klingo.mjs';
import { anexarJsonl, fmtCpf, gravarXlsx, lerJsonl, lerLinhas, telefone, textosPdf } from '../acesso-google/tabela.mjs';
import { baixar, escreverCelula, escreverTabela, idPasta, idPlanilha, lerFaixa, reabrirPlanilha } from '../acesso-google/sheets.mjs';
import { cruzar, lerFontes, mesmoNomeSemParticulas, nomeChave, planilhasDeConsulta, RAIZ, resumoCruzamento } from './cardio-agendas.mjs';
import { PLANILHAS } from '../caminhos.mjs';

export const PASTA = path.join(PLANILHAS, 'consultas', 'cardio', 'robo');
const arq = nome => path.join(PASTA, nome);
const INICIO = '2026-06-01'; // começo do programa OCI de cardiologia: consulta antes disso não abre ciclo
export const POLOS = { 5: 'Samambaia', 3: 'Sobradinho', 4: 'Gama' }; // id_unidade_operacao do Klingo (conferido em 10/11)
// unidades do programa de retorno: só elas trazem paciente novo (2, 6 e 1 são mutirões/outros locais — 10/11/2026)
const UO_PROGRAMA = new Set([5, 3]);
export const EXAMES = ['RX', 'ECG', 'LAB', 'ECTT', 'HOLTER', 'ERGOMÉTRICO'];
// Cardio Adulto não exige RX (pedido de 13/11/2026); o RX TÓRAX pedido continua indicando programa Risco
export const EXIGIDOS = { 'RISCO CIRÚRGICO': ['RX', 'ECG', 'LAB'], ADULTO: ['ECG', 'LAB', 'ECTT', 'HOLTER', 'ERGOMÉTRICO'] };
const SEM_FONTE = new Set(['HOLTER', 'ERGOMÉTRICO']); // o Klingo quase nunca tem: o robô só marca SIM quando acha
const MESES_LAB = 6;
export const COLUNAS_KLINGO = ['CPF', 'PACIENTE', 'TELEFONE', 'POLO', 'PROGRAMA', '1ª CONSULTA', ...EXAMES, 'JÁ REALIZOU', 'RETORNO',
  'EVIDÊNCIAS NO KLINGO', 'VERIFICADO EM', 'OBS. PLANILHA ANTIGA'];
export const COLUNAS_CONFERIR = ['PACIENTE', 'CPF', 'POLO', 'MOTIVO', 'DETALHE'];

const RE = {
  consulta: /^CONSULTA\s+(EM\s+)?CARDIOLOGIA/i,
  retorno: /RETORNO.*CARDIO/i,
  outraEsp: /ORTOPED|OFTALMO|DERMATO|GINECO|UROLOG|PEDIATR|NEUROL|PSIQ|ODONTO|FISIOT|NUTRI|PSICOL|TELEMEDICINA/i,
  rxProc: /T[OÓ]RAX/i, ecoProc: /ECOCARDIO/i, holterProc: /HOLTER/i, ergoProc: /ERGOM/i,
  ecgNome: /\bECG\b|ELETROCARD|DATEC\d/i,
  rxNome: /T[OÓ]RAX|RAIO.?X|RADIOGRAF|(^|[^A-Z])RX([^A-Z]|$)/i,
  ecoNome: /ECOCARDIO|ECODOPPLER|\bECO\s*TT\b|\bECOTT\b/i,
  holterNome: /HOLTER/i, ergoNome: /ERGOM/i,
  labNome: /\bLAB|LABORAT|HEMOGRAMA/i,
  rmNome: /(^|[^A-Z])RM([^A-Z]|$)|RESSON/i,
};
// CPF do PDF com só 1 dígito diferente do paciente = erro de digitação (ex.: 143… x 243…): conta, mas avisa
const umDigito = (a, b) => a.length === 11 && b.length === 11 && [...a].filter((d, i) => d !== b[i]).length === 1;
const PEDIDO = { RX: /\bRX\b|RAIO|T[OÓ]RAX/i, ECG: /ELETROCARD|\bECG\b/i, LAB: /HEMOGRAMA/i, ECTT: /ECOCARDIO/i, HOLTER: /HOLTER/i, 'ERGOMÉTRICO': /ERGOM/i };
// conclusão do risco cirúrgico/parecer no documento emitido (ou na evolução): "RISCO CIRÚRGICO: Risco BAIXO…", "APTA…",
// "CONCLUSÃO: BAIXO RISCO PARA COMPLICAÇÕES…" (Sobradinho), "FORNEÇO RISCO CIRÚRGICO", "SEM NECESSIDADE DE AVALIAÇÃO…"
const GRAU = '(?:BAIXO|INTERMEDI[AÁ]RIO|MODERADO|ALTO)';
const RISCO_INVERTIDO = `CONCLUS[AÃ]O\\s*:?\\s*(?:DE\\s+)?${GRAU}\\s+RISCO|${GRAU}\\s+RISCO\\s+PARA\\s+(?:COMPLICA|EVENTOS)`;
// 01/12/2026: + "RISCO CARDIOVASCULAR LEVE/MODERADO" (parecer em documento "Novo"), "RISCO CARDIOLÓGICO BAIXO PARA O
// PROCEDIMENTO PROPOSTO" (evolução do retorno) e "NÃO APTO"/"NÃO LIBERADO PARA" deixam de contar como conclusão
const CONCLUSAO_DOC = new RegExp(`RISCO\\s+(?:CIR[UÚ]RGICO\\s*:?\\s*)?(?:RISCO\\s+)?(?:(?:CARDIOL[OÓ]GICO|CARDIOVASCULAR)\\s+)?(?:${GRAU.slice(3, -1)}|LEVE)|(?<!N[AÃ]O\\s{1,3})\\bAPT[OA]\\b|(?<!N[AÃ]O\\s{1,3})LIBERAD[OA]\\s+PARA|${RISCO_INVERTIDO}`, 'i');
const CONCLUSAO_TXT = new RegExp(`RISCO\\s+CIR[UÚ]RGICO\\s*:?\\s*(?:RISCO\\s+)?${GRAU}|RISCO\\s+(?:CARDIOL[OÓ]GICO|CARDIOVASCULAR)\\s+(?:${GRAU.slice(3, -1)}|LEVE)|\\bAPT[OA]\\s+(?:CARDIOLOGICAMENTE\\s+)?PARA\\s+(?:O\\s+|A\\s+)?(?:PROCEDIMENTO|CIRURGIA)|${RISCO_INVERTIDO}` +
  `|(?<!N[AÃ]O[\\s/]{1,3})FORNE[CÇ]O\\s+(?:O\\s+)?(?:PARECER\\s+(?:DE\\s+)?)?RISCO\\s+CIR[UÚ]RGICO|N[AÃ]O\\s+HAVENDO\\s+MAIS\\s+NECESSIDADE|SEM\\s+NECESSIDADE\\s+DE\\s+(?:NOVA\\s+)?AVALIA[CÇ][AÃ]O`, 'i');
// o médico anotou que a cirurgia (ou o risco) já foi feito: encerra só se nenhum exame foi pedido e não há "solicito/retorno com…"
const JA_FEITO = /CIRURGIA\s+(?:J[AÁ]\s+)?(?:FOI\s+)?(?:FEITA|REALIZADA)|J[AÁ]\s+(?:FEZ|REALIZOU)\s+(?:A\s+)?CIRURGIA|J[AÁ]\s+OPEROU|J[AÁ]\s+(?:FOI\s+)?SUBMETID[OA]|RISCO\s+(?:CIR[UÚ]RGICO\s+)?(?:J[AÁ]\s+)?(?:FEITO|REALIZADO)|J[AÁ]\s+TEM\s+(?:O\s+)?RISCO/i;
const BLOQUEIO = /N[AÃ]O[\s/]+FORNE[CÇ]O|SOLICIT|\bSOL\.?\s+EX|RETORNO\s+COM|TRAZER|PR[OÓ]XIMA\s+CONSULTA|N[AÃ]O\s+TROUXE|AGUARD|N[AÃ]O\s+COMPARECEU/i;
const NAO_VEIO = /N[AÃ]O\s+COMPARECEU|N[AÃ]O\s+COMPARECIMENTO|AUS[EÊ]NCIA\s+DO\s+PACIENTE/i;
// retorno sem conclusão em que o médico NÃO liberou (01/12/2026: 30 pacientes estavam em JÁ REALIZOU com "NÃO LIBERADO",
// "NÃO FORNEÇO RISCO", "SOLICITO MAPA/ECO/HOLTER…", "ENCAMINHO AO ENDOCRINO…" no retorno)
const NAO_LIBERADO = /N[AÃ]O[\s/]+(?:LIBERAD|FORNE[CÇ]O)|\bSOLICITO\b|\bSOL\.?\s+(?:US|ECO|MAPA|HOLTER|TESTE|EXAMES?|NOV)|ENCAMINH[OA]\b|\bAGUARDO\b|REFOR[CÇ]O\s+A\s+NECESS/i;
// trecho curto do texto do médico (para EVIDÊNCIAS/CONFERIR)
// a evolução vem em campos separados por " | " (alguns só "SIM"/"NÃO" ou o rótulo vazio "NOME DO EXAME TEXTO"): tira o que não é texto
const limpo = t => String(t || '').replace(/NOME DO EXAME TEXTO/gi, ' ').split(/\s*\|+\s*/).map(s => s.replace(/\s+/g, ' ').trim())
  .filter(s => s && !/^(SIM|N[AÃ]O)$/i.test(s)).join(' | ');
const trecho = (t, re) => { const s = limpo(t); const m = re && s.match(re); if (!m) return s.slice(0, 120); const i = Math.max(0, m.index - 30); return `${i > 0 ? '…' : ''}${s.slice(i, m.index + m[0].length + 70).trim()}…`; };
// o retorno m terminou sem liberar o paciente? Devolve o motivo (vazio = liberou ou não dá para dizer).
// Só o texto do próprio retorno: vários médicos copiam a 1ª consulta no começo da evolução ("…SOL EXS 09/11/26 PRE OP
// CATARATA RETORNA COM EXAMES… SOLICITO MAPA") — vale o que vem depois da data do retorno, quando ela aparece.
// Pedido de ECG não conta (o ECG é feito no dia do retorno). Conclusão no retorno (texto ou documento) = liberou.
function naoLiberado(m) {
  const t = limpo(m.texto); const [a, mm, dd] = m.dt.slice(0, 10).split('-');
  const i = Math.max(t.lastIndexOf(`${dd}/${mm}/${a}`), t.lastIndexOf(`${dd}/${mm}/${a.slice(2)}`));
  const parte = i >= 0 ? t.slice(i) : t;
  if (CONCLUSAO_TXT.test(parte) || m.docs.some(d => CONCLUSAO_DOC.test(d.texto) && !/^\s*SOLICITO\b/i.test(d.texto))) return '';
  const alvo = [parte, ...m.docs.map(d => limpo(d.texto))].join(' | ');
  const pedidos = [...new Set(m.pedidos)].filter(p => !PEDIDO.ECG.test(p));
  const neg = NAO_LIBERADO.test(alvo);
  if (!neg && !pedidos.length) return '';
  return [neg ? `"${trecho(alvo, NAO_LIBERADO)}"` : '', pedidos.length ? `pediu: ${pedidos.slice(0, 6).join(', ')}` : ''].filter(Boolean).join(' · ');
}
const conduta = t => { const s = limpo(t); const m = s.match(/#?\s*CONDUTA\s*:?\s*(.{3,150})/i) || s.match(/\bCD\s*:\s*(.{3,150})/i); return (m ? m[1] : s.slice(0, 150)).trim(); };

// ---------- datas ----------
const p2 = n => String(n).padStart(2, '0');
export const agoraLocal = () => { const d = new Date(); return `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())} ${p2(d.getHours())}:${p2(d.getMinutes())}:${p2(d.getSeconds())}`; };
const br = s => { const m = String(s || '').match(/(\d{4})-(\d{2})-(\d{2})/); return m ? `${m[3]}/${m[2]}/${m[1]}` : ''; };
const brCurto = s => br(s).slice(0, 5);
const isoDeBr = s => { const m = String(s || '').match(/(\d{2})\/(\d{2})\/(\d{4})/); return m ? `${m[3]}-${m[2]}-${m[1]}` : ''; };
const somaMeses = (iso, n) => { const [y, m, d] = iso.split('-').map(Number); const t = new Date(y, m - 1 + n, d); return `${t.getFullYear()}-${p2(t.getMonth() + 1)}-${p2(t.getDate())}`; };
const somaDias = (iso, n) => { const [y, m, d] = iso.split('-').map(Number); const t = new Date(y, m - 1, d + n); return `${t.getFullYear()}-${p2(t.getMonth() + 1)}-${p2(t.getDate())}`; };
// data no nome do anexo: "NOME-08_07_2026_1626.pdf" ou "20260717_RX_LAUDO_NOME.pdf"
const dataNoNome = t => { let x = String(t || '').match(/(\d{2})_(\d{2})_(20\d{2})/); if (x) return `${x[3]}-${x[2]}-${x[1]}`;
  x = String(t || '').match(/(?:^|\D)(20\d{2})(\d{2})(\d{2})_/); return x ? `${x[1]}-${x[2]}-${x[3]}` : ''; };

// ---------- PDFs ----------
// Lê o texto de um PDF (pypdf) e guarda só o que interessa: tipo de laudo, data de coleta do hemograma e CPFs citados.
export function analisarTexto(texto) {
  const U = String(texto || '').toUpperCase(); const T = N(texto);
  const info = { chars: U.replace(/\s/g, '').length };
  const iH = U.indexOf('HEMOGRAMA');
  info.hemograma = iH >= 0;
  info.lab = /VALOR(ES)? DE REFERENCIA|RESULTADO:|METODO\.*:|MATERIAL:/.test(T);
  info.rx = /RADIOGRAFIA|RAIO.?X/.test(T) && /TORAX/.test(T);
  info.eco = /ECODOPPLER|ECOCARDIOGRA/.test(T);
  info.holter = /HOLTER/.test(T) && !info.lab;
  info.ergo = /ERGOMETRI/.test(T) && !info.lab;
  info.ecg = /ELETROCARDIOGRAMA/.test(T) && !info.lab && !info.eco;
  if (info.hemograma) {
    const coletas = [...String(texto).matchAll(/Coletad[oa] em\s*\(?\s*(\d{2}\/\d{2}\/\d{4})/gi)].map(m => ({ i: m.index, d: m[1] }));
    const depois = coletas.find(c => c.i > iH); const antes = [...coletas].reverse().find(c => c.i < iH);
    info.coleta = (depois || antes || {}).d || (String(texto).match(/Dt\.?\s*Cadastro:?\s*(\d{2}\/\d{2}\/\d{4})/i) || [])[1] || '';
  }
  const cpfs = new Set();
  for (const m of String(texto).matchAll(/(\d{3}\.\d{3}\.\d{3}-\d{2})|(\d{11})(?=\s*CPF)|CPF\s*:?\s*(\d{11})/g)) cpfs.add(so(m[1] || m[2] || m[3]));
  info.cpfs = [...cpfs];
  return info;
}

function tipoPeloNome(titulo, proc) {
  if (RE.rmNome.test(titulo)) return 'OUTRO'; // ressonância de outros programas (RM de ombro, joelho…): não conta, nem baixa
  if (RE.ecgNome.test(titulo)) return 'ECG';
  if (RE.holterNome.test(titulo)) return 'HOLTER';
  if (RE.ergoNome.test(titulo)) return 'ERGOMÉTRICO';
  if (RE.ecoNome.test(titulo)) return 'ECTT';
  if (RE.rxNome.test(titulo)) return 'RX';
  if (RE.rxProc.test(proc)) return 'RX'; // anexo da marcação "RX TORAX 2 INC" (laudo ou imagem)
  if (RE.ecoProc.test(proc)) return 'ECTT';
  if (RE.holterProc.test(proc)) return 'HOLTER';
  if (RE.ergoProc.test(proc)) return 'ERGOMÉTRICO';
  if (RE.labNome.test(titulo)) return 'LAB'; // ainda precisa do texto (hemograma e data)
  return '';
}

function tipoPeloTexto(info) {
  if (info.erro || info.chars < 40) return 'ILEGIVEL';
  if (info.hemograma) return 'LAB';
  if (info.rx) return 'RX';
  if (info.eco) return 'ECTT';
  if (info.holter) return 'HOLTER';
  if (info.ergo) return 'ERGOMÉTRICO';
  if (info.ecg) return 'ECG';
  if (info.lab) return 'LAB-SEM-HEMOGRAMA';
  return 'OUTRO';
}

// programa pelo começo da HDA (o título que o médico dá à consulta): "#HDA: RISCO CIRÚRGICO - …", "HDA: PRÉ-OPERATÓRIO…",
// "PRE OP - VARIZES…" (texto que já começa assim) = Risco · "#HDA: CARDIOLOGIA - …" = Adulto · senão '' (decidem os exames)
export function programaDaHda(texto) {
  const t = String(texto || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase();
  const m = t.match(/#?\s*HDA\s*:?\s*([^/|#.]{0,40})/) || t.match(/^\s*()(?=RISCO\s*CIR|PRE[\s-]*OP)/);
  const ini = m ? (m[1] || t.trim().slice(0, 40)) : '';
  if (/^\s*(RISCO\s*CIR|PRE[\s-]*OP|AVALIACAO\s+PRE)/.test(ini)) return 'RISCO CIRÚRGICO';
  if (/^\s*CARDIO/.test(ini)) return 'ADULTO';
  return '';
}

// ---------- classificação de um paciente ----------
// reg: cadastro do robô {cpf, nome, polo, programa, data, telefone, antigo}; pront: prontuarios()[cpf];
// anexos: {id_arquivo: análise do texto}. Devolve o resultado; resultado.faltaLer = PDFs que ainda precisam ser lidos.
export function classificar(reg, pront, anexos, agora = agoraLocal()) {
  const hoje = agora.slice(0, 10);
  const out = { cpf: reg.cpf, nome: reg.nome, em: agora, exames: {}, evid: {}, conferir: [], aTratar: [], faltaLer: [], polo: reg.polo || '',
    programa: reg.programa || 'A DEFINIR', primeira: reg.data || '', retorno: '', jaRealizou: false, tels: [], consultas: [] };
  if (!pront || pront.erro) { out.erro = pront ? pront.erro : 'não consultado'; return out; }
  if (!pront.achado) { out.conferir.push(['CPF não encontrado no Klingo', '']); out.semKlingo = true; return out; }
  out.nomeKlingo = pront.pacientes[0].nome;
  out.tels = pront.pacientes.flatMap(p => p.tels.map(t => t.num));
  const marc = pront.marc.filter(m => !m.cancelada).sort((a, b) => a.dt.localeCompare(b.dt));
  const consultas = marc.filter(m => RE.consulta.test(m.proc) || RE.retorno.test(m.proc));
  // dias com consulta/retorno de cardiologia finalizado: o cardio-agendas.mjs usa para saber quem faltou ao retorno agendado
  out.consultas = [...new Set(consultas.filter(m => m.finalizado && m.dt <= agora).map(m => m.dt.slice(0, 10)))];
  const primeira = consultas.find(m => RE.consulta.test(m.proc) && m.dt >= INICIO && m.finalizado) || consultas.find(m => m.dt >= INICIO && m.finalizado) || null;
  if (!primeira) out.conferir.push(['Sem consulta de cardiologia finalizada no Klingo desde 06/2026',
    consultas.map(m => `${m.proc} ${br(m.dt)} (${m.status || 'sem status'})`).join('; ') || 'nenhuma marcação de cardiologia']);
  if (primeira) { out.primeira = br(primeira.dt); out.polo = POLOS[primeira.uo] || reg.polo || `unidade ${primeira.uo}`; }
  const doCiclo = consultas.filter(m => !primeira || m.dt >= primeira.dt);
  const pedidos = doCiclo.flatMap(m => m.pedidos);
  const pedido = Object.fromEntries(EXAMES.map(e => [e, pedidos.some(p => PEDIDO[e].test(p))]));

  // programa (17/11/2026, pedido dela: "pedido de RX de tórax não necessariamente é risco cirúrgico — é o que o Klingo
  // definir"): 1º o que o médico escreveu no começo da HDA da consulta ("#HDA: RISCO CIRÚRGICO - CATARATA…" / "PRE OP -
  // VARIZES…" = Risco; "#HDA: CARDIOLOGIA - …" = Adulto); só sem isso, pelos exames pedidos (como antes)
  const textoCiclo = doCiclo.map(m => `${m.texto} ${m.docs.map(d => d.titulo).join(' ')}`).join(' ');
  const pedeRx = pedido.RX; const pedeAdulto = pedido.HOLTER || pedido['ERGOMÉTRICO'] || pedido.ECTT;
  let progK = '';
  for (const m of doCiclo) { progK = programaDaHda(m.texto); if (progK) break; }
  if (progK) { /* o médico definiu */ }
  else if (pedeRx && !pedeAdulto) progK = 'RISCO CIRÚRGICO';
  else if (pedeAdulto && !pedeRx) progK = 'ADULTO';
  // os dois pedidos: o texto decide. "PRE OP …" no meio do texto também é Risco (01/12/2026: ADILSON FERREIRA LIMA,
  // retorno "SOL EXS 09/11/26 PRE OP CATARATA … SOLICITO TESTE ERGOMÉTRICO" tinha caído em ADULTO)
  else if (pedeAdulto && pedeRx) progK = /RISCO\s*CIR|PR[EÉ][\s-]*OP/i.test(textoCiclo) ? 'RISCO CIRÚRGICO' : 'ADULTO';
  else if (/RISCO\s*CIR|PR[EÉ][\s-]*OP/i.test(textoCiclo)) progK = 'RISCO CIRÚRGICO';
  out.programa = progK || reg.programa || 'A DEFINIR';
  if (progK && reg.programa && progK !== reg.programa) out.conferir.push([programaDaHda(doCiclo.map(m => m.texto).find(t => programaDaHda(t)) || '') ? 'Programa mudou pelo texto do médico (HDA)' : 'Programa mudou pelos pedidos do Klingo',
    `planilha antiga: ${reg.programa} → Klingo: ${progK} (pedidos: ${[...new Set(pedidos)].filter(p => /RX|T[OÓ]RAX|HOLTER|ERGOM|ECOCARDIO/i.test(p)).join(', ') || '—'})`]);

  // exames: evidências por marcação e por anexo (só marcações de cardiologia/exames, não de outras especialidades)
  const ev = Object.fromEntries(EXAMES.map(e => [e, []])); const ilegiveis = []; const labSemHemo = [];
  for (const m of marc.filter(x => !RE.outraEsp.test(x.proc))) {
    const dm = m.dt.slice(0, 10);
    if (m.finalizado && RE.ecoProc.test(m.proc)) ev.ECTT.push({ dt: m.dt, real: dm, txt: `ECO ${br(m.dt)}` });
    if (m.finalizado && RE.holterProc.test(m.proc)) ev.HOLTER.push({ dt: m.dt, real: dm, txt: `HOLTER ${br(m.dt)}` });
    if (m.finalizado && RE.ergoProc.test(m.proc)) ev['ERGOMÉTRICO'].push({ dt: m.dt, real: dm, txt: `ERGOMÉTRICO ${br(m.dt)}` });
    const doExame = !RE.consulta.test(m.proc) && !RE.retorno.test(m.proc); // anexo na marcação do próprio exame (RX TORAX, ECO…)
    for (const a of m.arquivos) {
      const quando = (a.dt || m.dt).slice(0, 10);
      // data em que o exame foi feito, quando dá para saber (o anexo às vezes entra meses depois): marcação do exame ou data no nome
      const real = dataNoNome(a.titulo) || (doExame ? dm : '');
      const pdf = a.tipo === 'pdf' || /\.pdf$/i.test(a.titulo);
      const peloNome = tipoPeloNome(a.titulo, m.proc);
      if (peloNome === 'OUTRO') continue;
      if (peloNome && peloNome !== 'LAB') { ev[peloNome].push({ dt: quando, real, txt: `${a.titulo} (${br(quando)})` }); continue; }
      if (!pdf) { ilegiveis.push(a.titulo); continue; } // foto sem nome conhecido
      const info = anexos[a.id];
      if (!info) { out.faltaLer.push(a); continue; }
      const t = tipoPeloTexto(info);
      if (info.cpfs && info.cpfs.length && !info.cpfs.includes(reg.cpf) && t !== 'ILEGIVEL' && t !== 'OUTRO') {
        if (info.cpfs.some(x => umDigito(x, reg.cpf))) out.conferir.push(['CPF no PDF com 1 dígito diferente (contei: provável erro de digitação)', `${a.titulo} (CPF no PDF: ${info.cpfs.map(fmtCpf).join(', ')})`]);
        else { out.conferir.push(['PDF com CPF de outra pessoa (não contei)', `${a.titulo} (CPF no PDF: ${info.cpfs.map(fmtCpf).join(', ')})`]); continue; }
      }
      if (t === 'LAB') {
        const coleta = isoDeBr(info.coleta) || quando; const vence = somaMeses(coleta, MESES_LAB);
        ev.LAB.push({ dt: coleta, real: isoDeBr(info.coleta) || real, valido: vence >= hoje, txt: `hemograma coletado em ${br(coleta)} (${vence >= hoje ? 'vale até' : 'venceu em'} ${br(vence)}) — ${a.titulo}` });
      } else if (t === 'ILEGIVEL') ilegiveis.push(a.titulo);
      else if (t === 'LAB-SEM-HEMOGRAMA') labSemHemo.push(a.titulo);
      else if (EXAMES.includes(t)) ev[t].push({ dt: quando, real, txt: `${a.titulo} (${br(quando)})` });
    }
  }
  const duvida = [];
  for (const e of EXAMES) {
    const achados = ev[e].sort((a, b) => b.dt.localeCompare(a.dt));
    let v = '';
    if (e === 'LAB') { if (achados.some(x => x.valido)) v = 'SIM'; else if (achados.length) v = 'VENCIDO'; }
    else if (achados.length) v = 'SIM';
    if (!v) {
      if (!pedido[e]) v = 'NÃO PEDIDO';
      else if (ilegiveis.length) { v = '?'; duvida.push(e); }
      else v = SEM_FONTE.has(e) ? '' : 'NÃO';
    }
    out.exames[e] = v;
    const melhor = e === 'LAB' ? (achados.find(x => x.valido) || achados[0]) : achados[0];
    out.evid[e] = melhor ? melhor.txt : e === 'LAB' && labSemHemo.length ? `laboratório sem hemograma: ${labSemHemo.join(', ')}` : '';
  }

  // retorno / conclusão
  if (primeira) {
    const finalizadas = doCiclo.filter(m => m.finalizado && m.dt <= agora);
    const docConclusivo = d => CONCLUSAO_DOC.test(d.texto) && !/^\s*SOLICITO\b/i.test(d.texto);
    const concl = finalizadas.map(m => ({ m, d: m.docs.find(docConclusivo) || (CONCLUSAO_TXT.test(m.texto) ? { titulo: 'evolução da consulta' } : null) })).find(x => x.d);
    const retornos = doCiclo.filter(m => m.id !== primeira.id && (RE.retorno.test(m.proc) || m.dt.slice(0, 10) !== primeira.dt.slice(0, 10)));
    const feitos = retornos.filter(m => m.finalizado && m.dt <= agora);
    const futuros = retornos.filter(m => !m.finalizado && m.dt > agora);
    const faltou = retornos.filter(m => !m.finalizado && m.dt <= agora && m.dt.slice(0, 10) < hoje);
    const exigidos = EXIGIDOS[out.programa] || EXIGIDOS['RISCO CIRÚRGICO'];
    const faltam = exigidos.filter(e => !SEM_FONTE.has(e) && pedido[e] && out.exames[e] !== 'SIM');
    const nenhumPedido = !EXAMES.some(e => pedido[e]);
    const jaFeito = finalizadas.find(m => JA_FEITO.test(limpo(m.texto)));
    const encerra = jaFeito && nenhumPedido && !BLOQUEIO.test(limpo(jaFeito.texto)) && !futuros.length;
    // retorno = consulta DEPOIS dos exames: data em que o último exame pedido ficou pronto (só datas confiáveis:
    // coleta do hemograma, marcação do exame, data no nome do anexo; a data de envio do anexo não serve)
    const desde = e => ev[e].filter(x => x.real && (e !== 'LAB' || x.valido)).map(x => x.real).sort()[0] || '';
    const pronto = exigidos.filter(e => !SEM_FONTE.has(e) && pedido[e]).map(desde).filter(Boolean).sort().pop() || '';
    const depois = feitos.filter(m => !pronto || m.dt.slice(0, 10) >= pronto);
    if (concl) {
      out.jaRealizou = true;
      out.retorno = `${concl.m.id === primeira.id ? 'CONCLUÍDO NA 1ª CONSULTA' : 'RETORNO REALIZADO'} ${br(concl.m.dt)}`;
      out.conclusao = concl.d.titulo === 'evolução da consulta'
        ? `"${trecho(concl.m.texto, CONCLUSAO_TXT)}" em ${br(concl.m.dt)}${concl.m.medico ? ' — ' + concl.m.medico : ''}`
        : `${concl.d.titulo} em ${br(concl.m.dt)}${concl.m.medico ? ' — ' + concl.m.medico : ''}`;
    } else if (encerra) {
      // sem exame pedido e o médico anotou "cirurgia já feita" / "já tem risco": nada a esperar, não volta
      out.jaRealizou = true;
      out.retorno = `ENCERRADO ${jaFeito.id === primeira.id ? 'NA 1ª CONSULTA ' : ''}${br(jaFeito.dt)}`;
      out.conclusao = `"${trecho(jaFeito.texto, JA_FEITO)}" em ${br(jaFeito.dt)}${jaFeito.medico ? ' — ' + jaFeito.medico : ''}`;
    } else if (feitos.length) {
      const u = feitos[feitos.length - 1];
      if (faltam.length === 1 && faltam[0] === 'ECG') {
        // APTO* (13/11/2026): o ECG é feito no dia do retorno — se ainda não está no Klingo, conferir o anexo
        out.retorno = `RETORNO ${br(u.dt)} — FALTA O ECG DO DIA NO KLINGO`;
        out.conferir.push(['Retorno de APTO* (ECG no dia): o ECG do dia não está no Klingo', `retorno ${br(u.dt)} (${POLOS[u.uo] || 'unidade ' + u.uo}): anexar o ECG feito no dia`]);
      } else if (faltam.length) {
        out.retorno = `RETORNO ${br(u.dt)} SEM EXAMES COMPLETOS`;
        out.conferir.push(['Retorno feito sem os exames completos no Klingo', `retorno ${br(u.dt)} (${POLOS[u.uo] || 'unidade ' + u.uo}); faltam: ${faltam.join(', ')}`]);
      } else if (depois.length) {
        // 01/12/2026: retorno com os exames completos, mas o médico não liberou (pediu exame novo, encaminhou, "NÃO
        // LIBERADO"): não é JÁ REALIZOU — vai para A TRATAR para o polo ver o exame/encaminhamento e o novo retorno
        const ur = depois[depois.length - 1]; const motivo = naoLiberado(ur);
        if (motivo) {
          out.retorno = `RETORNO ${br(ur.dt)} — NÃO LIBERADO`;
          out.aTratar.push(`NÃO LIBERADO NO RETORNO (${br(ur.dt)}) — ${motivo}`);
        } else { out.jaRealizou = true; out.retorno = `RETORNO REALIZADO ${br(ur.dt)}`; }
      }
      else {
        // a consulta foi antes de os exames ficarem prontos (ex.: foi nela que o médico pediu): ainda falta o retorno
        out.retorno = `CONSULTA ${br(u.dt)} ANTES DOS EXAMES`;
        out.conferir.push(['Consulta depois da 1ª, mas antes dos exames ficarem prontos: falta o retorno com os resultados', `consulta ${br(u.dt)} (${POLOS[u.uo] || 'unidade ' + u.uo}); exames prontos em ${br(pronto)}`]);
      }
    }
    if (!out.jaRealizou && futuros.length) { const f = futuros[0]; out.retorno = `AGENDADO ${br(f.dt)} ${f.dt.slice(11, 16)}${POLOS[f.uo] ? ' ' + POLOS[f.uo] : ''}`; }
    else if (!out.jaRealizou && !feitos.length && faltou.length) out.retorno = `NÃO COMPARECEU ${br(faltou[faltou.length - 1].dt)}`;
    for (const m of depois) {
      const novos = [...m.pedidos, ...m.docs.filter(d => /^\s*SOLICITO\b/i.test(d.texto)).map(d => d.texto.slice(0, 90))];
      if (novos.length) out.conferir.push(['No retorno o médico pediu exame novo', `${br(m.dt)}: ${[...new Set(novos)].slice(0, 8).join(', ')}`]);
    }
    if (!out.jaRealizou) {
      const naoVeio = finalizadas.find(m => NAO_VEIO.test(limpo(m.texto)));
      if (naoVeio) out.conferir.push(['Consulta finalizada com a anotação "não compareceu"', `${br(naoVeio.dt)} (${naoVeio.medico || 'sem médico'}): "${trecho(naoVeio.texto, NAO_VEIO)}"`]);
      // vai para a aba A TRATAR (o polo encerra a OCI ou devolve à lista); a parte antes de " — " é a chave do motivo
      else if (jaFeito) out.aTratar.push(`MÉDICO ANOTOU CIRURGIA/RISCO JÁ FEITO (${br(jaFeito.dt)}) — "${trecho(jaFeito.texto, JA_FEITO)}"`);
      else if (nenhumPedido && out.programa !== 'A DEFINIR') out.conferir.push(['Nenhum exame do programa pedido no Klingo: conferir', `1ª consulta ${br(primeira.dt)} (${primeira.medico || 'sem médico'}), conduta: "${conduta(primeira.texto)}"`]);
    }
  }
  // avisos que só importam para quem ainda não terminou
  if (!out.jaRealizou && primeira) {
    const exigidos = EXIGIDOS[out.programa] || EXIGIDOS['RISCO CIRÚRGICO'];
    if (duvida.length) out.conferir.push([`Anexo que o robô não lê (foto/escaneado): conferir ${duvida.join(', ')}`, ilegiveis.join('; ')]);
    else if (ilegiveis.length && exigidos.some(e => out.exames[e] !== 'SIM')) out.conferir.push(['Anexo que o robô não lê (foto/escaneado): conferir os exames', ilegiveis.join('; ')]);
    if (out.exames.LAB === 'VENCIDO') out.conferir.push(['LAB vencido (hemograma com mais de 6 meses)', out.evid.LAB]);
    if (out.programa === 'A DEFINIR') out.conferir.push(['Programa a definir: sem pedido de exames no Klingo', `1ª consulta ${br(primeira.dt)} (${primeira.medico}): ${primeira.texto.slice(0, 150)}`]);
  }
  return out;
}

// texto da coluna EVIDÊNCIAS
const evidencias = r => [...EXAMES.filter(e => r.evid && r.evid[e]).map(e => `${e}: ${r.evid[e]}`),
  r.conclusao ? `Conclusão: ${r.conclusao}` : ''].filter(Boolean).join(' · ');

// ---------- arquivos do robô ----------
function lerMapa(nome, chave) { return Object.fromEntries(lerJsonl(arq(nome)).map(x => [x[chave], x])); }
function regravarJsonl(nome, itens) {
  const tmp = arq(nome + '.tmp'); fs.writeFileSync(tmp, itens.map(x => JSON.stringify(x)).join('\n') + (itens.length ? '\n' : ''));
  fs.renameSync(tmp, arq(nome));
}
const lerEstado = () => { try { return JSON.parse(fs.readFileSync(arq('estado.json'), 'utf8')); } catch { return {}; } };
const gravarEstado = e => fs.writeFileSync(arq('estado.json'), JSON.stringify(e, null, 1));

// Baixa os PDFs (link temporário do S3, vale 1 h), lê o texto e guarda a análise em anexos.jsonl. Apaga os PDFs.
// Até 3 tentativas por PDF; se falhar, o paciente vai para CONFERIR e é refeito na próxima rodada.
async function lerPdfs(lista, anexos) {
  if (!lista.length) return 0;
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'iev-cardio-pdf-'));
  try {
    const baixados = []; let i = 0;
    await Promise.all(Array.from({ length: 4 }, async () => {
      while (i < lista.length) {
        const a = lista[i++];
        if (a.kb > 25000) { anexos[a.id] = { id: a.id, titulo: a.titulo, erro: `PDF grande demais (${a.kb} KB)`, chars: 0, lidoEm: agoraLocal() }; anexarJsonl(arq('anexos.jsonl'), anexos[a.id]); continue; }
        for (let tentativa = 1; tentativa <= 3; tentativa++) {
          try {
            const r = await fetch(a.url, { signal: AbortSignal.timeout(180000) });
            if (!r.ok) throw new Error('HTTP ' + r.status);
            const f = path.join(dir, `${a.id}.pdf`); fs.writeFileSync(f, Buffer.from(await r.arrayBuffer())); baixados.push({ a, f });
            break;
          } catch (e) {
            if (tentativa === 3) console.log(`  não consegui baixar ${a.titulo}: ${e.message}`);
            else await new Promise(ok => setTimeout(ok, 3000 * tentativa));
          }
        }
      }
    }));
    for (let k = 0; k < baixados.length; k += 25) {
      const lote = baixados.slice(k, k + 25);
      const textos = textosPdf(lote.map(x => x.f));
      lote.forEach(({ a }, j) => {
        const t = textos[j] || {};
        const info = { id: a.id, titulo: a.titulo, paginas: t.paginas || 0, ...(t.erro ? { erro: t.erro, chars: 0 } : analisarTexto(t.texto)), lidoEm: agoraLocal() };
        anexos[a.id] = info; anexarJsonl(arq('anexos.jsonl'), info);
      });
    }
    return baixados.length;
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
}

// Confere uma lista de cadastros no Klingo (prontuário + PDFs), gravando cada resultado em resultados.jsonl.
async function conferir(c, regs, { detalhe = false } = {}) {
  fs.mkdirSync(PASTA, { recursive: true });
  const anexos = lerMapa('anexos.jsonl', 'id');
  const t0 = Date.now(); let pdfs = 0; const res = {};
  const porCpf = Object.fromEntries(regs.map(r => [r.cpf, r]));
  const cpfs = regs.map(r => r.cpf);
  for (let k = 0; k < cpfs.length; k += 25) {
    const lote = cpfs.slice(k, k + 25);
    const pront = await prontuarios(c, lote);
    let rs = lote.map(cpf => classificar(porCpf[cpf], pront[cpf], anexos));
    const faltam = rs.flatMap(r => r.faltaLer);
    if (faltam.length) { pdfs += await lerPdfs(faltam, anexos); rs = lote.map(cpf => classificar(porCpf[cpf], pront[cpf], anexos)); }
    for (const r of rs) {
      if (r.faltaLer.length) r.conferir.push(['PDF não baixado (falha de rede): o robô confere de novo na próxima rodada', r.faltaLer.map(a => a.titulo).join('; ')]);
      delete r.faltaLer; res[r.cpf] = r; anexarJsonl(arq('resultados.jsonl'), r);
      if (detalhe) console.log(`  ${r.nome} | ${EXAMES.map(e => `${e} ${r.exames[e] || '-'}`).join(' | ')} | ${r.jaRealizou ? 'JÁ REALIZOU' : ''} ${r.retorno}`);
    }
    const feitos = Math.min(k + 25, cpfs.length); const seg = (Date.now() - t0) / 1000;
    console.log(`${hora()} conferidos ${feitos}/${cpfs.length} (${(feitos * 100 / cpfs.length).toFixed(1).replace('.', ',')}%) | PDFs lidos ${pdfs} | ~${Math.ceil(seg / feitos * (cpfs.length - feitos) / 60)} min restantes`);
  }
  return res;
}

// ---------- agenda: pacientes novos e CPF de quem só tem o nome ----------
async function varrerAgenda(c, ini, fim) {
  let cache = {}; try { cache = JSON.parse(fs.readFileSync(arq('agenda.json'), 'utf8')); } catch { /* primeira vez */ }
  const recente = somaDias(agoraLocal().slice(0, 10), -7);
  const lista = dias(ini, fim); let n = 0;
  for (const d of lista) {
    if (cache[d] && d < recente) continue;
    const L = await agenda(c, d);
    cache[d] = L.filter(x => /CARDIO/i.test(x.procedimento)).map(x => ({ hora: x.hora, cpf: cpf11(x.cpf), nome: x.paciente, proc: x.procedimento, status: x.status, uo: x.unidade }));
    if (++n % 10 === 0) { console.log(`${hora()} agenda: ${br(d)} (${n} dias lidos)`); fs.writeFileSync(arq('agenda.json'), JSON.stringify(cache)); }
  }
  fs.writeFileSync(arq('agenda.json'), JSON.stringify(cache));
  return cache;
}

function novosDaAgenda(cache, cadastro, desde) {
  const novos = {};
  for (const [d, itens] of Object.entries(cache)) {
    if (d < desde) continue;
    for (const x of itens) {
      if (!x.cpf || cadastro[x.cpf] || novos[x.cpf] || !UO_PROGRAMA.has(x.uo) || !RE.consulta.test(x.proc) || !/finaliz|conclu|atendid/i.test(x.status || '')) continue;
      novos[x.cpf] = { cpf: x.cpf, nome: x.nome, polo: POLOS[x.uo] || '', programa: '', data: br(d), telefone: '', origem: `agenda do Klingo ${br(d)}` };
    }
  }
  return Object.values(novos);
}

// ---------- planilha antiga (migração) ----------
const ABAS_ANTIGAS = [
  ['Samambaia - Risco Cirúrgico', 'Samambaia', 'RISCO CIRÚRGICO'], ['Samambaia - Cardiologia', 'Samambaia', 'ADULTO'],
  ['Sobradinho - Risco Cirúrgico', 'Sobradinho', 'RISCO CIRÚRGICO'], ['Sobradinho - Cardiologia', 'Sobradinho', 'ADULTO'],
  ['A classificar', '', ''], ['Só no controle Samambaia', 'Samambaia', ''],
];
function lerPlanilhaAntiga(arquivo) {
  const regs = []; const conferirAntigo = [];
  for (const [aba, polo, programa] of ABAS_ANTIGAS) {
    const L = lerLinhas(arquivo, { aba }); const h = L[0].map(x => N(x)); const col = nome => h.indexOf(N(nome));
    const v = (l, nome) => { const i = col(nome); return i >= 0 ? String(l[i] ?? '').trim() : ''; };
    for (const l of L.slice(1)) {
      const nome = v(l, 'PACIENTE').replace(/\s+/g, ' '); if (!nome) continue;
      const obs = v(l, 'OBSERVAÇÃO'); const o = N(obs);
      regs.push({ cpf: cpf11(v(l, 'CPF')), nome, telefone: v(l, 'TELEFONE'), polo: v(l, 'POLO') || polo, programa, data: v(l, 'DATA CONSULTA').slice(0, 10),
        origem: `planilha antiga (${aba})`,
        antigo: { aba, rx: v(l, 'RX'), ecg: v(l, 'ECG'), lab: v(l, 'LAB'), ectt: v(l, 'ECTT'), obs, status: o.startsWith('JA REALIZADO') ? 'JÁ REALIZADO' : o.startsWith('AGENDADO') ? 'AGENDADO' : '' } });
    }
  }
  const C = lerLinhas(arquivo, { aba: 'Conferir Samambaia' });
  for (const l of C.slice(1)) if (l[0]) conferirAntigo.push({ nome: String(l[0]).trim(), cpf: cpf11(l[1]), detalhe: `${l[7] || ''} (controle Samambaia: LAB ${l[4] || '-'}, ECG ${l[5] || '-'}, ${l[6] || ''}, data ${l[3] || '-'})` });
  return { regs, conferirAntigo };
}

// Acha o CPF de quem está sem (aba "Só no controle Samambaia"): mesmo nome (ou parecido) na agenda de cardiologia do
// dia da consulta; senão pela busca de nome do Klingo (um só cadastro com o nome exato).
async function acharCpfs(c, semCpf, cacheAgenda) {
  const porNome = {};
  for (const r of semCpf) {
    const d = isoDeBr(r.data); const k = N(r.nome);
    let m = (cacheAgenda[d] || []).filter(x => x.cpf && N(x.nome) === k);
    if (!m.length) m = (cacheAgenda[d] || []).filter(x => x.cpf && parecido(N(x.nome), k));
    const cpfs = [...new Set(m.map(x => x.cpf))];
    if (cpfs.length === 1) { r.cpf = cpfs[0]; r.viaCpf = `agenda de ${r.data}`; } else porNome[r.nome] = r;
  }
  const nomes = Object.keys(porNome);
  if (nomes.length) {
    const achados = await buscarNomes(c, nomes, { saida: arq('nomes.jsonl') });
    for (const nome of nomes) { const x = resolverNome(achados[nome]); if (x.cpf) { porNome[nome].cpf = x.cpf; porNome[nome].viaCpf = 'busca pelo nome no Klingo'; } else porNome[nome].semCpfMotivo = x.motivo; }
  }
}

// junta cadastros repetidos (mesmo CPF em 2 abas): fica o da aba de programa definido; observações somadas
function juntar(regs) {
  const m = new Map(); const sem = [];
  for (const r of regs) {
    if (!r.cpf) { sem.push(r); continue; }
    const a = m.get(r.cpf);
    if (!a) { m.set(r.cpf, r); continue; }
    const fica = a.programa || !r.programa ? a : r; const sai = fica === a ? r : a;
    fica.antigo.obs = [fica.antigo.obs, `(também em ${sai.antigo.aba}: ${sai.antigo.obs || 'sem observação'})`].filter(Boolean).join(' ');
    fica.telefone ||= sai.telefone; m.set(r.cpf, fica);
  }
  return { regs: [...m.values()], sem };
}

// ---------- saídas ----------
function linhaKlingo(reg, r) {
  const tels = reg.telefone || (r.tels || []).map(t => telefone(t)).filter(t => t.valido).sort((a, b) => b.celular - a.celular)
    .map(t => t.fmt).filter((v, i, a) => a.indexOf(v) === i).join(' / ');
  return [fmtCpf(reg.cpf), reg.nome || r.nomeKlingo || '', tels, r.polo || reg.polo || '', r.programa || reg.programa || 'A DEFINIR', r.primeira || reg.data || '',
    ...EXAMES.map(e => (r.exames || {})[e] ?? ''), r.jaRealizou ? 'SIM' : '', r.retorno || '', evidencias(r), r.em ? `${br(r.em)} ${r.em.slice(11, 16)}` : '',
    reg.antigo && reg.antigo.obs ? reg.antigo.obs : ''];
}

// divergências com a planilha antiga (só para informar: o Klingo é a verdade)
function divergenciasAntigas(reg, r) {
  const out = []; const a = reg.antigo; if (!a || r.semKlingo || r.erro) return out;
  if (a.status === 'JÁ REALIZADO' && !r.jaRealizou) out.push(['Planilha antiga dizia JÁ REALIZADO; o Klingo não tem retorno nem parecer', a.obs.slice(0, 160)]);
  const sumiu = [['RX', a.rx], ['ECG', a.ecg], ['LAB', a.lab], ['ECTT', a.ectt]].filter(([e, v]) => N(v) === 'SIM' && r.exames[e] !== 'SIM').map(([e]) => `${e} (Klingo: ${r.exames[e] || 'vazio'})`);
  if (sumiu.length && !r.jaRealizou) out.push(['Planilha antiga marcava SIM e o Klingo não tem: anexar no Klingo', sumiu.join(', ')]);
  return out;
}

// Motivos de A TRATAR vindos do Klingo ("o médico anotou que a cirurgia/o risco já foi feito"). Resultados de antes de
// 12/11/2026 traziam isso como item da CONFERIR: converte (a parte antes de " — " é a chave do motivo no Apps Script).
const LEGADO_TRATAR = /^O médico anotou que a cirurgia\/o risco já foi feito/;
function motivosKlingo(r) {
  if (r.jaRealizou) return [];
  if (Array.isArray(r.aTratar)) return r.aTratar;
  return (r.conferir || []).filter(([m]) => LEGADO_TRATAR.test(m)).map(([, d]) => {
    const x = String(d || '').match(/^(\d{2}\/\d{2}\/\d{4}):\s*(.*)$/);
    return x ? `MÉDICO ANOTOU CIRURGIA/RISCO JÁ FEITO (${x[1]}) — ${x[2]}` : `MÉDICO ANOTOU CIRURGIA/RISCO JÁ FEITO — ${d}`;
  });
}

// aba ROBÔ das planilhas Google (12/11/2026): colunas da KLINGO + agenda (lidas pelo nome do cabeçalho no Apps Script)
// CONSULTAS NO KLINGO (13/11/2026): datas das consultas/retornos de cardiologia finalizados ("-" = nenhuma; vazio = resultado
// antigo, sem essa informação) — o Apps Script usa para saber se o paciente agendado à mão pelo polo veio ou faltou
export const COLUNAS_ROBO = [...COLUNAS_KLINGO, 'AGENDAMENTO', 'DISPAROS', 'A TRATAR', 'CONSULTAS NO KLINGO'];
const LARG_ROBO = [15, 38, 30, 12, 17, 12, 11, 11, 11, 11, 11, 13, 11, 34, 90, 16, 60, 40, 60, 60, 30];
const ARQ_CONFERIR = path.resolve(PASTA, '..', 'CONFERIR - Controle Cardiologia.xlsx');

function gravarSaidas(cadastro, resultados, extras = [], agendas = { porCpf: {}, conferir: [] }) {
  const regs = Object.values(cadastro).filter(r => r.cpf).sort((a, b) => N(a.nome).localeCompare(N(b.nome)));
  const linhas = regs.map(reg => linhaKlingo(reg, resultados[reg.cpf] || {}));
  const robo = regs.map((reg, i) => {
    const r = resultados[reg.cpf] || {}; const a = agendas.porCpf[reg.cpf] || {};
    return [...linhas[i], a.agendamento || '', (a.disparos || []).join(' · '), [...(a.tratar || []), ...motivosKlingo(r)].join(' ¦ '),
      Array.isArray(r.consultas) ? (r.consultas.length ? r.consultas.join(' ') : '-') : ''];
  });
  const conf = [];
  for (const reg of regs) {
    const r = resultados[reg.cpf] || {}; const polo = r.polo || reg.polo || '';
    for (const [motivo, det] of [...(r.conferir || []).filter(([m]) => !LEGADO_TRATAR.test(m)), ...divergenciasAntigas(reg, r), ...(r.cpf ? [] : [['Ainda não conferido no Klingo', '']])])
      conf.push([reg.nome, fmtCpf(reg.cpf), polo, motivo, det || '']);
  }
  // "Paciente novo" é só aviso (já aparece no HISTÓRICO como "entraram na planilha"): fica fora da CONFERIR
  for (const x of extras) if (!/^Paciente novo/i.test(x[3])) conf.push(x);
  conf.push(...agendas.conferir);
  // paciente cujo polo/programa não tem planilha (ex.: polo que não é Samambaia/Sobradinho): não aparece no Google
  const cfg = lerGoogleCfg();
  if (cfg && Array.isArray(cfg.polos) && cfg.polos.length) {
    const conhecidos = new Set(cfg.polos.map(p => chavePolo(p.polo, p.programa)));
    for (const l of linhas) if (!conhecidos.has(chavePolo(l[3], l[4]))) conf.push([l[1], l[0], l[3], 'Paciente fora das 4 planilhas dos polos (não aparece no Google)', `polo "${l[3] || 'vazio'}" · ${l[4]}`]);
  }
  conf.sort((a, b) => N(a[0]).localeCompare(N(b[0])) || String(a[3]).localeCompare(String(b[3])));
  const abas = [
    { nome: 'KLINGO', colunas: COLUNAS_KLINGO, linhas, larguras: LARG_ROBO.slice(0, COLUNAS_KLINGO.length), quebrar: [] },
    { nome: 'CONFERIR', colunas: COLUNAS_CONFERIR, linhas: conf, larguras: [38, 15, 12, 60, 90], quebrar: ['DETALHE'] },
  ];
  let onde;
  try { onde = gravarXlsx(arq('klingo-robo.xlsx'), abas); }
  catch (e) { onde = `NÃO gravado (${/Permission/i.test(e.message) ? 'klingo-robo.xlsx está aberto no Excel: feche e rode "agendas"' : e.message.slice(0, 160)})`; }
  const ondeConf = gravarConferirLocal(conf, cadastro, resultados);
  return { abas, onde, linhas, conf, ondeConf, robo: { colunas: COLUNAS_ROBO, linhas: robo } };
}

// planilhas\consultas\cardio\CONFERIR - Controle Cardiologia.xlsx (pedido de 12/11/2026: a CONFERIR saiu das planilhas
// Google e virou planilha local, para irmos tratando e melhorando o robô). RESUMO = 1 linha por motivo, do maior para o
// menor; ITENS = 1 linha por paciente e motivo. NOTA e DESDE ficam de uma rodada para outra (chave: CPF + motivo).
function gravarConferirLocal(conf, cadastro, resultados) {
  const chave = (cpf, nome, motivo) => `${cpf11(cpf) || N(nome)}|${N(motivo)}`;
  const antes = new Map();
  if (fs.existsSync(ARQ_CONFERIR)) {
    try {
      const L = lerLinhas(ARQ_CONFERIR, { aba: 'ITENS' }); const h = (L[0] || []).map(x => N(x)); const i = n => h.indexOf(n);
      for (const l of L.slice(1)) antes.set(chave(l[i('CPF')], l[i('PACIENTE')], l[i('MOTIVO')]), { desde: String(l[i('DESDE')] ?? ''), nota: String(l[i('NOTA')] ?? '') });
    } catch (e) { console.log(`  (não consegui ler a CONFERIR anterior, NOTA/DESDE recomeçam: ${e.message.slice(0, 120)})`); }
  }
  const hoje = br(agoraLocal());
  const itens = conf.map(([nome, cpf, polo, motivo, det]) => {
    const c = cpf11(cpf); const r = resultados[c] || {}; const a = antes.get(chave(cpf, nome, motivo)) || {};
    return [nome, cpf, polo, r.programa || (cadastro[c] || {}).programa || '', motivo, det, a.desde || hoje, a.nota || ''];
  });
  // grupo do RESUMO = motivo até o 1º ":" fora de parênteses, com as datas trocadas por dd/mm
  const grupo = m => { let p = 0; let i = 0; const s = String(m); for (; i < s.length; i++) { if (s[i] === '(') p++; else if (s[i] === ')') p--; else if (s[i] === ':' && p <= 0) break; }
    return s.slice(0, i).replace(/\d{2}\/\d{2}(\/\d{4})?/g, 'dd/mm').trim(); };
  const g = new Map();
  for (const it of itens) {
    const k = grupo(it[4]); const x = g.get(k) || { n: 0, sam: 0, sob: 0, out: 0, ex: it };
    x.n++; if (it[2] === 'Samambaia') x.sam++; else if (it[2] === 'Sobradinho') x.sob++; else x.out++;
    g.set(k, x);
  }
  const resumoConf = [...g.entries()].sort((a, b) => b[1].n - a[1].n || a[0].localeCompare(b[0]))
    .map(([k, x]) => [k, x.n, x.sam, x.sob, x.out, `${x.ex[0] || '—'}: ${String(x.ex[5] || '').slice(0, 160)}`]);
  try {
    return gravarXlsx(ARQ_CONFERIR, [
      { nome: 'RESUMO', colunas: ['MOTIVO', 'QUANTOS', 'SAMAMBAIA', 'SOBRADINHO', 'OUTROS', 'EXEMPLO'], linhas: resumoConf, larguras: [70, 10, 12, 12, 10, 110], quebrar: ['MOTIVO', 'EXEMPLO'] },
      { nome: 'ITENS', colunas: ['PACIENTE', 'CPF', 'POLO', 'PROGRAMA', 'MOTIVO', 'DETALHE', 'DESDE', 'NOTA'], linhas: itens, larguras: [38, 15, 12, 17, 60, 90, 11, 45], quebrar: ['DETALHE', 'NOTA'] },
    ]);
  } catch (e) { return `NÃO gravado (${/Permission/i.test(e.message) ? 'a planilha CONFERIR está aberta no Excel: feche e rode "agendas"' : e.message.slice(0, 160)})`; }
}

// Planilhas Google: robo\google.json (desde 11/11/2026) lista as 4 planilhas dos polos; cada uma recebe só os seus pacientes:
//   {"polos":[{"polo":"Samambaia","programa":"RISCO CIRÚRGICO","id":"…"}, …], "dias": […], "pastas": […], "envios": […]}
// ("A DEFINIR" vai para a de Risco). A Geral não recebe nada: ela junta as 4 sozinha (IMPORTRANGE).
const lerGoogleCfg = () => { try { return JSON.parse(fs.readFileSync(arq('google.json'), 'utf8')); } catch { return null; } };
const gravarGoogleCfg = cfg => fs.writeFileSync(arq('google.json'), JSON.stringify(cfg, null, 1));
const chavePolo = (polo, prog) => `${polo}|${prog === 'ADULTO' ? 'ADULTO' : 'RISCO CIRÚRGICO'}`;

// Cola a aba ROBÔ (oculta) em cada planilha de polo: 1) "ABRIR ROBÔ" na A1 do PAINEL (o Apps Script mostra a aba);
// 2) cola a tabela (dispara o "reorganizar", que esconde a aba de novo); 3) espera o PAINEL!D2 mudar (reorganizado).
async function colarPolos(robo, so = '') {
  const cfg = lerGoogleCfg();
  if (!cfg || !Array.isArray(cfg.polos) || !cfg.polos.length) { console.log('  sem as planilhas dos polos em robo\\google.json: nada colado no Google'); return; }
  const est = lerEstado(); est.google ||= {};
  // --so "samambaia risco": só as planilhas cujo "polo programa" tem todas essas palavras (para testar numa só)
  const filtro = p => !so || N(so).split(' ').every(w => N(`${p.polo} ${p.programa}`).includes(w));
  for (const p of cfg.polos.filter(filtro)) {
    const g = idPlanilha(p.id); const ch = chavePolo(p.polo, p.programa);
    const nome = `${p.polo} · ${p.programa === 'ADULTO' ? 'Cardio Adulto' : 'Risco Cirúrgico'}`;
    const linhas = robo.linhas.filter(l => chavePolo(l[3], l[4]) === ch);
    const umaPlanilha = async () => {
      const d2 = async () => { try { return await lerCelula(g, 'PAINEL', 'D2'); } catch { return ''; } };
      const antesD2 = await d2();
      const antes = est.google[g] || {};
      const colar = async () => {
        await escreverCelula(g, 'PAINEL', 'A1', 'ABRIR ROBÔ');
        return escreverTabela(g, 'ROBÔ', [robo.colunas, ...linhas], { limpar: Math.max(antes['ROBÔ'] || 0, antes.KLINGO || 0, linhas.length), larguras: LARG_ROBO, esperarAbaMs: 90000 }); // gatilho instalável (13/11/2026) demora mais a mostrar a aba
      };
      // 17/11/2026: com o Chrome do robô recém-aberto, 3 das 4 planilhas não mostraram a ROBÔ reexibida (a aba existia,
      // a tela é que não atualizou) → reabre a planilha e tenta mais uma vez
      // 18/11/2026: idem quando a seleção do A1 da ROBÔ não pega (a tela ficou na NÃO APTOS; o erro vem ANTES de colar)
      let r;
      try { r = await colar(); } catch (e) {
        if (!/não tem a aba|não consegui selecionar/.test(e.message)) throw e;
        console.log(`  Google ${nome}: a aba ROBÔ não apareceu na tela — reabrindo a planilha e tentando de novo…`);
        await reabrirPlanilha(g); r = await colar();
      }
      est.google[g] = { 'ROBÔ': linhas.length }; gravarEstado(est);
      let depois = '';
      for (let t = 0; t < 40; t++) { await espera(3000); depois = await d2(); if (depois && depois !== antesD2) break; }
      return `${r.linhas - 1} pacientes colados · ${depois && depois !== antesD2 ? depois : 'ATENÇÃO: o PAINEL não mostrou a reorganização em 2 min (confira a planilha)'}`;
    };
    // prazo por planilha: uma aba do Chrome travada não segura a rodada inteira
    try { console.log(`  Google ${nome}: ${await Promise.race([umaPlanilha(), espera(8 * 60000).then(() => { throw new Error('passou de 8 min (aba do Chrome travada?)'); })])}`); }
    catch (e) { console.log(`  Google ${nome}: ERRO — ${e.message}`); }
  }
}

// valor de uma célula (gviz range=…: um valor só, sem o problema de tipo misto da coluna inteira)
const lerCelula = async (id, aba, a1) => ((await lerFaixa(id, aba, a1))[0] || [])[0] || '';

function resumo(cadastro, resultados) {
  const cont = {}; const add = k => { cont[k] = (cont[k] || 0) + 1; };
  for (const reg of Object.values(cadastro).filter(r => r.cpf)) {
    const r = resultados[reg.cpf];
    if (!r) { add('ainda não conferidos'); continue; }
    if (r.semKlingo) { add('CPF não achado no Klingo'); continue; }
    const exig = EXIGIDOS[r.programa];
    const falta = exig ? exig.filter(e => r.exames[e] !== 'SIM') : [];
    const st = r.jaRealizou ? 'JÁ REALIZOU' : !exig ? 'NÃO APTO (programa a definir)' : !falta.length ? 'APTO (pelo Klingo)'
      : falta.length === 1 && falta[0] === 'ECG' ? 'APTO* (só falta o ECG, feito no dia do retorno)' : 'NÃO APTO';
    add(`${st} — ${r.polo || 'sem polo'} — ${r.programa}`);
  }
  for (const [k, n] of Object.entries(cont).sort()) console.log(`  ${String(n).padStart(5)}  ${k}`);
}

// ---------- comandos ----------
async function cmdPaciente(c, cpfs) {
  const cadastro = lerMapa('pacientes.jsonl', 'cpf');
  const regs = cpfs.map(cpf => cadastro[cpf] || { cpf, nome: '', polo: '', programa: '', data: '' });
  const res = await conferir(c, regs);
  for (const reg of regs) {
    const r = res[reg.cpf];
    console.log(`\n${fmtCpf(reg.cpf)} ${reg.nome || r.nomeKlingo || ''} | polo ${r.polo || '-'} | programa ${r.programa} | 1ª consulta ${r.primeira || '-'}`);
    for (const e of EXAMES) console.log(`  ${e.padEnd(12)} ${String(r.exames[e] || '-').padEnd(11)} ${r.evid[e] || ''}`);
    console.log(`  ${'RETORNO'.padEnd(12)} ${r.jaRealizou ? 'JÁ REALIZOU' : '-'.padEnd(11)} ${r.retorno || ''}${r.conclusao ? ' | ' + r.conclusao : ''}`);
    for (const [m, d] of r.conferir) console.log(`  CONFERIR: ${m}${d ? ' — ' + d : ''}`);
  }
}

async function cmdMigrar(c, arquivo, op) {
  if (!arquivo || !fs.existsSync(arquivo)) throw new Error('informe a planilha antiga: node cardio-retorno.mjs migrar <Controle_Retorno_Cardiologia.xlsx>');
  fs.mkdirSync(PASTA, { recursive: true });
  const { regs: lidos, conferirAntigo } = lerPlanilhaAntiga(arquivo);
  console.log(`planilha antiga: ${lidos.length} linhas (${lidos.filter(r => !r.cpf).length} sem CPF)`);
  const datas = lidos.map(r => isoDeBr(r.data)).filter(Boolean).sort();
  const ini = op.desde ? isoDeBr(op.desde) || op.desde : datas[0] || INICIO; const fim = agoraLocal().slice(0, 10);
  console.log(`${hora()} lendo a agenda de cardiologia de ${br(ini)} a ${br(fim)}…`);
  const cacheAgenda = await varrerAgenda(c, ini, fim);
  await acharCpfs(c, lidos.filter(r => !r.cpf), cacheAgenda);
  const { regs, sem } = juntar(lidos);
  const cadastro = Object.fromEntries(regs.map(r => [r.cpf, r]));
  const novos = novosDaAgenda(cacheAgenda, cadastro, ini);
  for (const n of novos) cadastro[n.cpf] = n;
  console.log(`cadastro: ${regs.length} da planilha antiga (CPF achado para ${lidos.filter(r => r.viaCpf).length} sem CPF; ${sem.length} continuam sem) + ${novos.length} novos da agenda`);
  regravarJsonl('pacientes.jsonl', Object.values(cadastro));
  const extras = [
    ...sem.map(r => [r.nome, '', r.polo, 'CPF não encontrado (estava só no controle Samambaia)', `${r.data} — ${r.semCpfMotivo || 'sem consulta no Klingo nesse dia'}${r.antigo && r.antigo.obs ? '; ' + r.antigo.obs.slice(0, 120) : ''}`]),
    ...conferirAntigo.map(x => [x.nome, fmtCpf(x.cpf), '', 'Planilha antiga: aba "Conferir Samambaia"', x.detalhe]),
  ];
  const est = lerEstado(); est.extrasMigracao = extras; est.agendaAte = fim; gravarEstado(est);
  let fila = Object.values(cadastro); if (op.limite) fila = fila.slice(0, +op.limite);
  const feitos = lerMapa('resultados.jsonl', 'cpf');
  const hojeIni = agoraLocal().slice(0, 10);
  const falta = fila.filter(r => !(feitos[r.cpf] && feitos[r.cpf].em && feitos[r.cpf].em.slice(0, 10) === hojeIni && !feitos[r.cpf].erro));
  if (falta.length < fila.length) console.log(`${fila.length - falta.length} já conferidos hoje (continua de onde parou)`);
  await conferir(c, falta, { detalhe: !!op.detalhe });
  await finalizar(cadastro, op, extras);
}

async function cmdAtualizar(c, op) {
  const cadastro = lerMapa('pacientes.jsonl', 'cpf');
  if (!Object.keys(cadastro).length) throw new Error('cadastro vazio: rode antes "migrar"');
  const est = lerEstado();
  const ini = op['novos-desde'] ? isoDeBr(op['novos-desde']) : somaDias(est.agendaAte || INICIO, -7);
  const fim = agoraLocal().slice(0, 10);
  console.log(`${hora()} agenda de ${br(ini)} a ${br(fim)} (pacientes novos)…`);
  const cacheAgenda = await varrerAgenda(c, ini, fim);
  const novos = novosDaAgenda(cacheAgenda, cadastro, ini);
  for (const n of novos) { cadastro[n.cpf] = n; anexarJsonl(arq('pacientes.jsonl'), n); }
  console.log(`pacientes novos na agenda: ${novos.length}`);
  est.agendaAte = fim; delete est.extrasNovos; gravarEstado(est);
  const feitos = lerMapa('resultados.jsonl', 'cpf');
  let fila = Object.values(cadastro).filter(r => op.todos || !(feitos[r.cpf] && feitos[r.cpf].jaRealizou));
  if (op.limite) fila = fila.slice(0, +op.limite);
  console.log(`conferindo ${fila.length} pacientes (fora ${Object.keys(cadastro).length - fila.length} em JÁ REALIZOU)`);
  await conferir(c, fila, { detalhe: !!op.detalhe });
  await finalizar(cadastro, op, extrasDoEstado(est), c);
}

// ---------- pacientes da 1ª consulta de um dia (pedido de 13/11/2026) ----------
// Lê as planilhas de 1ª consulta do dia (pastas "consultas" do google.json), cruza os confirmados com a agenda do Klingo
// daquele dia e põe no controle quem veio (consulta de cardiologia finalizada em Samambaia/Sobradinho): CPF do Klingo,
// polo pela unidade, programa da planilha (os exames pedidos ainda decidem, como sempre), 1ª consulta = o dia. Depois
// confere o prontuário e cola nas planilhas (como o "atualizar"). --ensaio: só o relatório, sem gravar nada.
const veioConsulta = s => /finaliz|conclu|atendid/i.test(s || '');
async function cmdConsultas(c, dataTxt, op) {
  const iso = isoDeBr(dataTxt) || (/^\d{4}-\d{2}-\d{2}$/.test(dataTxt || '') ? dataTxt : '');
  if (!iso) throw new Error('informe a data: node cardio-retorno.mjs consultas 13/11/2026 [--ensaio]');
  const cfg = lerGoogleCfg() || {};
  if (!(cfg.consultas || []).length) throw new Error('sem as pastas de consulta em robo\\google.json ("consultas": [{"polo", "pasta"}])');
  console.log(`${hora()} planilhas de 1ª consulta de ${br(iso)} (Drive)…`);
  const { listas, problemas } = await planilhasDeConsulta(cfg.consultas, iso);
  console.log(`${hora()} agenda de cardiologia do Klingo de ${br(iso)}…`);
  const ag = (await agenda(c, iso)).filter(x => RE.consulta.test(x.procedimento || '') && UO_PROGRAMA.has(x.unidade));
  const porNome = new Map(); for (const x of ag) { const k = nomeChave(x.paciente); if (!porNome.has(k)) porNome.set(k, []); porNome.get(k).push(x); }
  const naAgenda = (nome, polo) => {
    const k = nomeChave(nome); const doPolo = x => !polo || POLOS[x.unidade] === polo;
    let m = (porNome.get(k) || []).filter(doPolo); if (!m.length) m = porNome.get(k) || [];
    if (!m.length) m = ag.filter(x => parecido(nomeChave(x.paciente), k) && doPolo(x));
    if (!m.length) m = ag.filter(x => mesmoNomeSemParticulas(nomeChave(x.paciente), k) && doPolo(x));
    if (!m.length && k.length >= 12) m = ag.filter(x => { const n = nomeChave(x.paciente); return n.startsWith(k) || (n.length >= 12 && k.startsWith(n)); });
    return m.find(x => veioConsulta(x.status)) || m[0] || null; // se marcou 2 vezes, vale a que foi atendida
  };
  const cadastro = lerMapa('pacientes.jsonl', 'cpf');
  const entram = new Map(); const usados = new Set(); const extras = [];
  const entra = (x, programa, tel, origem) => {
    const cpf = cpf11(x.cpf); if (!cpf || entram.has(cpf)) return 'repetido';
    const ja = cadastro[cpf];
    const reg = ja ? { ...ja } : { cpf, nome: x.paciente, polo: POLOS[x.unidade] || '', programa: programa || '', data: br(iso), telefone: tel || '', origem };
    if (ja && (!ja.programa || ja.programa === 'A DEFINIR') && programa) reg.programa = programa;
    entram.set(cpf, { reg, novo: !ja, mudou: !!ja && reg.programa !== ja.programa });
    return ja ? 'ja' : 'novo';
  };
  console.log('');
  for (const L of listas) {
    const st = { vieram: 0, novos: 0, ja: 0, faltaram: [], cancelaram: [], naoAchados: [] };
    for (const p of L.pacientes) {
      const x = naAgenda(p.nome, L.polo);
      if (!x) { st.naoAchados.push(p.nome); extras.push([p.nome, '', L.polo, 'Confirmado para a 1ª consulta e sem marcação de cardiologia no Klingo nesse dia', `${L.titulo} (${br(iso)})${p.tel ? ' · tel ' + p.tel : ''}`]); continue; }
      usados.add(x.id_marcacao);
      if (veioConsulta(x.status)) { st.vieram++; const r = entra(x, L.programa, p.tel, `1ª consulta ${br(iso)} (${L.titulo})`); if (r === 'novo') st.novos++; else if (r === 'ja') st.ja++; }
      else if (/cancel/i.test(x.status)) st.cancelaram.push(p.nome);
      else st.faltaram.push(`${p.nome} (${x.status || 'sem status'})`);
    }
    console.log(`${L.titulo} — ${L.polo} · ${L.programa}: ${L.pacientes.length} confirmados · ${st.vieram} vieram (${st.novos} novos no controle, ${st.ja} já estavam) · ` +
      `${st.faltaram.length} não vieram · ${st.cancelaram.length} cancelaram · ${st.naoAchados.length} sem marcação no Klingo nesse dia`);
    if (st.faltaram.length) console.log(`   não vieram: ${st.faltaram.join('; ')}`);
    if (st.cancelaram.length) console.log(`   cancelaram: ${st.cancelaram.join('; ')}`);
    if (st.naoAchados.length) console.log(`   sem marcação no Klingo: ${st.naoAchados.join('; ')}`);
  }
  // consultas finalizadas no Klingo que não estão em nenhuma planilha do dia (entram também, como no "atualizar")
  const fora = ag.filter(x => veioConsulta(x.status) && !usados.has(x.id_marcacao));
  let foraNovos = 0; for (const x of fora) if (entra(x, '', '', `agenda do Klingo ${br(iso)} (fora das planilhas do dia)`) === 'novo') foraNovos++;
  if (fora.length) console.log(`Fora das planilhas do dia: ${fora.length} consultas finalizadas no Klingo (${foraNovos} novas no controle): ${fora.map(x => x.paciente).join('; ')}`);
  if (!listas.length) console.log(`(nenhuma planilha de 1ª consulta de ${br(iso)} nas pastas de Samambaia/Sobradinho)`);
  for (const p of problemas) console.log('  problema: ' + p);
  const novos = [...entram.values()].filter(x => x.novo);
  console.log(`\nResumo: ${entram.size} pacientes que vieram em ${br(iso)} · ${novos.length} entram agora no controle · ${entram.size - novos.length} já estavam`);
  if (op.ensaio) { console.log('(--ensaio: nada foi gravado nem colado)'); return; }
  for (const { reg } of entram.values()) cadastro[reg.cpf] = reg;
  regravarJsonl('pacientes.jsonl', Object.values(cadastro));
  const est = lerEstado();
  const hoje = agoraLocal().slice(0, 10);
  est.extrasConsultas = [...(est.extrasConsultas || []).filter(x => x.quando >= somaDias(hoje, -15) && !x.linha[4].includes(`(${br(iso)})`)),
    ...extras.map(linha => ({ quando: hoje, linha }))];
  gravarEstado(est);
  console.log(`${hora()} conferindo no Klingo os ${entram.size} pacientes de ${br(iso)}…`);
  await conferir(c, [...entram.values()].map(x => x.reg), { detalhe: !!op.detalhe });
  await finalizar(cadastro, op, extrasDoEstado(lerEstado()), c);
}

// itens extras da CONFERIR guardados no estado: os da migração e os "não achados" das 1ªs consultas dos últimos 15 dias
function extrasDoEstado(est) {
  const desde = somaDias(agoraLocal().slice(0, 10), -15);
  return [...(est.extrasMigracao || []), ...(est.extrasNovos || []), ...(est.extrasConsultas || []).filter(x => x.quando >= desde).map(x => x.linha)];
}

async function finalizar(cadastro, op, extras, c = null) {
  let resultados = lerMapa('resultados.jsonl', 'cpf');
  regravarJsonl('resultados.jsonl', Object.values(resultados)); // compacta: fica só o último de cada CPF
  // agendas (12/11/2026): planilhas do dia + Envios → AGENDAMENTO, DISPAROS (tentativas) e A TRATAR
  const hoje = op.hoje ? (isoDeBr(op.hoje) || String(op.hoje)) : agoraLocal().slice(0, 10);
  const cfg = lerGoogleCfg() || {};
  let agendas = { porCpf: {}, conferir: [] };
  if ((cfg.dias || []).length + (cfg.pastas || []).length + (cfg.envios || []).length) {
    console.log(`\n${hora()} agendas: planilhas do dia e Envios${op.hoje ? ` (SIMULAÇÃO: hoje = ${br(hoje)})` : ''}…`);
    await garantirChrome();
    const fontes = await lerFontes(cfg, { hoje });
    agendas = cruzar({ cadastro, resultados, fontes, hoje });
    // 17/11/2026: quem está em JÁ REALIZOU não é reconferido no "atualizar" — mas se foi AGENDADO de novo e a data já
    // passou, o robô precisa ver no Klingo se ele veio (ANTONIO LUIZ PEREIRA: concluído na 1ª consulta em 15/07,
    // agendado e atendido em 16/11, ficava preso em A TRATAR "desmarcar?"). Reconfere esses e refaz o cruzamento.
    const reconf = Object.entries(agendas.porCpf).filter(([cpf, a]) => a.aguardando && (resultados[cpf] || {}).jaRealizou && cadastro[cpf]).map(([cpf]) => cpf);
    if (c && reconf.length) {
      console.log(`  ${reconf.length} em JÁ REALIZOU com agendamento que já passou: conferindo de novo no Klingo…`);
      await conferir(c, reconf.map(cpf => cadastro[cpf]));
      resultados = lerMapa('resultados.jsonl', 'cpf');
      agendas = cruzar({ cadastro, resultados, fontes, hoje });
    }
    agendas.conferir.push(...fontes.problemas);
    console.log('  ' + resumoCruzamento(agendas));
    if (op.detalhe) for (const [cpf, a] of Object.entries(agendas.porCpf).sort((x, y) => N((cadastro[x[0]] || {}).nome).localeCompare(N((cadastro[y[0]] || {}).nome))))
      console.log(`   ${(cadastro[cpf] || {}).nome} | agenda: ${a.agendamento || '-'} | disparos: ${a.disparos.join(' · ') || '-'}${a.tratar.length ? ' | A TRATAR: ' + a.tratar.join(' ¦ ') : ''}`);
  } else console.log('\n(nenhuma planilha do dia/Envios cadastrada em robo\\google.json: AGENDADOS e TENTATIVAS ficam vazios)');
  const { onde, conf, ondeConf, robo } = gravarSaidas(cadastro, resultados, extras, agendas);
  console.log(`\nklingo-robo.xlsx -> ${onde}\nCONFERIR (${conf.length} itens) -> ${ondeConf}`);
  resumo(cadastro, resultados);
  if (op.hoje) console.log('(simulação com --hoje: nada colado no Google)');
  else if (op.google) await colarPolos(robo, typeof op.so === 'string' ? op.so : '');
  const est = lerEstado(); est.ultimaExecucao = agoraLocal(); gravarEstado(est);
}

// cadastra uma fonte das agendas em robo\google.json (sem repetir)
function cadastrarFonte(tipo, x) {
  if (!x) throw new Error(`informe o ${tipo === 'envio' ? 'arquivo .xlsx ou o link da Envios' : 'link'}: node cardio-retorno.mjs ${tipo} <…>`);
  const cfg = lerGoogleCfg() || {};
  const google = /docs\.google\.com|drive\.google\.com/.test(x);
  let v; let mesmo;
  if (tipo === 'pasta') { v = `https://drive.google.com/drive/folders/${idPasta(x)}`; mesmo = e => idPasta(e) === idPasta(v); }
  else if (google || tipo === 'dia') { v = `https://docs.google.com/spreadsheets/d/${idPlanilha(x)}/edit`; mesmo = e => idPlanilha(e) === idPlanilha(v); }
  else {
    const a = path.resolve(x); if (!fs.existsSync(a)) throw new Error('arquivo não encontrado: ' + a);
    // 23/11/2026: guarda uma CÓPIA em robo\envios — as pastas de disparo são limpas depois (a 16-11 foi apagada e o robô
    // perdeu a Envios daquele disparo). Cadastra a cópia; o mesmo nome de arquivo cadastrado antes passa a apontar para ela.
    const copia = path.join(PASTA, 'envios', path.basename(a));
    fs.mkdirSync(path.dirname(copia), { recursive: true });
    if (path.resolve(copia) !== a) fs.copyFileSync(a, copia);
    const rel = path.relative(RAIZ, copia); v = rel.startsWith('..') ? copia : rel;
    const nome = path.basename(a).toLowerCase();
    mesmo = e => !/^https?:/.test(e) && (path.resolve(RAIZ, e) === path.resolve(copia) || path.basename(e).toLowerCase() === nome);
  }
  const chave = { envio: 'envios', dia: 'dias', pasta: 'pastas' }[tipo];
  const lista = (cfg[chave] ||= []);
  const i = lista.findIndex(mesmo);
  if (i < 0) { lista.push(v); gravarGoogleCfg(cfg); console.log(`cadastrado em robo\\google.json (${chave}): ${v}`); }
  else if (lista[i] === v && lista.filter(mesmo).length === 1) console.log(`já estava cadastrado em robo\\google.json (${chave}): ${v}`);
  else {
    cfg[chave] = lista.filter((e, j) => j === i || !mesmo(e)); cfg[chave][i] = v; gravarGoogleCfg(cfg);
    console.log(`atualizado em robo\\google.json (${chave}): ${v}`);
  }
}

// backup das 5 planilhas Google (01/12/2026): antes era um "sheets.mjs baixar" por planilha, à mão.
// Nomes iguais aos backups manuais: geral.xlsx, samambaia-risco.xlsx, samambaia-adulto.xlsx, sobradinho-…
async function cmdBackup(rotulo = 'antes-atualizar') {
  const cfg = lerGoogleCfg();
  if (!cfg || !Array.isArray(cfg.polos) || !cfg.polos.length) throw new Error('sem as planilhas em robo\\google.json: nada para baixar');
  const d = new Date(); const p2 = n => String(n).padStart(2, '0');
  const pasta = path.join(PASTA, 'backup', `${p2(d.getDate())}-${p2(d.getMonth() + 1)}`, String(rotulo).replace(/[\\/:*?"<>|]/g, '-'));
  const nomeArq = p => `${N(p.polo).toLowerCase().replace(/\s+/g, '-')}-${p.programa === 'ADULTO' ? 'adulto' : 'risco'}.xlsx`;
  const lista = [...(cfg.geral ? [{ nome: 'geral.xlsx', id: idPlanilha(cfg.geral) }] : []), ...cfg.polos.map(p => ({ nome: nomeArq(p), id: idPlanilha(p.id) }))];
  console.log(`${hora()} backup de ${lista.length} planilhas em ${pasta}`);
  let falhas = 0;
  for (const x of lista) {
    try { await baixar(x.id, pasta, x.nome); console.log(`   ok  ${x.nome}`); }
    catch (e) { falhas++; console.log(`   ERRO ${x.nome}: ${e.message}`); }
  }
  if (falhas) { process.exitCode = 1; console.log(`${falhas} planilha(s) sem backup: confira o login da conta Google no Chrome do robô e rode de novo.`); }
  else console.log(`${hora()} backup completo.`);
}

async function principal() {
  const [cmd, ...resto] = process.argv.slice(2);
  const { pos, op } = argumentos(resto);
  if (!cmd || cmd === 'ajuda') { console.log(fs.readFileSync(new URL(import.meta.url), 'utf8').split('\n').filter(l => l.startsWith('//')).join('\n')); return; }
  if (cmd === 'backup') return cmdBackup(pos[0]);
  // a planilha Google fica lembrada: depois do 1º --google, as rodadas seguintes colam nela sozinhas (--sem-google desliga)
  if (fs.existsSync(PASTA)) {
    const est = lerEstado();
    if (op.google) { est.googlePadrao = idPlanilha(op.google); gravarEstado(est); }
    else if (est.googlePadrao && !op['sem-google'] && cmd !== 'paciente') op.google = est.googlePadrao;
  }
  if (['envio', 'dia', 'pasta'].includes(cmd)) cadastrarFonte(cmd, pos[0]);
  if (['saidas', 'agendas', 'envio', 'dia', 'pasta'].includes(cmd)) {
    const est = lerEstado();
    return finalizar(lerMapa('pacientes.jsonl', 'cpf'), op, extrasDoEstado(est));
  }
  const c = await abrirKlingo();
  try {
    if (cmd === 'paciente') await cmdPaciente(c, pos.map(cpf11).filter(Boolean));
    else if (cmd === 'migrar') await cmdMigrar(c, pos[0], op);
    else if (cmd === 'atualizar') await cmdAtualizar(c, op);
    else if (cmd === 'consultas') await cmdConsultas(c, pos[0], op);
    else throw new Error('comando desconhecido: ' + cmd + ' (node cardio-retorno.mjs ajuda)');
  } finally { c.fechar(); }
}

// no fim, sai mesmo que sobre conexão com o Chrome aberta (ex.: aba travada que passou do prazo)
if (ehPrincipal(import.meta.url)) principal().then(() => setTimeout(() => process.exit(process.exitCode || 0), 3000).unref(),
  e => { console.error('ERRO:', e.message); process.exitCode = 1; setTimeout(() => process.exit(1), 3000).unref(); });
