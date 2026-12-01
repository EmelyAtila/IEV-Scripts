// aptos-cardio.mjs — APTOS x NÃO APTOS de cardiologia pelo SISREG (pedido de 06/11/2026). SÓ LEITURA no SISREG.
//
//   node aptos-cardio.mjs <planilha...> [--saida aptos.xlsx] [--esperar] [--detalhe] [--limite N] [--parcial]
//
// Entrada: planilhas com coluna CPF (sem CPF? rode antes `node ..\\acesso-google\\klingo.mjs cpf-nome <planilha> --gravar`); usa também
// Paciente/Nome, "Data..." (data do pedido/eco), "Exame" e "Unidade", se existirem.
// Para cada CPF (o caminho que a usuária faz à mão):
//   CONSULTA GERAL > CNS (CPF só números) -> CONSULTA AMB > SOLICITAÇÕES com o CNS -> só as linhas do
//   CENTRO CLINICO E ECOGRAFICO / CENTRO CLINICO SAMAMBAIA -> ficha (clique) -> "Procedimentos Solicitados".
// Regra: APTO = CONSULTA EM CARDIOLOGIA - ADULTO. Risco cirúrgico = NÃO APTO. Sem consulta de cardiologia nessas
// unidades (ou sem cadastro no SISREG) também vai para NÃO APTOS, com o MOTIVO.
// Consulta que vale: a de cardiologia nessas unidades atendida NO DIA da data da planilha; senão, a mais recente até
// essa data; senão, a mais recente. As outras ficam na OBS.
// Limite do SISREG: ~3 páginas por paciente, máx. 450/hora (o mesmo registro do sisreg.mjs) => ~150 pacientes/hora.
// Rodar de novo continua de onde parou (consultas guardadas em %LOCALAPPDATA%\iev-navegador\solicitacoes\).
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { argumentos, cpf11, ehPrincipal, so } from '../acesso-google/cdp.mjs';
import { abrirSisreg, buscarSolicitacoes, naUnidade, PROC_CARDIO } from '../acesso-google/sisreg.mjs';
import { gravarXlsx, lerJsonl, lerLinhas, telefone } from '../acesso-google/tabela.mjs';
import { escreverTabela, idPlanilha } from '../acesso-google/sheets.mjs';

const N = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
const iso = s => { const m = String(s || '').match(/(\d{2})\/(\d{2})\/(\d{4})/); return m ? `${m[3]}-${m[2]}-${m[1]}` : ''; };
export const ehRisco = p => /RISCO CIRURG/i.test(p);
export const ehAdulto = p => /CONSULTA EM CARDIOLOGIA - ADULTO/i.test(p) && !ehRisco(p);

export function lerEntrada(arquivos) {
  const porCpf = new Map();
  for (const arq of arquivos) {
    const linhas = lerLinhas(arq);
    const h = linhas.slice(0, 20).findIndex(l => l.some(x => N(x) === 'CPF'));
    if (h < 0) throw new Error(`${path.basename(arq)}: sem coluna CPF (rode antes: node ..\\acesso-google\\klingo.mjs cpf-nome "${arq}" --gravar)`);
    const t = linhas[h].map(N);
    const col = re => t.findIndex(x => re.test(x));
    const iCpf = t.indexOf('CPF'); const iNome = col(/^PACIENTE|^NOME\b/); const iData = col(/^DATA/);
    const iExame = col(/^EXAME|^PROCEDIMENTO$/); const iUn = col(/^UNIDADE/);
    const txt = (l, i) => (i >= 0 ? String(l[i] ?? '').replace(/\s+/g, ' ').trim() : '');
    let n = 0;
    for (let r = h + 1; r < linhas.length; r++) {
      const l = linhas[r];
      if (so(l[iCpf]).length < 9) { if (txt(l, iNome)) console.log(`  ${path.basename(arq)} linha ${r + 1}: ${txt(l, iNome)} sem CPF (${txt(l, iCpf)}) — fica de fora`); continue; }
      const cpf = cpf11(l[iCpf]);
      const p = porCpf.get(cpf) || { cpf, nome: txt(l, iNome), datas: [], exames: [], origens: [] };
      const add = (k, v) => { if (v && !p[k].includes(v)) p[k].push(v); };
      add('datas', txt(l, iData)); add('exames', txt(l, iExame)); add('origens', txt(l, iUn) || path.basename(arq, path.extname(arq)));
      porCpf.set(cpf, p); n++;
    }
    console.log(`${path.basename(arq)}: ${n} linhas com CPF`);
  }
  return [...porCpf.values()];
}

export function classificar(pac, r) {
  if (!r) return null;
  if (r.semCns) return { apto: false, motivo: 'CPF sem cadastro (CNS) no SISREG' };
  const procDe = s => (r.fichas[s.codigo]?.procedimentos || []).map(p => p.nome).join(' + ') || s.procedimento;
  const execDe = s => r.fichas[s.codigo]?.atendimento || (iso(s.dataExec) ? s.dataExec : '');
  const nasUnid = r.lista.filter(s => naUnidade(s));
  const cons = nasUnid.filter(s => PROC_CARDIO.test(procDe(s)));
  const obs = [];
  if (r.cadastro.nome && N(r.cadastro.nome) !== N(pac.nome)) obs.push('nome no SISREG: ' + r.cadastro.nome);
  if (!cons.length) {
    obs.push(nasUnid.length ? 'nessas unidades só: ' + nasUnid.map(s => `${s.procedimento} (${s.codigo}, ${s.data})`).join('; ')
      : `${r.total} solicitações no SISREG, nenhuma no Centro Clínico`);
    return { apto: false, motivo: 'Sem consulta de cardiologia no Centro Clínico', obs: obs.join(' | ') };
  }
  const datas = pac.datas.map(iso).filter(Boolean);
  const ord = [...cons].sort((a, b) => iso(execDe(b)).localeCompare(iso(execDe(a))) || iso(b.data).localeCompare(iso(a.data)));
  const principal = ord.find(s => datas.includes(iso(execDe(s))))
    || ord.find(s => iso(execDe(s)) && datas.some(d => iso(execDe(s)) <= d)) || ord[0];
  const proc = procDe(principal); const exec = execDe(principal);
  if (datas.length && !datas.includes(iso(exec))) obs.push(exec ? `consulta atendida em ${exec}, não no dia do pedido (${pac.datas.join(', ')})` : 'consulta ainda sem atendimento');
  const outras = ord.filter(s => s !== principal);
  if (outras.length) obs.push('outras: ' + outras.map(s => `${procDe(s)} (${s.codigo}, ${execDe(s) || s.situacao})`).join('; '));
  const base = { s: principal, f: r.fichas[principal.codigo] || {}, proc, exec, obs: obs.join(' | ') };
  if (ehAdulto(proc)) return { apto: true, ...base };
  if (ehRisco(proc)) return { apto: false, motivo: 'Risco cirúrgico', ...base };
  return { apto: false, motivo: 'Outro procedimento: ' + proc, ...base };
}

function linhaSaida(p, r, k, comMotivo) {
  const tels = (r?.cadastro?.tels || []).map(t => telefone(t.num)).filter(t => t.valido).sort((a, b) => b.celular - a.celular)
    .map(t => t.fmt).filter((v, i, a) => a.indexOf(v) === i).join(' / ');
  const s = k.s || {}; const f = k.f || {};
  return [p.nome, p.cpf, ...(comMotivo ? [k.motivo] : []), r?.cadastro?.cns || '', tels, p.origens.join(', '), p.datas.join(', '), p.exames.join(', '),
    s.codigo || '', k.proc || '', f.unidadeExecutante || s.executante || '', k.exec ? k.exec + (f.horario ? ' ' + f.horario : '') : '',
    f.profissional || '', f.situacao || s.situacao || '', f.dataSolicitacao || s.data || '', f.cid || s.cid || '', k.obs || ''];
}

async function principal() {
  const { pos, op } = argumentos(process.argv.slice(2));
  if (!pos.length) { console.log(fs.readFileSync(new URL(import.meta.url), 'utf8').split('\n').filter(l => l.startsWith('//')).join('\n')); return; }
  const pacs = lerEntrada(pos);
  const usar = op.limite ? pacs.slice(0, +op.limite) : pacs;
  const saida = path.resolve(op.saida || path.join(path.dirname(pos[0]), 'APTOS x NAO APTOS - CARDIOLOGIA.xlsx'));
  const cache = path.resolve(op.cache || path.join(process.env.LOCALAPPDATA || os.tmpdir(), 'iev-navegador', 'solicitacoes', path.basename(saida, '.xlsx') + '.jsonl'));
  fs.mkdirSync(path.dirname(cache), { recursive: true });
  console.log(`${pacs.length} pacientes (CPFs diferentes)${op.limite ? `, usando os ${usar.length} primeiros` : ''} | consultas guardadas em ${cache}`);
  // --so-planilha: não consulta o SISREG; só monta a planilha com o que já foi consultado (para acompanhar uma execução em andamento)
  let completo = true;
  if (!op['so-planilha']) {
    const c = await abrirSisreg();
    try {
      ({ completo } = await buscarSolicitacoes(c, usar.map(p => p.cpf), { saida: cache, detalhe: !!op.detalhe, esperar: !!op.esperar,
        intervalo: +(op.intervalo || 8), maxHora: +(op['max-hora'] || 450), nomes: Object.fromEntries(usar.map(p => [p.cpf, p.nome])) }));
    } finally { c.fechar(); }
  }
  const feitos = Object.fromEntries(lerJsonl(cache).map(x => [x.cpf, x]));
  const res = usar.map(p => ({ p, r: feitos[p.cpf], k: classificar(p, feitos[p.cpf]) }));
  const pend = res.filter(x => !x.k);
  if (pend.length) completo = false;
  console.log(`progresso: ${res.length - pend.length}/${res.length} = ${((res.length - pend.length) * 100 / res.length).toFixed(1).replace('.', ',')}%`);
  if (pend.length && !op.parcial && !op['so-planilha']) { console.log(`\n${pend.length} pacientes ainda sem consulta no SISREG — rode o mesmo comando de novo (ou --parcial para gravar assim mesmo).`); return; }
  const ord = (a, b) => N(a.p.nome).localeCompare(N(b.p.nome));
  const aptos = res.filter(x => x.k?.apto).sort(ord); const nao = res.filter(x => x.k && !x.k.apto).sort(ord);
  const cols = ['PACIENTE', 'CPF', 'CNS', 'TELEFONE (SISREG)', 'UNIDADE DA PLANILHA', 'DATA DO PEDIDO', 'EXAME', 'CÓD. SOLICITAÇÃO SISREG',
    'PROCEDIMENTO SOLICITADO', 'UNIDADE EXECUTANTE', 'ATENDIMENTO', 'PROFISSIONAL', 'SITUAÇÃO', 'DATA SOLICITAÇÃO SISREG', 'CID', 'OBS'];
  const colsNao = [...cols.slice(0, 2), 'MOTIVO', ...cols.slice(2)];
  const larg = [38, 13, 17, 30, 18, 13, 34, 14, 36, 28, 17, 34, 36, 14, 7, 70];
  const abas = [
    { nome: 'Aptos', colunas: cols, linhas: aptos.map(x => linhaSaida(x.p, x.r, x.k, false)), larguras: larg, quebrar: ['OBS'] },
    { nome: 'Não aptos', colunas: colsNao, linhas: nao.map(x => linhaSaida(x.p, x.r, x.k, true)), larguras: [38, 13, 30, ...larg.slice(2)], quebrar: ['OBS', 'MOTIVO'] },
  ];
  if (pend.length || op.google) abas.push({ nome: 'Pendentes', colunas: ['PACIENTE', 'CPF', 'UNIDADE DA PLANILHA'], linhas: pend.map(x => [x.p.nome, x.p.cpf, x.p.origens.join(', ')]) });
  let gravado;
  try { gravado = gravarXlsx(saida, pend.length ? abas : abas.filter(a => a.nome !== 'Pendentes')); }
  catch (e) { gravado = `NÃO gravado (${/Permission/i.test(e.message) ? 'a planilha está aberta no Excel' : e.message.slice(0, 120)})`; }
  console.log(`\n${completo ? '' : '(PARCIAL) '}aptos ${aptos.length} | não aptos ${nao.length}${pend.length ? ` | pendentes ${pend.length}` : ''} -> ${gravado}`);
  // --google <id|url>: escreve as mesmas abas numa planilha Google feita para isso (abas Aptos / Não aptos / Pendentes)
  if (op.google) {
    for (const a of abas) {
      const r = await escreverTabela(idPlanilha(op.google), a.nome, [a.colunas, ...a.linhas], { limpar: usar.length, larguras: a.larguras || [38, 13, 30] });
      console.log(`  Google "${a.nome}": ${r.linhas - 1} pacientes`);
    }
  }
  const mot = {}; for (const x of nao) mot[x.k.motivo] = (mot[x.k.motivo] || 0) + 1;
  for (const [m, q] of Object.entries(mot).sort((a, b) => b[1] - a[1])) console.log(`  não apto — ${m}: ${q}`);
  const porUn = {}; for (const x of res.filter(y => y.k)) { const u = x.p.origens.join(', '); porUn[u] ||= { aptos: 0, nao: 0 }; porUn[u][x.k.apto ? 'aptos' : 'nao']++; }
  for (const [u, v] of Object.entries(porUn)) console.log(`  ${u}: aptos ${v.aptos} | não aptos ${v.nao}`);
}

if (ehPrincipal(import.meta.url)) principal().catch(e => { console.error('ERRO:', e.message); process.exitCode = 1; setTimeout(() => process.exit(1), 3000).unref(); });
