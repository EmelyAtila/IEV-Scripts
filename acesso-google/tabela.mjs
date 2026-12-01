// tabela.mjs — ler listas de pacientes (xlsx, csv, tsv, txt, json) e gravar xlsx/jsonl.
// xlsx passa pelo planilha.py com o Python do ambiente do otools (otools\.venv, criado pelo instalar.cmd);
// não precisa de Python no PATH.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { cpf11, so } from './cdp.mjs';
import { PYTHON } from '../caminhos.mjs';

export { PYTHON };
const AQUI = path.dirname(fileURLToPath(import.meta.url));
const PLANILHA_PY = path.join(AQUI, 'planilha.py');
const semAcento = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim();

function python(args) {
  if (!fs.existsSync(PYTHON)) throw new Error('Python do otools não encontrado em ' + PYTHON + ' — rode o instalar.cmd da pasta otools');
  return execFileSync(PYTHON, ['-I', PLANILHA_PY, ...args], { encoding: 'utf8', maxBuffer: 1024 * 1024 * 1024 });
}

export function lerCsv(texto) {
  texto = texto.replace(/^﻿/, '');
  const primeira = texto.split(/\r?\n/, 1)[0];
  const sep = [';', '\t', ','].sort((a, b) => primeira.split(b).length - primeira.split(a).length)[0];
  const linhas = []; let row = []; let cel = ''; let aspas = false;
  for (let i = 0; i < texto.length; i++) {
    const c = texto[i];
    if (aspas) { if (c === '"' && texto[i + 1] === '"') { cel += '"'; i++; } else if (c === '"') aspas = false; else cel += c; }
    else if (c === '"') aspas = true;
    else if (c === sep) { row.push(cel); cel = ''; }
    else if (c === '\n') { row.push(cel); linhas.push(row); row = []; cel = ''; }
    else if (c !== '\r') cel += c;
  }
  if (cel || row.length) { row.push(cel); linhas.push(row); }
  return linhas;
}

// ---------- tabelas HTML salvas como .xls (exportações do Klingo: "<html ...><table>...") ----------
const RE_TR = /<tr[\s>][\s\S]*?<\/tr>/gi;
const RE_CEL = /<(t[dh])([\s>][\s\S]*?)<\/\1>/gi;
const entidades = s => s.replace(/&nbsp;/gi, ' ').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>').replace(/&quot;/gi, '"').replace(/&#39;/g, "'")
  .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replace(/&amp;/gi, '&');
export const ehTabelaHtml = texto => /^\s*(<!doctype html|<html|<table)/i.test(texto.slice(0, 500));
export function lerTabelaHtml(texto) {
  return (texto.match(RE_TR) || []).map(tr => [...tr.matchAll(RE_CEL)]
    .map(m => entidades(m[2].replace(/^[^>]*>/, '').replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '')).trim()));
}
// Insere uma coluna depois da coluna `depois` (índice 0-based). valores[i] = texto da linha i (mesma ordem do
// lerTabelaHtml; a linha 0 é o cabeçalho). Células novas vão como texto (mso-number-format @) para o Excel não
// mexer em CPF/telefone.
export function inserirColunaHtml(texto, depois, valores) {
  const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  let r = -1;
  return texto.replace(RE_TR, tr => {
    r++; let c = -1;
    return tr.replace(RE_CEL, (cel, tag) => (++c === depois ? cel + (tag.toLowerCase() === 'th' ? `<th>${esc(valores[r])}</th>`
      : `<td style="mso-number-format:'\\@'">${esc(valores[r])}</td>`) : cel));
  });
}

// Linhas cruas (array de arrays de texto) de qualquer formato suportado.
export function lerLinhas(arquivo, { aba } = {}) {
  const ext = path.extname(arquivo).toLowerCase();
  if (ext === '.xlsx' || ext === '.xlsm') return JSON.parse(python(['ler', arquivo, ...(aba ? [aba] : [])])).linhas;
  const texto = fs.readFileSync(arquivo, 'utf8').replace(/^﻿/, '');
  if (ehTabelaHtml(texto)) return lerTabelaHtml(texto);
  if (ext === '.xls') throw new Error(`${path.basename(arquivo)} é .xls binário (Excel 97): abra no Excel e salve como .xlsx`);
  if (ext === '.json' || ext === '.jsonl') {
    const itens = ext === '.json' ? JSON.parse(texto) : texto.split('\n').filter(l => l.trim()).map(l => JSON.parse(l));
    if (itens.every(x => typeof x !== 'object' || x === null)) return [['CPF'], ...itens.map(x => [String(x ?? '')])];
    const chaves = [...new Set(itens.flatMap(x => Object.keys(x)))];
    return [chaves, ...itens.map(x => chaves.map(k => (x[k] == null ? '' : String(x[k]))))];
  }
  if (ext === '.txt') return [['CPF'], ...texto.split(/\r?\n/).filter(l => l.trim()).map(l => [l.trim()])];
  return lerCsv(texto);
}

const letraParaIndice = s => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;

// Lista de pacientes: [{linha, cpf, nome}] — linha = número da linha na planilha (1 = primeira).
// colunaCpf/colunaNome: nome do cabeçalho (sem diferenciar maiúsculas/acentos) ou letra da coluna (E, AB...).
export function lerPacientes(arquivo, { aba, colunaCpf, colunaNome } = {}) {
  const linhas = lerLinhas(arquivo, { aba });
  const casa = (cel, alvo) => semAcento(cel) === semAcento(alvo);
  let cab = -1; let iCpf = -1;
  for (let r = 0; r < Math.min(linhas.length, 20) && cab < 0; r++) {
    const i = linhas[r].findIndex(c => (colunaCpf ? casa(c, colunaCpf) : /\bcpf\b/i.test(semAcento(c))));
    if (i >= 0) { cab = r; iCpf = i; }
  }
  if (cab < 0 && colunaCpf && /^[a-z]{1,2}$/i.test(colunaCpf)) { cab = 0; iCpf = letraParaIndice(colunaCpf); }
  if (cab < 0) { // sem cabeçalho: primeira coluna com cara de CPF
    const i = (linhas[0] || []).findIndex((_, c) => linhas.slice(0, 20).filter(l => so(l[c]).length >= 9 && so(l[c]).length <= 11).length >= Math.min(3, linhas.length));
    if (i < 0) throw new Error('não achei a coluna de CPF; informe --coluna <cabeçalho ou letra>');
    cab = -1; iCpf = i;
  }
  const titulos = cab >= 0 ? linhas[cab] : [];
  let iNome = -1;
  if (colunaNome) iNome = /^[a-z]{1,2}$/i.test(colunaNome) && !titulos.some(t => casa(t, colunaNome)) ? letraParaIndice(colunaNome) : titulos.findIndex(t => casa(t, colunaNome));
  else {
    iNome = titulos.findIndex(t => /paciente/.test(semAcento(t)));
    if (iNome < 0) iNome = titulos.findIndex(t => /\bnome\b/.test(semAcento(t)) && !/mae|social|medico|profissional/.test(semAcento(t)));
  }
  const out = [];
  for (let r = cab + 1; r < linhas.length; r++) {
    const l = linhas[r];
    const cpf = cpf11(l[iCpf]);
    const nome = iNome >= 0 ? String(l[iNome] ?? '').trim() : '';
    if (!cpf && !nome) continue;
    out.push({ linha: r + 1, cpf: so(l[iCpf]).length >= 9 ? cpf : '', nome });
  }
  return { pacientes: out, colunaCpf: titulos[iCpf] ?? `coluna ${iCpf + 1}`, colunaNome: iNome >= 0 ? (titulos[iNome] ?? `coluna ${iNome + 1}`) : null };
}

// CPFs da linha de comando: se o 1º posicional for um arquivo, lê dele; senão os posicionais são CPFs.
export function pacientesDaEntrada(pos, op) {
  if (pos[0] && fs.existsSync(pos[0])) {
    const r = lerPacientes(pos[0], { aba: op.aba, colunaCpf: op.coluna, colunaNome: op['nome-coluna'] });
    console.log(`${r.pacientes.length} linhas lidas de ${path.basename(pos[0])} (CPF: "${r.colunaCpf}"${r.colunaNome ? `, nome: "${r.colunaNome}"` : ''})`);
    return r.pacientes;
  }
  return pos.map((x, i) => ({ linha: i + 1, cpf: cpf11(x), nome: '' })).filter(p => p.cpf);
}

export function lerJsonl(arquivo) {
  if (!fs.existsSync(arquivo)) return [];
  return fs.readFileSync(arquivo, 'utf8').split('\n').filter(l => l.trim()).map(l => JSON.parse(l));
}
export const anexarJsonl = (arquivo, obj) => fs.appendFileSync(arquivo, JSON.stringify(obj) + '\n');

// Texto de PDFs (planilha.py pdf, com pypdf). Devolve [{arquivo, paginas, chars, texto, erro?}] na mesma ordem.
export function textosPdf(arquivos) { return arquivos.length ? JSON.parse(python(['pdf', ...arquivos])) : []; }

// abas: [{nome, colunas, linhas, larguras?, quebrar?}]
export function gravarXlsx(saida, abas) {
  const tmp = path.join(os.tmpdir(), `iev-planilha-${process.pid}-${Date.now()}.json`);
  fs.writeFileSync(tmp, JSON.stringify({ abas }));
  try { python(['gravar', path.resolve(saida), tmp]); } finally { fs.rmSync(tmp, { force: true }); }
  return path.resolve(saida);
}

// ---------- telefones ----------
// Normaliza para só dígitos com DDD; celular antigo (DDD + 8 dígitos começando com 6-9) ganha o 9.
export function telefone(bruto) {
  let d = so(bruto).replace(/^0+/, '');
  if (d.length > 11 && d.startsWith('55')) d = d.slice(2);
  let nove = false; let antigo = '';
  if (d.length === 10 && /[6-9]/.test(d[2])) { antigo = `(${d.slice(0, 2)}) ${d.slice(2, 6)}-${d.slice(6)}`; d = d.slice(0, 2) + '9' + d.slice(2); nove = true; }
  const celular = d.length === 11 && d[2] === '9';
  const fmt = d.length === 11 ? `(${d.slice(0, 2)}) ${d.slice(2, 7)}-${d.slice(7)}`
    : d.length === 10 ? `(${d.slice(0, 2)}) ${d.slice(2, 6)}-${d.slice(6)}` : d;
  // antigo = como estava cadastrado, formatado (só quando o 9 foi inserido)
  return { digitos: d, fmt, celular, nove, antigo, original: String(bruto ?? '').trim(), valido: d.length === 10 || d.length === 11 };
}
export const fmtCpf = c => { const d = cpf11(c); return d ? `${d.slice(0, 3)}.${d.slice(3, 6)}.${d.slice(6, 9)}-${d.slice(9)}` : ''; };
