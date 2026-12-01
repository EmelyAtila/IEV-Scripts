// sheets.mjs — Google Sheets pelo Chrome de depuração (conta Google logada no perfil chrome-cdp).
//
//   node sheets.mjs baixar <id|url> <pasta> [nome.xlsx]   baixa a planilha inteira em xlsx (todas as abas)
//        (fetch() direto falha por CORS; o que funciona é Browser.setDownloadBehavior + abrir /export?format=xlsx)
//   node sheets.mjs csv <id|url> [gid] [saida.csv]         uma aba em CSV (gviz; sem gid, usa o da URL). Só traz
//        as linhas VISÍVEIS: se a aba tiver filtro, as ocultas ficam de fora. Sem saida.csv, imprime na tela
//   node sheets.mjs colar <id|url> <celula> <arquivo.txt> --confirmar
//        ESCREVE na planilha: cola o texto (1 linha por célula) a partir da célula, selecionada pela Caixa de nome
//        (nunca por &range= na URL: colou em A1). Em aba filtrada, colar pula as linhas ocultas.
//        Regras da usuária: mexer só na coluna pedida (nunca em filtro/ordem/outras colunas — outras pessoas
//        editam ao vivo); reler a planilha logo antes de colar e conferir depois.
//   node sheets.mjs script <id|url> <arquivo.gs> [--projeto <id do projeto do Apps Script>]
//        troca o código do Apps Script da planilha e salva (Monaco). Com --projeto abre o editor direto (não depende do
//        menu Extensões, que não abre com a janela do Chrome coberta por outras)
//   node sheets.mjs executar <id do projeto> [função]    roda a função pelo editor (padrão instalarGatilhos), passando
//        pelas telas de autorização do Google na 1ª vez; traz a janela do robô para a frente
//   escreverTabela(id, aba, linhas) (usada pelo aptos-cardio.mjs --google): tabela inteira a partir de A1 por evento de
//        "colar" sintético — não mexe na área de transferência nem traz a janela para frente; células como texto.
//        Planilha nova: abrir https://docs.google.com/spreadsheets/create numa janela própria (Target.createTarget
//        newWindow) e criar/renomear abas com clique (+ e duplo clique no nome) via Input.dispatchMouseEvent.
//   escreverCelula(id, aba, celula, texto): uma célula só, pelo mesmo "colar" sintético (comandos na A1 do Controle Cardio)
//   lerPlanilha(id, [abas]) — SÓ LEITURA: título, abas visíveis e as abas pedidas em linhas (CSV do gviz, com quebra de
//        linha dentro da célula). listarPasta(id) — itens de uma pasta do Drive (nome, id, tipo), pela página da pasta.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { abas, abrirAba, argumentos, conectar, ehPrincipal, espera, fecharAba, navegador, respondeAba, restaurarJanela } from './cdp.mjs';

export const idPlanilha = s => (String(s).match(/\/d\/([\w-]{20,})/) || [])[1] || String(s);
export const idPasta = s => (String(s).match(/\/folders\/([\w-]{20,})/) || [])[1] || String(s);
export const gidDaUrl = s => (String(s).match(/[#&?]gid=(\d+)/) || [])[1] || '';
const semAcento = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();

// CSV do gviz → linhas. Aceita vírgula e quebra de linha dentro da célula entre aspas (ex.: vários telefones numa célula).
export function parseCsv(txt) {
  const out = []; let l = []; let v = ''; let q = false;
  const t = String(txt ?? '').replace(/^﻿/, '');
  for (let i = 0; i < t.length; i++) {
    const ch = t[i];
    if (q) { if (ch === '"') { if (t[i + 1] === '"') { v += '"'; i++; } else q = false; } else v += ch; }
    else if (ch === '"') q = true;
    else if (ch === ',') { l.push(v); v = ''; }
    else if (ch === '\n') { l.push(v); out.push(l); l = []; v = ''; }
    else if (ch !== '\r') v += ch;
  }
  if (v !== '' || l.length) { l.push(v); out.push(l); }
  return out;
}

// cliques e teclas numa aba já conectada (Input.dispatch*, sem trazer a janela para frente)
const cliqueEm = async (c, x, y, n = 1) => { for (const type of ['mousePressed', 'mouseReleased']) await c.send('Input.dispatchMouseEvent', { type, x, y, button: 'left', clickCount: n }); };
const teclaEm = async (c, key, code, vk, modifiers = 0, commands = []) => {
  await c.send('Input.dispatchKeyEvent', { type: 'rawKeyDown', key, code, windowsVirtualKeyCode: vk, modifiers, commands });
  await c.send('Input.dispatchKeyEvent', { type: 'keyUp', key, code, windowsVirtualKeyCode: vk, modifiers });
};
// só as abas visíveis (aba oculta continua na página, com display:none)
const nomesDasAbas = c => c.avaliar(() => [...document.querySelectorAll('.docs-sheet-tab')].filter(e => e.offsetParent).map(e => ((e.querySelector('.docs-sheet-tab-name') || {}).textContent || '').trim()));
// traz a aba do Chrome para a frente e espera a página ficar "visible": com a página em 2º plano o Planilhas não atualiza
// a barra de abas nem processa o colar (17/11/2026: o "ABRIR ROBÔ" colado não disparou nada em 3 planilhas, e a ROBÔ
// mostrada pelo script não apareceu em 90 s). Tenta de novo a cada segundo, por até 10 s.
async function paraFrente(c) {
  for (let i = 0; i < 10; i++) {
    await c.send('Page.bringToFront').catch(() => {});
    if ((await c.avaliar(() => document.visibilityState).catch(() => '')) === 'visible') return true;
    await espera(1000);
  }
  return false;
}
// espera a aba aparecer na barra de abas (ex.: a ROBÔ, que o Apps Script mostra depois do comando ABRIR ROBÔ)
async function esperarAba(c, nomeAba, ms) {
  for (let t = 0; t <= ms; t += 1000) {
    if ((await nomesDasAbas(c)).includes(nomeAba)) return true;
    if (t % 5000 === 0) await paraFrente(c); // outra aba pode ter vindo para a frente no meio da espera
    await espera(1000);
  }
  return false;
}
// seleciona 'ABA'!CÉLULA pela Caixa de nome e confere a seleção (a aba precisa estar visível)
async function selecionar(c, nomeAba, celula) {
  await c.send('Emulation.setFocusEmulationEnabled', { enabled: true });
  const box = await c.avaliar(() => { const r = document.querySelector('#t-name-box').getBoundingClientRect(); return [r.x + r.width / 2, r.y + r.height / 2]; });
  await cliqueEm(c, ...box); await espera(600);
  await teclaEm(c, 'a', 'KeyA', 65, 2, ['selectAll']); await c.send('Input.insertText', { text: `'${nomeAba}'!${celula}` }); await teclaEm(c, 'Enter', 'Enter', 13);
  await espera(1500);
  const est = await c.avaliar(() => ({ box: document.querySelector('#t-name-box').value, alvo: document.activeElement && document.activeElement.className,
    gid: (location.href.match(/gid=(\d+)/) || [])[1] || '', aba: (document.querySelector('.docs-sheet-active-tab .docs-sheet-tab-name') || {}).textContent }));
  if (String(est.box).toUpperCase() !== celula.toUpperCase() || !/cell-input/.test(est.alvo || '') || est.aba !== nomeAba)
    throw new Error(`não consegui selecionar ${celula} da aba "${nomeAba}" (seleção ${est.box}, aba ${est.aba}, foco ${est.alvo}) — nada foi colado`);
  return est;
}
const escHtml = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
// dispara o "colar" na célula em foco: cada célula vai como TEXTO (CPF/CNS não perdem zeros)
// fundos[i] = cor de fundo das células da linha i (ou {cor, ate: nº de colunas pintadas}), opcional
async function colarHtml(c, linhas, { cabecalho = false, larguras = [], fundos = [] } = {}) {
  const nCol = Math.max(1, ...linhas.map(l => l.length));
  const td = (v, cab, fundo) => {
    const st = cab ? ' style="font-weight:bold;background-color:#1f4e78;color:#ffffff;"' : fundo ? ` style="background-color:${fundo};"` : '';
    return v === '' || v == null ? `<td${st}></td>` : `<td${st} data-sheets-value="${escHtml(JSON.stringify({ 1: 2, 2: String(v) }))}">${escHtml(v)}</td>`;
  };
  const fundoDe = (i, j) => { const f = fundos[i]; if (!f) return ''; return typeof f === 'string' ? f : (j < (f.ate || nCol) ? f.cor : ''); };
  const corpo = linhas.map((l, i) => '<tr>' + Array.from({ length: nCol }, (_, j) => td(l[j], cabecalho && i === 0, fundoDe(i, j))).join('') + '</tr>').join('');
  const cols = larguras.length ? '<colgroup>' + Array.from({ length: nCol }, (_, j) => `<col width="${Math.round((larguras[j] || 12) * 7)}">`).join('') + '</colgroup>' : '';
  const html = `<google-sheets-html-origin><table data-sheets-root="1">${cols}<tbody>${corpo}</tbody></table></google-sheets-html-origin>`;
  const tsv = linhas.map(l => Array.from({ length: nCol }, (_, j) => String(l[j] ?? '').replace(/[\t\n]/g, ' ')).join('\t')).join('\n');
  await c.avaliar((html, tsv) => {
    const dt = new DataTransfer(); dt.setData('text/html', html); dt.setData('text/plain', tsv);
    document.activeElement.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
  }, html, tsv);
}

export async function baixar(id, pasta, nome) {
  pasta = path.resolve(pasta); fs.mkdirSync(pasta, { recursive: true });
  const b = await navegador();
  try {
    const fim = {};
    b.ouvir(m => {
      if (m.method === 'Browser.downloadWillBegin') fim.guid = m.params.guid;
      if (m.method === 'Browser.downloadProgress' && m.params.state !== 'inProgress' && m.params.guid === fim.guid) fim.estado = m.params.state;
    });
    await b.send('Browser.setDownloadBehavior', { behavior: 'allowAndName', downloadPath: pasta, eventsEnabled: true });
    const { targetId } = await b.send('Target.createTarget', { url: `https://docs.google.com/spreadsheets/d/${id}/export?format=xlsx`, background: true });
    for (let t = 0; t < 120 && !fim.estado; t++) await espera(1000);
    await b.send('Target.closeTarget', { targetId }).catch(() => {});
    if (fim.estado !== 'completed') throw new Error('download não terminou (' + (fim.estado || 'sem resposta') + ') — a conta Google do Chrome tem acesso à planilha?');
    const destino = path.join(pasta, nome || `${id}.xlsx`);
    fs.rmSync(destino, { force: true });
    fs.renameSync(path.join(pasta, fim.guid), destino);
    return destino;
  } finally {
    await b.send('Browser.setDownloadBehavior', { behavior: 'default' }).catch(() => {}); // downloads da usuária voltam ao normal
    b.fechar();
  }
}

// Conecta na aba da planilha (abre se não houver). c.abriu = id da aba aberta agora, para poder fechar depois.
// Aba que já existia e não responde (travada depois de horas em segundo plano) é fechada e aberta de novo.
// nova: sempre abre uma aba própria (leituras de planilhas de outras pessoas, que ficam abertas e mudando o tempo todo).
async function abaDaPlanilha(id, { nova = false } = {}) {
  if (nova) for (const t of await abas()) if (t.url.includes(id)) await fecharAba(t.id).catch(() => {}); // abas velhas dela
  let aba = nova ? null : (await abas()).find(t => t.url.includes(id));
  if (aba) {
    const c = await Promise.race([conectar(aba.id), espera(10000).then(() => null)]).catch(() => null); // aba fechando: abre outra
    if (c && await respondeAba(c)) { await restaurarJanela(c); return { ...c, abriu: null }; }
    if (c) c.fechar();
    await fecharAba(aba.id).catch(() => {}); aba = null;
  }
  const abriu = await abrirAba(`https://docs.google.com/spreadsheets/d/${id}/edit`);
  for (let i = 0; i < 30 && !aba; i++) { await espera(500); aba = (await abas()).find(t => t.id === abriu); }
  if (!aba) throw new Error('não consegui abrir a planilha ' + id);
  await espera(4000);
  const c = await conectar(aba.id);
  await restaurarJanela(c);
  for (let i = 0; i < 20 && !(await respondeAba(c, 3000)); i++) await espera(1000);
  return { ...c, abriu };
}

// Fecha a(s) aba(s) da planilha e abre de novo (a tela que não recebeu uma mudança do Apps Script — ex.: a ROBÔ reexibida
// não aparecia na barra de abas logo depois de o Chrome do robô abrir, 17/11/2026)
export async function reabrirPlanilha(id) {
  const c = await abaDaPlanilha(id, { nova: true });
  await espera(3000); c.fechar();
}

export async function csv(id, gid = '') {
  const c = await abaDaPlanilha(id);
  try {
    return await c.avaliar(async (id, gid) => {
      const r = await fetch(`/spreadsheets/d/${id}/gviz/tq?tqx=out:csv${gid ? '&gid=' + gid : ''}`, { credentials: 'include' });
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.text();
    }, id, gid);
  } finally { c.fechar(); if (c.abriu) await fecharAba(c.abriu).catch(() => {}); }
}

export async function colar(id, celula, texto) {
  const tmp = path.join(os.tmpdir(), `iev-colar-${process.pid}.txt`);
  fs.writeFileSync(tmp, texto, 'utf8');
  try { execFileSync('powershell', ['-NoProfile', '-Command', `Get-Content -Raw -Encoding utf8 '${tmp}' | Set-Clipboard`]); }
  finally { fs.rmSync(tmp, { force: true }); }
  const c = await abaDaPlanilha(id);
  const tecla = async (key, code, vk, modifiers = 0, commands = []) => {
    await c.send('Input.dispatchKeyEvent', { type: 'rawKeyDown', key, code, windowsVirtualKeyCode: vk, modifiers, commands });
    await c.send('Input.dispatchKeyEvent', { type: 'keyUp', key, code, windowsVirtualKeyCode: vk, modifiers });
  };
  try {
    await c.send('Page.bringToFront');
    const box = await c.avaliar(() => { const r = document.querySelector('#t-name-box').getBoundingClientRect(); return [r.x + r.width / 2, r.y + r.height / 2]; });
    for (const type of ['mousePressed', 'mouseReleased']) await c.send('Input.dispatchMouseEvent', { type, x: box[0], y: box[1], button: 'left', clickCount: 1 });
    await espera(800);
    if ((await c.avaliar(() => document.activeElement && document.activeElement.id)) !== 't-name-box') throw new Error('a Caixa de nome não ficou em foco');
    await tecla('a', 'KeyA', 65, 2, ['selectAll']);
    await c.send('Input.insertText', { text: celula });
    await tecla('Enter', 'Enter', 13);
    await espera(2500);
    const sel = await c.avaliar(() => document.querySelector('#t-name-box').value);
    if (String(sel).toUpperCase() !== celula.toUpperCase()) throw new Error('a seleção ficou em ' + sel + ', não em ' + celula + ' — nada foi colado');
    await tecla('v', 'KeyV', 86, 2, ['paste']);
    await espera(5000);
    return sel;
  } finally { c.fechar(); }
}

// Escreve uma tabela inteira numa aba, a partir de A1, SEM usar a área de transferência do Windows e sem trazer a
// janela para frente (evento de "colar" disparado na própria página, com HTML no formato do Sheets: cada célula vai
// como TEXTO, então CPF/CNS não perdem zeros). Linhas além da tabela, até `limpar`, são apagadas (colar vazio).
// linhas[0] = cabeçalho (negrito, fundo azul). Confere relendo a aba (gviz) e devolve {gid, linhas}.
// Só para planilhas feitas para isso (ESCREVE do A1 em diante): nunca numa planilha compartilhada de outras pessoas.
export async function escreverTabela(id, nomeAba, linhas, { limpar = 0, larguras = [], esperarAbaMs = 0 } = {}) {
  const c = await abaDaPlanilha(id);
  try {
    // aba em 2º plano é "oculta": o Planilhas não atualiza a barra de abas (a ROBÔ reexibida pelo script não aparecia,
    // 16/11/2026). Traz a aba para a frente dentro da janela do robô e espera ficar visível (17/11/2026).
    await paraFrente(c);
    if (!(await esperarAba(c, nomeAba, esperarAbaMs))) throw new Error(`a planilha não tem a aba "${nomeAba}" (ou ela está oculta)`);
    // vai para a aba pela Caixa de nome ('ABA'!A1); a aba precisa estar visível
    const est = await selecionar(c, nomeAba, 'A1');
    const nCol = Math.max(...linhas.map(l => l.length));
    const vazias = Math.max(0, limpar - (linhas.length - 1));
    await colarHtml(c, [...linhas, ...Array.from({ length: vazias }, () => Array(nCol).fill(''))], { cabecalho: true, larguras });
    // confere: relê a aba até aparecerem as linhas coladas
    let lidas = -1;
    for (let t = 0; t < 10; t++) {
      await espera(2000);
      const csvTxt = await c.avaliar(async (id, gid) => (await fetch(`/spreadsheets/d/${id}/gviz/tq?tqx=out:csv&headers=1&gid=${gid}&t=${Date.now()}`, { credentials: 'include' })).text(), id, est.gid);
      lidas = parseCsv(csvTxt).filter(l => l.some(v => String(v).trim())).length;
      if (lidas === linhas.length) break;
    }
    if (lidas !== linhas.length) throw new Error(`aba "${nomeAba}": colei ${linhas.length} linhas mas a planilha mostra ${lidas}`);
    return { gid: est.gid, linhas: lidas };
  } finally { c.fechar(); }
}

// Escreve um texto numa célula (ex.: comando "ABRIR ROBÔ" na A1 do PAINEL do Controle Cardio). Dispara o onEdit.
export async function escreverCelula(id, nomeAba, celula, texto) {
  const c = await abaDaPlanilha(id);
  try {
    await paraFrente(c); // aba em 2º plano não atualiza a tela nem processa o colar (ver paraFrente)
    if (!(await esperarAba(c, nomeAba, 5000))) throw new Error(`a planilha não tem a aba "${nomeAba}"`);
    await selecionar(c, nomeAba, celula);
    await colarHtml(c, [[texto]]);
    await espera(1500);
  } finally { c.fechar(); }
}

// Cola uma tabela (sem cabeçalho) a partir de uma célula, ex. linhas novas no fim da COMUNICADOS de uma planilha do dia
// do polo (26/11/2026). Só escreve na faixa colada; quem chama confere antes que ela está vazia. fundos: ver colarHtml.
export async function colarFaixa(id, nomeAba, celula, linhas, { fundos = [] } = {}) {
  const c = await abaDaPlanilha(id);
  try {
    await paraFrente(c);
    if (!(await esperarAba(c, nomeAba, 5000))) throw new Error(`a planilha não tem a aba "${nomeAba}"`);
    await selecionar(c, nomeAba, celula);
    await colarHtml(c, linhas, { fundos });
    await espera(3000);
  } finally { c.fechar(); }
}

// SÓ LEITURA. Título, abas visíveis e o conteúdo das abas pedidas (linhas cruas: a 1ª linha da aba é a linha 0).
// Aba pedida que não existe volta null (o gviz devolveria a 1ª aba no lugar). Nome da aba sem diferença de acento.
export async function lerPlanilha(id, nomesAbas = [], { nova = false } = {}) {
  const c = await abaDaPlanilha(id, { nova });
  try {
    let info = { titulo: '', abas: [] };
    for (let t = 0; t < 25; t++) {
      info = await c.avaliar(() => ({ titulo: document.title.replace(/\s+-\s+Google (Planilhas|Sheets)\s*$/i, '').trim(),
        abas: [...document.querySelectorAll('.docs-sheet-tab')].filter(e => e.offsetParent).map(e => ((e.querySelector('.docs-sheet-tab-name') || {}).textContent || '').trim()) }));
      if (info.abas.length && info.titulo && !/^Google (Planilhas|Sheets)$/i.test(info.titulo)) break;
      await espera(1000);
    }
    const dados = {}; const filtradas = {};
    let gids = null; // nome da aba → gid (htmlview), só quando precisar
    for (const n of nomesAbas) {
      // '*' = 1ª aba; senão o nome sem diferença de acento, ou a 1ª aba que começa com ele ("CONFIRMADO" → "CONFIRMADOS 13/11")
      const nome = n === '*' ? info.abas[0] : info.abas.find(a => semAcento(a) === semAcento(n)) || info.abas.find(a => semAcento(a).startsWith(semAcento(n)));
      if (!nome) { dados[n] = null; continue; }
      const t = await c.avaliar(async (id, nome) => {
        const r = await fetch(`/spreadsheets/d/${id}/gviz/tq?tqx=out:csv&headers=0&sheet=${encodeURIComponent(nome)}&t=${Date.now()}`, { credentials: 'include' });
        if (!r.ok) throw new Error('HTTP ' + r.status);
        return r.text();
      }, id, nome);
      dados[n] = parseCsv(t);
      // 17/11/2026: o gviz NÃO devolve as linhas escondidas por FILTRO (a NÃO APTOS da Sobradinho Risco com filtro no LAB
      // veio com 3 de 388). Confere com o "baixar CSV" da aba (traz todas) e, se tiver mais linhas, usa ele.
      try {
        gids ||= await gidsDasAbas(c, id);
        const gid = gids[nome];
        if (gid !== undefined) {
          const todas = await csvExportado(c, id, gid);
          const cheias = m => m.filter(l => l.some(v => String(v ?? '').trim())).length;
          if (todas && cheias(todas) > cheias(dados[n])) {
            filtradas[n] = cheias(todas) - cheias(dados[n]);
            console.log(`  (aba "${nome}" de "${info.titulo}" está com FILTRO: ${filtradas[n]} linhas escondidas — li todas)`);
            dados[n] = todas;
          }
        }
      } catch { /* sem o CSV exportado: fica a leitura do gviz */ }
    }
    return { id, titulo: info.titulo, abas: info.abas, dados, filtradas };
  } finally { c.fechar(); if (c.abriu) await fecharAba(c.abriu).catch(() => {}); }
}

// nome da aba → gid, pela página htmlview da planilha (items.push({name: "NÃO APTOS", …, gid: "665496200"}))
async function gidsDasAbas(c, id) {
  const h = await c.avaliar(async id => (await fetch(`/spreadsheets/d/${id}/htmlview`, { credentials: 'include' })).text(), id);
  const out = {};
  for (const m of h.matchAll(/items\.push\(\{name: "((?:[^"\\]|\\.)*)"[\s\S]*?gid: "(\d+)"/g)) out[JSON.parse(`"${m[1]}"`)] = m[2];
  return out;
}

// "Baixar CSV" de uma aba (export?format=csv): traz também as linhas escondidas por filtro. Feito pelo Node com os cookies
// do Chrome do robô (dentro da página o redirecionamento para googleusercontent bloqueia o fetch).
async function csvExportado(c, id, gid) {
  const { cookies } = await c.send('Network.getCookies', { urls: ['https://docs.google.com/', 'https://www.google.com/', 'https://accounts.google.com/'] });
  const r = await fetch(`https://docs.google.com/spreadsheets/d/${id}/export?format=csv&gid=${gid}`, { headers: { cookie: cookies.map(k => `${k.name}=${k.value}`).join('; ') } });
  if (!r.ok) return null;
  const txt = await r.text();
  if (/^\s*<(!doctype|html)/i.test(txt)) return null; // página de login/erro, não CSV
  return parseCsv(txt);
}

// SÓ LEITURA. Uma faixa de uma aba (gviz range=…), em linhas de texto. Para uma célula: (await lerFaixa(id, aba, 'D2'))[0][0].
export async function lerFaixa(id, nomeAba, faixa) {
  const c = await abaDaPlanilha(id);
  try {
    const t = await c.avaliar(async (id, n, f) => {
      const r = await fetch(`/spreadsheets/d/${id}/gviz/tq?tqx=out:csv&headers=0&sheet=${encodeURIComponent(n)}&range=${encodeURIComponent(f)}&t=${Date.now()}`, { credentials: 'include' });
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.text();
    }, id, nomeAba, faixa);
    return parseCsv(t);
  } finally { c.fechar(); if (c.abriu) await fecharAba(c.abriu).catch(() => {}); }
}

// SÓ LEITURA. Itens de uma pasta do Drive (sem entrar nas subpastas): [{nome, id, tipo: 'planilha'|'pasta'|'excel'|'outro'}].
export async function listarPasta(pasta) {
  const id = idPasta(pasta);
  const alvo = await abrirAba(`https://drive.google.com/drive/folders/${id}`);
  let c = null;
  try {
    for (let i = 0; i < 30 && !c; i++) { await espera(500); const t = (await abas()).find(x => x.id === alvo); if (t) c = await conectar(t.id); }
    if (!c) throw new Error('não consegui abrir a pasta ' + id);
    // a lista é uma tabela (role=grid) com uma linha (TR role=row data-id=<id>) por item; o tipo vem no data-tooltip
    // ("<nome> Folder", "<nome> Google Sheets", "<nome> Microsoft Excel"…). Demora uns 10 s para carregar.
    let itens = []; let gradeDesde = 0;
    for (let t = 0; t < 45; t++) {
      await espera(1000);
      const r = await c.avaliar(() => {
        const grade = document.querySelector('table[role=grid]');
        const out = [];
        for (const tr of document.querySelectorAll('tr[role=row][data-id]')) {
          const id = tr.getAttribute('data-id') || ''; if (!/^[\w-]{20,}$/.test(id)) continue;
          const dica = (tr.querySelector('[data-tooltip]') || {}).getAttribute?.('data-tooltip') || '';
          // aba em segundo plano: innerText vem vazio. Nome = data-tooltip sem o tipo; senão o 1º texto da linha que não
          // seja o rótulo do ícone ("Google Sheets", "Folder"…)
          const TIPO = /^(Folder|Pasta|Google Sheets|Planilhas Google|Microsoft Excel|Excel|Shared|Compartilhad[oa])$/i;
          let nome = dica.replace(/\s+(Folder|Pasta|Google Sheets|Planilhas Google|Microsoft Excel|Excel)$/i, '').replace(/\s+(Shared|Compartilhad[oa]|Shortcut to)$/i, '').trim();
          const w = document.createTreeWalker(tr, NodeFilter.SHOW_TEXT);
          while (!nome && w.nextNode()) { const s = w.currentNode.textContent.trim(); if (s && !TIPO.test(s)) nome = s; }
          const tipo = /(Google Sheets|Planilhas Google)$/i.test(dica) ? 'planilha' : /(Folder|Pasta)$/i.test(dica) ? 'pasta' : /Excel$/i.test(dica) ? 'excel' : 'outro';
          if (nome) out.push({ nome, id, tipo });
        }
        return { grade: !!grade, out };
      });
      itens = r.out;
      if (itens.length) break;
      if (r.grade) { gradeDesde ||= t; if (t - gradeDesde >= 20) break; } // a grade aparece antes das linhas: 20 s sem itens = pasta vazia
    }
    return itens;
  } finally { if (c) c.fechar(); await fecharAba(alvo).catch(() => {}); }
}

// Instala (substitui) o código do Apps Script vinculado à planilha: abre o editor, troca o conteúdo do arquivo de código
// (Monaco) e salva. Usado pelo Controle de Retorno da Cardiologia (10/11/2026).
//   com projeto (id do projeto do Apps Script, ex.: robo\google.json "scripts"): abre o editor direto pelo endereço —
//   funciona mesmo com a janela do Chrome atrás de outras (aí o menu Extensões da planilha não abre; 12/11/2026)
//   sem projeto: Extensões › Apps Script (precisa da janela visível)
export async function instalarScript(id, arquivoGs, { projeto = '' } = {}) {
  const codigo = fs.readFileSync(arquivoGs, 'utf8');
  if (projeto) {
    const ehEditor = u => /script\.google\.com\/.*projects\/[\w-]+\/edit/.test(u || '');
    for (const t of await abas()) if (ehEditor(t.url)) await fecharAba(t.id).catch(() => {});
    const alvo = await abrirAba(`https://script.google.com/home/projects/${projeto}/edit`);
    let editor = null; for (let i = 0; i < 30 && !editor; i++) { await espera(1000); editor = (await abas()).find(t => t.id === alvo && ehEditor(t.url)); }
    if (!editor) { await fecharAba(alvo).catch(() => {}); throw new Error('o editor do projeto ' + projeto + ' não abriu'); }
    return salvarNoEditor(editor, codigo);
  }
  const c = await abaDaPlanilha(id);
  const clique = async (cx, x, y) => { for (const type of ['mousePressed', 'mouseReleased']) await cx.send('Input.dispatchMouseEvent', { type, x, y, button: 'left', clickCount: 1 }); };
  const centro = (cx, sel, re) => cx.avaliar((sel, re) => {
    const casa = x => !re || new RegExp(re, 'i').test((x.getAttribute('aria-label') || '').trim()) || new RegExp(re, 'i').test(x.textContent.trim());
    const e = [...document.querySelectorAll(sel)].find(x => x.offsetParent && casa(x));
    if (!e) return null; const b = e.getBoundingClientRect(); return [b.x + b.width / 2, b.y + b.height / 2];
  }, sel, re);
  let editor;
  try {
    await c.send('Page.bringToFront');
    // editor = aba que passou a mostrar o editor (nova, ou uma aba em branco que o Chrome reaproveitou); editores velhos
    // de outra tentativa são fechados antes
    const ehEditor = u => /script\.google\.com\/.*projects\/[\w-]+\/edit/.test(u || '');
    for (const t of await abas()) if (ehEditor(t.url)) await fecharAba(t.id).catch(() => {});
    const antes = new Map((await abas()).map(t => [t.id, t.url]));
    let menu = null; for (let i = 0; i < 20 && !menu; i++) { menu = await centro(c, '#docs-extensions-menu'); if (!menu) await espera(1000); }
    if (!menu) throw new Error('menu Extensões não encontrado na planilha');
    // planilha recém-aberta: o menu demora a ficar pronto. Cada tentativa fecha o menu (Esc) e abre de novo
    // (clicar com ele aberto fecharia o menu)
    let item = null;
    for (let i = 0; i < 8 && !item; i++) {
      for (const type of ['keyDown', 'keyUp']) await c.send('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
      await espera(i ? 2500 : 500);
      await clique(c, ...menu); await espera(1500); item = await centro(c, '.goog-menuitem', 'Apps Script');
    }
    if (!item) throw new Error('item "Apps Script" não encontrado no menu Extensões');
    await clique(c, ...item);
    for (let i = 0; i < 40 && !editor; i++) { await espera(1000); editor = (await abas()).find(t => ehEditor(t.url) && !ehEditor(antes.get(t.id))); }
    if (!editor) throw new Error('o editor do Apps Script não abriu');
  } finally { c.fechar(); }
  return salvarNoEditor(editor, codigo);
}

// Roda uma função do projeto pelo editor do Apps Script (13/11/2026): escolhe a função na lista, clica em Executar e, se
// o Google pedir autorização (1ª vez), passa pelas telas Revisar permissões → Avançado → Acessar (não seguro) → Continuar
// → Permitir/Continuar na conta logada no Chrome do robô (a dona das planilhas). Devolve as linhas do registro de execução.
// Traz a janela do robô para a frente: com ela coberta, a lista de funções e as telas do Google não respondem.
export async function executarNoEditor(projeto, funcao, { prazoMs = 360000 } = {}) {
  const ehEditor = u => /script\.google\.com\/.*projects\/[\w-]+\/edit/.test(u || '');
  // editor sempre recém-aberto (uma aba antiga mostraria a lista de funções do código de antes)
  let c = null, abriu = null;
  const abrirEditor = async () => {
    if (c) { c.fechar(); c = null; }
    for (const t of await abas()) if (ehEditor(t.url) && t.url.includes(projeto)) await fecharAba(t.id).catch(() => {});
    let ed = null;
    abriu = await abrirAba(`https://script.google.com/home/projects/${projeto}/edit`);
    for (let i = 0; i < 30 && !ed; i++) { await espera(1000); ed = (await abas()).find(t => t.id === abriu && ehEditor(t.url)); }
    if (!ed) throw new Error('o editor do projeto ' + projeto + ' não abriu');
    c = await conectar(ed.id);
    // janela minimizada não desenha (a lista de funções fica parada na animação): restaura
    const jan = await c.send('Browser.getWindowForTarget').catch(() => null);
    if (jan && jan.bounds.windowState === 'minimized') await c.send('Browser.setWindowBounds', { windowId: jan.windowId, bounds: { windowState: 'normal' } }).catch(() => {});
    // janela do robô pequena: a lista de funções só mostra as 1ªs opções; tela fixa grande resolve
    await c.send('Emulation.setDeviceMetricsOverride', { width: 1400, height: 1000, deviceScaleFactor: 1, mobile: false }).catch(() => {});
    await c.send('Page.bringToFront'); await espera(4000);
  };
  await abrirEditor();
  const clique = async (cx, x, y) => { for (const type of ['mousePressed', 'mouseReleased']) await cx.send('Input.dispatchMouseEvent', { type, x, y, button: 'left', clickCount: 1 }); };
  const centro = (cx, sel, re) => cx.avaliar((sel, re) => { const e = [...document.querySelectorAll(sel)].find(x => x.offsetParent && (!re || new RegExp(re, 'i').test((x.innerText || x.getAttribute('aria-label') || '').trim()))); if (!e) return null; e.scrollIntoView?.({ block: 'center' }); const b = e.getBoundingClientRect(); return [b.x + b.width / 2, b.y + b.height / 2]; }, sel, re);
  // linhas do registro de execução: só os elementos mais internos (os pais repetiriam o texto todo)
  const registro = () => c.avaliar(() => { const m = [...document.querySelectorAll('div')].filter(x => x.children.length < 6 && /^\d{2}:\d{2}:\d{2}\s/.test((x.innerText || '').trim())); return m.filter(x => !m.some(y => y !== x && x.contains(y))).map(x => x.innerText.replace(/\s+/g, ' ').trim()); });
  try {
    // logo depois de salvar, o editor às vezes abre com a lista de funções antiga: fecha, espera e abre outra aba
    let op = null, vistas = [];
    for (let tentativa = 0; tentativa < 4 && !op; tentativa++) {
      if (tentativa) { await espera(10000 * tentativa); await abrirEditor(); }
      let lista = null; for (let i = 0; i < 20 && !lista; i++) { lista = await centro(c, '[role=listbox][aria-label^="Selecione a função"]'); if (!lista) await espera(1000); }
      if (!lista) continue;
      const opcao = () => c.avaliar(f => { const e = [...document.querySelectorAll('[role=option]')].find(x => (x.innerText || '').trim() === f && x.getBoundingClientRect().height > 0); if (!e) return null; e.scrollIntoView?.({ block: 'center' }); const b = e.getBoundingClientRect(); return b.height > 0 ? [b.x + b.width / 2, b.y + b.height / 2] : null; }, funcao);
      for (let i = 0; i < 3 && !op; i++) {
        await clique(c, ...lista);
        for (let k = 0; k < 6 && !op; k++) { await espera(700); op = await opcao(); }
        if (!op) { await c.send('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 }); await c.send('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 }); await espera(800); }
      }
      if (!op) vistas = await c.avaliar(() => [...document.querySelectorAll('[role=option]')].map(o => (o.innerText || '').trim()));
    }
    if (!op) throw new Error(`a função ${funcao} não aparece na lista do editor (vi: ${vistas.join(', ') || 'nada'})`);
    await clique(c, ...op); await espera(1000);
    const antes = (await registro()).length;
    const run = await centro(c, 'button[aria-label="Executar a função selecionada"]'); await clique(c, ...run);
    const t0 = Date.now(); let autorizou = false;
    while (Date.now() - t0 < prazoMs) {
      await espera(2000);
      const rev = await centro(c, '[role=dialog] button, [role=alertdialog] button', '^Revisar permiss|^Review permissions');
      if (rev && !autorizou) {
        const ids = new Set((await abas()).map(t => t.id));
        await clique(c, ...rev);
        let pop = null; for (let i = 0; i < 20 && !pop; i++) { await espera(1000); pop = (await abas()).find(t => !ids.has(t.id)); }
        if (!pop) throw new Error('a janela de autorização do Google não abriu');
        const p = await conectar(pop.id);
        try {
          for (let passo = 0; passo < 12; passo++) {
            await espera(2500);
            const vivo = (await abas()).some(t => t.id === pop.id); if (!vivo) break;
            await p.send('Page.bringToFront').catch(() => {});
            const alvo = await p.avaliar(() => {
              const vis = [...document.querySelectorAll('a, button, [role=button], [role=link], [role=checkbox], input[type=checkbox]')].filter(x => x.offsetParent);
              const txt = x => (x.innerText || x.getAttribute('aria-label') || '').trim();
              const um = re => vis.find(x => re.test(txt(x)));
              // marca "Selecionar tudo" (consentimento por partes) antes de continuar
              const desmarcada = x => x.getAttribute('aria-checked') === 'false' || x.checked === false;
              const perto = x => { let s = txt(x), p = x; for (let k = 0; k < 4 && p; k++) { p = p.parentElement; if (p && (p.innerText || '').length < 80) s += ' ' + p.innerText; } return s; };
              const caixas = vis.filter(x => (x.type === 'checkbox' || x.getAttribute('role') === 'checkbox') && desmarcada(x));
              const tudo = caixas.find(x => /Selecionar tudo|Select all/i.test(perto(x))) || caixas[0];
              const e = tudo || um(/^(Avançado|Advanced)$/i) || um(/^(Acessar|Go to) .*\((não seguro|unsafe)\)$/i) || um(/^(Permitir|Allow)$/i) || um(/^(Continuar|Continue)$/i);
              if (!e) return null; const b = e.getBoundingClientRect(); return [b.x + b.width / 2, b.y + b.height / 2, txt(e).slice(0, 60)];
            }).catch(() => null);
            if (process.env.DEPURAR_AUT) console.log('  [autorização]', passo, alvo ? alvo[2] : '(nada para clicar)', '|', (await p.avaliar(() => document.body.innerText.replace(/\s+/g, ' ').slice(0, 400)).catch(() => '')));
            if (alvo) await clique(p, alvo[0], alvo[1]);
          }
        } finally { p.fechar(); }
        autorizou = true;
        await c.send('Page.bringToFront').catch(() => {});
      }
      const r = await registro();
      const novos = r.slice(antes);
      if (novos.some(l => /Execução concluída|Execution completed|Erro|Error|Exception/i.test(l))) return { autorizou, registro: novos };
    }
    throw new Error(`a execução de ${funcao} não terminou em ${Math.round(prazoMs / 1000)} s (confira o editor)`);
  } finally { c.fechar(); if (abriu) await fecharAba(abriu).catch(() => {}); }
}

// troca o código no editor do Apps Script (Monaco) e salva; clique pelo DOM (vale com a janela coberta). Fecha a aba.
async function salvarNoEditor(editor, codigo) {
  const norm = s => String(s || '').replace(/\r\n/g, '\n');
  const url = editor.url;
  const e = await conectar(editor.id);
  let r = null;
  try {
    // aba em 2º plano / janela minimizada: o editor não percebe a troca do texto e o Salvar fica desativado (13/11/2026)
    const jan = await e.send('Browser.getWindowForTarget').catch(() => null);
    if (jan && jan.bounds.windowState === 'minimized') await e.send('Browser.setWindowBounds', { windowId: jan.windowId, bounds: { windowState: 'normal' } }).catch(() => {});
    await e.send('Page.bringToFront').catch(() => {});
    for (let i = 0; i < 30 && !r; i++) {
      await espera(1000);
      r = await e.avaliar(txt => {
        if (!window.monaco || !monaco.editor.getEditors || !monaco.editor.getEditors()[0]) return null;
        const ed = monaco.editor.getEditors()[0]; ed.getModel().setValue(txt); ed.focus(); return { len: ed.getModel().getValue().length };
      }, codigo);
    }
    if (!r) throw new Error('editor Monaco não carregou');
    const botao = () => [...document.querySelectorAll('[aria-label]')].find(x => /^Salvar projeto|^Save project/i.test(x.getAttribute('aria-label')));
    // (texto com "return": o avaliar do cdp.mjs roda como corpo de função)
    let ativo = false;
    for (let i = 0; i < 15 && !ativo; i++) { await espera(1000); ativo = await e.avaliar(`const s = (${botao})(); return !!s && s.getAttribute('aria-disabled') !== 'true' && !s.disabled;`); }
    if (ativo) await e.avaliar(`const s = (${botao})(); s.click(); return 'ok';`);
    else { // código igual ao salvo, ou o botão não acordou: Ctrl+S no editor
      for (const type of ['rawKeyDown', 'keyUp']) await e.send('Input.dispatchKeyEvent', { type, key: 's', code: 'KeyS', windowsVirtualKeyCode: 83, modifiers: 2 });
    }
    let ok = false;
    for (let i = 0; i < 25 && !ok; i++) {
      await espera(1000);
      ok = await e.avaliar(`const s = (${botao})(); return !!s && (s.getAttribute('aria-disabled') === 'true' || s.disabled === true);`);
    }
    if (!ok) throw new Error('não confirmei o salvamento do projeto (confira o editor)');
  } finally { e.fechar(); await fecharAba(editor.id).catch(() => {}); }
  // conferência: abre o editor de novo e compara com o arquivo (o botão desativado não garante que salvou)
  let salvo = '';
  for (let tentativa = 0; tentativa < 4; tentativa++) {
    if (tentativa) await espera(8000);
    const alvo = await abrirAba(url);
    try {
      let c2 = null; for (let i = 0; i < 30 && !c2; i++) { await espera(1000); const t = (await abas()).find(x => x.id === alvo); if (t) c2 = await conectar(t.id); }
      try {
        let v = null; for (let i = 0; i < 30 && v === null; i++) { await espera(1000); v = await c2.avaliar(() => (window.monaco && monaco.editor.getEditors && monaco.editor.getEditors()[0]) ? monaco.editor.getEditors()[0].getModel().getValue() : null).catch(() => null); }
        salvo = v || '';
      } finally { c2?.fechar(); }
    } finally { await fecharAba(alvo).catch(() => {}); }
    if (norm(salvo) === norm(codigo)) return { caracteres: r.len, editor: url, conferido: true };
  }
  throw new Error(`o código salvo no projeto não confere com o arquivo (${norm(salvo).length} × ${norm(codigo).length} caracteres): rode de novo`);
}

async function principal() {
  const [cmd, ...resto] = process.argv.slice(2);
  const { pos, op } = argumentos(resto);
  if (cmd === 'baixar') console.log('salvo', await baixar(idPlanilha(pos[0]), pos[1] || '.', pos[2]));
  else if (cmd === 'csv') {
    const temGid = /^\d+$/.test(pos[1] || '');
    const saida = temGid ? pos[2] : pos[1];
    const t = await csv(idPlanilha(pos[0]), temGid ? pos[1] : gidDaUrl(pos[0]));
    if (saida) { fs.writeFileSync(saida, '﻿' + t); console.log('salvo', saida, t.split('\n').length, 'linhas'); } else console.log(t);
  } else if (cmd === 'script') {
    const r = await instalarScript(idPlanilha(pos[0]), pos[1], { projeto: typeof op.projeto === 'string' ? op.projeto : '' });
    console.log(`Apps Script instalado e salvo (${r.caracteres} caracteres${r.conferido ? ', conferido no projeto' : ''}) — ${r.editor}`);
  } else if (cmd === 'executar') {
    const r = await executarNoEditor(pos[0], pos[1] || 'instalarGatilhos');
    console.log(`${r.autorizou ? '(autorizado agora) ' : ''}${r.registro.join('\n')}`);
  } else if (cmd === 'colar') {
    if (!op.confirmar) throw new Error('colar ESCREVE na planilha compartilhada. Confira a célula e rode de novo com --confirmar');
    const texto = fs.readFileSync(pos[2], 'utf8').replace(/^﻿/, '');
    console.log('colado a partir de', await colar(idPlanilha(pos[0]), pos[1], texto), `(${texto.split(/\r?\n/).length} linhas) — confira a planilha`);
  } else console.log(fs.readFileSync(new URL(import.meta.url), 'utf8').split('\n').filter(l => l.startsWith('//')).join('\n'));
}

if (ehPrincipal(import.meta.url)) principal().catch(e => { console.error('ERRO:', e.message); process.exitCode = 1; setTimeout(() => process.exit(1), 3000).unref(); });
