// cdp.mjs — acesso ao Chrome de depuração (porta 9222) pelo DevTools Protocol.
// Sem dependências: Node 24+ (fetch e WebSocket nativos). É a base de klingo.mjs, sisreg.mjs,
// sheets.mjs e telefones.mjs.
//
// Por que assim: a extensão Claude in Chrome é bloqueada nas máquinas do trabalho ("This site is blocked by
// your site permissions"). Um Chrome separado, com --remote-debugging-port=9222 e perfil próprio
// (%USERPROFILE%\chrome-cdp, ver ..\caminhos.mjs), funciona: quem usa faz login nos sistemas nessa janela e os
// scripts usam essa sessão. Senhas e códigos de verificação quem digita é sempre a pessoa.
//
// Uso direto:
//   node cdp.mjs chrome [klingo] [sisreg] [url...]  abre o Chrome de depuração (se fechado) e as abas pedidas
//   node cdp.mjs abas                               lista as abas abertas
//   node cdp.mjs abrir <klingo | sisreg | url>      abre uma aba nova (em segundo plano)
//   node cdp.mjs eval <trecho-da-url> <arquivo.js | -e "código">
//                                                   roda JS na aba (com "return", vira função async)
//   node cdp.mjs print <trecho-da-url> <saida.png>  captura a tela da aba
//   node cdp.mjs rede <trecho-da-url> [segundos] [saida.json]
//                                                   registra as chamadas XHR/fetch da aba (para descobrir APIs)
import fs from 'node:fs';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { PERFIL } from '../caminhos.mjs';

export { PERFIL };
export const PORTA = 9222;
export const SITES = {
  klingo: { url: 'https://iev.klingo.app/#/', trecho: 'iev.klingo.app' },
  sisreg: { url: 'https://sisregiii.saude.gov.br/cgi-bin/index', trecho: 'sisregiii.saude.gov.br' },
  sheets: { url: 'https://docs.google.com/spreadsheets/', trecho: 'docs.google.com/spreadsheets' },
  chatfast: { url: 'https://app.chatfast.chat/', trecho: 'app.chatfast.chat' },
};
const HTTP = `http://127.0.0.1:${PORTA}`;
export const espera = ms => new Promise(r => setTimeout(r, ms));

export async function chromeAberto() {
  try { return (await fetch(`${HTTP}/json/version`, { signal: AbortSignal.timeout(2000) })).ok; } catch { return false; }
}

// Abre o Chrome de depuração se ainda não estiver aberto. Devolve true se precisou abrir.
export async function garantirChrome() {
  if (await chromeAberto()) return false;
  const exe = [
    'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
    'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
    path.join(process.env.LOCALAPPDATA || '', 'Google\\Chrome\\Application\\chrome.exe'),
  ].find(p => fs.existsSync(p));
  if (!exe) throw new Error('chrome.exe não encontrado');
  // sem "backgrounding": com a janela coberta por outras, o Windows a marca como oculta e menus/listas
  // do Google (Planilhas, Apps Script) não abrem. Assim a página continua "visível" para os scripts.
  spawn(exe, [`--remote-debugging-port=${PORTA}`, `--user-data-dir=${PERFIL}`, '--no-first-run', '--no-default-browser-check',
    '--disable-backgrounding-occluded-windows', '--disable-renderer-backgrounding', '--disable-background-timer-throttling'],
    { detached: true, stdio: 'ignore' }).unref();
  for (let i = 0; i < 40; i++) { await espera(500); if (await chromeAberto()) return true; }
  throw new Error('o Chrome abriu, mas a porta 9222 não respondeu. Se já havia um Chrome com o perfil chrome-cdp '
    + 'aberto sem a porta de depuração, feche essa janela e rode de novo.');
}

export async function abas() {
  if (!(await chromeAberto())) throw new Error('o Chrome de depuração está fechado. Rode: node cdp.mjs chrome klingo sisreg');
  return (await (await fetch(`${HTTP}/json/list`)).json()).filter(t => t.type === 'page');
}

// Conexão WebSocket crua (aba ou navegador). send() devolve o "result" do comando ou lança o erro.
async function ligar(wsUrl) {
  const ws = new WebSocket(wsUrl);
  await new Promise((ok, erro) => { ws.onopen = ok; ws.onerror = () => erro(new Error('falha ao conectar em ' + wsUrl)); });
  let id = 0;
  const pend = new Map();
  const ouvintes = new Set();
  ws.onmessage = e => {
    const m = JSON.parse(e.data);
    if (m.id && pend.has(m.id)) { const f = pend.get(m.id); pend.delete(m.id); f(m); }
    else if (m.method) for (const f of ouvintes) f(m);
  };
  ws.onclose = () => { for (const f of pend.values()) f({ error: { message: 'conexão com o Chrome fechada' } }); pend.clear(); };
  const send = (method, params = {}, sessionId) => new Promise((ok, erro) => {
    const i = ++id;
    pend.set(i, m => (m.error ? erro(new Error(`${method}: ${m.error.message}`)) : ok(m.result)));
    ws.send(JSON.stringify({ id: i, method, params, ...(sessionId ? { sessionId } : {}) }));
  });
  return { send, ouvir: f => { ouvintes.add(f); return () => ouvintes.delete(f); }, fechar: () => ws.close() };
}

// Conexão no nível do navegador (abrir/fechar abas, downloads).
export async function navegador() {
  await garantirChrome();
  const { webSocketDebuggerUrl } = await (await fetch(`${HTTP}/json/version`)).json();
  return ligar(webSocketDebuggerUrl);
}

export async function abrirAba(url, { fundo = true } = {}) {
  const b = await navegador();
  try { return (await b.send('Target.createTarget', { url, background: fundo })).targetId; } finally { b.fechar(); }
}

// Janela do robô minimizada: as páginas ficam "ocultas" e o Google (Planilhas, Apps Script) para de atualizar a tela
// (a aba ROBÔ mostrada pelo script não aparecia; a lista de funções do editor não abria). Coberta por outras janelas
// tudo bem (o Chrome abre com --disable-backgrounding-occluded-windows); minimizada, restaura. (13/11/2026)
export async function restaurarJanela(c) {
  const jan = await c.send('Browser.getWindowForTarget').catch(() => null);
  if (jan && jan.bounds.windowState === 'minimized') { await c.send('Browser.setWindowBounds', { windowId: jan.windowId, bounds: { windowState: 'normal' } }).catch(() => {}); return true; }
  return false;
}

export async function fecharAba(targetId) {
  const b = await navegador();
  try { await b.send('Target.closeTarget', { targetId }); } finally { b.fechar(); }
  // a aba fechada ainda aparece na lista por um instante: quem procurar logo depois acharia uma aba "fantasma"
  for (let i = 0; i < 10; i++) { const l = await (await fetch(`${HTTP}/json/list`)).json().catch(() => []); if (!l.some(t => t.id === targetId)) break; await espera(300); }
}

// Conecta numa aba. alvo = 'klingo' | 'sisreg' | 'sheets' | trecho da URL | id da aba.
// Com abrirSeFaltar, abre o site conhecido quando não há aba dele.
export async function conectar(alvo, { abrirSeFaltar = false } = {}) {
  const site = SITES[alvo];
  const trecho = site ? site.trecho : alvo;
  const acha = async () => (await abas()).find(t => t.id === alvo || t.url.includes(trecho));
  let aba = await acha();
  if (!aba && site && abrirSeFaltar) {
    await abrirAba(site.url);
    for (let i = 0; i < 30 && !aba; i++) { await espera(500); aba = await acha(); }
  }
  if (!aba) throw new Error(`nenhuma aba com "${trecho}" no Chrome 9222` + (site ? ` (abra com: node cdp.mjs abrir ${alvo})` : ''));
  const c = await ligar(aba.webSocketDebuggerUrl);
  // aba em segundo plano há muito tempo fica "congelada" pelo Chrome e não roda JS (o avaliar esperava para sempre —
  // aconteceu em 12/11/2026 com a planilha do dia aberta há 1 h): acorda a aba antes de usar
  // (com prazo: numa aba travada de vez nem esse comando responde — quem chama testa a aba com respondeAba)
  await Promise.race([c.send('Page.setWebLifecycleState', { state: 'active' }).catch(() => {}), espera(3000)]);
  // avaliar(função, ...args): a função roda NA PÁGINA (não enxerga variáveis do Node; tudo entra pelos args).
  // avaliar("código"): expressão; se tiver "return", roda como corpo de função async.
  const avaliar = async (codigo, ...args) => {
    const expression = typeof codigo === 'function' ? `(${codigo})(...${JSON.stringify(args)})`
      : /\breturn\b/.test(codigo) ? `(async () => { ${codigo} })()` : codigo;
    const r = await c.send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
    if (r.exceptionDetails) throw new Error('erro na página: ' + (r.exceptionDetails.exception?.description || r.exceptionDetails.text));
    return r.result.value;
  };
  return { ...c, aba, avaliar };
}

// A aba responde JavaScript em até ms? (aba travada: o avaliar esperaria para sempre — 12/11/2026)
export async function respondeAba(c, ms = 5000) {
  return Promise.race([c.avaliar('1').then(() => true, () => false), espera(ms).then(() => false)]);
}

// ---------- utilidades comuns ----------
export const so = s => String(s ?? '').replace(/\D/g, '');
export const cpf11 = s => { const d = so(s); return d && d.length <= 11 ? d.padStart(11, '0') : ''; };
export const hora = () => new Date().toLocaleTimeString('pt-BR');

export function argumentos(lista) { // separa posicionais e --opcoes (--x valor | --flag)
  const pos = []; const op = {};
  for (let i = 0; i < lista.length; i++) {
    const a = lista[i];
    if (a.startsWith('--')) { const k = a.slice(2); const v = lista[i + 1]; if (v !== undefined && !v.startsWith('--')) { op[k] = v; i++; } else op[k] = true; }
    else pos.push(a);
  }
  return { pos, op };
}

export const ehPrincipal = url => !!process.argv[1] && path.resolve(process.argv[1]).toLowerCase() === fileURLToPath(url).toLowerCase();

// ---------- linha de comando ----------
async function principal() {
  const [cmd, ...resto] = process.argv.slice(2);
  if (cmd === 'chrome') {
    const abriu = await garantirChrome();
    console.log(abriu ? 'Chrome de depuração aberto (perfil chrome-cdp).' : 'Chrome de depuração já estava aberto.');
    const atuais = await abas();
    for (const a of resto) {
      const url = SITES[a]?.url || a;
      const trecho = SITES[a]?.trecho || a;
      if (atuais.some(t => t.url.includes(trecho))) { console.log('já aberta:', a); continue; }
      await abrirAba(url, { fundo: false }); console.log('aberta:', url);
    }
    console.log('Faça o login nas abas que pedirem (Klingo / SISREG) e avise.');
  } else if (cmd === 'abas') {
    for (const t of await abas()) console.log(t.id.slice(0, 8), t.url.slice(0, 120), '|', t.title.slice(0, 60));
  } else if (cmd === 'abrir') {
    const url = SITES[resto[0]]?.url || resto[0];
    if (!url) throw new Error('uso: node cdp.mjs abrir <klingo | sisreg | url>');
    console.log('aba aberta:', await abrirAba(url, { fundo: false }), url);
  } else if (cmd === 'eval') {
    const [alvo, a, b] = resto;
    const codigo = a === '-e' ? b : fs.readFileSync(a, 'utf8');
    const c = await conectar(alvo);
    try { const v = await c.avaliar(codigo); console.log(typeof v === 'string' ? v : JSON.stringify(v, null, 1)); } finally { c.fechar(); }
  } else if (cmd === 'print') {
    const [alvo, saida] = resto;
    const c = await conectar(alvo);
    try { const r = await c.send('Page.captureScreenshot', { format: 'png' }); fs.writeFileSync(saida, Buffer.from(r.data, 'base64')); console.log('salvo', saida); } finally { c.fechar(); }
  } else if (cmd === 'rede') {
    const [alvo, seg = '15', saida] = resto;
    const c = await conectar(alvo);
    const reqs = {}; const log = [];
    c.ouvir(async m => {
      if (m.method === 'Network.requestWillBeSent' && /^(XHR|Fetch)$/.test(m.params.type || '') && m.params.request.method !== 'OPTIONS') {
        reqs[m.params.requestId] = { metodo: m.params.request.method, url: m.params.request.url, corpo: (m.params.request.postData || '').slice(0, 2000) };
        console.log('>>', m.params.request.method, m.params.request.url, (m.params.request.postData || '').slice(0, 300));
      }
      if (m.method === 'Network.loadingFinished' && reqs[m.params.requestId]) {
        const r = reqs[m.params.requestId];
        try { r.resposta = ((await c.send('Network.getResponseBody', { requestId: m.params.requestId })).body || '').slice(0, 3000); } catch { r.resposta = ''; }
        log.push(r); console.log('<<', r.url, r.resposta.slice(0, 300));
      }
    });
    await c.send('Network.enable', { maxPostDataSize: 100000 });
    console.log(`escutando ${seg}s — use a tela agora...`);
    await espera(+seg * 1000);
    if (saida) { fs.writeFileSync(saida, JSON.stringify(log, null, 1)); console.log('salvo', saida); }
    c.fechar();
  } else {
    console.log(fs.readFileSync(fileURLToPath(import.meta.url), 'utf8').split('\n').filter(l => l.startsWith('//')).join('\n'));
  }
}

if (ehPrincipal(import.meta.url)) principal().catch(e => { console.error('ERRO:', e.message); process.exitCode = 1; setTimeout(() => process.exit(1), 3000).unref(); });
