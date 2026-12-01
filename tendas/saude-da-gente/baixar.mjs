// Baixa em xlsx as planilhas de agenda de um evento (uma por especialidade) do Google Drive.
// uso: node baixar.mjs <planilhas.json> [pasta-destino]
//   planilhas.json = {"DERMATOLOGIA": "<id ou link da planilha>", ...}. Fica junto dos dados do evento, fora do otools
//   (ex.: planilhas\tendas\13-saudeDaGente\planilhas-drive.json).
// Precisa do Chrome 9222 aberto (..\..\acesso-google\abrir-chrome.cmd) com uma aba do Google logada numa conta com acesso.
import fs from 'node:fs'; import path from 'node:path';
if (!process.argv[2] || !fs.existsSync(process.argv[2])) { console.log('uso: node baixar.mjs <planilhas.json> [pasta-destino]'); process.exit(1); }
const planilhas = JSON.parse(fs.readFileSync(process.argv[2], 'utf8').replace(/^﻿/, ''));
for (const k of Object.keys(planilhas)) planilhas[k] = (String(planilhas[k]).match(/\/d\/([-\w]{25,})/) || [])[1] || String(planilhas[k]).trim();
const dir = path.resolve(process.argv[3] || 'planilhas');
fs.mkdirSync(dir, { recursive: true });
const ver = await (await fetch('http://127.0.0.1:9222/json/version')).json();
const ws = new WebSocket(ver.webSocketDebuggerUrl);
await new Promise(r => ws.onopen = r);
let id = 0; const pend = {}; const fim = {};
ws.onmessage = e => { const m = JSON.parse(e.data);
  if (m.id && pend[m.id]) { pend[m.id](m); delete pend[m.id]; }
  if (m.method === 'Browser.downloadProgress' && m.params.state !== 'inProgress') fim[m.params.guid]?.(m.params.state);
  if (m.method === 'Browser.downloadWillBegin') console.log('  baixando', m.params.suggestedFilename); };
const send = (method, params = {}, sessionId) => new Promise(r => { const i = ++id; pend[i] = r; ws.send(JSON.stringify({ id: i, method, params, sessionId })); });
await send('Browser.setDownloadBehavior', { behavior: 'allowAndName', downloadPath: dir, eventsEnabled: true });
const tabs = await (await fetch('http://127.0.0.1:9222/json')).json();
const tab = tabs.find(t => t.type === 'page' && /google\.com/.test(t.url));
const { result: { sessionId } } = await send('Target.attachToTarget', { targetId: tab.id, flatten: true });
for (const [nome, sid] of Object.entries(planilhas)) {
  const before = new Set(fs.readdirSync(dir));
  await send('Page.navigate', { url: `https://docs.google.com/spreadsheets/d/${sid}/export?format=xlsx` }, sessionId);
  let novo; for (let t = 0; t < 60 && !novo; t++) { await new Promise(r => setTimeout(r, 1000));
    novo = fs.readdirSync(dir).find(f => !before.has(f)); }
  await new Promise(r => setTimeout(r, 2000));
  if (novo) { fs.rmSync(path.join(dir, nome + '.xlsx'), { force: true }); fs.renameSync(path.join(dir, novo), path.join(dir, nome + '.xlsx')); console.log(nome, 'OK', fs.statSync(path.join(dir, nome + '.xlsx')).size); }
  else console.log(nome, 'FALHOU');
}
ws.close();
