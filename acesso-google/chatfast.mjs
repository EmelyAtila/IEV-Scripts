// chatfast.mjs — ChatFast / Fasterisk (app.chatfast.chat, API api.app.chatfast.chat) pelo Chrome de depuração. SÓ LEITURA.
// O login é sempre da usuária, na aba do ChatFast do Chrome 9222. O token de acesso (Bearer) é lido dos cabeçalhos da
// própria página ao recarregá-la: fica só na memória deste processo (nunca é impresso nem gravado em arquivo).
//
//   node chatfast.mjs status                      a aba está aberta e logada?
//   node chatfast.mjs contato "<NOME>"            contatos pelo nome (POST core/v1/contact/filter {name})
//   node chatfast.mjs telefone 61992535512         contatos pelo telefone (DDD + número)
//   node chatfast.mjs mensagens <id do contato>    mensagens do contato (todas as sessões), resumidas
//
// API (descoberta em 17/11/2026):
//   POST core/v1/contact/filter {name} ("contém", sem diferença de maiúsculas) · {phonenumber: "61992535512"}
//   GET  chat/v1/message?contactId=<id>&page=N&pageSize=100 — direction TO_HUB = equipe/campanha, FROM_HUB = paciente
//   (também: chat/v2/session?contactId=, chat/v1/message?sessionId=, chat/v1/campaign/<id>/submission)
import { argumentos, conectar, ehPrincipal, espera } from './cdp.mjs';

// Em 30/11/2026 a API passou de api.app.chatfast.chat para wapi.app.chatfast.chat: o endereço é o da
// 1ª chamada da página (fica em API depois de tokenChatfast()).
export let API = 'https://wapi.app.chatfast.chat';

// Recarrega a aba do ChatFast e pega o Authorization da 1ª chamada da página à API.
export async function tokenChatfast() {
  const c = await conectar('chatfast', { abrirSeFaltar: true });
  try {
    let token = null;
    c.ouvir(m => {
      const u = m.method === 'Network.requestWillBeSent' && /^(https:\/\/w?api\.app\.chatfast\.chat)\//.exec(m.params.request.url);
      if (!u || /\/auth\//.test(m.params.request.url)) return;
      const h = m.params.request.headers || {}; const a = h.Authorization || h.authorization;
      if (a && /^Bearer\s/.test(a) && !token) { token = a; API = u[1]; }
    });
    await c.send('Network.enable', {});
    await c.send('Page.reload', {});
    for (let i = 0; i < 60 && !token; i++) await espera(500);
    await c.send('Network.disable', {}).catch(() => {});
    if (!token) {
      const url = await c.avaliar('location.href').catch(() => '');
      throw new Error(/login|sign|auth/i.test(url) ? 'ChatFast não está logado — entre na aba do ChatFast (Chrome 9222) e rode de novo'
        : 'não consegui o token do ChatFast (a página não chamou a API em 30 s) — confira a aba do ChatFast');
    }
    return token;
  } finally { c.fechar(); }
}

// Cliente da API. Ritmo: no máximo `paralelo` chamadas ao mesmo tempo e `pausa` ms entre elas (mais rápido que
// 3 + 400 ms deu erro de limite em 16/11/2026). 401 → pega o token de novo uma vez; 429/5xx → espera e repete.
export async function abrirChatfast({ paralelo = 3, pausa = 400 } = {}) {
  let token = await tokenChatfast();
  let ativos = 0; const fila = [];
  const vez = () => new Promise(ok => { if (ativos < paralelo) { ativos++; ok(); } else fila.push(ok); });
  const libera = async () => { await espera(pausa); const p = fila.shift(); if (p) p(); else ativos--; };
  const pedir = async (metodo, caminho, corpo) => {
    await vez();
    try {
      let renovou = false;
      for (let t = 0; t < 6; t++) {
        const r = await fetch(API + caminho, { method: metodo, body: corpo ? JSON.stringify(corpo) : undefined,
          headers: { authorization: token, accept: 'application/json', ...(corpo ? { 'content-type': 'application/json' } : {}) } });
        if (r.ok) { const t2 = await r.text(); return t2 ? JSON.parse(t2) : null; }
        if (r.status === 401 && !renovou) { renovou = true; token = await tokenChatfast(); continue; }
        if (r.status === 401) throw new Error('ChatFast respondeu 401 — faça login de novo na aba do ChatFast');
        if (r.status === 429 || r.status >= 500) { await espera(3000 * (t + 1)); continue; }
        throw new Error(`ChatFast ${metodo} ${caminho.split('?')[0]} → ${r.status}`);
      }
      throw new Error(`ChatFast ${metodo} ${caminho.split('?')[0]}: muitas falhas seguidas (limite?)`);
    } finally { await libera(); }
  };
  const paginas = async (montar, max = 50) => {
    const tudo = [];
    for (let p = 1; p <= max; p++) {
      const j = await montar(p);
      tudo.push(...((j && j.items) || []));
      if (!j || j.isLastPage !== false || !(j.items || []).length) break;
    }
    return tudo;
  };
  const contato = x => ({ id: x.id, nome: x.name || '', nomeWhatsapp: x.nameWhatsapp || '', telefone: String(x.phonenumber || '').replace(/\D/g, '').replace(/^55(?=\d{10,11}$)/, ''),
    telefoneFmt: x.phonenumberFormatted || '', ativo: x.active !== false, status: x.status || '', etiquetas: (x.tags || []).map(t => t.name || t).filter(Boolean) });
  return {
    pedir,
    contatosPorNome: async nome => (await paginas(p => pedir('POST', '/core/v1/contact/filter', { name: nome, page: p, pageSize: 100 }), 5)).map(contato),
    contatosPorTelefone: async dig => (await paginas(p => pedir('POST', '/core/v1/contact/filter', { phonenumber: String(dig).replace(/\D/g, ''), page: p, pageSize: 100 }), 2)).map(contato),
    mensagens: async contactId => (await paginas(p => pedir('GET', `/chat/v1/message?contactId=${contactId}&page=${p}&pageSize=100`)))
      .map(m => ({ ...m, contactId })).sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt))),
  };
}

// Anexo de uma mensagem (arquivo, PDF, imagem…) ou null. O texto da legenda continua em m.text.
export function anexoDe(m) {
  const d = m.details || {};
  const arqs = [...(d.files || []), ...(d.file ? [d.file] : [])].filter(Boolean);
  const temArq = !!(m.fileId || (m.filesIds && m.filesIds.length) || arqs.length);
  if (!temArq && /^(TEXT|TEMPLATE|INTERACTIVE|SYSTEM|LOCATION|CONTACT|REACTION|UNDEFINED)?$/i.test(m.type || '')) return null;
  // documento da equipe (17/11/2026): type DOCUMENT, details.file = {originalName, mimeType "application/pdf", type "PDF", publicUrl…}
  const f = arqs[0] || {};
  const nome = f.originalName || f.name || f.fileName || f.title || '';
  const mime = [f.mimeType, f.contentType, f.type].filter(Boolean).join(' ');
  return { tipo: String(m.type || ''), nome, mime, pdf: /pdf/i.test(mime + ' ' + nome + ' ' + (m.type || '')), imagem: /image|jpe?g|png/i.test(mime + ' ' + nome + ' ' + (m.type || '')) };
}

const curta = s => String(s || '').replace(/\s+/g, ' ').trim();

// ---------- linha de comando ----------
async function principal() {
  const [cmd, ...resto] = process.argv.slice(2);
  const { pos } = argumentos(resto);
  if (!cmd || cmd === 'ajuda') { console.log((await import('node:fs')).readFileSync(new URL(import.meta.url), 'utf8').split('\n').filter(l => l.startsWith('//')).join('\n')); return; }
  const cf = await abrirChatfast();
  if (cmd === 'status') { await cf.pedir('GET', '/core/v1/agent/me/preference'); console.log(JSON.stringify({ logado: true })); return; }
  if (cmd === 'contato' || cmd === 'telefone') {
    const l = cmd === 'contato' ? await cf.contatosPorNome(pos.join(' ')) : await cf.contatosPorTelefone(pos[0]);
    for (const x of l) console.log(x.id, '|', x.nome, '|', x.telefoneFmt || x.telefone, '|', x.nomeWhatsapp, x.etiquetas.length ? '| ' + x.etiquetas.join(', ') : '');
    console.log(l.length, 'contato(s)');
    return;
  }
  if (cmd === 'mensagens') {
    for (const m of await cf.mensagens(pos[0])) {
      const a = anexoDe(m);
      console.log(new Date(m.createdAt).toLocaleString('pt-BR', { timeZone: 'America/Sao_Paulo' }).replace(',', '').slice(0, 16), m.direction === 'TO_HUB' ? 'EQUIPE  ' : 'PACIENTE', m.type, a ? `[ANEXO ${a.nome || a.mime || a.tipo}]` : '', '|', curta(m.text).slice(0, 140));
    }
    return;
  }
  throw new Error('comando desconhecido: ' + cmd + ' (node chatfast.mjs ajuda)');
}

if (ehPrincipal(import.meta.url)) principal().catch(e => { console.error('ERRO:', e.message); process.exitCode = 1; setTimeout(() => process.exit(1), 3000).unref(); });
