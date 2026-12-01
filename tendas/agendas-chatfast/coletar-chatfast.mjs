// Coleta (só leitura) as respostas das campanhas da 3ª edição do Saúde nos Bairros no ChatFast.
// node coletar-chatfast.mjs  -> submissoes.jsonl (todas) + respostas.jsonl (quem interagiu: mensagem enviada + respostas)
import fs from 'node:fs';
import path from 'node:path';
import { conectar, espera } from '../../acesso-google/cdp.mjs';

import { fileURLToPath } from 'node:url';
import { PLANILHAS } from '../../caminhos.mjs';
// dados (respostas de pacientes) ficam fora do otools: <planilhas>\tendas\agendas-chatfast (ou AGENDAS_DADOS)
const DIR = process.env.AGENDAS_DADOS || path.join(PLANILHAS, 'tendas', 'agendas-chatfast');
fs.mkdirSync(DIR, { recursive: true });
const CAMPANHAS = {
  '6c2b1c63-c035-433c-89a8-325a398faa89': 'Especialidades',
  '0b5fc48a-db4a-49ed-8bef-e60d60f884b3': 'Ressonância',
  '9260a6db-e685-443d-a1de-c106cd02327f': 'Laboratório',
  '39cb8904-de7f-4641-92cf-ab3e8455e125': 'Laboratório Parcial 2',
  '0f2ff415-53dd-458c-a0a9-4e1bf62823a3': 'Endocrinologia Reagendamento',
  'd9567442-0430-41ac-9c29-a2b79e0ae52f': 'TC Densito Mamografia Espiro',
  '43f71409-b3c6-4d0b-9aea-18f4076de531': 'Extras 12/11 (a)',
  '1f79c1ba-4567-434d-9c87-8c3c3d8d724d': 'Extras 12/11 (b)',
  '08f3f819-7e53-4abf-ab3b-f16618a606e9': 'RM e Densito C. Clínico Samambaia 14/11',
};
const SUB = path.join(DIR, 'submissoes.jsonl');
const RESP = path.join(DIR, 'respostas.jsonl');

let c = await conectar('chatfast');
const api = (caminhos) => c.avaliar(async (caminhos) => {
  if (!window.__cfAuth) throw new Error('sem token');
  return Promise.all(caminhos.map(async p => {
    let st = 0;
    for (let t = 0; t < 6; t++) {
      const r = await fetch('https://api.app.chatfast.chat' + p, { headers: { authorization: window.__cfAuth, accept: 'application/json' } });
      if (r.ok) return r.json();
      st = r.status;
      if (r.status === 401) throw new Error('401 token expirou');
      await new Promise(s => setTimeout(s, 3000 * (t + 1)));
    }
    return { erro: true, status: st };
  }));
}, caminhos);

// 1) submissões de cada campanha
let subs = [];
if (fs.existsSync(SUB)) subs = fs.readFileSync(SUB, 'utf8').trim().split('\n').filter(Boolean).map(JSON.parse);
const feitas = new Set(subs.map(s => s.campaignId));
for (const [id, nome] of Object.entries(CAMPANHAS)) {
  if (feitas.has(id)) continue;
  let pag = 1, lista = [];
  for (;;) {
    const [j] = await api([`/chat/v1/campaign/${id}/submission?page=${pag}&pageSize=200&orderBy=contactchannelkey`]);
    lista.push(...j.items);
    if (j.isLastPage || !j.items.length) break;
    pag++;
  }
  for (const s of lista) s.campanha = nome;
  fs.appendFileSync(SUB, lista.map(s => JSON.stringify(s)).join('\n') + '\n');
  subs.push(...lista);
  console.log(nome, lista.length, 'envios;', lista.filter(s => s.startedContactInteraction).length, 'interagiram');
}

// 2) conversas de quem interagiu
// linhas com erro são descartadas e lidas de novo
const linhasOk = fs.existsSync(RESP) ? fs.readFileSync(RESP, 'utf8').trim().split('\n').filter(Boolean).map(JSON.parse).filter(x => !x.erro) : [];
fs.writeFileSync(RESP, linhasOk.map(x => JSON.stringify(x)).join('\n') + (linhasOk.length ? '\n' : ''));
const ja = new Set(linhasOk.map(x => x.subId));
const pend = subs.filter(s => s.startedContactInteraction && s.sessionId && !ja.has(s.id));
console.log('conversas a ler:', pend.length);
const LOTE = 3;
for (let i = 0; i < pend.length; i += LOTE) {
  const lote = pend.slice(i, i + LOTE);
  const pags = await api(lote.map(s => `/chat/v1/message?sessionId=${s.sessionId}&pageSize=100`));
  const saida = [];
  for (let k = 0; k < lote.length; k++) {
    const s = lote[k], j = pags[k];
    const msgs = (j.items || []);
    const env = msgs.find(m => m.id === s.campaignMessageId);
    const respostas = msgs.filter(m => m.direction === 'FROM_HUB').map(m => ({ ts: m.timestamp, texto: m.text, ref: m.refId === s.campaignMessageId, tipo: m.type, inter: m.details?.interactive || null }));
    saida.push({ subId: s.id, campanha: s.campanha, telefone: s.contactChannelKey, sessao: s.sessionId, msgId: s.campaignMessageId,
      enviada: env ? env.text : null, enviadaEm: env?.timestamp || null, ultimaPagina: j.isLastPage !== false, erro: !!j.erro, respostas });
  }
  fs.appendFileSync(RESP, saida.map(x => JSON.stringify(x)).join('\n') + '\n');
  if ((i / LOTE) % 20 === 0) console.log(new Date().toLocaleTimeString('pt-BR'), i + lote.length, '/', pend.length);
  if (saida.some(x => x.erro)) console.log('erro', pags.filter(p => p.erro).map(p => p.status).join(','));
  await espera(400);
}
console.log('fim');
c.fechar();
