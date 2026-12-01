// Monta o plano de atualização da plataforma a partir do cruzamento. node plano.mjs -> plano.json + resumo
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { PLANILHAS } from '../../caminhos.mjs';
// dados (respostas de pacientes) ficam fora do otools: <planilhas>\tendas\agendas-chatfast (ou AGENDAS_DADOS)
const DIR = process.env.AGENDAS_DADOS || path.join(PLANILHAS, 'tendas', 'agendas-chatfast');
const X = JSON.parse(fs.readFileSync(path.join(DIR, 'cruzamento.json'), 'utf8'));

// Respostas em texto lidas uma a uma (prefixo do id do envio → decisão).
// S = confirmou por texto · R = revisar · C:<motivo> = cancelado
const CAT = {
  NP: 'não pode comparecer', NE: 'não é o paciente / número errado', FA: 'paciente falecido', JR: 'já realizou / já foi atendido',
  SP: 'sem pedido médico', NN: 'não precisa mais', AU: 'resposta automática de outro WhatsApp (número não é do paciente)',
  MU: 'não mora mais em Águas Lindas', DT: 'não pode na data; pediu outra',
};
const M = {
  a2398aa6: 'C:AU', f295d39f: 'C:AU', '86dc027c': 'R', '6e553d1c': 'R', '4073f190': 'C:DT', eccbb621: 'C:NE', a15975d4: 'R',
  '6ef8c828': 'R', '68eb4164': 'C:NN', f4bb86e4: 'C:JR', '8a63a405': 'C:JR', d0e99980: 'R', '6a359f0b': 'C:NP', f8af23ab: 'R',
  '2e3ea6ec': 'C:AU', '9cea4430': 'C:AU', f27220f9: 'R', bb5084db: 'C:DT', '96c75fd2': 'C:AU', d4a05870: 'R', '5a0f5862': 'R',
  '8c794962': 'C:DT', '75b408d9': 'R', '484f47ef': 'C:NP', ac3bea43: 'C:JR', '1c9fc086': 'C:NP', b5728eb7: 'R', '1ffd5561': 'R',
  '26b80a71': 'C:AU', '92f58294': 'C:NE', '20bf72f9': 'R', '1ad1e0b7': 'R', '27e2efed': 'C:NP', ae6861cf: 'C:NP', '203cac5d': 'R',
  '8fa5fd3c': 'C:NP', '1bb4e520': 'R', e82ac1fc: 'R', '351a058d': 'R', '27310d2d': 'C:AU', '9bdd9a63': 'C:NP', '77a8068c': 'C:AU',
  '76dd45d1': 'C:AU', f5d17294: 'C:NP', ef443e99: 'C:NP', cf9976a2: 'C:NP', '5a0829f0': 'C:NP', '4351e3f1': 'C:JR', a692314f: 'C:JR',
  '65de4c08': 'C:SP', '095d2a32': 'C:FA', '9b86d478': 'C:NE', '912402ec': 'R', bd82d3a2: 'C:NP', '82df2d21': 'C:AU', bcb42a59: 'R',
  db1a4746: 'C:NE', '67109f2f': 'C:NE', d5e3ee12: 'C:NE', '5635c15c': 'C:NE', '5ef7faf0': 'R', cdeeea78: 'C:NP', ecf3b2f9: 'C:NE',
  dfc3b462: 'C:NE', '7801b583': 'C:NP', '46a71d37': 'R', ad343402: 'C:NP', bb111f47: 'R', d37de09f: 'R', '7e203617': 'R',
  '8ec15fe9': 'C:NP', aa93e879: 'R', b90d17e1: 'R', bcddfe8c: 'R', '2b149915': 'R', '5dcc416d': 'R', '466a139f': 'C:NN',
  '201195e8': 'R', a8d5003d: 'R', a818e5d0: 'R', dd2d5d8e: 'C:SP', '1bbdd1e1': 'C:JR', '196e4f77': 'R', '64c43280': 'R',
  '2f8c220c': 'R', '9b88bd2c': 'R', '1fd3ba35': 'C:SP', '779e3103': 'R', '7b9fbba3': 'C:NE', '48f4e774': 'C:JR', '06392558': 'R',
  '2e65991e': 'R', '23608984': 'R', '68132424': 'C:NP', '6cf33269': 'R', '836009df': 'C:AU', a4fd9125: 'C:NP', '8fa8572e': 'C:FA',
  '92ddc9b5': 'R', '217283e1': 'R', c8731ca2: 'R', '1dd96aaa': 'C:NP', ae278ccf: 'C:JR', '4f4ac271': 'S', b1ae3139: 'C:NE',
  '21c54e89': 'C:AU', '456e46b0': 'S', '198df4d5': 'C:AU', a1f18aa0: 'C:FA', a49b4b52: 'C:AU', '851f7b7a': 'C:NP', fc294192: 'R',
  '057a9eb6': 'C:AU', '677a6fe3': 'C:NP', df23db1b: 'C:MU', '464deb5b': 'C:JR', '6f410d6f': 'C:FA', '51bb620d': 'C:NE',
  '3f2d94ce': 'C:NP', '6426e358': 'C:FA', '7a00fc81': 'C:JR', '3e788773': 'R', f1ccfe80: 'C:NE', '7e9824ff': 'C:AU', c3fb1a94: 'C:FA',
  fd8cafcc: 'C:AU', '7c9864ad': 'S', b70616ba: 'C:FA', '73638dba': 'C:AU', a7cf819d: 'C:AU', c7ce17f6: 'C:NP', acd357b0: 'C:AU',
  '0c51717a': 'C:NP', fcaffd97: 'C:SP', afbd2856: 'C:NP', a2f21481: 'C:AU', '24e5467a': 'R', '402f2433': 'C:NN', f19fbe82: 'R',
  '3839d6db': 'C:NP', '7f3ed6c4': 'R', fdbc8316: 'C:AU', cfb09cb1: 'C:AU', '7b99412e': 'C:NP', bd6e4224: 'R', aee1ac6c: 'C:NN',
  '38791e54': 'C:AU', '9b3525dc': 'C:AU', '5a7d0d88': 'C:NP', '5819e0af': 'C:JR', '0f8e8a7f': 'C:SP', b043ca30: 'C:SP',
  '007b8dd6': 'C:NE', '595d66ac': 'R', b49deb77: 'R', c42a8165: 'R', '34331097': 'C:JR', fea77d29: 'R', '0d9b4b3d': 'C:FA',
  a058d6c4: 'C:NN', f7144993: 'C:JR', be668fda: 'R', '45e88be5': 'C:SP', b468df7d: 'C:NP', fb859a4b: 'C:JR', '326d9ec9': 'R',
  '6258d435': 'R', '12fa3bbb': 'C:AU', '5b5012cf': 'R', a4147429: 'C:NP', af9fc66f: 'C:NE', d085d8b6: 'C:NP', dc46bce7: 'C:JR',
  ae706196: 'S', '4259f1ff': 'C:JR', '593c7157': 'C:JR', dd16aa66: 'S', '61ac31e0': 'C:JR', '1a315064': 'C:NP', '88a5b1d7': 'C:NP',
  '97e8cac0': 'C:SP', '16e0903b': 'R', e732a346: 'C:NP', fec64b25: 'C:SP', '3d9ba3a2': 'R', '4ad2f0f8': 'C:NP', a862c35d: 'C:SP',
  e12daee4: 'C:NP', f0e27776: 'C:FA', f19d1efb: 'C:NP', db1ae8ae: 'S', '01c1360e': 'C:NE', '9ee8d7dd': 'C:DT', '43c3a292': 'C:SP',
  '66211ade': 'C:FA', '6e62c84f': 'C:MU', b0ec37be: 'C:NN', '1587e080': 'S', '14a242b5': 'C:NN', b183f7be: 'C:SP', e89d42ae: 'C:NP',
  '41ee2068': 'R', e3c76132: 'C:DT', '120a5bf3': 'C:NP', '55094bec': 'R', '208b2a0c': 'C:NP', b9ce45d4: 'C:NP', '7aed36c6': 'C:NE',
  '20f97b95': 'S', '590d90f3': 'R', a5bf65df: 'S', '4d57ed80': 'C:NP', b9ca279e: 'R', '470ff3fc': 'C:DT', e97c0803: 'R', fd1cc200: 'R',
  a8ee7cf8: 'R', '85ec2355': 'S', '0a88476e': 'R', '7ec20553': 'C:NE',
};

// Apertaram "Confirmar" mas escreveram que não vão (ou o caso é outro) → decisão pelo texto (id da linha na plataforma)
const OV = {
  23516: 'C:NP', 23390: 'C:NP', 20396: 'C:NP', 20909: 'C:NP', 20598: 'C:NP', 20709: 'C:JR', 21201: 'C:JR', 21060: 'C:MU',
  21676: 'C:FA', 21624: 'C:JR', 22568: 'C:SP', 21137: 'C:JR', 21742: 'C:NP', 21715: 'C:NP', 22530: 'C:NP', 22546: 'C:NP',
  22674: 'C:NP', 22663: 'C:NP',
  21016: 'R', 21756: 'R', 22880: 'R', 20630: 'R',
};

const hBR = iso => { const d = new Date(new Date(iso).getTime() - 3 * 3600e3); const p = n => String(n).padStart(2, '0');
  return `${p(d.getUTCDate())}/${p(d.getUTCMonth() + 1)} ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}`; };
const curto = (rs) => rs.map(r => r.tipo === 'AUDIO' ? '[áudio]' : r.tipo === 'IMAGE' ? '[imagem]' : r.tipo === 'STICKER' ? '[figurinha]' : (r.texto || '').replace(/\s+/g, ' ').trim())
  .filter(Boolean).join(' / ').slice(0, 220);

const PESO = { confirmado: 3, cancelado: 2, retornar: 1 };
const porLinha = new Map();
const semDecisao = [];
for (const x of X) {
  if (!x.alvo) continue;
  const dep = x.respostas.filter(r => !x.enviadaEm || r.ts >= x.enviadaEm).sort((a, b) => a.ts.localeCompare(b.ts));
  const bot = dep.find(r => /^confirmar$/i.test((r.texto || '').trim()));
  let status, motivo, base;
  const ov = (x.alvo || []).map(p => OV[p.id]).find(Boolean);
  if (bot && ov) {
    const quando = hBR(bot.ts), txt = curto(dep);
    if (ov === 'R') { status = 'retornar'; base = 'botão+texto'; motivo = `Apertou "Confirmar" no ChatFast (${quando}) mas escreveu: "${txt}"`; }
    else { status = 'cancelado'; base = ov.slice(2); motivo = `${CAT[ov.slice(2)]} — apertou "Confirmar" no ChatFast (${quando}) mas escreveu: "${txt}"`; }
  } else if (bot) {
    status = 'confirmado'; base = 'botão';
    motivo = `Confirmou na campanha do ChatFast (${x.campanha}): botão "Confirmar" em ${hBR(bot.ts)}`;
    const resto = dep.filter(r => r !== bot);
    if (resto.length) motivo += ` · também escreveu: "${curto(resto).slice(0, 120)}"`;
  } else {
    const d = M[x.subId.slice(0, 8)];
    if (!d) { semDecisao.push(x); continue; }
    const quando = dep.length ? hBR(dep[0].ts) : '';
    if (d === 'S') { status = 'confirmado'; base = 'texto'; motivo = `Confirmou por mensagem no ChatFast (${quando}): "${curto(dep)}"`; }
    else if (d === 'R') { status = 'retornar'; base = 'texto'; motivo = `Respondeu no ChatFast (${quando}) sem confirmar: "${curto(dep)}"`; }
    else { status = 'cancelado'; base = d.slice(2); motivo = `${CAT[d.slice(2)]} — respondeu no ChatFast (${quando}): "${curto(dep)}"`; }
  }
  for (const p of x.alvo) {
    const atual = porLinha.get(p.id);
    if (!atual || PESO[status] > PESO[atual.status]) porLinha.set(p.id, { id: p.id, nome: p.nome, tel: p.tel, esp: p.esp, dia: p.dia, sitAtual: p.sit, status, base, motivo, campanha: x.campanha });
  }
}
const linhas = [...porLinha.values()];
const aplicar = linhas.filter(l => l.sitAtual === 'nao_alcancado');
const conflitos = linhas.filter(l => l.sitAtual !== 'nao_alcancado' && l.sitAtual !== l.status);
const iguais = linhas.filter(l => l.sitAtual === l.status);
fs.writeFileSync(path.join(DIR, 'plano.json'), JSON.stringify({ aplicar, conflitos, iguais }, null, 1));
const cont = {}; aplicar.forEach(l => { const k = l.status + (l.status === 'cancelado' ? ':' + l.base : ':' + l.base); cont[k] = (cont[k] || 0) + 1; });
console.log('linhas da plataforma com resposta:', linhas.length, '| já estavam iguais:', iguais.length, '| a gravar:', aplicar.length, '| conflitos (não mexer):', conflitos.length, '| sem decisão:', semDecisao.length);
console.log(cont);
for (const c of conflitos) console.log(`CONFLITO ${c.id} ${c.nome} ${c.esp} | plataforma: ${c.sitAtual} | ChatFast: ${c.status} | ${c.motivo.slice(0, 150)}`);
for (const s of semDecisao) console.log('SEM DECISÃO', s.subId, s.nome, s.alvo.map(p => p.sit).join('/'));
