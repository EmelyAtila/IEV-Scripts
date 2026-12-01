// Resumo das 1.092 interações (classificação pela resposta no ChatFast, sem olhar a plataforma) + gerais por campanha.
// node resumo.mjs [--pendentes]  -> resumo.json (para o resumo.py)
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { PLANILHAS } from '../../caminhos.mjs';
// dados (respostas de pacientes) ficam fora do otools: <planilhas>\tendas\agendas-chatfast (ou AGENDAS_DADOS)
const DIR = process.env.AGENDAS_DADOS || path.join(PLANILHAS, 'tendas', 'agendas-chatfast');
const CODIGO = path.dirname(fileURLToPath(import.meta.url));
const X = JSON.parse(fs.readFileSync(path.join(DIR, 'cruzamento.json'), 'utf8'));
const SUB = fs.readFileSync(path.join(DIR, 'submissoes.jsonl'), 'utf8').trim().split('\n').map(JSON.parse);
const CAMP = JSON.parse(fs.readFileSync(path.join(DIR, 'resumos-campanhas.json'), 'utf8').replace(/^﻿/, ''));
const src = fs.readFileSync(path.join(CODIGO, 'plano.mjs'), 'utf8');
const M = eval('(' + src.match(/const M = (\{[\s\S]*?\n\});/)[1] + ')');
const OV = eval('(' + src.match(/const OV = (\{[\s\S]*?\n\});/)[1] + ')');
const plano = JSON.parse(fs.readFileSync(path.join(DIR, 'plano.json'), 'utf8'));
const revisados = new Set(plano.aplicar.map(a => a.id));

// respostas em texto de linhas que a equipe já tinha tratado (não entraram no plano)
Object.assign(M, {
  '8a57f2b6': 'C:NP', '870b2d10': 'C:NE', cb3673cf: 'S', e69d2777: 'C:NP', '7c9b7af5': 'C:JR', '482bd3dd': 'C:MU', '76b83ec9': 'C:NE',
  '2ec427b2': 'C:NE', c37986cd: 'C:NP', bbb2c33d: 'C:SP', '9c91d5fb': 'C:NE', '873663ef': 'C:NP', '1b441d46': 'C:FA', '2c8fecce': 'C:NP',
  '72b9460b': 'C:JR', f658252f: 'C:NP', a298d0bf: 'C:NP', '255afc2a': 'C:NP', bd84c4f9: 'S', '2c498656': 'C:FA', '0f1f4f0e': 'R',
  '6234dea5': 'R', '87b4680a': 'R', '9834ce64': 'C:FA', '3e082443': 'R', c319b4c1: 'C:JR', b9844f0b: 'C:NN', fa2ddcf7: 'R',
  '34adee99': 'C:NE', bd40787d: 'C:NP', dddbba46: 'C:JR', d8ec19c9: 'S', '981bf18b': 'C:NP', feae6a82: 'C:MU', '67fb8ce0': 'C:NP',
  '98745c9a': 'C:NP', ad5bbeaa: 'C:NN', '8aff3968': 'C:FA', '764ba5f7': 'C:NN', '247e7cce': 'C:NN', '1a404879': 'C:NP',
  bcff1f04: 'C:NN', '9ea1917a': 'C:AU', '26c0cd87': 'R', '2de11631': 'C:MU', '77f199bc': 'R',
});
// apertaram Confirmar e escreveram outra coisa, em linhas que a equipe já tinha tratado
Object.assign(OV, { 19529: 'C:NP', 19912: 'C:NP', 19277: 'C:FA', 20067: 'C:NP', 19785: 'C:NP' });
const OVX = JSON.parse(fs.existsSync(path.join(DIR, 'ov-extra.json')) ? fs.readFileSync(path.join(DIR, 'ov-extra.json'), 'utf8') : '{}');
Object.assign(OV, OVX);

const ROT = {
  CB: 'Confirmou (botão "Confirmar")', S: 'Confirmou por mensagem', NP: 'Não pode comparecer', DT: 'Não pode na data / pediu outra',
  NE: 'Não é o paciente / número errado', AU: 'Resposta automática (WhatsApp de empresa/outra pessoa)', FA: 'Paciente falecido',
  JR: 'Já realizou / já foi atendido', SP: 'Sem pedido médico', NN: 'Não precisa / não quer mais', MU: 'Mudou de cidade',
  R: 'Respondeu sem confirmar (dúvida, áudio, "oi", "ok"...)',
};
const GRUPO = { CB: 'CONFIRMOU', S: 'CONFIRMOU', R: 'SEM DEFINIÇÃO' };
const ESP = p => {
  const x = String(p || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase();
  if (/LABORAT/.test(x)) return 'LABORATÓRIO'; if (/RESSON/.test(x)) return 'RESSONÂNCIA'; if (/TOMOGR/.test(x)) return 'TOMOGRAFIA';
  if (/OTORRINO/.test(x)) return 'OTORRINO'; if (/DENSITO/.test(x)) return 'DENSITOMETRIA'; if (/MAMOGR/.test(x)) return 'MAMOGRAFIA';
  if (/ESPIRO/.test(x)) return 'ESPIROMETRIA'; if (/ULTRAS/.test(x)) return 'ULTRASSOM'; if (/GINECO/.test(x)) return 'GINECOLOGIA';
  if (/CARDIO/.test(x)) return 'CARDIOLOGIA'; if (/ENDOCR/.test(x)) return 'ENDOCRINOLOGIA'; if (/DERMATO/.test(x)) return 'DERMATOLOGIA';
  if (/ORTOP/.test(x)) return 'ORTOPEDIA'; if (/PEDIAT/.test(x)) return 'PEDIATRIA'; if (/REUMATO/.test(x)) return 'REUMATOLOGIA';
  if (/CLINIC/.test(x)) return 'CLÍNICA MÉDICA'; return x || '(sem procedimento)';
};
const hBR = iso => { const d = new Date(new Date(iso).getTime() - 3 * 3600e3); const p = n => String(n).padStart(2, '0');
  return `${p(d.getUTCDate())}/${p(d.getUTCMonth() + 1)} ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}`; };
const curto = rs => rs.map(r => r.tipo === 'AUDIO' ? '[áudio]' : r.tipo === 'IMAGE' ? '[imagem]' : r.tipo === 'STICKER' ? '[figurinha]' : (r.texto || '').replace(/\s+/g, ' ').trim()).filter(Boolean).join(' / ').slice(0, 300);

const inter = [];
const pend = [];
for (const x of X) {
  const dep = x.respostas.filter(r => !x.enviadaEm || r.ts >= x.enviadaEm).sort((a, b) => a.ts.localeCompare(b.ts));
  const bot = dep.find(r => /^confirmar$/i.test((r.texto || '').trim()));
  const ids = (x.alvo || []).map(p => p.id);
  const ov = ids.map(i => OV[i]).find(Boolean);
  let cod;
  if (bot && ov) cod = ov;
  else if (bot) {
    cod = 'CB';
    const resto = dep.filter(r => r !== bot && !/^confirmar$/i.test((r.texto || '').trim()));
    if (resto.length && !ids.some(i => revisados.has(i))) pend.push(`${ids.join('/')} | ${x.nome} | ${curto(resto).slice(0, 160)}`);
  } else cod = M[x.subId.slice(0, 8)] || '?';
  cod = cod.replace(/^C:/, '');
  inter.push({
    campanha: x.campanha, nome: x.nome, telefone: x.telefone.replace('+55|', ''), procedimento: x.proc, especialidade: ESP(x.proc), data: x.data,
    cod, resultado: ROT[cod] || cod, grupo: GRUPO[cod] || 'NÃO VAI', quando: dep.length ? hBR(dep[0].ts) : '', resposta: curto(dep),
    linhaPlataforma: ids.join('/'),
  });
}
if (process.argv.includes('--pendentes')) { console.log(pend.length + ' com Confirmar + texto ainda não revisados:'); pend.forEach(p => console.log(p)); process.exit(0); }

// gerais por campanha: números oficiais do ChatFast + contagem pelas submissões
const NOMES = { '6c2b1c63': 'Especialidades', '0b5fc48a': 'Ressonância', '9260a6db': 'Laboratório', '39cb8904': 'Laboratório Parcial 2',
  '0f2ff415': 'Endocrinologia Reagendamento', d9567442: 'TC / Densito / Mamografia / Espiro', '43f71409': 'Disparos Extras 12/11 (1º)',
  '1f79c1ba': 'Disparos Extras 12/11 (2º)', '08f3f819': 'RM e Densito – C. Clínico Samambaia 14/11' };
const gerais = CAMP.map(c => {
  const nome = NOMES[c.campaignId.slice(0, 8)];
  const subs = SUB.filter(s => s.campaignId === c.campaignId);
  const it = inter.filter(i => i.campanha === subs[0]?.campanha);
  return { campanha: nome, disparo: hBR(c.quando), destinatarios: c.publicCount, enviadas: c.sentMessageCount, semWhatsapp: c.invalidWhatsAppNumberCount,
    falhas: c.failedMessageCount + c.canceledMessageCount, entregues: c.deliveredMessageCount, lidas: c.readMessageCount, interagiram: c.startedInteractionCount,
    confirmaram: it.filter(i => i.grupo === 'CONFIRMOU').length, naoVao: it.filter(i => i.grupo === 'NÃO VAI').length, semDef: it.filter(i => i.grupo === 'SEM DEFINIÇÃO').length,
    telefonesUnicos: new Set(subs.map(s => s.contactChannelKey)).size };
});
const tels = new Set(SUB.map(s => s.contactChannelKey));
const telsInter = new Set(SUB.filter(s => s.startedContactInteraction).map(s => s.contactChannelKey));
fs.writeFileSync(path.join(DIR, 'resumo.json'), JSON.stringify({ inter, gerais, ROT, unicos: { envios: SUB.length, telefones: tels.size, telefonesInteragiram: telsInter.size } }, null, 1));
const cont = {}; inter.forEach(i => cont[i.resultado] = (cont[i.resultado] || 0) + 1);
console.log('interações', inter.length, cont);
console.log('grupos', JSON.stringify(inter.reduce((a, i) => (a[i.grupo] = (a[i.grupo] || 0) + 1, a), {})));
console.log('telefones únicos', tels.size, 'que interagiram', telsInter.size, '| envios', SUB.length);
console.table(gerais);
