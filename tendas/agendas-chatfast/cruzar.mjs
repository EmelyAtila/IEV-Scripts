// Cruza as respostas do ChatFast com as linhas da plataforma. node cruzar.mjs -> cruzamento.json + resumo
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { PLANILHAS } from '../../caminhos.mjs';
// dados (respostas de pacientes) ficam fora do otools: <planilhas>\tendas\agendas-chatfast (ou AGENDAS_DADOS)
const DIR = process.env.AGENDAS_DADOS || path.join(PLANILHAS, 'tendas', 'agendas-chatfast');
const R = fs.readFileSync(path.join(DIR, 'respostas.jsonl'), 'utf8').trim().split('\n').map(JSON.parse);
const P = JSON.parse(fs.readFileSync(path.join(DIR, 'plataforma.json'), 'utf8'));

const sem = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[^A-Z ]/g, ' ').replace(/\s+/g, ' ').trim();
const dig = s => String(s || '').replace(/\D/g, '');
const telChave = s => { let d = dig(s); if (d.startsWith('55') && d.length >= 12) d = d.slice(2); if (d.length === 10 && /^[6-9]/.test(d.slice(2))) d = d.slice(0, 2) + '9' + d.slice(2); return d; };
const campo = (txt, rot) => { const m = (txt || '').match(new RegExp(rot + '[^:]*:\\s*\\*?([^*\\n]+)', 'i')); return m ? m[1].trim() : ''; };
const ESP = s => {
  const x = sem(s);
  if (/LABORAT/.test(x)) return 'LABORATORIO';
  if (/RESSON/.test(x)) return 'RESSONANCIA';
  if (/TOMOGR/.test(x)) return 'TOMOGRAFIA';
  if (/OTORRINO/.test(x)) return 'OTORRINO';
  if (/DENSITO|DESINTO/.test(x)) return 'DENSITOMETRIA';
  if (/MAMOGR/.test(x)) return 'MAMOGRAFIA';
  if (/ESPIRO/.test(x)) return 'ESPIROMETRIA';
  if (/ULTRAS|USG/.test(x)) return 'ULTRASSOM';
  if (/CLINIC/.test(x)) return 'CLINICA MEDICA';
  return x.split(' ')[0];
};
const porTel = new Map();
for (const p of P) { const k = telChave(p.tel); if (!porTel.has(k)) porTel.set(k, []); porTel.get(k).push(p); }
const simNome = (a, b) => { a = sem(a); b = sem(b); if (!a || !b) return 0; if (a === b) return 3; const pa = a.split(' '), pb = b.split(' ');
  if (pa[0] === pb[0] && pa.at(-1) === pb.at(-1)) return 2; if (pa[0] === pb[0]) return 1; return 0; };

const saida = [];
const cont = {};
for (const r of R) {
  const nome = campo(r.enviada, 'Paciente'), proc = campo(r.enviada, 'Procedimento'), data = campo(r.enviada, 'Data');
  const tel = telChave(r.telefone);
  let cand = porTel.get(tel) || [];
  let modo = 'tel';
  if (!cand.length) { // tenta pelo nome em toda a base
    cand = P.filter(p => sem(p.nome) === sem(nome)); modo = 'nome';
  }
  // pontua
  const pont = cand.map(p => ({ p, s: simNome(p.nome, nome) * 10 + (ESP(p.esp).slice(0, 6) === ESP(proc).slice(0, 6) ? 5 : 0) + (data && data.includes(p.dia) ? 2 : 0) }));
  pont.sort((a, b) => b.s - a.s);
  let esc = null, como = '';
  if (pont.length && pont[0].s >= 15) {
    const top = pont.filter(x => x.s === pont[0].s);
    esc = top.map(x => x.p); como = top.length > 1 ? 'MULTI' : 'OK';
  } else if (pont.length && pont[0].s >= 10) { esc = [pont[0].p]; como = 'NOME_SEM_ESP'; }
  else como = cand.length ? 'TEL_SEM_NOME' : 'NAO_ACHOU';
  cont[modo + ':' + como] = (cont[modo + ':' + como] || 0) + 1;
  saida.push({ ...r, nome, proc, data, como, modo, alvo: esc, cands: cand.map(p => `${p.id} ${p.nome} ${p.esp} ${p.dia} ${p.sit}`) });
}
fs.writeFileSync(path.join(DIR, 'cruzamento.json'), JSON.stringify(saida, null, 1));
console.log(cont);
for (const x of saida.filter(x => !['OK'].includes(x.como)).slice(0, Number(process.argv[2] || 40)))
  console.log(`${x.como} | ${x.campanha} | ${x.telefone} | ${x.nome} | ${x.proc} | ${x.data} || ${x.cands.join(' ; ')}`);
