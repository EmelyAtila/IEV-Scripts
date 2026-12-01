import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { PLANILHAS } from '../../caminhos.mjs';
// dados (respostas de pacientes) ficam fora do otools: <planilhas>\tendas\agendas-chatfast (ou AGENDAS_DADOS)
const DIR = process.env.AGENDAS_DADOS || path.join(PLANILHAS, 'tendas', 'agendas-chatfast');
const X = JSON.parse(fs.readFileSync(path.join(DIR, 'cruzamento.json'), 'utf8'));
let n = 0;
for (const x of X) {
  const dep = x.respostas.filter(r => !x.enviadaEm || r.ts >= x.enviadaEm).sort((a, b) => a.ts.localeCompare(b.ts));
  const botao = dep.some(r => r.ref && /^confirmar$/i.test((r.texto || '').trim()));
  if (botao) continue;
  n++;
  const sit = (x.alvo || []).map(p => p.sit).join('/');
  console.log(`#${n} ${x.subId.slice(0, 8)} [${sit}] ${x.nome} | ${x.proc} | ` + dep.map(r => (r.tipo !== 'TEXT' ? r.tipo : '') + (r.ref ? '↩' : '') + (r.texto || '').replace(/\s+/g, ' ').slice(0, 160)).join(' ‖ '));
}
