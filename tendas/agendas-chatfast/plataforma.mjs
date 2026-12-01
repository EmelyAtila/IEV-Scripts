// Lê (só leitura) todas as linhas de /admin/agendamentos da edição em andamento, com o id de cada agendamento.
// node plataforma.mjs -> plataforma.json   (ABA=<id da aba> para usar uma aba específica)
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { conectar } from '../../acesso-google/cdp.mjs';
import { PLANILHAS } from '../../caminhos.mjs';
// dados (respostas de pacientes) ficam fora do otools: <planilhas>\tendas\agendas-chatfast (ou AGENDAS_DADOS)
const DIR = process.env.AGENDAS_DADOS || path.join(PLANILHAS, 'tendas', 'agendas-chatfast');
fs.mkdirSync(DIR, { recursive: true });
const c = await conectar(process.env.ABA || 'agendas-xjcv');
const todas = [];
let paginas = 0;
for (let p = 1; p < 100; p++) {
  const r = await c.avaliar(async (p) => {
    const resp = await fetch('/admin/agendamentos?q=&status=&esp=&dia=&edicao=5&p=' + p);
    const d = new DOMParser().parseFromString(await resp.text(), 'text/html');
    const linhas = [...d.querySelectorAll('table tbody tr')].map(tr => {
      const f = tr.querySelector('form[action*="/status"]');
      if (!f) return null;
      const td = tr.querySelectorAll('td');
      const txt = e => (e?.textContent || '').trim().replace(/\s+/g, ' ');
      return {
        id: Number(f.getAttribute('action').match(/\/agendamento\/(\d+)\//)[1]),
        nome: txt(td[0].querySelector('strong')),
        tel: (tr.querySelector('a[href^="tel:"]')?.getAttribute('href') || '').replace('tel:', ''),
        esp: txt(td[2]),
        dia: txt(td[3].querySelector('strong')), hora: txt(td[3].querySelector('.secundario')),
        resp: txt(td[4]),
        sit: f.querySelector('input[name=status]').value,
        sitTxt: txt(td[5]),
      };
    }).filter(Boolean);
    const prox = !![...d.querySelectorAll('a[href]')].find(a => /p=\d+/.test(a.getAttribute('href')) && /xima/.test(a.textContent));
    return { linhas, prox };
  }, p);
  todas.push(...r.linhas);
  paginas = p;
  if (!r.prox) break;
}
const cont = {}; todas.forEach(x => cont[x.sit] = (cont[x.sit] || 0) + 1);
console.log('paginas', paginas, 'linhas', todas.length, 'ids', new Set(todas.map(x => x.id)).size, JSON.stringify(cont));
if (todas.length < 4500) { console.log('LEITURA INCOMPLETA - plataforma.json NÃO foi regravado'); process.exit(1); }
fs.writeFileSync(path.join(DIR, 'plataforma.json'), JSON.stringify(todas, null, 1));
c.fechar();
