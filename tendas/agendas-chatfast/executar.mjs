// Grava a situação na plataforma Agendas (ESCREVE). node executar.mjs [--limite N] [--id 123]
// Só mexe em linha que continua "nao_alcancado" na releitura (plataforma.json fresco) e registra tudo em executado.jsonl.
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { conectar, espera } from '../../acesso-google/cdp.mjs';
import { PLANILHAS } from '../../caminhos.mjs';
// dados (respostas de pacientes) ficam fora do otools: <planilhas>\tendas\agendas-chatfast (ou AGENDAS_DADOS)
const DIR = process.env.AGENDAS_DADOS || path.join(PLANILHAS, 'tendas', 'agendas-chatfast');
const args = process.argv.slice(2);
const limite = args.includes('--limite') ? Number(args[args.indexOf('--limite') + 1]) : Infinity;
const soId = args.includes('--id') ? Number(args[args.indexOf('--id') + 1]) : null;
const { aplicar } = JSON.parse(fs.readFileSync(path.join(DIR, 'plano.json'), 'utf8'));
const fresco = new Map(JSON.parse(fs.readFileSync(path.join(DIR, 'plataforma.json'), 'utf8')).map(p => [p.id, p]));
const LOG = path.join(DIR, 'executado.jsonl');
const feitos = new Set(fs.existsSync(LOG) ? fs.readFileSync(LOG, 'utf8').trim().split('\n').filter(Boolean).map(JSON.parse).filter(x => x.ok).map(x => x.id) : []);

let fila = aplicar.filter(a => !feitos.has(a.id) && (!soId || a.id === soId));
const mudou = fila.filter(a => fresco.get(a.id)?.sit !== 'nao_alcancado');
if (mudou.length) console.log('pulados (mudaram na plataforma desde o plano):', mudou.map(a => `${a.id} ${a.nome} → ${fresco.get(a.id)?.sit}`).join('; '));
fila = fila.filter(a => fresco.get(a.id)?.sit === 'nao_alcancado').slice(0, limite);
console.log('a gravar:', fila.length);

const aba = args.includes('--aba') ? args[args.indexOf('--aba') + 1] : 'agendas-xjcv';
let c = await conectar(aba);
let ok = 0, erro = 0;
for (const a of fila) {
  let r;
  for (let t = 0; ; t++) {
    try { r = await gravar(a); break; } catch (e) {
      if (t >= 4) throw e;
      console.log('aba ocupada/recarregou, tentando de novo:', e.message.slice(0, 80));
      try { c.fechar(); } catch {}
      await espera(4000); c = await conectar(aba);
    }
  }
  const sucesso = r.http === 200 && r.redirecionou && !/erro|não foi|recus/i.test(r.aviso);
  fs.appendFileSync(LOG, JSON.stringify({ id: a.id, nome: a.nome, status: a.status, ok: sucesso, ...r, em: new Date().toISOString() }) + '\n');
  sucesso ? ok++ : erro++;
  if (!sucesso) console.log('FALHOU', a.id, a.nome, JSON.stringify(r));
  if ((ok + erro) % 50 === 0) console.log(new Date().toLocaleTimeString('pt-BR'), ok + erro, '/', fila.length, '· ok', ok, '· erro', erro);
  await espera(250);
}
console.log('fim · ok', ok, '· erro', erro);
c.fechar();

async function gravar(a) {
  return c.avaliar(async (id, status, observacao) => {
    const corpo = new URLSearchParams({ volta: 'admin', observacao, status });
    const resp = await fetch(`/agendamento/${id}/status`, { method: 'POST', body: corpo, headers: { 'content-type': 'application/x-www-form-urlencoded' } });
    const t = await resp.text();
    const d = new DOMParser().parseFromString(t, 'text/html');
    const aviso = [...d.querySelectorAll('.flash, .aviso, .alerta, [role=alert], .toast, .mensagem')].map(e => e.textContent.trim().replace(/\s+/g, ' ')).join(' | ').slice(0, 300);
    return { http: resp.status, url: resp.url, redirecionou: resp.redirected, aviso };
  }, a.id, a.status, a.motivo);
}
