// lÃª [{id_paciente, atendimentos}] e grava {id_atendimento: {texto, inicio, ...}} â€” retoma do que jÃ¡ existe
import fs from 'node:fs';
import { abrirKlingo, anotacoes } from './klingo.mjs';
const [entrada, saida] = process.argv.slice(2);
const itens = JSON.parse(fs.readFileSync(entrada, 'utf8'));
const feito = fs.existsSync(saida) ? JSON.parse(fs.readFileSync(saida, 'utf8')) : {};
const faltam = itens.filter(it => it.atendimentos.some(a => !feito[a]));
console.log('pacientes:', itens.length, '| faltam:', faltam.length);
const c = await abrirKlingo();
try {
  for (let k = 0; k < faltam.length; k += 60) {
    Object.assign(feito, await anotacoes(c, faltam.slice(k, k + 60), 4));
    fs.writeFileSync(saida, JSON.stringify(feito));
    console.log(Math.min(k + 60, faltam.length), '/', faltam.length);
  }
} finally { c.fechar(); }
