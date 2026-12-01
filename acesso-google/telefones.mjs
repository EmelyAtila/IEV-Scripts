// telefones.mjs — telefones de uma lista de pacientes: Klingo (principal) + SISREG (secundário).
// Só leitura nos sistemas. Lê CPFs (e nomes) de xlsx/csv/txt/json, consulta os dois, junta e grava:
//   <saida>.xlsx  1 linha por paciente da entrada: TELEFONE (1º celular), OUTROS TELEFONES, KLINGO, SISREG, OBS
//   <saida>.txt   só os números, na ordem da entrada ("a / b / c"), pronto para colar na coluna TELEFONE
// Ordem: Klingo primeiro, depois SISREG; em cada um, celulares antes de fixos; sem repetir número.
// Celular antigo de 8 dígitos (sem o 9) ganha o 9 e fica anotado em OBS. Linha sem CPF: procura no Klingo
// pelo nome exato. Caches <saida>.klingo.jsonl e <saida>.sisreg.jsonl: rodar de novo continua de onde parou
// (o SISREG faz no máximo ~450 CPFs por hora).
//
//   node telefones.mjs <entrada> [--saida arquivo.xlsx] [--coluna CPF] [--nome-coluna PACIENTE] [--aba NOME]
//                      [--so-klingo | --so-sisreg | --sisreg-faltantes] [--esperar]
//   --sisreg-faltantes  no SISREG, só quem ficou sem telefone no Klingo (economiza o limite por hora)
//   --esperar           quando bater o limite/hora do SISREG, aguarda e continua sozinho
import fs from 'node:fs';
import path from 'node:path';
import { argumentos, ehPrincipal } from './cdp.mjs';
import { anexarJsonl, fmtCpf, gravarXlsx, lerJsonl, lerPacientes, telefone } from './tabela.mjs';
import * as K from './klingo.mjs';
import * as S from './sisreg.mjs';

const ordemSisreg = t => (/CELULAR/i.test(t.tipo) ? 0 : /CONTATO/i.test(t.tipo) ? 1 : 2);
const celularesPrimeiro = arr => [...arr].sort((a, b) => b.celular - a.celular);

async function principal() {
  const { pos, op } = argumentos(process.argv.slice(2));
  if (!pos[0] || !fs.existsSync(pos[0])) {
    console.log(fs.readFileSync(new URL(import.meta.url), 'utf8').split('\n').filter(l => l.startsWith('//')).join('\n'));
    return;
  }
  const { pacientes, colunaCpf, colunaNome } = lerPacientes(pos[0], { aba: op.aba, colunaCpf: op.coluna, colunaNome: op['nome-coluna'] });
  console.log(`${pacientes.length} pacientes em ${path.basename(pos[0])} (CPF: "${colunaCpf}"${colunaNome ? `, nome: "${colunaNome}"` : ''})`);
  const saida = path.resolve(op.saida || pos[0].replace(/\.[^.\\/]+$/, '') + '-telefones.xlsx');
  const base = saida.replace(/\.xlsx$/i, '');
  const cacheK = base + '.klingo.jsonl';
  const cacheS = base + '.sisreg.jsonl';
  const cpfs = [...new Set(pacientes.map(p => p.cpf).filter(Boolean))];
  const nomes = Object.fromEntries(pacientes.filter(p => p.cpf).map(p => [p.cpf, p.nome]));
  const avisos = [];

  // 1) Klingo (principal)
  let kl = Object.fromEntries(lerJsonl(cacheK).filter(x => x.cpf).map(x => [x.cpf, x]));
  const klNome = Object.fromEntries(lerJsonl(cacheK).filter(x => x.nome_busca).map(x => [x.nome_busca, x]));
  let klingoOk = !!op['so-sisreg'];
  if (!op['so-sisreg']) {
    try {
      const c = await K.abrirKlingo();
      try {
        kl = await K.buscarCpfs(c, cpfs, { saida: cacheK, nomes });
        const semCpf = [...new Set(pacientes.filter(p => !p.cpf && p.nome).map(p => p.nome))].filter(n => !klNome[n]);
        for (const nome of semCpf) {
          const achados = (await K.buscarNome(c, nome)).filter(p => p.exato);
          const linha = { nome_busca: nome, achados: achados.length, pacientes: achados.map(p => ({ id: p.id, nome: p.nome, cpf: p.cpf, tels: p.tels })) };
          anexarJsonl(cacheK, linha); klNome[nome] = linha;
        }
        klingoOk = true;
      } finally { c.fechar(); }
    } catch (e) { avisos.push('KLINGO NÃO CONSULTADO (ou incompleto): ' + e.message); }
  }

  // 2) SISREG (secundário)
  let sr = Object.fromEntries(lerJsonl(cacheS).filter(x => x.cpf).map(x => [x.cpf, x]));
  if (!op['so-klingo']) {
    const temTelK = cpf => (kl[cpf]?.pacientes || []).some(p => p.tels.length);
    const alvo = op['sisreg-faltantes'] ? cpfs.filter(x => !temTelK(x)) : cpfs;
    try {
      const c = await S.abrirSisreg();
      try {
        const r = await S.buscarCpfs(c, alvo, { saida: cacheS, esperar: !!op.esperar, nomes });
        sr = r.feitos;
        if (!r.completo) avisos.push('SISREG parcial (limite por hora): rode o mesmo comando depois para completar.');
      } finally { c.fechar(); }
    } catch (e) { avisos.push('SISREG NÃO CONSULTADO (ou incompleto): ' + e.message); }
  }

  // 3) juntar
  const linhas = []; const coluna = []; const st = { klingo: 0, sisreg: 0, sem: 0, nove: 0, semCelular: 0 };
  for (const p of pacientes) {
    const obs = [];
    const k = p.cpf ? kl[p.cpf] : klNome[p.nome];
    const s = p.cpf ? sr[p.cpf] : null;
    if (!p.cpf) obs.push(k ? (k.achados ? 'sem CPF: achado no Klingo pelo nome' : 'sem CPF e nome não achado no Klingo') : 'sem CPF');
    else if (k && !k.achados) obs.push('não encontrado no Klingo');
    else if (k && k.achados > 1) obs.push(`${k.achados} cadastros no Klingo com esse CPF`);
    if (p.cpf && !k && !op['so-sisreg']) obs.push('Klingo pendente');
    if (s?.naoEncontrado) obs.push('não encontrado no SISREG');
    if (p.cpf && !s && !op['so-klingo'] && !(op['sisreg-faltantes'] && (k?.pacientes || []).some(x => x.tels.length))) obs.push('SISREG pendente');
    const kTels = celularesPrimeiro((k?.pacientes || []).flatMap(x => x.tels).map(t => telefone(t.num)).filter(t => t.valido));
    const sTels = celularesPrimeiro([...(s?.tels || [])].sort((a, b) => ordemSisreg(a) - ordemSisreg(b)).map(t => telefone(t.num)).filter(t => t.valido));
    const todos = []; const vistos = new Set();
    for (const t of [...kTels, ...sTels]) if (!vistos.has(t.digitos)) { vistos.add(t.digitos); todos.push(t); }
    for (const t of todos) if (t.nove) {
      const confere = [...kTels, ...sTels].some(x => x.digitos === t.digitos && !x.nove); // outro cadastro já tem o número com o 9
      obs.push(`celular antigo ${t.antigo}: 9 inserido${confere ? ' (o outro sistema já tem com o 9)' : ''}`); st.nove++;
    }
    const principalTel = todos.find(t => t.celular) || todos[0];
    if (!todos.length) { obs.push('SEM TELEFONE'); st.sem++; } else if (!todos.some(t => t.celular)) { obs.push('sem celular (só fixo)'); st.semCelular++; }
    if (kTels.length) st.klingo++; else if (sTels.length) st.sisreg++;
    const outros = todos.filter(t => t !== principalTel).map(t => t.fmt);
    linhas.push([String(p.linha), fmtCpf(p.cpf), p.nome, (k?.pacientes || []).map(x => x.nome).join(' / '), principalTel ? principalTel.fmt : '', outros.join(' / '),
      kTels.map(t => t.fmt).join(' / '), sTels.map(t => t.fmt).join(' / '), obs.join('; ')]);
    coluna.push(todos.map(t => t.fmt).join(' / '));
  }
  const cols = ['LINHA', 'CPF', 'PACIENTE', 'NOME NO KLINGO', 'TELEFONE', 'OUTROS TELEFONES', 'KLINGO', 'SISREG', 'OBS'];
  gravarXlsx(saida, [{ nome: 'Telefones', colunas: cols, linhas, larguras: [7, 16, 40, 40, 18, 40, 40, 40, 50], quebrar: ['OBS'] }]);
  fs.writeFileSync(base + '.txt', coluna.join('\r\n'));
  console.log(`\n${pacientes.length} pacientes | com telefone do Klingo ${st.klingo} | só do SISREG ${st.sisreg} | sem telefone ${st.sem}`
    + ` | só fixo ${st.semCelular} | celular com 9 inserido ${st.nove}`);
  for (const a of avisos) console.log('ATENÇÃO:', a);
  console.log('planilha:', saida);
  console.log('coluna para colar:', base + '.txt');
  if (!klingoOk && !op['so-sisreg']) process.exitCode = 2;
}

if (ehPrincipal(import.meta.url)) principal().catch(e => { console.error('ERRO:', e.message); process.exitCode = 1; setTimeout(() => process.exit(1), 3000).unref(); });
