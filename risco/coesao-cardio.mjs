// SÓ LEITURA. Teste de coesão planilhas × Klingo:
// 1) agenda do Klingo de <data> (consultas de cardiologia e RETORNO, unidades 5/3): status de cada paciente × aba onde ele
//    está nas 4 planilhas (veio retorno → JÁ REALIZOU; veio 1ª consulta → NÃO APTOS/APTOS/JÁ REALIZOU; faltou → não em JÁ REALIZOU)
// 2) contagem por aba das 4 planilhas × Geral
// uso: node coesao-cardio.mjs 16/11/2026   (SÓ LEITURA; precisa do Chrome do robô com o Klingo logado)
const NAV = new URL('../acesso-google/', import.meta.url).href;
const { lerPlanilha, lerFaixa } = await import(NAV + 'sheets.mjs');
const { conectar } = await import(NAV + 'cdp.mjs');
const { agenda } = await import(NAV + 'klingo.mjs');
const fs = await import('node:fs');
const path = await import('node:path');
const { PLANILHAS } = await import(new URL('../caminhos.mjs', import.meta.url).href);
const G = JSON.parse(fs.readFileSync(path.join(PLANILHAS, 'consultas', 'cardio', 'robo', 'google.json'), 'utf8'));
const [d, m, a] = (process.argv[2] || '16/11/2026').split('/'); const iso = `${a}-${m}-${d}`;
const ABAS = ['NÃO APTOS', 'APTOS', 'AGENDADOS', 'A TRATAR', 'JÁ REALIZOU'];
const cpf11 = s => String(s ?? '').replace(/\D/g, '').padStart(11, '0');

// onde cada CPF está
const onde = {}; const soma = Object.fromEntries(ABAS.map(x => [x, 0]));
for (const p of G.polos) {
  const r = await lerPlanilha(p.id, ABAS);
  for (const aba of ABAS) {
    const t = r.dados[aba] || []; const cab = t[0] || []; const iC = cab.indexOf('CPF'); const iR = cab.indexOf('RETORNO'); const iS = cab.indexOf('SITUAÇÃO');
    const linhas = t.slice(1).filter(l => String(l[0] ?? '').trim()); soma[aba] += linhas.length;
    for (const l of linhas) (onde[cpf11(l[iC])] ||= []).push({ planilha: `${p.polo} ${p.programa}`, aba, nome: l[0], retorno: iR >= 0 ? l[iR] : '', sit: iS >= 0 ? l[iS] : '' });
  }
}
const g = await lerPlanilha(G.geral, ABAS);
const contaG = Object.fromEntries(ABAS.map(x => [x, (g.dados[x] || []).slice(1).filter(l => String(l[0] ?? '').trim()).length]));
console.log('SOMA DOS 4:', JSON.stringify(soma)); console.log('GERAL     :', JSON.stringify(contaG));
console.log('D2 da Geral:', (await lerFaixa(G.geral, 'PAINEL', 'D2'))[0]?.[0]);
const dup = Object.entries(onde).filter(([, v]) => v.length > 1);
console.log(`CPF em mais de uma aba/planilha: ${dup.length}`); for (const [c, v] of dup.slice(0, 10)) console.log('  ', c, v.map(x => `${x.planilha}/${x.aba}`).join(' + '));

// agenda do Klingo
const c = await conectar('klingo');
let ag; try { ag = await agenda(c, iso); } finally { c.fechar(); }
for (const x of ag) x.unidade = Number(x.unidade);
const card = ag.filter(x => /(CONSULTA|RETORNO).*CARDIO/i.test(x.procedimento) && (x.unidade === 5 || x.unidade === 3));
console.log('procedimentos de cardio na agenda:', JSON.stringify(Object.fromEntries(Object.entries(card.reduce((o, x) => (o[x.procedimento] = (o[x.procedimento] || 0) + 1, o), {})))));
const veio = s => /finaliz|conclu|atendid/i.test(s || '');
const grupos = {};
for (const x of card) {
  const ret = /RETORNO/i.test(x.procedimento); const cpf = cpf11(x.cpf);
  const w = onde[cpf] || [];
  const st = veio(x.status) ? 'veio' : /cancel/i.test(x.status) ? 'cancelou' : (x.status || 'sem status');
  const k = `${ret ? 'RETORNO' : '1ª CONSULTA'} · ${x.unidade === 5 ? 'Samambaia' : 'Sobradinho'} · ${st}`;
  const abas = w.length ? w.map(y => y.aba).join('+') : 'FORA DO CONTROLE';
  (grupos[k] ||= {})[abas] = ((grupos[k] || {})[abas] || 0) + 1;
  // incoerências
  const inc = ret && veio(x.status) && !w.some(y => y.aba === 'JÁ REALIZOU') ? 'retorno feito e NÃO está em JÁ REALIZOU'
    : ret && !veio(x.status) && w.some(y => y.aba === 'JÁ REALIZOU') && !/REALIZADO|CONCLU/.test(w.map(y => y.retorno).join(' ')) ? 'faltou o retorno e está em JÁ REALIZOU'
    : !ret && veio(x.status) && !w.length ? '1ª consulta feita e FORA do controle' : '';
  if (inc) console.log(`  ⚠ ${x.paciente} (${cpf}) ${x.procedimento} ${x.status} → ${inc} | ${w.map(y => `${y.planilha}/${y.aba}: ${y.sit} ${y.retorno}`).join(' ; ')}`);
}
console.log(`\nAgenda de cardiologia do Klingo ${d}/${m}/${a}: ${card.length} marcações`);
for (const [k, v] of Object.entries(grupos).sort()) console.log(`  ${k}: ${Object.entries(v).map(([ab, n]) => `${n} em ${ab}`).join(', ')}`);
