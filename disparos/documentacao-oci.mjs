// documentacao-oci.mjs — quem ATENDEU a teleconsulta da OCI (Klingo) × o que já recebeu no ChatFast. SÓ LEITURA.
// Pedido de 17/11/2026: enviar a documentação (prescrições/exames) para encerrar a OCI de quem atendeu a telemedicina.
// A equipe manda primeiro a mensagem da LGPD (nome completo + 3 primeiros dígitos do CPF) e, depois que o paciente
// confirma, os documentos (PDF/imagem). Este script monta as listas de disparo para ela conferir — não envia nada.
//
//   node documentacao-oci.mjs <inicio> [fim] [--proc "^TELEMEDICINA-OCI"] [--limite N] [--detalhe] [--ensaio] [--saida-dir pasta]
//   ex.: node documentacao-oci.mjs 03/11/2026 06/11/2026
//
// Klingo (Recepção, agendas.index): marcações TELEMEDICINA-OCI-* do período com sinalizador de chamada ATENDIDA —
//   "1 CHAMADA - ATENDIDA" (ícone $) e "2 CHAMADA ATENDIDA" (triângulo); "3 CHAMADA ATENDIDA" entra se aparecer.
//   Também entra quem está sem esse sinalizador (nenhum, "PACIENTE 2 CHAVES"…) mas tem a anotação do médico dizendo que
//   atendeu ("Paciente atendeu à ligação…", "Realizado contato telefônico com paciente…") — 9 casos em 03–06/11.
//   Sinalizador de atendida com anotação "sem atendimento" vai para CONFERIR. Retorno presencial fica de fora.
// ChatFast: contato pelo nome (e pelos telefones do Klingo); mensagens da equipe desde o dia da teleconsulta.
//   LGPD = texto com "Lei Geral de Proteção de Dados"/"LGPD"/"3 primeiros dígitos do seu CPF".
//   Documento = anexo PDF/imagem enviado pela equipe DEPOIS da LGPD.
// Saídas (pasta planilhas\disparos\documentacao-oci):
//   "Documentacao OCI <ini> a <fim> - SEM LGPD - Envios Geral.xlsx"        não recebeu a LGPD (ou não está no ChatFast):
//        formato de importação do ChatFast (Nome | Telefone | Notas Internas | Etiquetas | [paciente] | [data] | [especialidade]),
//        etiquetas "Telemedicina, OCI Encerrada" (outras: --etiquetas "A, B")
//   "Documentacao OCI <ini> a <fim> - LGPD SEM DOCUMENTOS - Envios.xlsx"   recebeu a LGPD e ainda não os documentos
//   "Documentacao OCI <ini> a <fim> - Conferencia.xlsx"                     TODOS (com o que foi achado) + CONFERIR
//   Quem recebeu LGPD + documentos é descartado (só aparece na conferência). --ensaio só mostra, não grava.
import fs from 'node:fs';
import path from 'node:path';
import { argumentos, ehPrincipal, hora } from '../acesso-google/cdp.mjs';
import { abrirKlingo, agenda, anotacoes, dataIso, dias, N, pacientes } from '../acesso-google/klingo.mjs';
import { abrirChatfast, anexoDe } from '../acesso-google/chatfast.mjs';
import { mesmoNomeSemParticulas, semParticulas } from '../risco/cardio-agendas.mjs';
import { fmtCpf, gravarXlsx, telefone } from '../acesso-google/tabela.mjs';
import { PLANILHAS } from '../caminhos.mjs';

const PASTA = path.join(PLANILHAS, 'disparos', 'documentacao-oci');

export const chamadaAtendida = s => /CHAMADA/i.test(s) && /ATENDIDA/i.test(s) && !/N[AÃ]O\s*ATENDIDA/i.test(N(s));
// Anotação do médico na teleconsulta (18/11/2026: 9 pacientes atenderam e ficaram sem o $ — sem sinalizador ou com
// "PACIENTE 2 CHAVES"; o texto dizia "Paciente atendeu à ligação…" / "Realizado contato telefônico com paciente…").
// true = atendeu · false = não atendeu · null = sem texto / não dá para dizer (ex. "retorno presencial", "via telemedicina em 28/10")
export function anotacaoAtendeu(t) {
  const n = N(t); if (!n) return null;
  const sim = /PACIENTE ATENDEU|ATENDEU A LIGACAO|REALIZAD[OA] CONTATO TELEFONICO (COM|EM)|CONTATO TELEFONICO REALIZADO COM/.test(n);
  const nao = /SEM ATENDIMENTO|SEM SUCESSO|NAO ATENDEU|NAO ATENDIDA|INTERRUP/.test(n);
  return sim && !nao ? true : nao && !sim ? false : null;
}
export const ehLgpd = t => /LEI GERAL DE PROTECAO DE DADOS|\bLGPD\b|3 PRIMEIROS DIGITOS DO SEU CPF/.test(N(t));

const br = iso => iso.split('-').reverse().join('/');
const dm = iso => iso.slice(8, 10) + '-' + iso.slice(5, 7);
const quando = z => (z ? new Date(z).toLocaleString('pt-BR', { timeZone: 'America/Sao_Paulo' }).replace(',', '').slice(0, 16) : '');
const curta = s => String(s || '').replace(/\s+/g, ' ').trim();
const ult8 = d => String(d || '').replace(/\D/g, '').slice(-8);

export const SITUACOES = {
  sem: 'SEM LGPD',
  lgpd: 'LGPD ENVIADA – SEM DOCUMENTOS',
  feito: 'LGPD + DOCUMENTOS ENVIADOS',
  conferir: 'CONFERIR',
};
const DESTINO = { sem: 'Envios SEM LGPD', lgpd: 'Envios LGPD SEM DOCUMENTOS', feito: 'Descartado (já recebeu)', conferir: 'CONFERIR' };

// 1) Klingo: quem atendeu a teleconsulta no período (1 linha por paciente)
async function atendidos(c, ini, fim, re) {
  const porPac = new Map();
  for (const d of dias(ini, fim)) {
    const tele = (await agenda(c, d)).filter(x => re.test(x.procedimento) && x.status !== 'cancelado');
    // anotação do médico de cada teleconsulta (pep.load → marcacoes.index)
    const itens = {}; for (const x of tele) if (x.id_atendimento) (itens[x.id_paciente] ||= []).push(x.id_atendimento);
    const an = await anotacoes(c, Object.entries(itens).map(([id_paciente, atendimentos]) => ({ id_paciente, atendimentos })));
    const at = [];
    for (const x of tele) {
      x.anotacao = ((an[x.id_atendimento] || {}).texto || '').replace(/^Anotações:\s*/i, '');
      const t = anotacaoAtendeu(x.anotacao);
      if (chamadaAtendida(x.sinalizador)) {
        x.origem = 'sinalizador ' + (/^1/.test(x.sinalizador) ? '($)' : '');
        if (t === false) x.alerta = 'tem o sinalizador de atendida, mas a anotação do médico diz que não houve atendimento';
        at.push(x);
      } else if (t === true) { x.origem = `anotação do médico (sinalizador: ${x.sinalizador || 'nenhum'})`; at.push(x); }
    }
    const cont = {}; for (const x of at) { const k = x.origem.startsWith('anot') ? 'pela anotação, sem $' : x.sinalizador; cont[k] = (cont[k] || 0) + 1; }
    console.log(`${br(d)}: ${tele.length} teleconsultas | atenderam ${at.length}` + (at.length ? ` (${Object.entries(cont).map(([k, n]) => `${k}: ${n}`).join(' · ')})` : ''));
    for (const x of at) {
      const p = porPac.get(x.id_paciente);
      if (p) p.outras.push(x); else porPac.set(x.id_paciente, { ...x, outras: [] });
    }
  }
  return [...porPac.values()];
}

// 2) ChatFast: contatos do paciente
async function contatosDoPaciente(cf, p) {
  const fonesK = p.tels.map(t => t.digitos);
  const bate = k => !!k.telefone && fonesK.some(f => ult8(f) === ult8(k.telefone));
  // mesmo nome (sem acento/DE/DA/DO, ou grafia parecida); com o telefone do Klingo, aceita também sobrenome a mais ou a
  // menos ("VERA LUCIA CONCEICAO COVA" × "VERA LUCIA CONCEICAO COVA MARQUES"), desde que o 1º nome seja o mesmo
  const contido = (a, b) => { const x = semParticulas(N(a)).split(' '); const y = semParticulas(N(b)).split(' ');
    const [c, l] = x.length <= y.length ? [x, y] : [y, x]; return c.length >= 2 && c[0] === l[0] && c.every(w => l.includes(w)); };
  const mesmoNome = k => N(k.nome) === N(p.paciente) || mesmoNomeSemParticulas(N(k.nome), N(p.paciente)) || (bate(k) && contido(k.nome, p.paciente));
  const porId = new Map();
  for (const k of await cf.contatosPorNome(p.paciente)) if (mesmoNome(k)) porId.set(k.id, { ...k, por: 'nome' });
  if (!porId.size) { // nome sem DE/DA/DO, pelos 2 primeiros nomes (ex. "ALVARO RAMOS DE OLIVEIRA" × "ALVARO RAMOS OLIVEIRA")
    const doisNomes = semParticulas(N(p.paciente)).split(' ').slice(0, 2).join(' ');
    if (doisNomes !== N(p.paciente)) for (const k of await cf.contatosPorNome(doisNomes)) if (mesmoNome(k)) porId.set(k.id, { ...k, por: 'nome parecido' });
  }
  const outroNome = new Map();
  for (const f of [...new Set(fonesK)]) {
    for (const k of await cf.contatosPorTelefone(f)) {
      if (porId.has(k.id) || outroNome.has(k.id)) continue;
      if (mesmoNome(k)) porId.set(k.id, { ...k, por: 'telefone' }); else outroNome.set(k.id, { ...k, por: 'telefone (outro nome)' });
    }
  }
  // Vários contatos com o mesmo nome = quase sempre a mesma pessoa com outro número (ex.: a importação da Envios cria um
  // contato novo com o telefone do Klingo, 18/11/2026): lê as conversas de TODOS. Se a LGPD/documento estiver só no
  // contato com telefone fora do Klingo, o principal() manda para CONFERIR (pode ser homônimo).
  const usados = [...porId.values()]; const obs = []; const conferir = '';
  if (usados.length > 1) obs.push(`${usados.length} contatos com o mesmo nome no ChatFast (conversas de todos lidas)`);
  else if (usados.length === 1 && !bate(usados[0]) && fonesK.length) obs.push('telefone do ChatFast diferente do Klingo');
  return { usados, outroNome: [...outroNome.values()], obs, conferir, bate };
}

// 3) Classificação pelas mensagens da equipe desde o dia da teleconsulta
function classificar(msgs, desde) {
  const eq = msgs.filter(m => m.direction === 'TO_HUB' && String(m.createdAt) >= desde);
  const lgpd = eq.find(m => ehLgpd(m.text));
  const docs = eq.map(m => ({ m, a: anexoDe(m) })).filter(x => x.a);
  const docsDepois = lgpd ? docs.filter(x => String(x.m.createdAt) >= String(lgpd.createdAt)) : [];
  const ultimaTexto = [...eq].reverse().find(m => curta(m.text));
  return { lgpd, docs, docsDepois, ultimaTexto, nEquipe: eq.length };
}

async function principal() {
  const { pos, op } = argumentos(process.argv.slice(2));
  if (!pos[0]) { console.log(fs.readFileSync(new URL(import.meta.url), 'utf8').split('\n').filter(l => l.startsWith('//')).join('\n')); return; }
  const ini = dataIso(pos[0]); const fim = dataIso(pos[1] || pos[0]);
  const re = new RegExp(op.proc || '^TELEMEDICINA-OCI', 'i');

  // --- Klingo
  const c = await abrirKlingo();
  let lista; let tels;
  try {
    lista = await atendidos(c, ini, fim, re);
    if (op.limite) lista = lista.slice(0, +op.limite);
    tels = await pacientes(c, lista.map(p => p.id_paciente));
  } finally { c.fechar(); }
  for (const p of lista) {
    const t = (tels[p.id_paciente]?.tels || []).map(x => telefone(x.num)).filter(x => x.valido);
    p.tels = t.sort((a, b) => b.celular - a.celular).filter((x, i, a) => a.findIndex(y => y.digitos === x.digitos) === i);
    p.datas = [p, ...p.outras].map(x => x.data).sort();
  }
  console.log(`${hora()} Klingo: ${lista.length} pacientes atenderam — conferindo no ChatFast…`);

  // --- ChatFast
  const cf = await abrirChatfast();
  let feitos = 0;
  await Promise.all(lista.map(async p => {
    const desde = `${p.datas[0]}T03:00:00Z`; // 00:00 de Brasília do dia da teleconsulta
    try {
      const ct = await contatosDoPaciente(cf, p);
      p.contatos = ct.usados; p.outroNome = ct.outroNome; p.obs = [...ct.obs];
      const ordem = (a, b) => String(a.createdAt).localeCompare(String(b.createdAt));
      const porContato = await Promise.all(ct.usados.map(async k => ({ k, ms: await cf.mensagens(k.id) })));
      const r = classificar(porContato.flatMap(x => x.ms).sort(ordem), desde);
      Object.assign(p, r);
      const comFone = porContato.filter(x => ct.bate(x.k));
      let soOutroFone = '';
      if (comFone.length && comFone.length < porContato.length && (r.lgpd || r.docs.length)) {
        const rf = classificar(comFone.flatMap(x => x.ms).sort(ordem), desde);
        if (!rf.lgpd && !rf.docs.length) {
          const k = porContato.find(x => !ct.bate(x.k) && (classificar(x.ms, desde).lgpd || classificar(x.ms, desde).docs.length))?.k;
          soOutroFone = `${r.lgpd ? 'LGPD' : 'documento'} só no contato com o mesmo nome e outro telefone${k ? ' (' + telefone(k.telefone).fmt + ')' : ''} — mesma pessoa ou homônimo?`;
        }
      } else if (!comFone.length && porContato.length > 1 && (r.lgpd || r.docs.length))
        soOutroFone = `${r.lgpd ? 'LGPD' : 'documento'} num dos ${porContato.length} contatos com o mesmo nome, nenhum com telefone do Klingo — mesma pessoa ou homônimo?`;
      const outros = (await Promise.all(ct.outroNome.map(async k => ({ k, r: classificar(await cf.mensagens(k.id), desde) }))))
        .filter(x => x.r.lgpd || x.r.docs.length);
      if (ct.conferir) { p.sit = 'conferir'; p.motivo = ct.conferir; }
      else if (!ct.usados.length) {
        if (outros.length) { p.sit = 'conferir'; p.motivo = `não achado pelo nome; o telefone do Klingo está no contato "${outros[0].k.nome}" com ${outros[0].r.lgpd ? 'LGPD' : 'documento'} desde a teleconsulta`; }
        else { p.sit = 'sem'; p.obs.push('não achado no ChatFast' + (ct.outroNome.length ? ` (telefone está no contato "${ct.outroNome[0].nome}", sem LGPD)` : '')); }
      } else if (r.lgpd && r.docsDepois.length) {
        const fora = r.docsDepois.filter(x => !(x.a.pdf || x.a.imagem));
        if (fora.length === r.docsDepois.length) { p.sit = 'conferir'; p.motivo = `depois da LGPD só anexo que não é PDF/imagem (${fora.map(x => x.a.tipo).join(', ')})`; }
        else p.sit = 'feito';
      } else if (r.lgpd) {
        p.sit = 'lgpd';
        if (r.docs.length) p.obs.push(`${r.docs.length} anexo(s) ANTES da LGPD`);
      } else if (r.docs.length) { p.sit = 'conferir'; p.motivo = `${r.docs.length} anexo(s) da equipe desde a teleconsulta, sem mensagem da LGPD`; }
      else p.sit = 'sem';
      if (p.sit !== 'conferir' && outros.length) p.obs.push(`contato "${outros[0].k.nome}" (mesmo telefone) também tem ${outros[0].r.lgpd ? 'LGPD' : 'documento'}`);
      if (soOutroFone && p.sit !== 'conferir') { p.motivo = soOutroFone + ` (lendo todos: ${SITUACOES[p.sit]})`; p.sit = 'conferir'; }
      if (p.alerta) { p.motivo = p.alerta + (p.sit === 'conferir' ? '; ' + p.motivo : ` (no ChatFast: ${SITUACOES[p.sit]})`); p.sit = 'conferir'; }
      // telefone para o disparo: o do contato do ChatFast que bate com o Klingo (WhatsApp que já funcionou); senão o 1º celular do Klingo
      const kBate = ct.usados.find(ct.bate);
      p.telEnvio = kBate ? telefone(kBate.telefone).fmt : p.tels[0] ? p.tels[0].fmt : ct.usados[0] ? telefone(ct.usados[0].telefone).fmt : '';
      if (!p.telEnvio) p.obs.push('SEM TELEFONE');
    } catch (e) { p.sit = 'conferir'; p.motivo = 'erro ao ler o ChatFast: ' + e.message; p.contatos ||= []; p.obs ||= []; p.telEnvio ||= p.tels[0]?.fmt || ''; }
    feitos++;
    if (op.detalhe) console.log(` ${br(p.data)} ${p.hora} ${p.paciente} → ${SITUACOES[p.sit]}${p.motivo ? ' (' + p.motivo + ')' : ''}${p.lgpd ? ' | LGPD ' + quando(p.lgpd.createdAt) : ''}${p.docs?.length ? ' | anexos: ' + p.docs.map(x => quando(x.m.createdAt) + ' ' + (x.a.nome || x.a.tipo)).join(' ; ') : ''}${p.obs.length ? ' | ' + p.obs.join('; ') : ''}`);
    else if (feitos % 10 === 0) console.log(`${hora()} ChatFast: ${feitos}/${lista.length}`);
  }));

  // --- planilhas
  lista.sort((a, b) => (a.data + a.hora + a.paciente).localeCompare(b.data + b.hora + b.paciente));
  const cont = {}; for (const p of lista) cont[p.sit] = (cont[p.sit] || 0) + 1;
  const envios = sit => lista.filter(p => p.sit === sit).map(p => [p.paciente, p.telEnvio, p.datas.map(br).join(', '), p.procedimento, p.profissional]);
  const colEnv = ['Nome', 'Telefone', 'Data teleconsulta', 'Procedimento', 'Médico'];
  const largEnv = [42, 18, 18, 30, 38];
  // SEM LGPD = Envios geral no formato de importação do ChatFast (pedido de 17/11/2026), com as etiquetas
  // "Telemedicina, OCI Encerrada"; telefones que sobram vão em Notas Internas ("Outros telefones: …")
  const etiquetas = op.etiquetas || 'Telemedicina, OCI Encerrada';
  const especialidade = proc => String(proc || '').replace(/^TELEMEDICINA-OCI-?/i, '').toLowerCase().replace(/(^|[\s-])\p{L}/gu, s => s.toUpperCase()) || proc;
  const colGeral = ['Nome', 'Telefone', 'Notas Internas', 'Etiquetas', '[paciente]', '[data]', '[especialidade]'];
  const largGeral = [42, 18, 40, 30, 42, 18, 20];
  const enviosGeral = sit => lista.filter(p => p.sit === sit).map(p => {
    const outros = p.tels.map(t => t.fmt).filter(f => f !== p.telEnvio);
    return [p.paciente, p.telEnvio, outros.length ? 'Outros telefones: ' + outros.join(', ') : '', etiquetas, p.paciente, p.datas.map(br).join(', '), especialidade(p.procedimento)];
  });
  const colConf = ['DATA', 'HORA', 'PACIENTE', 'CPF', 'SINALIZADOR', 'ATENDEU POR', 'STATUS KLINGO', 'MÉDICO', 'TELEFONE (ENVIOS)', 'TELEFONES KLINGO',
    'CONTATO CHATFAST', 'SITUAÇÃO', 'VAI PARA', 'LGPD EM', 'DOCUMENTOS DA EQUIPE', 'ÚLTIMA MSG DA EQUIPE', 'OBS', 'ANOTAÇÃO DO MÉDICO'];
  const linhaConf = p => [p.datas.map(br).join(', '), p.hora, p.paciente, fmtCpf(p.cpf), [p, ...p.outras].map(x => x.sinalizador || '(nenhum)').join(' / '), p.origem.trim(), p.status, p.profissional,
    p.telEnvio, p.tels.map(t => t.fmt).join(' / '),
    (p.contatos || []).map(k => `${k.nome} ${telefone(k.telefone).fmt} (${k.por})`).join(' + ') || 'NÃO ACHADO',
    SITUACOES[p.sit] + (p.motivo ? ' — ' + p.motivo : ''), DESTINO[p.sit], p.lgpd ? quando(p.lgpd.createdAt) : '',
    (p.docs || []).map(x => `${quando(x.m.createdAt)} ${x.a.nome || x.a.tipo}`).join(' | '),
    p.ultimaTexto ? `${quando(p.ultimaTexto.createdAt)} ${curta(p.ultimaTexto.text).slice(0, 220)}` : '', (p.obs || []).join('; '), curta(p.anotacao).slice(0, 600)];
  const largConf = [13, 7, 40, 16, 28, 26, 12, 30, 17, 30, 40, 40, 26, 17, 70, 70, 50, 80];

  console.log(`\n${lista.length} pacientes: ${Object.entries(SITUACOES).map(([k, v]) => `${v} ${cont[k] || 0}`).join(' | ')}`);
  for (const [sit, nome] of [['sem', 'SEM LGPD'], ['lgpd', 'LGPD SEM DOCUMENTOS']]) {
    const porDia = {}; for (const p of lista.filter(x => x.sit === sit)) porDia[br(p.data)] = (porDia[br(p.data)] || 0) + 1;
    console.log(`  ${nome}: ${cont[sit] || 0} — ${Object.entries(porDia).map(([d, n]) => `${d}: ${n}`).join(' · ')}`);
  }
  const conf = lista.filter(p => p.sit === 'conferir');
  if (conf.length) { console.log('\nCONFERIR:'); for (const p of conf) console.log(`  ${br(p.data)} ${p.paciente} — ${p.motivo}`); }
  if (op.ensaio) { console.log('\n(--ensaio: nada gravado)'); return; }

  const dir = path.resolve(op['saida-dir'] || PASTA);
  fs.mkdirSync(dir, { recursive: true });
  const base = `Documentacao OCI ${dm(ini)}${fim !== ini ? ' a ' + dm(fim) : ''}`;
  console.log('');
  console.log('salvo', gravarXlsx(path.join(dir, `${base} - SEM LGPD - Envios Geral.xlsx`), [{ nome: 'Envios', colunas: colGeral, linhas: enviosGeral('sem'), larguras: largGeral }]));
  const arqLgpd = path.join(dir, `${base} - LGPD SEM DOCUMENTOS - Envios.xlsx`);
  if (envios('lgpd').length) console.log('salvo', gravarXlsx(arqLgpd, [{ nome: 'Envios', colunas: colEnv, linhas: envios('lgpd'), larguras: largEnv }]));
  else if (fs.existsSync(arqLgpd)) { fs.rmSync(arqLgpd); console.log('removida (ninguém mais com LGPD sem documentos):', arqLgpd); }
  console.log('salvo', gravarXlsx(path.join(dir, `${base} - Conferencia.xlsx`), [
    { nome: 'TODOS', colunas: colConf, linhas: lista.map(linhaConf), larguras: largConf, quebrar: ['DOCUMENTOS DA EQUIPE', 'ÚLTIMA MSG DA EQUIPE', 'ANOTAÇÃO DO MÉDICO'] },
    { nome: 'CONFERIR', colunas: colConf, linhas: conf.map(linhaConf), larguras: largConf, quebrar: ['DOCUMENTOS DA EQUIPE', 'ÚLTIMA MSG DA EQUIPE', 'ANOTAÇÃO DO MÉDICO'] },
  ]));
}

if (ehPrincipal(import.meta.url)) principal().catch(e => { console.error('ERRO:', e.message); process.exitCode = 1; setTimeout(() => process.exit(1), 3000).unref(); });
