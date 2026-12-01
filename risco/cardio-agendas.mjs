// cardio-agendas.mjs — AGENDADOS, TENTATIVAS e A TRATAR do Controle de Retorno da Cardiologia (pedido de 12/11/2026).
// SÓ LÊ: as planilhas do dia (Drive) e as Envios dos disparos. Quem escreve no controle é o cardio-retorno.mjs (aba ROBÔ).
//
// Fontes (planilhas\consultas\cardio\robo\google.json):
//   "dias":   links das planilhas do dia (ex.: "OCI RETORNO CARDIO RISCO CIR. SAMAMBAIA - 16/11"): aba COMUNICADOS (quem foi
//             chamado e o resultado da ligação/WhatsApp) e aba CONFIRMADOS (horário de quem confirmou)
//   "pastas": pastas do Drive (entra até 2 níveis de subpasta): pega as planilhas com RETORNO e data no nome; as que têm
//             "Envios" no nome contam como Envios
//   "envios": Envios dos disparos (.xlsx local, caminho a partir da pasta que contém a planilhas, ou link de planilha Google)
//
// Regras (decididas com a usuária em 12/11/2026):
//   AGENDADO  = está na aba CONFIRMADOS de uma planilha do dia (ou "CONFIRMADO" na COMUNICADOS, sem horário)
//   TENTATIVA = cada disparo (data da Envios: Etiquetas → [data] → nome do arquivo) em que o paciente aparece; faltar ao
//               retorno conta mais uma ("FALTOU dd/mm"). Fica registrado na linha do paciente (coluna DISPAROS)
//   FALTOU    = o Klingo foi conferido 2+ dias depois da data e não tem consulta/retorno de cardiologia a partir dela
//               (antes disso o paciente continua em AGENDADOS: "já passou: aguardando conferir no Klingo")
//   A TRATAR  = da planilha do dia: JÁ FEZ A CIRURGIA, CANCELADA, óbito, desistência, texto com "ENCERRAR"; e agendado
//               que o Klingo já dá como concluído ("desmarcar?"). 3 tentativas e "médico anotou" vêm de outros lugares
//               (Apps Script e classificar do cardio-retorno.mjs)
import path from 'node:path';
import { N, parecido } from '../acesso-google/klingo.mjs';
import { fmtCpf, lerLinhas } from '../acesso-google/tabela.mjs';
import { idPlanilha, lerPlanilha, listarPasta } from '../acesso-google/sheets.mjs';
import { RAIZ } from '../caminhos.mjs';

export { RAIZ }; // pasta que contém a "planilhas" (os caminhos das Envios locais no google.json são relativos a ela)

// ---------- datas ----------
const p2 = n => String(n).padStart(2, '0');
const isoDe = (d, m, a) => `${a}-${p2(m)}-${p2(d)}`;
export const brCurto = iso => (iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}` : '');
const brLongo = iso => (iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : '');
const dias = (a, b) => (Date.parse(a) - Date.parse(b)) / 864e5;
const somaDias = (iso, n) => { const [y, m, d] = iso.split('-').map(Number); const t = new Date(y, m - 1, d + n); return isoDe(t.getDate(), t.getMonth() + 1, t.getFullYear()); };
const isoNoTexto = s => { const m = String(s ?? '').match(/(20\d{2})-(\d{2})-(\d{2})/); return m ? `${m[1]}-${m[2]}-${m[3]}` : ''; };
// a ÚLTIMA data dd/mm(/aaaa) do texto ("… - 16/11", "16-11", "16_11_2026"); sem ano: o ano que deixa a data mais perto de hoje
export function dataDoTexto(t, hoje) {
  const iso = isoNoTexto(t); if (iso) return iso;
  const ms = [...String(t ?? '').matchAll(/(?<!\d)(\d{1,2})\s*[\/_.-]\s*(\d{1,2})(?:\s*[\/_.-]\s*(\d{4}|\d{2}))?(?!\d)/g)].reverse();
  for (const m of ms) {
    const d = +m[1]; const mes = +m[2]; if (d < 1 || d > 31 || mes < 1 || mes > 12) continue;
    if (m[3]) return isoDe(d, mes, +m[3] < 100 ? 2000 + +m[3] : +m[3]);
    const y = +hoje.slice(0, 4);
    return [y - 1, y, y + 1].map(a => isoDe(d, mes, a)).sort((x, z) => Math.abs(dias(x, hoje)) - Math.abs(dias(z, hoje)))[0];
  }
  return '';
}

// ---------- textos ----------
const limpar = s => String(s ?? '').replace(/\s+/g, ' ').trim();
export const nomeChave = s => N(s).replace(/[^A-Z ]/g, ' ').replace(/\s+/g, ' ').trim();
// nome sem DE/DA/DO/DAS/DOS/E: "ALVARO RAMOS DE OLIVEIRA" (planilha) = "ALVARO RAMOS OLIVEIRA" (Klingo) — 17/11/2026
export const semParticulas = k => k.split(' ').filter(w => !/^(DE|DA|DO|DAS|DOS|E)$/.test(w)).join(' ');
export const mesmoNomeSemParticulas = (a, b) => { const x = semParticulas(a), y = semParticulas(b); return x === y || parecido(x, y); };
// 8 últimos dígitos de cada telefone de uma célula ("(61) 98129-8261, (61) 3453-1196" / "Outros telefones: …")
const digitosFones = s => String(s ?? '').split(/[,;\/\n|]|\s{2,}|\s+e\s+/).map(x => x.replace(/\D/g, '')).filter(d => d.length >= 8).map(d => d.slice(-8));
const poloDe = t => (/SAMAMBAIA/.test(N(t)) ? 'Samambaia' : /SOBRADINHO/.test(N(t)) ? 'Sobradinho' : '');
const progDe = t => (/RISCO/.test(N(t)) ? 'RISCO CIRÚRGICO' : /ADULTO/.test(N(t)) ? 'ADULTO' : '');
export const ehPlanilhaDoDia = nome => /RETORNO/.test(N(nome)) && !/CONTROLE/.test(N(nome)) && !!dataDoTexto(nome, '2026-01-01');

// resultado do contato (COMUNICADOS: INFORMAÇÕES + CONFIRMADO PELO WPP)
export function desfechoContato(info, conf) {
  const t = N(`${info} ${conf}`);
  if (/OBITO|FALEC/.test(t)) return { tipo: 'TRATAR', motivo: 'ÓBITO' };
  if (/CANCEL/.test(t)) return { tipo: 'TRATAR', motivo: 'CANCELOU O RETORNO' };
  // 18/11/2026: "JA FEZ O RETORNO TA AGUARDANDO A CIR." não é cirurgia feita (o Klingo confirma o retorno → JÁ REALIZOU)
  if (/JA (FEZ|REALIZOU|PASSOU (N|PEL)O) (O |A |NO |PELO )?RETORNO/.test(t)) return { tipo: 'TRATAR', motivo: 'DIZ QUE JÁ FEZ O RETORNO (CONFERIR NO KLINGO)' };
  if (/JA (FEZ|REALIZOU|OPEROU|FOI OPERAD)|(CIRURGIA|OPERACAO) (JA )?(FEITA|REALIZADA)/.test(t)) return { tipo: 'TRATAR', motivo: 'JÁ FEZ A CIRURGIA' };
  // 23/11/2026: "Ñ FOI POSSIVEL COMPLETAR A LIGAÇÃO/RECUSADA/CAIXA POSTAL" = a CHAMADA foi recusada, não o retorno
  const ligacaoRecusada = /RECUSAD/.test(t) && /LIGAC|CHAMADA|CAIXA POSTAL|COMPLETAR|INDISP|N(AO)? ATEND/.test(t);
  if (/DESIST|NAO QUER|SEM INTERESSE/.test(t) || (/RECUS/.test(t) && !ligacaoRecusada)) return { tipo: 'TRATAR', motivo: 'DESISTIU' };
  if (/ENCERRA/.test(t)) return { tipo: 'TRATAR', motivo: limpar(/ENCERRA/.test(N(conf)) ? conf : info).toUpperCase() };
  if (/CONFIRMAD/.test(t)) return { tipo: 'CONFIRMADO' };
  if (/REMARC/.test(t)) return { tipo: 'REMARCADO' };
  return { tipo: 'SEM CONTATO' };
}
const textoContato = l => {
  const info = limpar(l.info) || (l.conf ? limpar(l.conf) : 'SEM RESPOSTA');
  return `${info.toUpperCase()}${/^\d+$/.test(l.lig) && +l.lig > 0 ? ` (${l.lig} lig.)` : ''}`;
};

// ---------- leitura das abas ----------
function acharCabecalho(linhas, exigidos) {
  for (let i = 0; i < Math.min((linhas || []).length, 8); i++) {
    const h = linhas[i].map(x => N(x));
    if (exigidos.every(re => h.some(c => re.test(c)))) return { i, h };
  }
  return null;
}
const col = (h, re) => h.findIndex(c => re.test(c));
const cel = (l, i) => (i >= 0 ? limpar(l[i]) : '');
const pareceNome = s => s.split(' ').length >= 2 && !/^(NOME|PACIENTE|HORARIO|COMUNICADO|TOTAL|MANHA|TARDE)/.test(N(s));

export function lerComunicados(linhas) {
  const cab = acharCabecalho(linhas, [/^(NOME|PACIENTE)/]); if (!cab) return [];
  const h = cab.h; const corpo = linhas.slice(cab.i + 1);
  const iNome = col(h, /^(NOME|PACIENTE)/); const iTel = col(h, /TELEFONE|CELULAR/); const iAt = col(h, /ATENDID/);
  const iMeio = col(h, /MEIO|COMUNICA/); const iInfo = col(h, /INFORMA|RESULTADO|STATUS/); const iConf = col(h, /CONFIRMAD/);
  // nº de ligações: coluna "LIGAÇÕES"/"TENTATIVAS" ou a coluna sem título que só tem números
  let iLig = col(h, /LIGAC|TENTATIV|QTD/);
  if (iLig < 0) iLig = h.findIndex((c, j) => !c && corpo.filter(l => /^\d+$/.test(cel(l, j))).length >= 3);
  return corpo.map(l => ({ nome: cel(l, iNome), tel: cel(l, iTel), atendido: cel(l, iAt), meio: cel(l, iMeio), info: cel(l, iInfo), lig: cel(l, iLig), conf: cel(l, iConf) }))
    .filter(x => x.nome && pareceNome(x.nome));
}

export function lerConfirmados(linhas) {
  const cab = acharCabecalho(linhas, [/^HORARIO/, /^(PACIENTE|NOME)/]); if (!cab) return [];
  const h = cab.h;
  const iHora = col(h, /^HORARIO/); const iNome = col(h, /^(PACIENTE|NOME)/); const iTel = col(h, /TELEFONE/); const iOrig = col(h, /ORIGEM/); const iObs = col(h, /OBSERVA/);
  return linhas.slice(cab.i + 1).map(l => {
    const m = cel(l, iHora).match(/(\d{1,2})\s*[:hH]\s*(\d{2})/);
    return { hora: m ? `${p2(m[1])}:${m[2]}` : '', nome: cel(l, iNome), tel: cel(l, iTel), origem: cel(l, iOrig), obs: cel(l, iObs) };
  }).filter(x => x.nome && pareceNome(x.nome));
}

// Envios (Nome | Telefone | Notas Internas | Etiquetas | [paciente] | [data] | [horario] | [especialidade] | [local] | …)
export function lerEnvios(linhas, nomeArq, hoje) {
  const cab = acharCabecalho(linhas, [/^(NOME|\[PACIENTE\])$/, /^TELEFONE$/]);
  if (!cab) throw new Error('não parece uma Envios (sem as colunas Nome e Telefone)');
  const h = cab.h;
  const iPac = col(h, /^\[PACIENTE\]$/); const iNome = iPac >= 0 ? iPac : col(h, /^NOME$/); const iTel = col(h, /^TELEFONE$/);
  const iNotas = col(h, /NOTAS/); const iEtiq = col(h, /ETIQUETA/); const iData = col(h, /^\[DATA\]$/); const iEsp = col(h, /ESPECIALIDADE/); const iLocal = col(h, /^\[LOCAL\]$/);
  const dataArq = dataDoTexto(nomeArq, hoje);
  const out = [];
  for (const l of linhas.slice(cab.i + 1)) {
    const nome = cel(l, iNome); if (!nome) continue;
    const texto = `${nomeArq} ${cel(l, iEtiq)} ${cel(l, iEsp)} ${cel(l, iLocal)}`;
    out.push({ nome, tel: [cel(l, iTel), cel(l, iNotas)].filter(Boolean).join(', '),
      data: isoNoTexto(cel(l, iEtiq)) || dataDoTexto(cel(l, iData), hoje) || dataArq, polo: poloDe(texto), prog: progDe(texto) });
  }
  return { nome: nomeArq, linhas: out };
}

// ---------- fontes ----------
async function varrerPasta(pasta, nivel, caminho = '') {
  const out = [];
  for (const it of await listarPasta(pasta)) {
    const c = caminho ? `${caminho} › ${it.nome}` : it.nome;
    if (it.tipo === 'pasta' && nivel > 0) out.push(...(await varrerPasta(it.id, nivel - 1, c)));
    else out.push({ ...it, caminho: c });
  }
  return out;
}

// Lê todas as fontes do google.json. Devolve {dias, envios, problemas} — problemas no formato da CONFERIR.
export async function lerFontes(cfg, { hoje, log = console.log } = {}) {
  const fontes = { dias: [], envios: [], problemas: [] };
  const prob = (motivo, det) => fontes.problemas.push(['', '', '', motivo, det]);
  const idsDia = new Map(); const envios = [...(cfg.envios || [])];
  for (const x of cfg.dias || []) idsDia.set(idPlanilha(x), 'cadastrada');
  for (const pasta of cfg.pastas || []) {
    try {
      for (const it of await varrerPasta(pasta, 2)) {
        if (!ehPlanilhaDoDia(it.nome)) continue;
        if (it.tipo === 'excel') { prob('Arquivo Excel na pasta do Drive: o robô só lê planilha Google', `${it.caminho} — abra como Planilha Google ou mande o arquivo`); continue; }
        if (it.tipo !== 'planilha') continue;
        if (/ENVIOS/.test(N(it.nome))) { if (!envios.some(e => idPlanilha(e) === it.id)) envios.push(it.id); } else idsDia.set(it.id, it.caminho);
      }
    } catch (e) { prob('Não consegui ler a pasta do Drive', `${pasta}: ${e.message}`); }
  }
  for (const [id, origem] of idsDia) {
    try {
      // aba própria a cada leitura: a planilha do dia fica aberta e sendo editada pelo polo (aba velha pode travar).
      // Nome da aba pelo começo ("COMUNICADO 16/11", "COMUNICADOS", "CONFIRMADOS 13/11"…)
      const pl = await lerPlanilha(id, ['COMUNICADO', 'CONFIRMADO'], { nova: true });
      if (!pl.dados.COMUNICADO && !pl.dados.CONFIRMADO) { prob('Planilha do dia sem as abas COMUNICADOS/CONFIRMADOS', `${pl.titulo} (${id})`); continue; }
      const data = dataDoTexto(pl.titulo, hoje) || dataDoTexto(((pl.dados.CONFIRMADO || [])[0] || []).join(' '), hoje);
      if (!data) { prob('Planilha do dia sem data no nome', `${pl.titulo} (${id})`); continue; }
      const d = { id, titulo: pl.titulo, origem, data, polo: poloDe(pl.titulo), prog: progDe(pl.titulo),
        comunicados: lerComunicados(pl.dados.COMUNICADO), confirmados: lerConfirmados(pl.dados.CONFIRMADO) };
      fontes.dias.push(d);
      log(`  planilha do dia ${brLongo(d.data)} (${d.polo || 'polo?'} · ${d.prog || 'programa?'}): ${d.comunicados.length} em COMUNICADOS, ${d.confirmados.length} em CONFIRMADOS — ${pl.titulo}`);
    } catch (e) { prob('Não consegui ler a planilha do dia', `${id} (${origem}): ${e.message}`); }
  }
  for (const x of envios) {
    try {
      let linhas; let nome;
      if (/docs\.google\.com|^[\w-]{30,}$/.test(x)) { const pl = await lerPlanilha(idPlanilha(x), ['*'], { nova: true }); linhas = pl.dados['*'] || []; nome = pl.titulo; }
      else { const arq = path.resolve(RAIZ, x); linhas = lerLinhas(arq); nome = path.basename(arq); }
      const e = lerEnvios(linhas, nome, hoje);
      fontes.envios.push(e);
      const datas = [...new Set(e.linhas.map(l => l.data))].filter(Boolean).map(brLongo);
      log(`  Envios ${nome}: ${e.linhas.length} pacientes, disparo de ${datas.join(', ') || 'data?'}`);
      if (e.linhas.some(l => !l.data)) prob('Envios sem data do disparo (Etiquetas/[data]/nome do arquivo)', nome);
    } catch (e) { prob('Não consegui ler a Envios', `${x}: ${e.message}`); }
  }
  return fontes;
}

// ---------- planilhas de 1ª consulta (pedido de 13/11/2026) ----------
// Pastas "Cardiologia" de cada polo na pasta de consultas do Drive (robo\google.json "consultas": [{polo, pasta}]), com a
// subpasta ARQUIVO: uma planilha por dia, polo e programa ("OCI-CARDIOLOGIA SAMAMBAIA 13/11", "OCI - CARDIOLOGIA RISCO -
// 18-11-2026"), abas COMUNICADOS e CONFIRMADOS. As de RETORNO ficam de fora. Programa: RISCO no título do bloco ou no nome
// = Risco Cirúrgico; senão Adulto ("COMUNICADOS CARDIO …").
// Devolve [{titulo, polo, programa, pacientes: [{nome, tel, hora, origem}]}] — os confirmados (CONFIRMADOS e "CONFIRMADO"
// na COMUNICADOS).
export async function planilhasDeConsulta(pastas, iso, { log = console.log } = {}) {
  const out = []; const problemas = [];
  for (const { polo, pasta } of pastas) {
    let itens = [];
    try { itens = await varrerPasta(pasta, 1); } catch (e) { problemas.push(`pasta de ${polo}: ${e.message}`); continue; }
    for (const it of itens) {
      if (it.tipo !== 'planilha' || /RETORNO/.test(N(it.nome)) || dataDoTexto(it.nome, iso) !== iso) continue;
      try {
        const pl = await lerPlanilha(it.id, ['COMUNICADO', 'CONFIRMADO'], { nova: true });
        const titulos = `${it.nome} ${pl.titulo} ${((pl.dados.COMUNICADO || [])[0] || []).join(' ')} ${((pl.dados.CONFIRMADO || [])[0] || []).join(' ')}`;
        const programa = /RISCO/.test(N(titulos)) ? 'RISCO CIRÚRGICO' : 'ADULTO';
        const vistos = new Map();
        for (const l of lerConfirmados(pl.dados.CONFIRMADO)) vistos.set(nomeChave(l.nome), { nome: l.nome, tel: l.tel, hora: l.hora, origem: 'CONFIRMADOS' });
        for (const l of lerComunicados(pl.dados.COMUNICADO)) {
          if (desfechoContato(l.info, l.conf).tipo !== 'CONFIRMADO' || vistos.has(nomeChave(l.nome))) continue;
          vistos.set(nomeChave(l.nome), { nome: l.nome, tel: l.tel, hora: '', origem: 'COMUNICADOS (confirmado, sem horário)' });
        }
        out.push({ id: it.id, titulo: pl.titulo || it.nome, caminho: it.caminho, polo, programa, pacientes: [...vistos.values()] });
        log(`  ${pl.titulo || it.nome} (${polo} · ${programa}): ${vistos.size} confirmados`);
      } catch (e) { problemas.push(`${it.nome}: ${e.message}`); }
    }
  }
  return { listas: out, problemas };
}

// ---------- casamento nome → CPF ----------
export function indice(cadastro, resultados) {
  const pac = Object.values(cadastro).filter(r => r.cpf).map(r => {
    const k = resultados[r.cpf] || {};
    return { cpf: r.cpf, nome: nomeChave(r.nome || k.nomeKlingo), nomeK: nomeChave(k.nomeKlingo || ''), polo: k.polo || r.polo || '',
      prog: k.programa || r.programa || '', fones: new Set([...digitosFones(r.telefone), ...(k.tels || []).flatMap(t => digitosFones(t))]) };
  });
  const porNome = new Map(); const porFone = new Map();
  for (const p of pac) {
    for (const n of new Set([p.nome, p.nomeK].filter(Boolean))) { if (!porNome.has(n)) porNome.set(n, []); porNome.get(n).push(p); }
    for (const f of p.fones) { if (!porFone.has(f)) porFone.set(f, []); porFone.get(f).push(p); }
  }
  return { pac, porNome, porFone };
}

// ordem: nome igual (sem acento) → nome parecido → telefone → começo do nome; empate desfeito pelo polo/programa e telefone
export function achar(ix, nome, tel, polo, prog) {
  const k = nomeChave(nome); if (!k) return { cpf: '', como: 'sem nome' };
  const fs = digitosFones(tel);
  const doLocal = p => (!polo || p.polo === polo) && (!prog || p.prog === prog || (prog !== 'ADULTO' && (!p.prog || p.prog === 'A DEFINIR')));
  const escolher = (cands, como) => {
    const u = [...new Map(cands.map(p => [p.cpf, p])).values()];
    if (!u.length) return null;
    if (u.length === 1) return { cpf: u[0].cpf, como };
    const loc = u.filter(doLocal); if (loc.length === 1) return { cpf: loc[0].cpf, como: `${como} (desempate pelo polo/programa)` };
    const tf = u.filter(p => fs.some(f => p.fones.has(f))); if (tf.length === 1) return { cpf: tf[0].cpf, como: `${como} (desempate pelo telefone)` };
    return { cpf: '', como: `${u.length} pacientes com ${como}: ${u.map(p => fmtCpf(p.cpf)).join(', ')}` };
  };
  return escolher(ix.porNome.get(k) || [], 'nome igual')
    || escolher(ix.pac.filter(p => parecido(p.nome, k) || (p.nomeK && parecido(p.nomeK, k))), 'nome parecido')
    || escolher(ix.pac.filter(p => mesmoNomeSemParticulas(p.nome, k) || (p.nomeK && mesmoNomeSemParticulas(p.nomeK, k))), 'nome parecido (sem DE/DA/DOS)')
    || escolher(fs.flatMap(f => ix.porFone.get(f) || []), 'telefone')
    || (k.length >= 12 ? escolher(ix.pac.filter(p => p.nome.startsWith(k) || (p.nome.length >= 12 && k.startsWith(p.nome))), 'começo do nome') : null)
    || { cpf: '', como: 'não achado' };
}

// ---------- cruzamento ----------
// data (aaaa-mm-dd) do retorno/conclusão no texto RETORNO do robô ("RETORNO REALIZADO 16/11/2026", "CONCLUÍDO NA 1ª CONSULTA …")
const dataDoRetorno = s => { const m = String(s || '').match(/(\d{2})\/(\d{2})\/(\d{4})/); return m ? `${m[3]}-${m[2]}-${m[1]}` : ''; };

// Junta as fontes com o cadastro e o último resultado do Klingo. hoje = aaaa-mm-dd.
// Devolve { porCpf: {cpf: {agendamento, disparos: [textos], tratar: [textos], resumo}}, conferir: [linhas da CONFERIR], estat }
export function cruzar({ cadastro, resultados, fontes, hoje }) {
  const ix = indice(cadastro, resultados);
  const P = {}; const pac = cpf => (P[cpf] ||= { agenda: [], disparos: new Map(), contatos: new Map(), tratar: [] });
  const conferir = []; const estat = { naoAchados: 0, porParecido: 0 };
  const nomeDe = cpf => (cadastro[cpf] || {}).nome || (resultados[cpf] || {}).nomeKlingo || '';
  const poloDeCpf = cpf => (resultados[cpf] || {}).polo || (cadastro[cpf] || {}).polo || '';
  const casar = (l, polo, prog, origem) => {
    const a = achar(ix, l.nome, l.tel, polo, prog);
    if (!a.cpf) { estat.naoAchados++; conferir.push([l.nome, '', polo, 'Paciente da planilha do dia/Envios não achado no controle', `${origem} — ${a.como}${l.tel ? ' · tel ' + l.tel : ''}`]); return ''; }
    if (!/^nome igual/.test(a.como)) { estat.porParecido++; conferir.push([nomeDe(a.cpf), fmtCpf(a.cpf), poloDeCpf(a.cpf), `Achado por ${a.como.replace(/ \(.*$/, '')} na planilha do dia/Envios: conferir`, `${origem}: "${l.nome}" → ${nomeDe(a.cpf)}`]); }
    return a.cpf;
  };
  // 1) planilhas do dia: CONFIRMADOS = agendado; COMUNICADOS = resultado do contato (e motivos de A TRATAR)
  for (const d of [...fontes.dias].sort((a, b) => a.data.localeCompare(b.data))) {
    const rot = `planilha do dia ${brCurto(d.data)}`;
    const noDia = new Set();
    for (const l of d.confirmados) {
      const cpf = casar(l, d.polo, d.prog, `${rot} (CONFIRMADOS ${l.hora || 'sem horário'})`); if (!cpf) continue;
      noDia.add(cpf); pac(cpf).agenda.push({ data: d.data, hora: l.hora, origem: l.origem, obs: l.obs });
    }
    for (const l of d.comunicados) {
      const cpf = casar(l, d.polo, d.prog, `${rot} (COMUNICADOS)`); if (!cpf) continue;
      const x = desfechoContato(l.info, l.conf);
      pac(cpf).contatos.set(d.data, textoContato(l));
      // "CONFIRMADO DIA 01/12 ÀS 07:30" na COMUNICADOS de 23/11 = agendado em 01/12, não em 23/11; se ele ficou
      // esquecido na CONFIRMADOS de 23/11, essa vaga antiga não conta (senão vira FALTOU 23/11 — 25/11/2026)
      const outra = x.tipo === 'CONFIRMADO' ? dataDoTexto(String(l.info || '').replace(/\d{1,2}:\d{2}/g, ''), d.data) : '';
      if (outra && outra !== d.data) {
        const ag = pac(cpf).agenda; for (let i = ag.length - 1; i >= 0; i--) if (ag[i].data === d.data) ag.splice(i, 1);
        ag.push({ data: outra, hora: '', origem: l.meio, obs: `confirmado para ${brCurto(outra)} na COMUNICADOS de ${brCurto(d.data)}` });
      } else if (x.tipo === 'CONFIRMADO' && !noDia.has(cpf)) pac(cpf).agenda.push({ data: d.data, hora: '', origem: l.meio, obs: 'confirmado na COMUNICADOS (sem horário na CONFIRMADOS)' });
      if (x.tipo === 'TRATAR') pac(cpf).tratar.push({ data: d.data, texto: `${brCurto(d.data)} ${x.motivo}` });
    }
  }
  // 2) Envios: cada disparo (data) = 1 tentativa
  for (const e of fontes.envios) for (const l of e.linhas) {
    if (!l.data) continue;
    const cpf = casar(l, l.polo, l.prog, `Envios ${e.nome}`); if (!cpf) continue;
    pac(cpf).disparos.set(l.data, e.nome);
  }
  // planilha do dia sem Envios da mesma data: as tentativas daquele disparo não contaram (avisa uma vez por planilha)
  const datasEnvios = new Set(fontes.envios.flatMap(e => e.linhas.map(l => l.data)));
  for (const d of fontes.dias) if (d.comunicados.length && !datasEnvios.has(d.data))
    conferir.push(['', '', d.polo, 'Planilha do dia sem a Envios do disparo: as tentativas desse dia não contaram', `${d.titulo} — mande a Envios de ${brCurto(d.data)} (node cardio-retorno.mjs envio <arquivo>)`]);

  // 3) por paciente: agendamento vigente, faltou, DISPAROS e A TRATAR
  const porCpf = {};
  for (const [cpf, p] of Object.entries(P)) {
    const r = resultados[cpf] || {};
    const conferidoEm = (r.em || '').slice(0, 10);
    const concl = r.jaRealizou ? dataDoRetorno(r.retorno) : '';
    const veio = d => (Array.isArray(r.consultas) && r.consultas.some(x => x >= d)) || (!!concl && concl >= d) ? true : Array.isArray(r.consultas) ? false : null;
    const entradas = new Map(); // chave → {iso, texto}
    for (const [d] of p.disparos) entradas.set(brCurto(d), { iso: d, texto: [brCurto(d), p.contatos.get(d)].filter(Boolean).join(' ') });
    const porDia = new Map(); for (const a of p.agenda) { const x = porDia.get(a.data); if (!x || (!x.hora && a.hora)) porDia.set(a.data, a); }
    const ultimaAgenda = [...porDia.keys()].sort().pop() || ''; // só agendamento de verdade (planilha do dia)
    // disparado para uma data que ainda não chegou = AGENDADO (horário a definir), mesmo sem confirmar — pedido de
    // 26/11/2026 ("todos os disparados são agendados e contam como 1 tentativa"; a tentativa é o próprio disparo).
    // Passada a data, quem não confirmou e não veio volta para a lista sem FALTOU. Quem já tem agendamento futuro ou
    // JÁ REALIZOU no Klingo fica como está.
    const dispFuturo = [...p.disparos.keys()].filter(d => d >= hoje).sort().pop();
    let soDisparo = false;
    if (dispFuturo && !r.jaRealizou && ![...porDia.keys()].some(x => x >= hoje)) {
      porDia.set(dispFuturo, { data: dispFuturo, hora: '', origem: 'DISPARO (HORÁRIO A DEFINIR)', obs: 'aguardando confirmação' });
      soDisparo = true;
    }
    let vigente = null; let aguardando = false; let faltas = 0;
    for (const a of [...porDia.values()].sort((x, y) => x.data.localeCompare(y.data))) {
      if (a.data >= hoje) { vigente = a; aguardando = false; continue; }
      const v = veio(a.data);
      if (v) { vigente = null; continue; } // compareceu: o Klingo decide (JÁ REALIZOU ou volta para a lista)
      if (v === false && conferidoEm >= somaDias(a.data, 2)) { entradas.set(`FALTOU ${brCurto(a.data)}`, { iso: a.data, texto: `FALTOU ${brCurto(a.data)}` }); faltas++; vigente = null; continue; }
      vigente = a; aguardando = true; // a data passou, mas o Klingo ainda não foi conferido depois dela
    }
    const agendamento = vigente ? [`${brLongo(vigente.data)}${vigente.hora ? ' ' + vigente.hora : ''}`, (vigente.origem || '').toUpperCase(),
      vigente.obs ? `obs: ${vigente.obs}` : '', aguardando ? 'já passou: aguardando conferir no Klingo' : ''].filter(Boolean).join(' · ') : '';
    // motivos de A TRATAR da planilha do dia: valem se não houver agendamento numa planilha MAIS NOVA
    const tratar = p.tratar.filter(m => !(ultimaAgenda > m.data)).map(m => m.texto);
    if (vigente && r.jaRealizou && (!concl || concl < vigente.data))
      tratar.unshift(`AGENDADO ${brCurto(vigente.data)}, MAS O KLINGO JÁ TEM A CONCLUSÃO — ${r.retorno || 'JÁ REALIZOU'}: desmarcar?`);
    // chamado (sem agendamento) depois de o Klingo já dar JÁ REALIZOU: só para conferir a regra do robô
    const ultimoContato = [...p.disparos.keys(), ...p.contatos.keys()].sort().pop() || '';
    if (!vigente && r.jaRealizou && ultimoContato && (!concl || concl < ultimoContato))
      conferir.push([nomeDe(cpf), fmtCpf(cpf), poloDeCpf(cpf), 'Chamado para o retorno, mas o Klingo já dá JÁ REALIZOU: conferir a regra do robô', `${brCurto(ultimoContato)} · ${r.retorno || ''}`]);
    // REMARCADO = contato feito: não soma tentativa além da do disparo (o texto do disparo daquele dia já mostra "REMARCADO")
    const lista = [...entradas.values()].sort((a, b) => a.iso.localeCompare(b.iso) || a.texto.localeCompare(b.texto));
    porCpf[cpf] = { agendamento, vigente: vigente ? vigente.data : '', aguardando, faltas, soDisparo, disparos: lista.map(x => x.texto), tratar };
  }
  return { porCpf, conferir, estat };
}

// resumo para o terminal
export function resumoCruzamento(c) {
  const v = Object.values(c.porCpf);
  const tent = {}; for (const x of v) { const n = x.disparos.length; if (n) tent[n] = (tent[n] || 0) + 1; }
  return [`agendados ${v.filter(x => x.agendamento && !x.aguardando).length} (${v.filter(x => x.soDisparo).length} só disparados, a confirmar)`, `aguardando conferir no Klingo ${v.filter(x => x.aguardando).length}`,
    `faltaram ${v.filter(x => x.faltas).length}`, `com motivo de A TRATAR ${v.filter(x => x.tratar.length).length}`,
    `tentativas: ${Object.entries(tent).map(([n, q]) => `${q} com ${n}`).join(', ') || 'nenhuma'}`,
    `não achados ${c.estat.naoAchados}`, `achados por nome parecido/telefone ${c.estat.porParecido}`].join(' · ');
}
