// klingo.mjs — consultas no Klingo (https://iev.klingo.app) pelo Chrome de depuração. SÓ LEITURA.
// Usa o axios do próprio app, já autenticado com o login da usuária (Bearer + X-DOMAIN=iev, base
// https://api.klingo.app/api/). Se a sessão cair (401), ela faz login de novo na aba do Klingo.
//
//   node klingo.mjs status                        a aba está aberta e logada?
//   node klingo.mjs cpf <cpf...|arquivo> [--saida x.jsonl] [--coluna CPF] [--aba NOME] [--detalhe]
//        busca cada CPF (pacientes.index) e grava 1 linha JSON por CPF; rodar de novo continua de onde parou
//   node klingo.mjs nome "<NOME COMPLETO>"        busca por nome (marca quem bate exato)
//   node klingo.mjs cpf-nome <planilha> [--gravar] [--coluna Paciente] [--data "Data Solicitação"] [--sem-agenda]
//        acha o CPF de cada paciente pelo NOME (homônimo/não achado: procura o nome na agenda do dia da planilha);
//        sem --gravar só mostra; com --gravar põe a coluna CPF logo depois do nome (tabela HTML .xls do Klingo:
//        no próprio arquivo, com backup em backup\; xlsx: grava "<nome> com CPF.xlsx")
//   node klingo.mjs paciente <id_pessoa>          cadastro completo (pacientes.show)
//   node klingo.mjs agenda <data> [fim] [--proc REGEX] [--saida x.json|x.xlsx]
//        marcações do dia em todas as agendas (agendas.index); data aaaa-mm-dd, dd/mm/aaaa ou dd/mm
//   node klingo.mjs anotacoes <id_paciente> [id_atendimento]   anotações do PEP (pep.load / marcacoes.index)
//   node klingo.mjs ligacoes <inicio> [fim] [--saida arquivo.xlsx] [--todos]
//        planilha de quem ATENDEU as ligações (procedimentos TELEMEDICINA-OCI-*), com telefone e anotação;
//        --todos inclui também quem não atendeu / ainda sem anotação (coluna RESULTADO)
//   node klingo.mjs prontuario <cpf...>           resumo do prontuário (marcações, exames pedidos, documentos, anexos)
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { argumentos, conectar, cpf11, ehPrincipal, espera, hora } from './cdp.mjs';
import { anexarJsonl, ehTabelaHtml, fmtCpf, gravarXlsx, inserirColunaHtml, lerJsonl, lerLinhas, pacientesDaEntrada, telefone } from './tabela.mjs';

// ---------- funções que rodam NA PÁGINA do Klingo (não enxergam nada do Node) ----------
async function pgStatus() {
  const el = [...document.querySelectorAll('*')].find(e => e.__vue__ && e.__vue__.axios);
  if (!el) return { logado: false, motivo: 'o app do Klingo não carregou nesta aba (recarregue a página)', url: location.href };
  try { await el.__vue__.axios.get('aql/pacientes.index?size=1&search=0&bm=1&rota=/'); return { logado: true, url: location.href }; }
  catch (e) { return { logado: false, motivo: 'API respondeu ' + (e.response ? e.response.status : e.message) + ' — faça login de novo', url: location.href }; }
}

async function pgCpfs(cpfs, paralelo) {
  const ax = [...document.querySelectorAll('*')].find(e => e.__vue__ && e.__vue__.axios)?.__vue__.axios;
  if (!ax) return { parar: 'app do Klingo não carregado na aba' };
  const dig = s => String(s || '').replace(/\D/g, '');
  const res = {}; let i = 0; let parar = null;
  const um = async cpf => {
    const r = await ax.get('aql/pacientes.index?size=100&search=' + cpf + '&bm=1&rota=/');
    const achados = (Array.isArray(r.data) ? r.data : []).filter(p => p.cadastro && dig(p.cadastro.st_cpf).padStart(11, '0') === cpf);
    return { achados: achados.length, pacientes: achados.map(p => ({
      id: p.id_pessoa, nome: p.st_nome, nasc: p.cadastro.dt_nascimento || '', mae: p.cadastro.st_nome_mae || '',
      whatsapp: p.cadastro.st_whatsapp_number || '',
      tels: (p.cadastro.telefone_cadastros || []).filter(t => !t.excluido && t.telefone && t.telefone.st_numero)
        .map(t => ({ tipo: t.telefone.ch_tipo_telefone, num: dig(t.telefone.st_numero) })),
    })) };
  };
  await Promise.all(Array.from({ length: paralelo }, async () => {
    while (i < cpfs.length && !parar) {
      const cpf = cpfs[i++];
      try { res[cpf] = await um(cpf); }
      catch (e) { const st = e.response && e.response.status; if (st === 401 || st === 403) parar = 'sessão do Klingo expirou (' + st + ') — faça login de novo'; else res[cpf] = { erro: String(st || e.message) }; }
    }
  }));
  return { res, parar };
}

async function pgNome(nome) {
  const ax = [...document.querySelectorAll('*')].find(e => e.__vue__ && e.__vue__.axios)?.__vue__.axios;
  const norm = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
  const r = await ax.get('aql/pacientes.index?size=100&search=' + encodeURIComponent(nome) + '&bm=1&rota=/');
  return (Array.isArray(r.data) ? r.data : []).filter(p => p.cadastro).map(p => ({
    id: p.id_pessoa, nome: p.st_nome, cpf: p.cadastro.st_cpf || '', nasc: p.cadastro.dt_nascimento || '', exato: norm(p.st_nome) === norm(nome),
    tels: (p.cadastro.telefone_cadastros || []).filter(t => !t.excluido && t.telefone && t.telefone.st_numero)
      .map(t => ({ tipo: t.telefone.ch_tipo_telefone, num: String(t.telefone.st_numero).replace(/\D/g, '') })),
  }));
}

// nomes -> {res: {nome: {total, exatos: [...], outros: [...]}}}; "exato" = mesmo nome sem acento/espaços extras
async function pgNomes(nomes, paralelo) {
  const ax = [...document.querySelectorAll('*')].find(e => e.__vue__ && e.__vue__.axios)?.__vue__.axios;
  if (!ax) return { parar: 'app do Klingo não carregado na aba' };
  const norm = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
  const dig = s => String(s || '').replace(/\D/g, '');
  const res = {}; let i = 0; let parar = null;
  const um = async nome => {
    const r = await ax.get('aql/pacientes.index?size=100&search=' + encodeURIComponent(nome) + '&bm=1&rota=/');
    const L = (Array.isArray(r.data) ? r.data : []).filter(p => p.cadastro);
    const m = p => ({ id: p.id_pessoa, nome: p.st_nome, cpf: dig(p.cadastro.st_cpf), nasc: p.cadastro.dt_nascimento || '',
      mae: p.cadastro.st_nome_mae || '', excluido: !!(p.excluido || p.cadastro.excluido) });
    const exatos = L.filter(p => norm(p.st_nome) === norm(nome)).map(m);
    return { total: L.length, exatos, outros: exatos.length ? [] : L.slice(0, 5).map(m) };
  };
  await Promise.all(Array.from({ length: paralelo }, async () => {
    while (i < nomes.length && !parar) {
      const nome = nomes[i++];
      try { res[nome] = await um(nome); }
      catch (e) { const st = e.response && e.response.status; if (st === 401 || st === 403) parar = 'sessão do Klingo expirou (' + st + ') — faça login de novo'; else res[nome] = { erro: String(st || e.message) }; }
    }
  }));
  return { res, parar };
}

async function pgPacientes(ids, paralelo) {
  const ax = [...document.querySelectorAll('*')].find(e => e.__vue__ && e.__vue__.axios)?.__vue__.axios;
  if (!ax) return { parar: 'app do Klingo não carregado na aba' };
  const res = {}; let i = 0; let parar = null;
  const um = async id => {
    const r = await ax.post('/aql?a=pacientes.show', { q: [{ name: 'pacientes.show', id: 'paciente', parms: { id: String(id) } }] });
    const p = r.data && r.data.paciente && r.data.paciente.data;
    if (!p) return null;
    const c = p.cadastro || {}; const e = c.endereco || {};
    return {
      id: p.id_pessoa, nome: p.st_nome, nome_social: p.st_nome_social || '', cpf: c.st_cpf || '', nasc: c.dt_nascimento || '',
      sexo: c.ch_sexo || '', mae: c.st_nome_mae || '', email: c.st_email || '', whatsapp: c.st_whatsapp_number || '',
      // telefones ficam em cadastro.telefone_cadastros[].telefone (endereco.st_numero é o número da casa!)
      tels: (c.telefone_cadastros || []).filter(t => !t.excluido && t.telefone && t.telefone.st_numero)
        .map(t => ({ tipo: t.telefone.ch_tipo_telefone, num: String(t.telefone.st_numero).replace(/\D/g, '') })),
      endereco: [e.st_logradouro, e.st_numero, e.st_complemento, e.st_bairro, e.cidade && (e.cidade.st_nome || e.cidade.st_cidade)].filter(Boolean).join(', '),
    };
  };
  await Promise.all(Array.from({ length: paralelo }, async () => {
    while (i < ids.length && !parar) {
      const id = ids[i++];
      try { res[id] = await um(id); }
      catch (e) { const st = e.response && e.response.status; if (st === 401 || st === 403) parar = 'sessão do Klingo expirou (' + st + ')'; else res[id] = { erro: String(st || e.message) }; }
    }
  }));
  return { res, parar };
}

async function pgAgenda(data) {
  const ax = [...document.querySelectorAll('*')].find(e => e.__vue__ && e.__vue__.axios)?.__vue__.axios;
  const parms = { turno: 'G', medico: '', medicos: null, group: 'none', livres: 0, status: 'T', especialidade: '', unidade_operacao: '',
    faixa_hora: 'D', recepcao: null, page: null, search: null, view_status: '', id_atendimento: null, id_fila_laudo: '', tipo_proced: 'T',
    editados: false, agora: new Date().toTimeString().slice(0, 8), te_max: '', na_recepcao: true, block_view_pacotes: false, filtro_teleatend: false, data };
  const out = [];
  for (let page = 1; page < 200; page++) {
    const r = await ax.post('/aql?a=agendas.index&page=' + page, { q: [{ name: 'agendas.index', id: 'lista', parms }], modulo: 4 });
    const L = r.data.lista.data;
    for (const a of L.agendas || []) {
      const m = a.marcacao; if (!m) continue;
      out.push({ data, hora: a.hora, id_marcacao: m.id_marcacao, id_atendimento: m.id_atendimento, id_paciente: m.id_paciente,
        paciente: m.paciente ? m.paciente.st_nome : '', cpf: m.paciente && m.paciente.cadastro ? m.paciente.cadastro.st_cpf || '' : '',
        nasc: m.paciente && m.paciente.cadastro ? m.paciente.cadastro.dt_nascimento || '' : '',
        procedimento: m.procedimento ? m.procedimento.st_procedimento : '', profissional: m.medico ? m.medico.st_nome_exibicao : '',
        status: m.item_status ? m.item_status.valor : '', estado: m.ch_estado_marcacao, unidade: m.id_unidade_operacao,
        // sinalizador da marcação (ícone na Recepção): "1 CHAMADA - ATENDIDA" = $, "2 CHAMADA ATENDIDA" = triângulo…
        sinalizador: m.sinalizador_atendimento ? m.sinalizador_atendimento.st_sinalizador_atendimento || '' : '',
        sinal_icone: m.sinalizador_atendimento ? m.sinalizador_atendimento.st_icon || '' : '',
        observacao: m.st_observacoes || '' });
    }
    const p = L.paginate || {};
    if (!(p.last_page > page)) break;
  }
  return out;
}

// itens: [{id_paciente, atendimentos: [id_atendimento...]}] -> {res: {id_atendimento: {achou, inicio, texto}}}
async function pgAnotacoes(itens, paralelo) {
  const ax = [...document.querySelectorAll('*')].find(e => e.__vue__ && e.__vue__.axios)?.__vue__.axios;
  if (!ax) return { parar: 'app do Klingo não carregado na aba' };
  const limpa = s => String(s).replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim();
  const res = {}; let i = 0; let parar = null;
  const um = async ({ id_paciente, atendimentos }) => {
    const q = await ax.post('/aql?a=pep.load', { q: [{ name: 'marcacoes.index', id: 'marcacoes', parms: { id_paciente: String(id_paciente) } }] });
    const alvo = new Set((atendimentos || []).map(String)); const todos = !alvo.size; const acc = {};
    const visita = o => {
      if (!o || typeof o !== 'object') return;
      if (Array.isArray(o)) { o.forEach(visita); return; }
      if (o.id_atendimento != null && Array.isArray(o.atendimento_procedimentos) && (todos || alvo.has(String(o.id_atendimento)))) {
        const a = acc[o.id_atendimento] || (acc[o.id_atendimento] = { inicio: o.dt_inicio || '', procs: new Set(), textos: [] });
        for (const ap of o.atendimento_procedimentos) {
          if (ap.procedimento && ap.procedimento.st_procedimento) a.procs.add(ap.procedimento.st_procedimento);
          const s = ap.anamnese && ap.anamnese.st_anamnese; if (!s) continue;
          try { for (const f of JSON.parse(s)) if (f && f.value) a.textos.push((f.label ? f.label + ': ' : '') + limpa(f.value)); }
          catch (e) { a.textos.push(limpa(s)); }
        }
      }
      for (const k in o) visita(o[k]);
    };
    visita(q.data);
    for (const id of (todos ? Object.keys(acc) : alvo)) {
      const a = acc[id];
      res[id] = a ? { achou: true, id_paciente, inicio: a.inicio, procedimentos: [...a.procs], texto: [...new Set(a.textos)].join(' | ') } : { achou: false, id_paciente, texto: '' };
    }
  };
  await Promise.all(Array.from({ length: paralelo }, async () => {
    while (i < itens.length && !parar) {
      const it = itens[i++];
      try { await um(it); }
      catch (e) { const st = e.response && e.response.status; if (st === 401 || st === 403) parar = 'sessão do Klingo expirou (' + st + ')'; else for (const id of it.atendimentos || []) res[id] = { erro: String(st || e.message) }; }
    }
  }));
  return { res, parar };
}

// CPFs -> {res: {cpf: {achado, pacientes, marc}}}: prontuário resumido (pep.load -> marcacoes.index), com o que o
// controle da cardiologia usa. Cada marcação traz: procedimento, status (item_status.valor: finalizado/concluido...),
// unidade (id_unidade_operacao: 5 = Samambaia, 3 = Sobradinho), texto da consulta, documentos emitidos (ex.: "RISCO
// CIRÚRGICO", com a conclusão no fim do texto), exames pedidos (requisicao) e anexos. Os anexos ficam em m.arquivos
// (model App\azure\marcacao) com st_titulo e temporary_url (link do S3 que vale 1 hora). CPF com 2 cadastros: junta.
async function pgProntuarios(cpfs, paralelo) {
  const ax = [...document.querySelectorAll('*')].find(e => e.__vue__ && e.__vue__.axios)?.__vue__.axios;
  if (!ax) return { parar: 'app do Klingo não carregado na aba' };
  const dig = s => String(s || '').replace(/\D/g, '');
  const limpa = s => String(s || '').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();
  const anamnese = s => { if (!s) return ''; try { return JSON.parse(s).map(f => (f && f.value ? limpa(f.value) : '')).filter(Boolean).join(' | '); } catch (e) { return limpa(s); } };
  const arq = (f, origem) => { const a = f.arquivo || f; return { id: a.id_arquivo || f.id_arquivo, titulo: a.st_titulo || '', tipo: String(a.st_tipo_arquivo || '').toLowerCase(),
    dt: a.created_at || '', kb: Math.round((a.in_tamanho || 0) / 1024), url: a.temporary_url || '', origem }; };
  const resumo = m => {
    const aps = (m.atendimento && m.atendimento.atendimento_procedimentos) || []; const st = m.item_status || {};
    return { id: m.id_marcacao, dt: m.dt_inicio || '', proc: (m.procedimento && m.procedimento.st_procedimento) || '', status: st.valor || '',
      finalizado: !!st.finalizado, estado: m.ch_estado_marcacao || '', cancelada: !!m.dt_cancelamento, uo: m.id_unidade_operacao,
      medico: (m.medico && (m.medico.st_nome_exibicao || m.medico.st_nome)) || '',
      procs: aps.map(ap => ap.procedimento && ap.procedimento.st_procedimento).filter(Boolean),
      // começo (HDA) + fim (HD/CONDUTA, onde fica a decisão do médico)
      texto: ((t) => (t.length > 2000 ? t.slice(0, 800) + ' … ' + t.slice(-1200) : t))(aps.map(ap => anamnese(ap.anamnese && ap.anamnese.st_anamnese)).filter(Boolean).join(' || ')),
      docs: aps.flatMap(ap => ((ap.anamnese && ap.anamnese.documentos) || []).map(d => ({ titulo: d.st_titulo || '', modelo: d.id_modelo_documento, texto: limpa(d.st_descricao).slice(-1200) }))),
      pedidos: aps.flatMap(ap => ((ap.anamnese && ap.anamnese.requisicao) || []).flatMap(rq => (rq.items || []).map(it => (it.item && it.item.st_procedimento) || ''))).filter(Boolean),
      arquivos: [...(m.arquivos || []).map(f => arq(f, 'marcacao')), ...aps.flatMap(ap => ((ap.anamnese && ap.anamnese.arquivos) || []).map(f => arq(f, 'anamnese')))],
    };
  };
  const res = {}; let i = 0; let parar = null;
  const um = async cpf => {
    const r = await ax.get('aql/pacientes.index?size=100&search=' + cpf + '&bm=1&rota=/');
    const ps = (Array.isArray(r.data) ? r.data : []).filter(p => p.cadastro && dig(p.cadastro.st_cpf).padStart(11, '0') === cpf && !p.excluido);
    if (!ps.length) return { achado: false };
    const marc = [];
    for (const p of ps) {
      const q = await ax.post('/aql?a=pep.load', { q: [{ name: 'marcacoes.index', id: 'marcacoes', parms: { id_paciente: String(p.id_pessoa) } }] });
      for (const m of (q.data && q.data.marcacoes && q.data.marcacoes.data) || []) marc.push(resumo(m));
    }
    return { achado: true, marc, pacientes: ps.map(p => ({ id: p.id_pessoa, nome: p.st_nome, nasc: p.cadastro.dt_nascimento || '', whatsapp: p.cadastro.st_whatsapp_number || '',
      tels: (p.cadastro.telefone_cadastros || []).filter(t => !t.excluido && t.telefone && t.telefone.st_numero).map(t => ({ tipo: t.telefone.ch_tipo_telefone, num: dig(t.telefone.st_numero) })) })) };
  };
  await Promise.all(Array.from({ length: paralelo }, async () => {
    while (i < cpfs.length && !parar) {
      const cpf = cpfs[i++];
      try { res[cpf] = await um(cpf); }
      catch (e) { const st = e.response && e.response.status; if (st === 401 || st === 403) parar = 'sessão do Klingo expirou (' + st + ') — faça login de novo'; else res[cpf] = { erro: String(st || e.message) }; }
    }
  }));
  return { res, parar };
}

// preenche a tela de login do Klingo (campos login-username / login-userpassword) e clica em ENTRAR
async function pgLogin(usuario, senha) {
  const u = document.querySelector('input[name="login-username"]'); const s = document.querySelector('input[name="login-userpassword"]');
  if (!u || !s) return { erro: 'a tela de login do Klingo não apareceu' };
  const setar = (el, v) => { Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(el, v); el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true })); };
  setar(u, usuario); setar(s, senha);
  const b = [...document.querySelectorAll('button')].find(x => /ENTRAR/i.test(x.textContent));
  if (!b) return { erro: 'botão ENTRAR não encontrado' };
  b.click();
  return { ok: true };
}

// ---------- login automático (pedido de 10/11/2026, para o robô rodar sozinho) ----------
// Credenciais: variáveis KLINGO_USUARIO/KLINGO_SENHA ou o arquivo salvo por salvar-login-klingo.cmd
// (%LOCALAPPDATA%\iev-navegador\klingo-login.xml: PSCredential criptografada pelo Windows/DPAPI — só o mesmo usuário do
// Windows, neste computador, consegue abrir). A senha nunca é impressa, registrada em log nem gravada em outro lugar.
export const ARQ_LOGIN = path.join(process.env.LOCALAPPDATA || os.tmpdir(), 'iev-navegador', 'klingo-login.xml');
function credenciais() {
  if (process.env.KLINGO_USUARIO && process.env.KLINGO_SENHA) return { usuario: process.env.KLINGO_USUARIO, senha: process.env.KLINGO_SENHA };
  if (!fs.existsSync(ARQ_LOGIN)) return null;
  const cmd = `[Console]::OutputEncoding = [Text.Encoding]::UTF8; $c = Import-Clixml -LiteralPath '${ARQ_LOGIN.replace(/'/g, "''")}'; [Console]::Out.Write($c.UserName + [char]10 + $c.GetNetworkCredential().Password)`;
  const saida = execFileSync('powershell', ['-NoProfile', '-NonInteractive', '-Command', cmd], { encoding: 'utf8', windowsHide: true });
  const i = saida.indexOf('\n');
  return i > 0 ? { usuario: saida.slice(0, i).trim(), senha: saida.slice(i + 1) } : null;
}

// ---------- API para outros scripts ----------
export async function abrirKlingo() {
  const c = await conectar('klingo', { abrirSeFaltar: true });
  let st = await c.avaliar(pgStatus);
  if (st.logado) return c;
  const cred = credenciais();
  if (!cred) { c.fechar(); throw new Error('Klingo não está logado: ' + st.motivo + ' (para o robô entrar sozinho: salvar-login-klingo.cmd)'); }
  console.log(`${hora()} Klingo fora do ar para o robô (${st.motivo}): fazendo o login automático…`);
  await c.send('Page.navigate', { url: 'https://iev.klingo.app/#/' }); await espera(7000);
  const r = await c.avaliar(pgLogin, cred.usuario, cred.senha);
  if (r.erro) { c.fechar(); throw new Error('login automático: ' + r.erro); }
  for (let i = 0; i < 10 && !st.logado; i++) { await espera(2000); try { st = await c.avaliar(pgStatus); } catch { /* a página está trocando */ } }
  if (!st.logado) { c.fechar(); throw new Error('o login automático não funcionou (senha mudou? o Klingo pediu código?) — entre à mão na aba do Klingo'); }
  console.log(`${hora()} Klingo: login automático feito`);
  return c;
}

// Busca CPFs em lotes, gravando cada resultado no jsonl (retoma). Devolve {cpf: resultado}.
export async function buscarCpfs(c, cpfs, { saida, detalhe = false, paralelo = 4, nomes = {} } = {}) {
  const feitos = Object.fromEntries(lerJsonl(saida).filter(x => x.cpf).map(x => [x.cpf, x]));
  const faltam = [...new Set(cpfs)].filter(x => x && !feitos[x]);
  if (Object.keys(feitos).length) console.log(`Klingo: ${Object.keys(feitos).length} CPFs já consultados em ${path.basename(saida)}; faltam ${faltam.length}`);
  for (let k = 0; k < faltam.length; k += 100) {
    const lote = faltam.slice(k, k + 100);
    const { res = {}, parar } = await c.avaliar(pgCpfs, lote, paralelo);
    for (const [cpf, r] of Object.entries(res)) {
      if (r.erro) { console.log('  erro', cpf, r.erro); continue; }
      const linha = { cpf, nome_entrada: nomes[cpf] || '', ...r };
      anexarJsonl(saida, linha); feitos[cpf] = linha;
      if (detalhe) console.log(' ', cpf, nomes[cpf] || '', '->', r.achados ? r.pacientes.map(p => p.tels.map(t => telefone(t.num).fmt).join(' / ') || 'sem telefone').join(' || ') : 'NÃO ENCONTRADO');
    }
    console.log(`${hora()} Klingo: ${Math.min(k + 100, faltam.length)}/${faltam.length}`);
    if (parar) throw new Error(parar);
  }
  return feitos;
}

export async function buscarNome(c, nome) { return c.avaliar(pgNome, nome); }

// Busca vários nomes (pacientes.index), gravando cada resultado no jsonl (retoma). Devolve {nome: resultado}.
export async function buscarNomes(c, nomes, { saida, paralelo = 4 } = {}) {
  const feitos = Object.fromEntries(lerJsonl(saida).filter(x => x.nome).map(x => [x.nome, x]));
  const faltam = [...new Set(nomes)].filter(x => x && !feitos[x]);
  if (Object.keys(feitos).length) console.log(`Klingo: ${Object.keys(feitos).length} nomes já consultados em ${path.basename(saida)}; faltam ${faltam.length}`);
  for (let k = 0; k < faltam.length; k += 50) {
    const { res = {}, parar } = await c.avaliar(pgNomes, faltam.slice(k, k + 50), paralelo);
    for (const [nome, r] of Object.entries(res)) {
      if (r.erro) { console.log('  erro', nome, r.erro); continue; }
      const linha = { nome, ...r }; anexarJsonl(saida, linha); feitos[nome] = linha;
    }
    console.log(`${hora()} Klingo: ${Math.min(k + 50, faltam.length)}/${faltam.length} nomes`);
    if (parar) throw new Error(parar);
  }
  return feitos;
}

export async function pacientes(c, ids, paralelo = 4) {
  const tudo = {};
  for (let k = 0; k < ids.length; k += 100) {
    const { res = {}, parar } = await c.avaliar(pgPacientes, ids.slice(k, k + 100), paralelo);
    Object.assign(tudo, res);
    if (parar) throw new Error(parar);
  }
  return tudo;
}

export async function agenda(c, data) { return c.avaliar(pgAgenda, data); }

// Prontuários resumidos por CPF (ver pgProntuarios). Lotes de 25; erro 401/403 para tudo (sessão caiu).
export async function prontuarios(c, cpfs, { paralelo = 4, aoLote } = {}) {
  const tudo = {};
  for (let k = 0; k < cpfs.length; k += 25) {
    const { res = {}, parar } = await c.avaliar(pgProntuarios, cpfs.slice(k, k + 25), paralelo);
    Object.assign(tudo, res);
    if (aoLote) await aoLote(res, Math.min(k + 25, cpfs.length));
    if (parar) throw new Error(parar);
  }
  return tudo;
}

export async function anotacoes(c, itens, paralelo = 4) {
  const tudo = {};
  for (let k = 0; k < itens.length; k += 60) {
    const { res = {}, parar } = await c.avaliar(pgAnotacoes, itens.slice(k, k + 60), paralelo);
    Object.assign(tudo, res);
    if (parar) throw new Error(parar);
  }
  return tudo;
}

// ---------- datas ----------
export function dataIso(s) {
  const t = String(s || '').trim();
  let m = t.match(/^(\d{4})-(\d{2})-(\d{2})$/); if (m) return t;
  m = t.match(/^(\d{1,2})[/-](\d{1,2})(?:[/-](\d{4}))?$/);
  if (m) return `${m[3] || new Date().getFullYear()}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  throw new Error('data inválida: ' + s + ' (use aaaa-mm-dd ou dd/mm/aaaa)');
}
export function dias(ini, fim = ini) {
  const out = [];
  for (let d = new Date(dataIso(ini) + 'T12:00:00'); d <= new Date(dataIso(fim) + 'T12:00:00'); d.setDate(d.getDate() + 1)) out.push(d.toISOString().slice(0, 10));
  return out;
}
const br = iso => iso.split('-').reverse().join('/');

// Regra validada com a planilha de 21/08/2026 (8 atenderam): tem "atendeu"/"atendido" e não tem "não atendeu".
export const atendeu = t => /atendeu|atendido/i.test(t) && !/n[ãa]o\s+atendeu|n[ãa]o\s+(foi\s+)?atendid/i.test(t);

// ---------- linha de comando ----------
async function principal() {
  const [cmd, ...resto] = process.argv.slice(2);
  const { pos, op } = argumentos(resto);
  if (!cmd || cmd === 'ajuda') { console.log(fs.readFileSync(new URL(import.meta.url), 'utf8').split('\n').filter(l => l.startsWith('//')).join('\n')); return; }
  if (cmd === 'status') {
    const c = await conectar('klingo');
    try { console.log(JSON.stringify(await c.avaliar(pgStatus))); } finally { c.fechar(); }
    return;
  }
  const c = await abrirKlingo();
  try {
    if (cmd === 'cpf') {
      const lista = pacientesDaEntrada(pos, op);
      const nomes = Object.fromEntries(lista.filter(p => p.cpf).map(p => [p.cpf, p.nome]));
      const saida = path.resolve(op.saida || 'klingo-telefones.jsonl');
      const r = await buscarCpfs(c, lista.map(p => p.cpf).filter(Boolean), { saida, detalhe: !!op.detalhe, nomes });
      const v = Object.values(r);
      console.log(`fim: ${v.length} CPFs | encontrados ${v.filter(x => x.achados).length} | não encontrados ${v.filter(x => !x.achados).length}`
        + ` | sem telefone ${v.filter(x => x.achados && !x.pacientes.some(p => p.tels.length)).length} -> ${saida}`);
    } else if (cmd === 'nome') {
      for (const p of await buscarNome(c, pos.join(' '))) console.log(p.exato ? 'EXATO' : '     ', p.id, p.nome, fmtCpf(p.cpf), p.nasc, '|', p.tels.map(t => telefone(t.num).fmt).join(' / '));
    } else if (cmd === 'paciente') {
      console.log(JSON.stringify(await pacientes(c, pos), null, 1));
    } else if (cmd === 'anotacoes') {
      console.log(JSON.stringify(await anotacoes(c, [{ id_paciente: pos[0], atendimentos: pos.slice(1) }]), null, 1));
    } else if (cmd === 'agenda') {
      const re = op.proc ? new RegExp(op.proc, 'i') : null;
      let linhas = [];
      for (const d of dias(pos[0], pos[1] || pos[0])) {
        const l = (await agenda(c, d)).filter(x => !re || re.test(x.procedimento));
        console.log(`${br(d)}: ${l.length} marcações`); linhas.push(...l);
      }
      const porProc = {}; for (const x of linhas) porProc[x.procedimento] = (porProc[x.procedimento] || 0) + 1;
      console.log(Object.entries(porProc).sort((a, b) => b[1] - a[1]).map(([k, n]) => `${String(n).padStart(5)}  ${k}`).join('\n'));
      if (op.saida && /\.xlsx$/i.test(op.saida)) {
        const cols = ['data', 'hora', 'paciente', 'cpf', 'procedimento', 'profissional', 'status', 'estado', 'id_paciente', 'id_atendimento', 'id_marcacao', 'unidade'];
        console.log('salvo', gravarXlsx(op.saida, [{ nome: 'Agenda', colunas: cols.map(x => x.toUpperCase()), linhas: linhas.map(x => cols.map(k => (k === 'data' ? br(x[k]) : k === 'cpf' ? fmtCpf(x[k]) : String(x[k] ?? '')))) }]));
      } else if (op.saida) { fs.writeFileSync(op.saida, JSON.stringify(linhas, null, 1)); console.log('salvo', op.saida); }
    } else if (cmd === 'ligacoes') {
      await ligacoes(c, dataIso(pos[0]), dataIso(pos[1] || pos[0]), op);
    } else if (cmd === 'cpf-nome') {
      await cpfPorNome(c, pos[0], op);
    } else if (cmd === 'prontuario') {
      const r = await prontuarios(c, pos.map(cpf11).filter(Boolean));
      for (const [cpf, p] of Object.entries(r)) {
        console.log(`\n${fmtCpf(cpf)} ${p.achado ? p.pacientes.map(x => `${x.nome} (id ${x.id})`).join(' + ') : p.erro || 'NÃO ENCONTRADO'}`);
        for (const m of (p.marc || []).sort((a, b) => a.dt.localeCompare(b.dt))) {
          console.log(`  ${m.dt.slice(0, 16)} ${m.proc} | ${m.status}${m.cancelada ? ' (CANCELADA)' : ''} | unidade ${m.uo} | ${m.medico}`);
          if (m.pedidos.length) console.log(`      pedidos: ${m.pedidos.join(', ')}`);
          for (const d of m.docs) console.log(`      documento "${d.titulo}": …${d.texto.slice(-160)}`);
          for (const a of m.arquivos) console.log(`      anexo: ${a.titulo} (${a.tipo}, ${a.kb} KB, ${a.dt.slice(0, 10)})`);
        }
      }
    } else throw new Error('comando desconhecido: ' + cmd + ' (node klingo.mjs ajuda)');
  } finally { c.fechar(); }
}

async function ligacoes(c, ini, fim, op) {
  const linhas = [];
  for (const d of dias(ini, fim)) {
    const tele = (await agenda(c, d)).filter(x => /^TELEMEDICINA-OCI/i.test(x.procedimento));
    const porPac = {};
    for (const x of tele) if (x.id_atendimento) (porPac[x.id_paciente] ||= []).push(x.id_atendimento);
    const anot = await anotacoes(c, Object.entries(porPac).map(([id_paciente, atendimentos]) => ({ id_paciente, atendimentos })));
    let at = 0; let nao = 0; let sem = 0;
    for (const x of tele) {
      const t = (anot[x.id_atendimento] || {}).texto || '';
      x.anotacao = t.replace(/^Anotações:\s*/i, '');
      x.resultado = !t ? 'Sem anotação' : atendeu(t) ? 'Atendeu' : 'Não atendeu';
      if (x.resultado === 'Atendeu') at++; else if (t) nao++; else sem++;
      linhas.push(x);
    }
    console.log(`${br(d)}: ${tele.length} ligações (TELEMEDICINA-OCI) | atenderam ${at} | não atenderam/outros ${nao} | sem anotação ${sem}`);
  }
  const sai = op.todos ? linhas : linhas.filter(x => x.resultado === 'Atendeu');
  const tel = await pacientes(c, [...new Set(sai.map(x => x.id_paciente))]);
  const tels = id => (tel[id]?.tels || []).map(t => telefone(t.num)).filter(t => t.valido)
    .sort((a, b) => b.celular - a.celular).map(t => t.fmt).filter((v, i, a) => a.indexOf(v) === i).join(' / ');
  sai.sort((a, b) => (a.data + a.hora).localeCompare(b.data + b.hora));
  const cols = ['DATA AGENDA', 'HORA', ...(op.todos ? ['RESULTADO'] : []), 'PACIENTE', 'CPF', 'TELEFONE', 'PROCEDIMENTO', 'PROFISSIONAL', 'DATA DA LIGAÇÃO', 'ANOTAÇÃO'];
  const corpo = sai.map(x => [br(x.data), x.hora, ...(op.todos ? [x.resultado] : []), x.paciente, fmtCpf(x.cpf), tels(x.id_paciente), x.procedimento, x.profissional,
    (x.anotacao.match(/dia (\d{2}\/\d{2}\/\d{4})/) || [])[1] || '', x.anotacao]);
  const nome = op.saida || `Ligacoes_Atendidas_${br(ini).replace(/\//g, '-')}${fim !== ini ? '_a_' + br(fim).replace(/\//g, '-') : ''}.xlsx`;
  const larguras = [13, 7, ...(op.todos ? [14] : []), 42, 16, 18, 30, 26, 16, 90];
  console.log(`${sai.length} linhas -> ${gravarXlsx(nome, [{ nome: op.todos ? 'Ligações' : 'Atenderam', colunas: cols, linhas: corpo, larguras, quebrar: ['ANOTAÇÃO'] }])}`);
}

// ---------- CPF pelo nome do paciente (ex.: exportações do Klingo sem CPF) ----------
export const N = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
const fmtNasc = s => (s ? String(s).slice(0, 10).split('-').reverse().join('/') : '');
function distancia(a, b) { // Levenshtein
  let ant = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    const at = [i];
    for (let j = 1; j <= b.length; j++) at[j] = Math.min(ant[j] + 1, at[j - 1] + 1, ant[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    ant = at;
  }
  return ant[b.length];
}
export const parecido = (a, b) => a.replace(/(.)\1+/g, '$1') === b.replace(/(.)\1+/g, '$1') || (Math.min(a.length, b.length) >= 12 && distancia(a, b) <= 2);

export function resolverNome(r) {
  if (!r) return { cpf: '', motivo: 'não consultado', opcoes: [] };
  const ativos = r.exatos.filter(p => !p.excluido);
  const lista = ativos.length ? ativos : r.exatos;
  const cpfs = [...new Set(lista.map(p => cpf11(p.cpf)).filter(Boolean))];
  if (cpfs.length === 1) return { cpf: cpfs[0], motivo: '', opcoes: lista };
  if (cpfs.length > 1) return { cpf: '', motivo: `${cpfs.length} homônimos`, opcoes: lista };
  if (lista.length) return { cpf: '', motivo: 'cadastro sem CPF', opcoes: lista };
  return { cpf: '', motivo: 'não encontrado', opcoes: r.outros || [] };
}

async function cpfPorNome(c, arquivo, op) {
  if (!arquivo || !fs.existsSync(arquivo)) throw new Error('informe a planilha: node klingo.mjs cpf-nome <planilha> [--gravar]');
  const ext = path.extname(arquivo);
  const linhas = lerLinhas(arquivo, { aba: op.aba });
  const h = linhas.slice(0, 20).findIndex(l => l.some(x => /^(PACIENTE|NOME)\b/.test(N(x))));
  if (h < 0) throw new Error('não achei o cabeçalho com a coluna Paciente/Nome');
  const tit = linhas[h].map(N);
  const iNome = op.coluna ? tit.indexOf(N(op.coluna))
    : [tit.findIndex(t => /^PACIENTE\b/.test(t)), tit.findIndex(t => /^NOME\b/.test(t) && !/MAE|SOCIAL|MEDICO/.test(t))].find(i => i >= 0) ?? -1;
  if (iNome < 0) throw new Error('coluna do nome não encontrada' + (op.coluna ? ': ' + op.coluna : ''));
  if (tit.includes('CPF') && !op.forcar) throw new Error('a planilha já tem coluna CPF (use --forcar para buscar mesmo assim)');
  const iData = op.data ? tit.indexOf(N(op.data)) : tit.findIndex(t => /^DATA\b/.test(t));
  const corpo = [];
  for (let r = h + 1; r < linhas.length; r++) {
    const nome = String(linhas[r][iNome] ?? '').replace(/\s+/g, ' ').trim();
    if (nome) corpo.push({ r, nome, chave: N(nome), data: iData >= 0 ? String(linhas[r][iData] ?? '').trim() : '' });
  }
  const busca = {}; for (const x of corpo) busca[x.chave] ||= x.nome;
  console.log(`${corpo.length} pacientes em ${path.basename(arquivo)} (nome: "${linhas[h][iNome]}"${iData >= 0 ? `, data: "${linhas[h][iData]}"` : ''}); ${Object.keys(busca).length} nomes diferentes`);
  const base = path.basename(arquivo, ext);
  const cache = path.resolve(op.saida || path.join(process.env.LOCALAPPDATA || os.tmpdir(), 'iev-navegador', 'cpf-nome', base + '.jsonl'));
  fs.mkdirSync(path.dirname(cache), { recursive: true });
  const achados = await buscarNomes(c, Object.values(busca), { saida: cache });

  // sem CPF único pelo nome (homônimos / não achou): procura o mesmo nome na agenda do dia da planilha
  const porDia = {};
  for (const x of corpo) {
    Object.assign(x, resolverNome(achados[busca[x.chave]]));
    if (x.cpf || !x.data || op['sem-agenda']) continue;
    let iso; try { iso = dataIso(x.data.slice(0, 10)); } catch { continue; }
    if (!porDia[iso]) { porDia[iso] = await agenda(c, iso); console.log(`${hora()} agenda de ${br(iso)}: ${porDia[iso].length} marcações`); }
    let m = porDia[iso].filter(a => N(a.paciente) === x.chave && cpf11(a.cpf));
    // não achou pelo nome: aceita grafia parecida no mesmo dia (RITTA x RITA, 1-2 letras trocadas)
    if (!m.length && x.motivo === 'não encontrado') m = porDia[iso].filter(a => cpf11(a.cpf) && parecido(N(a.paciente), x.chave));
    const cpfs = [...new Set(m.map(a => cpf11(a.cpf)))];
    if (cpfs.length === 1) {
      const nk = N(m[0].paciente);
      x.cpf = cpfs[0]; x.via = `agenda de ${br(iso)} (${x.motivo}${nk !== x.chave ? '; no Klingo: ' + m[0].paciente : ''})`; x.motivo = '';
    }
  }

  const valor = x => (x.cpf ? fmtCpf(x.cpf) : x.motivo === 'não encontrado' ? 'NÃO ENCONTRADO' : x.motivo === 'cadastro sem CPF' ? 'SEM CPF NO KLINGO' : `VERIFICAR (${x.motivo})`);
  const ok = corpo.filter(x => x.cpf);
  console.log(`\nCPF encontrado: ${ok.length}/${corpo.length} linhas (${ok.filter(x => x.via).length} pela agenda do dia)`);
  for (const x of ok.filter(x => x.via)) console.log(`  linha ${x.r + 1}: ${x.nome} -> ${fmtCpf(x.cpf)} pela ${x.via}`);
  for (const x of corpo.filter(x => !x.cpf)) {
    console.log(`  linha ${x.r + 1}: ${x.nome} ${x.data} -> ${valor(x)}`);
    for (const p of x.opcoes) console.log(`      ${p.nome} | CPF ${fmtCpf(p.cpf) || '-'} | nasc ${fmtNasc(p.nasc)} | mãe ${p.mae || '-'} | id ${p.id}${p.excluido ? ' | EXCLUÍDO' : ''}`);
  }
  fs.writeFileSync(cache.replace(/\.jsonl$/, '') + '.resultado.json', JSON.stringify(corpo, null, 1));

  if (!op.gravar) { console.log('\n(nada gravado na planilha: rode de novo com --gravar)'); return; }
  const valores = []; valores[h] = 'CPF'; for (const x of corpo) valores[x.r] = valor(x);
  const texto = fs.readFileSync(arquivo, 'utf8');
  if (ehTabelaHtml(texto)) {
    const d = new Date(); const p2 = n => String(n).padStart(2, '0');
    const bak = path.join(path.dirname(arquivo), 'backup', `${base} (antes do CPF ${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())} ${p2(d.getHours())}h${p2(d.getMinutes())})${ext}`);
    fs.mkdirSync(path.dirname(bak), { recursive: true }); fs.copyFileSync(arquivo, bak);
    fs.writeFileSync(arquivo, inserirColunaHtml(texto, iNome, valores));
    console.log(`coluna CPF inserida depois de "${linhas[h][iNome]}" em ${arquivo}\nbackup: ${bak}`);
  } else {
    const out = path.join(path.dirname(arquivo), `${base} com CPF.xlsx`);
    const ins = (l, v) => [...l.slice(0, iNome + 1), v, ...l.slice(iNome + 1)];
    gravarXlsx(out, [{ nome: 'Planilha', colunas: ins(linhas[h], 'CPF'), linhas: linhas.slice(h + 1).map((l, k) => ins(l, valores[h + 1 + k] ?? '')) }]);
    console.log('salvo', out);
  }
}

if (ehPrincipal(import.meta.url)) principal().catch(e => { console.error('ERRO:', e.message); process.exitCode = 1; setTimeout(() => process.exit(1), 3000).unref(); });
