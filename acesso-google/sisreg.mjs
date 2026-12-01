// sisreg.mjs — consultas no SISREG III (https://sisregiii.saude.gov.br) pelo Chrome de depuração. SÓ LEITURA.
// Login: a usuária entra com o operador dela na aba do SISREG; o script só usa essa sessão.
// LIMITE: acima de ~500 requisições/hora por operador o SISREG bloqueia e pede verificação humana.
// Por isso as consultas têm 8 s de intervalo e nunca passam de 450 numa janela de 1 hora, somando todas
// as execuções (registro em %LOCALAPPDATA%\iev-navegador\sisreg-consultas.json). Se aparecer o aviso de
// bloqueio ou a sessão cair, o script para — quem resolve a verificação/login é a usuária.
//
//   node sisreg.mjs status                     a aba está aberta e logada? (gasta 1 requisição)
//   node sisreg.mjs cpf <cpf...|arquivo> [--saida x.jsonl] [--coluna CPF] [--aba NOME] [--detalhe]
//                       [--intervalo 8] [--max-hora 450] [--esperar]
//        telefones do cadastro do paciente (tela SOLICITAR: POST /cgi-bin/cadweb50, etapa DETALHAR);
//        1 linha JSON por CPF; rodar de novo continua de onde parou. Sem --esperar, para quando bater o
//        limite da hora e diz quando dá para continuar; com --esperar, aguarda sozinho.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { argumentos, conectar, ehPrincipal, espera, hora, so } from './cdp.mjs';
import { anexarJsonl, lerJsonl, pacientesDaEntrada, telefone } from './tabela.mjs';

const REGISTRO = process.env.IEV_SISREG_REGISTRO || path.join(process.env.LOCALAPPDATA || os.tmpdir(), 'iev-navegador', 'sisreg-consultas.json');

// ---------- funções que rodam NA PÁGINA do SISREG ----------
async function pgStatus() {
  const r = await fetch('/cgi-bin/index', { credentials: 'include' });
  const html = new TextDecoder('iso-8859-1').decode(await r.arrayBuffer());
  const d = new DOMParser().parseFromString(html, 'text/html');
  const txt = (d.body ? d.body.textContent : '').replace(/\s+/g, ' ').trim();
  if (/grande quantidade de requisi/i.test(txt)) return { logado: true, bloqueio: true, url: location.href };
  const login = !!d.querySelector('input[type=password]');
  return { logado: !login, url: location.href, trecho: txt.slice(0, 150) };
}

// htmlTeste: só para testar o leitor sem consultar o SISREG
export async function pgCadastro(cpf, htmlTeste) {
  let html = htmlTeste;
  if (!html) {
    const corpo = new URLSearchParams({ nu_cns: cpf, nome_paciente: '', nome_mae: '', dt_nascimento: '', uf_nasc: '', mun_nasc: '', uf_res: '',
      mun_res: '', sexo: '', etapa: 'DETALHAR', url: '/cgi-bin/marcar', standalone: '' });
    const r = await fetch('/cgi-bin/cadweb50?url=/cgi-bin/marcar', { method: 'POST', body: corpo, credentials: 'include' });
    html = new TextDecoder('iso-8859-1').decode(await r.arrayBuffer());
  }
  const d = new DOMParser().parseFromString(html, 'text/html');
  d.querySelectorAll('script, style').forEach(s => s.remove());
  const txt = (d.body ? d.body.textContent : '').replace(/\s+/g, ' ').trim();
  if (/grande quantidade de requisi/i.test(txt)) return { bloqueio: true };
  if (d.querySelector('input[type=password]')) return { sessao: true };
  // erro do próprio SISREG (visto em 2026-11-06, até pela tela, com o operador logado): NÃO é "sem telefone"
  if (/erro inesperado|banco local|tente novamente/i.test(txt)) return { erroSisreg: txt.replace(/^.*?Processando\.*\s*/i, '').slice(0, 200) };
  if (!/CONSULTA AO CADASTRO/i.test(txt)) return { inesperado: txt.slice(0, 300) };
  const linhas = [...d.querySelectorAll('tr')].map(tr => [...tr.children].map(td => td.textContent.replace(/\s+/g, ' ').trim()));
  // telefones: linhas da tabela com 3 células [tipo, (DDD), número] — formato validado em 2026-11-03
  let tels = linhas.filter(c => c.length === 3 && /^\(\d{2}\)$/.test(c[1])).map(c => ({ tipo: c[0], num: c[1] + ' ' + c[2] }));
  if (!tels.length) { // plano B: texto corrido (formato usado em 2026-11-04)
    const parte = (txt.split('Telefone(s):')[1] || '').split('Documentos:')[0];
    tels = [...parte.matchAll(/([A-ZÇÃÉÁÍÓÚ]{3,})\s*\((\d{2})\)\s*([\d-]{8,10})/g)].map(m => ({ tipo: m[1], num: '(' + m[2] + ') ' + m[3] }));
  }
  if (!tels.length) {
    if (/n[ãa]o (foi )?encontrad|nenhum (registro|paciente|usu[áa]rio)/i.test(txt)) return { tels: [], naoEncontrado: true };
    // página de resultado de verdade tem a parte de telefones, mesmo vazia; sem ela, não dá para afirmar "sem telefone"
    if (!/telefone/i.test(txt)) return { inesperado: txt.slice(0, 300) };
  }
  // demais campos: "Rótulo:" com o valor na mesma célula, na célula ao lado ou na linha de baixo
  const campos = {};
  for (let i = 0; i < linhas.length; i++) for (let j = 0; j < linhas[i].length; j++) {
    const m = linhas[i][j].match(/^([^:]{2,40}):\s*(.*)$/); if (!m) continue;
    let v = m[2];
    if (!v && linhas[i][j + 1] !== undefined && !/:\s*$/.test(linhas[i][j + 1])) v = linhas[i][j + 1];
    if (!v && linhas[i + 1] && linhas[i + 1][j] !== undefined && !/:\s*$/.test(linhas[i + 1][j])) v = linhas[i + 1][j];
    if (v && !(m[1] in campos)) campos[m[1]] = v;
  }
  const campo = re => { const k = Object.keys(campos).find(x => re.test(x)); return k ? campos[k] : ''; };
  // nascimento vem como "dd/mm/aaaa (NN anos)": fica só a data
  const kNasc = Object.keys(campos).find(k => /nascimento/i.test(k) && /\d{2}\/\d{2}\/\d{4}/.test(campos[k]));
  const nasc = kNasc ? campos[kNasc].match(/\d{2}\/\d{2}\/\d{4}/)[0] : '';
  return { tels, nome: campo(/^nome( do (paciente|usu[aá]rio))?$/i), mae: campo(/m[ãa]e/i), nasc, cns: campo(/^cns/i) };
}

// CONSULTA AMB > SOLICITAÇÕES (gerenciador_solicitacao) com o CNS: todas as solicitações do paciente, de qualquer
// unidade (o SISREG acha pelos outros CNS do paciente também). Com CNS a tela não usa período nem "itens por página";
// em 06/11/2026 vieram 65 numa página só. Páginas em UTF-8 (o texto fixo vem em entidades HTML).
export async function pgSolicitacoes(cns, pagina, htmlTeste) {
  let html = htmlTeste;
  if (!html) {
    const q = new URLSearchParams({ etapa: 'LISTAR_SOLICITACOES', cns_paciente: cns, cnes_solicitante: '', cnes_executante: '', co_proc_unificado: '',
      co_pa_interno: '', ds_procedimento: '', dt_inicial: '', dt_final: '', co_seq_solicitacao: '', ordenacao: '2', pagina: String(pagina || 0) });
    const buf = await (await fetch('/cgi-bin/gerenciador_solicitacao?' + q, { credentials: 'include' })).arrayBuffer();
    html = new TextDecoder('utf-8').decode(buf);
    if (html.includes('�')) html = new TextDecoder('windows-1252').decode(buf);
  }
  const d = new DOMParser().parseFromString(html, 'text/html');
  d.querySelectorAll('script, style').forEach(s => s.remove());
  const txt = (d.body ? d.body.textContent : '').replace(/\s+/g, ' ').trim();
  if (/grande quantidade de requisi/i.test(txt)) return { bloqueio: true };
  if (d.querySelector('input[type=password]')) return { sessao: true };
  if (/erro inesperado|banco local|tente novamente/i.test(txt)) return { erroSisreg: txt.replace(/^.*?Processando\.*\s*/i, '').slice(0, 200) };
  const m = txt.match(/RETORNADAS\s*\((\d+)\)/i);
  const trs = [...d.querySelectorAll('tr')].filter(tr => /visualizaFicha\(/.test(tr.getAttribute('onclick') || ''));
  if (!m && !trs.length) {
    if (/nenhum|n[ãa]o (foi|foram) encontrad/i.test(txt) && /CONSULTA DE SOLICITA/i.test(txt)) return { total: 0, lista: [] };
    return { inesperado: txt.slice(0, 300) };
  }
  const lista = trs.map(tr => {
    const t = [...tr.children]; const v = i => (t[i] ? t[i].textContent.replace(/\s+/g, ' ').trim() : '');
    return { codigo: v(0), data: v(1), risco: t[2] ? t[2].getAttribute('title') || '' : '', paciente: v(3),
      cns: ((t[3] && t[3].getAttribute('title') || '').match(/CNS:\s*(\d+)/) || [])[1] || '', municipio: v(5), procedimento: v(7), cid: v(8),
      solicitante: v(9), executante: v(10), dataExec: v(11), situacao: v(12) };
  });
  return { total: m ? +m[1] : lista.length, lista };
}

// Ficha da solicitação (o clique na linha: etapa VISUALIZAR_FICHA). Rótulos numa linha da tabela e valores na de baixo.
export async function pgFicha(codigo, htmlTeste) {
  let html = htmlTeste;
  if (!html) {
    const buf = await (await fetch('/cgi-bin/gerenciador_solicitacao?etapa=VISUALIZAR_FICHA&co_seq_solicitacao=' + encodeURIComponent(codigo), { credentials: 'include' })).arrayBuffer();
    html = new TextDecoder('utf-8').decode(buf);
    if (html.includes('�')) html = new TextDecoder('windows-1252').decode(buf);
  }
  const d = new DOMParser().parseFromString(html, 'text/html');
  d.querySelectorAll('script, style').forEach(s => s.remove());
  const txt = (d.body ? d.body.textContent : '').replace(/\s+/g, ' ').trim();
  if (/grande quantidade de requisi/i.test(txt)) return { bloqueio: true };
  if (d.querySelector('input[type=password]')) return { sessao: true };
  if (/erro inesperado|banco local|tente novamente/i.test(txt)) return { erroSisreg: txt.replace(/^.*?Processando\.*\s*/i, '').slice(0, 200) };
  if (!/Procedimentos Solicitados/i.test(txt)) return { inesperado: txt.slice(0, 300) };
  const L = [...d.querySelectorAll('tr')].filter(tr => !tr.querySelector('table'))
    .map(tr => [...tr.children].map(td => td.textContent.replace(/\s+/g, ' ').trim()));
  const rotulo = s => /:\s*$/.test(s);
  const campos = {};
  for (let i = 0; i < L.length; i++) for (let j = 0; j < L[i].length; j++) {
    if (!rotulo(L[i][j])) continue;
    const k = L[i][j].replace(/:\s*$/, '').trim();
    const v = L[i + 1] && L[i + 1][j] !== undefined && !rotulo(L[i + 1][j]) ? L[i + 1][j] : '';
    if (!(k in campos) || (!campos[k] && v)) campos[k] = v;
  }
  const campo = re => { const k = Object.keys(campos).find(x => re.test(x)); return k ? campos[k] : ''; };
  const iP = L.findIndex(l => l.some(c => /^Procedimentos Solicitados/i.test(c)));
  const procedimentos = [];
  for (let k = iP + 1; iP >= 0 && k < L.length && L[k].length && !rotulo(L[k][0]) && !/AVISOS/i.test(L[k][0]); k++)
    if (L[k][0]) procedimentos.push({ nome: L[k][0], unificado: L[k][1] || '', interno: L[k][2] || '' });
  const at = campo(/Data e Hor/i);
  return {
    codigo: campo(/^C.d(igo)?\.? da Solicita/i) || String(codigo), situacao: campo(/^Situa..o Atual/i),
    unidadeSolicitante: campo(/^Unidade Solicitante/i), unidadeExecutante: campo(/^Unidade Executante/i),
    profissional: campo(/^Profissional Executante/i), atendimento: (at.match(/\d{2}\/\d{2}\/\d{4}/) || [''])[0],
    horario: ((at.match(/(\d{1,2})h(\d{2})/) || []).slice(1).join(':')), procedimentos,
    diagnostico: campo(/^Diagn.stico/i), cid: campo(/^CID$/i), risco: campo(/^Risco$/i),
    dataSolicitacao: campo(/^Data Solicita/i), medicoSolicitante: campo(/^Nome M.dico Solicitante/i),
  };
}

// ---------- controle de requisições por hora (vale para todas as execuções) ----------
// Nunca zerar o contador por engano: se a leitura falhar (arquivo preso pelo antivírus etc.), tenta de novo e, se não
// der, PARA. (Em 2026-11-06 a versão antiga engoliu um erro de leitura e o contador recomeçou do zero.)
const dormir = ms => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);
export function registro() {
  for (let i = 0; ; i++) {
    try { return JSON.parse(fs.readFileSync(REGISTRO, 'utf8')).filter(t => Date.now() - t < 3600e3); }
    catch (e) {
      if (e.code === 'ENOENT') return [];
      if (i >= 20) throw new Error(`não consegui ler o registro de consultas do SISREG (${e.code || e.message}) em ${REGISTRO}. `
        + 'Parei para não passar do limite por hora. Se não houve consultas ao SISREG na última hora, apague esse arquivo e rode de novo.');
      dormir(150);
    }
  }
}
export function anotar() {
  const r = registro(); r.push(Date.now());
  fs.mkdirSync(path.dirname(REGISTRO), { recursive: true });
  const tmp = `${REGISTRO}.${process.pid}.tmp`; // grava inteiro num temporário e troca de uma vez (ninguém lê arquivo pela metade)
  fs.writeFileSync(tmp, JSON.stringify(r));
  for (let i = 0; ; i++) {
    try { fs.renameSync(tmp, REGISTRO); return; }
    catch (e) { if (i >= 20) { fs.rmSync(tmp, { force: true }); throw new Error('não consegui gravar o registro de consultas do SISREG: ' + (e.code || e.message)); } dormir(150); }
  }
}
export async function vaga(maxHora, esperar) {
  for (;;) {
    const r = registro();
    if (r.length < maxHora) return true;
    const ms = 3600e3 - (Date.now() - r[0]) + 2000;
    const quando = new Date(Date.now() + ms).toLocaleTimeString('pt-BR');
    if (!esperar) { console.log(`Limite de ${maxHora} consultas/hora no SISREG atingido. Dá para continuar a partir de ${quando} (ou use --esperar).`); return false; }
    console.log(`${hora()} limite de ${maxHora}/hora atingido — aguardando até ${quando}...`);
    await espera(Math.min(ms, 5 * 60e3));
  }
}

// ---------- API para outros scripts ----------
export async function abrirSisreg() {
  const c = await conectar('sisreg');
  anotar();
  const st = await c.avaliar(pgStatus);
  if (st.bloqueio) { c.fechar(); throw new Error('o SISREG está pedindo verificação humana por excesso de requisições — resolva na aba e espere'); }
  if (!st.logado) { c.fechar(); throw new Error('SISREG não está logado — faça login na aba do SISREG'); }
  return c;
}

// Consulta CPFs um a um, gravando no jsonl (retoma). Devolve {cpf: resultado} e se terminou tudo.
export async function buscarCpfs(c, cpfs, { saida, detalhe = false, intervalo = 8, maxHora = 450, esperar = false, nomes = {} } = {}) {
  const feitos = Object.fromEntries(lerJsonl(saida).filter(x => x.cpf).map(x => [x.cpf, x]));
  const faltam = [...new Set(cpfs)].filter(x => x && !feitos[x]);
  if (Object.keys(feitos).length) console.log(`SISREG: ${Object.keys(feitos).length} CPFs já consultados em ${path.basename(saida)}; faltam ${faltam.length}`);
  if (faltam.length) console.log(`SISREG: ${faltam.length} consultas, ~${Math.ceil(faltam.length * intervalo / 60)} min (máx. ${maxHora}/hora)`);
  let n = 0; let falhas = 0;
  for (const cpf of faltam) {
    if (!(await vaga(maxHora, esperar))) return { feitos, completo: false };
    anotar();
    const r = await c.avaliar(pgCadastro, cpf);
    if (r.bloqueio) throw new Error('o SISREG pediu verificação humana (excesso de requisições) — parei. Resolva na aba e rode de novo mais tarde.');
    if (r.sessao) throw new Error('a sessão do SISREG caiu — faça login de novo na aba e rode o mesmo comando para continuar.');
    if (r.erroSisreg || r.inesperado) { // não grava: o CPF volta na próxima execução
      const msg = r.erroSisreg || r.inesperado.slice(0, 150);
      console.log(`  ${cpf}: ${r.erroSisreg ? 'o SISREG respondeu com erro' : 'resposta inesperada do SISREG'}: "${msg}" (não gravado)`);
      if (++falhas >= 3) throw new Error(`3 respostas de erro seguidas do SISREG ("${msg}"). Parei para não gastar o limite por hora nem gravar "sem telefone" errado. `
        + 'Faça uma busca à mão em SOLICITAR com um CPF: se der o mesmo erro, é do SISREG/operador — tente mais tarde ou com outro operador.');
      await espera(intervalo * 1000); continue;
    }
    falhas = 0;
    const linha = { cpf, nome_entrada: nomes[cpf] || '', ...r };
    anexarJsonl(saida, linha); feitos[cpf] = linha; n++;
    if (detalhe) console.log(' ', n, cpf, nomes[cpf] || r.nome, '->', r.tels.map(t => t.tipo + ' ' + telefone(t.num).fmt).join(' / ') || 'SEM TELEFONE');
    else if (n % 25 === 0) console.log(`${hora()} SISREG: ${n}/${faltam.length}`);
    await espera(intervalo * 1000);
  }
  return { feitos, completo: true };
}

// Unidades da OCI no SISREG (nome como aparece na lista de solicitações) e quais linhas merecem abrir a ficha.
export const UNIDADES_OCI = ['CENTRO CLINICO E ECOGRAFICO', 'CENTRO CLINICO SAMAMBAIA'];
// (nessas unidades, em 06/11/2026, só apareceram "CONSULTA EM CARDIOLOGIA - ADULTO", "... - RISCO CIRURGICO" e ortopedia)
export const PROC_CARDIO = /CONSULTA EM CARDIOLOGIA|RISCO CIRURG/i;
const semAc = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
export const naUnidade = (s, unidades = UNIDADES_OCI) => unidades.some(u => semAc(s.executante).includes(semAc(u)) || semAc(s.solicitante).includes(semAc(u)));

// Para cada CPF: CONSULTA GERAL > CNS (cadweb50) -> CONSULTA AMB > SOLICITAÇÕES pelo CNS -> ficha de cada linha das
// unidades da OCI cujo procedimento bate com procFicha. 1 linha JSON por CPF no jsonl (retoma). Cada página = 1
// requisição no limite por hora. Paciente que deu erro no meio não é gravado (volta na próxima execução).
export async function buscarSolicitacoes(c, cpfs, { saida, unidades = UNIDADES_OCI, procFicha = PROC_CARDIO, detalhe = false,
  intervalo = 8, maxHora = 450, esperar = false, nomes = {} } = {}) {
  const feitos = Object.fromEntries(lerJsonl(saida).filter(x => x.cpf).map(x => [x.cpf, x]));
  const faltam = [...new Set(cpfs)].filter(x => x && !feitos[x]);
  if (Object.keys(feitos).length) console.log(`SISREG: ${Object.keys(feitos).length} CPFs já consultados em ${path.basename(saida)}; faltam ${faltam.length}`);
  if (faltam.length) console.log(`SISREG: ${faltam.length} pacientes × ~3 páginas (CNS, solicitações, ficha) ≈ ${Math.ceil(faltam.length * 3 * Math.max(intervalo, 3600 / maxHora) / 60)} min (máx. ${maxHora}/hora)`);
  let falhas = 0; let n = 0;
  const pedir = async (fn, ...args) => {
    if (!(await vaga(maxHora, esperar))) return { parou: true };
    anotar();
    const r = await c.avaliar(fn, ...args);
    await espera(intervalo * 1000);
    if (r.bloqueio) throw new Error('o SISREG pediu verificação humana (excesso de requisições) — parei. Resolva na aba e rode de novo mais tarde.');
    if (r.sessao) throw new Error('a sessão do SISREG caiu — faça login de novo na aba e rode o mesmo comando para continuar.');
    if (r.erroSisreg || r.inesperado) {
      const msg = r.erroSisreg || r.inesperado.slice(0, 150);
      if (++falhas >= 3) throw new Error(`3 respostas de erro seguidas do SISREG ("${msg}"). Parei; tente mais tarde (ou com outro operador) e rode o mesmo comando.`);
      return { falhou: msg };
    }
    falhas = 0; return r;
  };
  for (const cpf of faltam) {
    const cad = await pedir(pgCadastro, cpf);
    if (cad.parou) return { feitos, completo: false };
    if (cad.falhou) { console.log(`  ${cpf}: erro no cadastro (CNS): "${cad.falhou}" (não gravado)`); continue; }
    const linha = { cpf, nome_entrada: nomes[cpf] || '', cadastro: { nome: cad.nome || '', mae: cad.mae || '', nasc: cad.nasc || '', cns: so(cad.cns), tels: cad.tels || [] },
      total: 0, lista: [], fichas: {} };
    if (!linha.cadastro.cns) { linha.semCns = true; anexarJsonl(saida, linha); feitos[cpf] = linha; n++; console.log(`  ${cpf} ${nomes[cpf] || ''}: sem cadastro/CNS no SISREG`); continue; }
    let ok = true;
    for (let pag = 0; pag < 20; pag++) {
      const r = await pedir(pgSolicitacoes, linha.cadastro.cns, pag);
      if (r.parou) return { feitos, completo: false };
      if (r.falhou) { ok = false; console.log(`  ${cpf}: erro na lista de solicitações: "${r.falhou}" (não gravado)`); break; }
      linha.total = r.total; linha.lista.push(...r.lista.filter(s => !linha.lista.some(x => x.codigo === s.codigo)));
      if (!r.lista.length || linha.lista.length >= r.total) break;
    }
    if (!ok) continue;
    for (const s of linha.lista.filter(s => naUnidade(s, unidades) && procFicha.test(s.procedimento))) {
      const f = await pedir(pgFicha, s.codigo);
      if (f.parou) return { feitos, completo: false };
      if (f.falhou) { ok = false; console.log(`  ${cpf}: erro na ficha ${s.codigo}: "${f.falhou}" (não gravado)`); break; }
      linha.fichas[s.codigo] = f;
    }
    if (!ok) continue;
    anexarJsonl(saida, linha); feitos[cpf] = linha; n++;
    if (detalhe) {
      const un = linha.lista.filter(s => naUnidade(s, unidades));
      console.log(` ${n} ${cpf} ${linha.cadastro.nome} CNS ${linha.cadastro.cns}: ${linha.total} solicitações, ${un.length} nas unidades`);
      for (const s of un) console.log(`     ${s.codigo} ${s.data} ${(linha.fichas[s.codigo]?.procedimentos || []).map(p => p.nome).join(' + ') || s.procedimento} | ${s.executante} ${s.dataExec} | ${s.situacao}`);
    } else if (n % 10 === 0) console.log(`${hora()} SISREG: ${n}/${faltam.length} pacientes`);
  }
  return { feitos, completo: true };
}

// ---------- linha de comando ----------
async function principal() {
  const [cmd, ...resto] = process.argv.slice(2);
  const { pos, op } = argumentos(resto);
  if (cmd === 'status') {
    const c = await conectar('sisreg');
    try { anotar(); console.log(JSON.stringify(await c.avaliar(pgStatus))); console.log(`consultas na última hora: ${registro().length}`); } finally { c.fechar(); }
  } else if (cmd === 'cpf') {
    const lista = pacientesDaEntrada(pos, op);
    const nomes = Object.fromEntries(lista.filter(p => p.cpf).map(p => [p.cpf, p.nome]));
    const saida = path.resolve(op.saida || 'sisreg-telefones.jsonl');
    const c = await abrirSisreg();
    try {
      const { feitos, completo } = await buscarCpfs(c, lista.map(p => p.cpf).filter(Boolean), { saida, detalhe: !!op.detalhe,
        intervalo: +(op.intervalo || 8), maxHora: +(op['max-hora'] || 450), esperar: !!op.esperar, nomes });
      const v = Object.values(feitos);
      console.log(`${completo ? 'fim' : 'parcial'}: ${v.length} CPFs | com telefone ${v.filter(x => x.tels.length).length}`
        + ` | sem telefone ${v.filter(x => !x.tels.length && !x.naoEncontrado).length} | não encontrados ${v.filter(x => x.naoEncontrado).length} -> ${saida}`);
    } finally { c.fechar(); }
  } else {
    console.log(fs.readFileSync(new URL(import.meta.url), 'utf8').split('\n').filter(l => l.startsWith('//')).join('\n'));
  }
}

if (ehPrincipal(import.meta.url)) principal().catch(e => { console.error('ERRO:', e.message); process.exitCode = 1; setTimeout(() => process.exit(1), 3000).unref(); });
