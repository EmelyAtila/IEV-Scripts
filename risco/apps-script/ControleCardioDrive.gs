// Controle Retorno Cardiologia — PASTAS NO DRIVE (projeto Apps Script avulso da conta do robô, 16/11/2026).
// Fica fora das 5 planilhas de propósito: o DriveApp pede a permissão "Drive" e, se entrasse no código das planilhas,
// os gatilhos aoEditar parariam até autorizar de novo. Rodar pelo editor (na pasta otools\risco): node ..\acesso-google\sheets.mjs executar <projeto> <função>.
//   diagnosticoDrive()  SÓ LEITURA: dono, link, acesso do robô, editores e pasta-mãe de cada pasta/planilha do controle
//   moverParaEmpresa()  move a pasta "Retorno Cardiologia" (polos) para dentro da pasta da empresa e a Geral para a
//                       pasta própria dela (PASTA_GERAL) — os arquivos continuam os mesmos (mesmos links/ids)
// IDS: esta cópia compartilhada vem com marcadores '<…>'. Antes de instalar, preencha com os ids de
// planilhas\consultas\cardio\robo\google.json (geral, polos[].id) e das pastas do Drive. A versão com os ids
// preenchidos fica em planilhas\consultas\cardio\robo\apps-script-com-ids\ (fora do otools, não vai no compartilhamento).
const EMPRESA = '<ID da pasta da empresa>';                 // pasta da empresa (Drive da empresa)
const RETORNO = '<ID da pasta Retorno Cardiologia>';        // pasta "Retorno Cardiologia" (subpastas Samambaia/Sobradinho)
const GERAL = '<ID da planilha Geral>';
const POLOS = ['<ID Samambaia Risco>', '<ID Samambaia Adulto>',
  '<ID Sobradinho Risco>', '<ID Sobradinho Adulto>'];

function tenta_(f) { try { return f(); } catch (e) { return 'ERRO: ' + e.message; } }
function emails_(lista) { return lista.map(u => u.getEmail()).filter(Boolean).join(', ') || '—'; }
function pais_(it) { const out = []; const ps = it.getParents(); while (ps.hasNext()) { const p = ps.next(); out.push(p.getName() + ' [' + p.getId() + ']'); } return out.join('; ') || '(raiz do Meu Drive / sem acesso à pasta-mãe)'; }
function descreve_(it) {
  const eu = Session.getEffectiveUser();
  return [it.getName(),
    'dono ' + tenta_(() => (it.getOwner() ? it.getOwner().getEmail() : '(Drive compartilhado)')),
    'link ' + tenta_(() => it.getSharingAccess() + '/' + it.getSharingPermission()),
    'robô ' + tenta_(() => String(it.getAccess(eu))),
    'editores ' + tenta_(() => emails_(it.getEditors())),
    'leitores ' + tenta_(() => emails_(it.getViewers())),
    'mãe ' + tenta_(() => pais_(it))].join(' · ');
}

// estrutura pedida em 16/11: <empresa>/Samambaia/Cardiologia/Retorno/(2 planilhas) e o mesmo em Sobradinho
const DESTINO_POLOS = [
  { polo: 'Samambaia', pasta: '<ID da pasta Samambaia>', planilhas: [POLOS[0], POLOS[1]] },
  { polo: 'Sobradinho', pasta: '<ID da pasta Sobradinho>', planilhas: [POLOS[2], POLOS[3]] },
];
const DIA = '<ID de uma planilha do dia>'; // planilha do dia cadastrada (robo\google.json "dias")
function N_(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().trim(); }
function filhas_(pasta) { const out = []; const it = pasta.getFolders(); while (it.hasNext()) out.push(it.next()); return out; }
function uma_(lista, oQue) { if (lista.length > 1) throw new Error('mais de uma pasta ' + oQue + ': ' + lista.map(f => f.getId()).join(', ')); return lista[0] || null; }
function cardiologia_(d) {
  const polo = DriveApp.getFolderById(d.pasta);
  const card = uma_(filhas_(polo).filter(f => N_(f.getName()) === 'CARDIOLOGIA'), 'Cardiologia em ' + d.polo);
  if (!card) throw new Error('não achei a pasta Cardiologia dentro de ' + d.polo + ' [' + d.pasta + ']');
  return card;
}

// SÓ LEITURA: o que existe em <polo>/Cardiologia e onde está a planilha do dia
function verPolos() {
  for (const d of DESTINO_POLOS) {
    const card = cardiologia_(d);
    Logger.log(d.polo + '/Cardiologia [' + card.getId() + '] subpastas: ' + filhas_(card).map(f => f.getName() + ' [' + f.getId() + ']').join('; '));
    let n = 0; const it = card.getFiles(); while (it.hasNext()) { it.next(); n++; } Logger.log('  arquivos soltos em Cardiologia: ' + n);
  }
  Logger.log('planilha do dia cadastrada: ' + descreve_(DriveApp.getFileById(DIA)));
}

// move as 4 planilhas dos polos para <polo>/Cardiologia/Retorno (cria Retorno se não existir). Mesmos arquivos e links.
function moverPolos() {
  for (const d of DESTINO_POLOS) {
    const card = cardiologia_(d);
    const ret = uma_(filhas_(card).filter(f => N_(f.getName()) === 'RETORNO'), 'Retorno em ' + d.polo + '/Cardiologia') || card.createFolder('Retorno');
    for (const id of d.planilhas) { const f = DriveApp.getFileById(id); f.moveTo(ret); Logger.log('movida: ' + f.getName() + ' → ' + d.polo + '/Cardiologia/Retorno [' + ret.getId() + ']'); }
    Logger.log('  ' + d.polo + '/Cardiologia/Retorno: ' + descreve_(ret));
  }
}

// Geral (decisão 16/11): pasta própria e PRIVADA fora da pasta da empresa (que é "qualquer pessoa com o link pode editar"
// e não deixa restringir o que fica dentro dela) + atalho na pasta da empresa. A pasta é a antiga "Retorno Cardiologia"
// (Meu Drive do robô, já privada), renomeada; as subpastas Samambaia/Sobradinho que ficaram vazias vão para a lixeira.
const NOME_PASTA_GERAL = 'Retorno Cardiologia - Geral';
function pastaGeral() {
  const pg = DriveApp.getFolderById(RETORNO);
  if (pg.getName() !== NOME_PASTA_GERAL) { Logger.log('pasta renomeada: ' + pg.getName() + ' → ' + NOME_PASTA_GERAL); pg.setName(NOME_PASTA_GERAL); }
  const geral = DriveApp.getFileById(GERAL);
  if (!pais_(geral).includes(RETORNO)) { geral.moveTo(pg); Logger.log('Geral movida para ' + NOME_PASTA_GERAL); }
  for (const f of filhas_(pg)) {
    const temArq = f.getFiles().hasNext(), temPasta = f.getFolders().hasNext();
    if (!temArq && !temPasta) { f.setTrashed(true); Logger.log('subpasta vazia para a lixeira: ' + f.getName() + ' [' + f.getId() + ']'); }
    else Logger.log('subpasta NÃO vazia, ficou: ' + f.getName() + ' [' + f.getId() + ']');
  }
  const emp = DriveApp.getFolderById(EMPRESA);
  let atalho = null; const it = emp.getFiles();
  while (it.hasNext()) { const f = it.next(); if (f.getMimeType() === MimeType.SHORTCUT && f.getTargetId() === RETORNO) atalho = f; }
  if (!atalho) { atalho = emp.createShortcut(RETORNO); Logger.log('atalho criado na pasta da empresa: ' + atalho.getName() + ' [' + atalho.getId() + ']'); }
  else Logger.log('atalho já existia na pasta da empresa: ' + atalho.getName());
  Logger.log('PASTA GERAL: ' + descreve_(pg));
  Logger.log('GERAL: ' + descreve_(geral));
}

// cópias de TESTE (feitas pela página /copy) para a lixeira — só as listadas aqui, só se o nome começar com "Cópia de" e
// nunca a Geral/os polos. Trocar a lista a cada teste. (17/11/2026: teste da lista ▾ MOVER P/)
const COPIAS_TESTE = []; // ex.: ['<ID da cópia de teste>']
function lixeiraCopiasTeste() {
  for (const id of COPIAS_TESTE) {
    if (id === GERAL || POLOS.indexOf(id) >= 0) { Logger.log('RECUSADO (planilha de verdade): ' + id); continue; }
    const f = DriveApp.getFileById(id); const nome = f.getName();
    if (!/^(Cópia de|Copy of|TESTE)/i.test(nome)) { Logger.log('RECUSADO (nome não é de cópia): ' + nome); continue; }
    f.setTrashed(true); Logger.log('na lixeira: ' + nome + ' [' + id + ']');
  }
}

function diagnosticoDrive() {
  Logger.log('CONTA: ' + Session.getEffectiveUser().getEmail());
  const emp = DriveApp.getFolderById(EMPRESA);
  Logger.log('EMPRESA: ' + descreve_(emp));
  const fs = emp.getFolders(); while (fs.hasNext()) { const f = fs.next(); Logger.log('  pasta na empresa: ' + f.getName() + ' [' + f.getId() + '] dono ' + tenta_(() => f.getOwner().getEmail())); }
  Logger.log('RETORNO: ' + descreve_(DriveApp.getFolderById(RETORNO)));
  Logger.log('GERAL: ' + descreve_(DriveApp.getFileById(GERAL)));
  for (const id of POLOS) Logger.log('POLO: ' + descreve_(DriveApp.getFileById(id)));
}
