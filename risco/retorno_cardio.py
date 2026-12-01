"""Envios + OCI de RETORNO Risco Cirúrgico a partir da aba APTOS de uma planilha do Controle Cardio (xlsx baixado).
uso (na pasta de trabalho, a que tem otools\\ e planilhas\\):
  node otools\\acesso-google\\sheets.mjs baixar <id da planilha do polo> <pasta> controle.xlsx
      (ids em planilhas\\consultas\\cardio\\robo\\google.json)
  uv run --project otools python otools\\risco\\retorno_cardio.py <controle.xlsx> <Polo> <dd/mm/aaaa> <máx>
      <pasta-saída> <modelo-Envios.xlsx> [vagas da CONFIRMADOS, padrão 30 = 2 por horário]
  (passo a passo completo: otools\\risco\\README.md)
- APTOS já vem em ordem de 1ª consulta (mais antigos primeiro): pega os <máx> primeiros com telefone.
- Envios: layout do modelo (ex. a Envios de retorno de 16/11), [horario] "HORÁRIO A DEFINIR", [especialidade]
  "Retorno Cardiologia – Risco Cirúrgico", etiqueta "<aaaa-mm-dd>, Automação, Cardiologia, <Polo>, Retorno",
  celular como telefone principal e os outros em Notas Internas.
- OCI: COMUNICADO num bloco só "HORÁRIO A DEFINIR" + CONFIRMADOS com os 15 horários do Risco Cirúrgico.
- 2ª/3ª tentativa (coluna TENTATIVAS da APTOS): vão primeiro, com "2ª TENTATIVA — antes: <DISPAROS>" nas Notas
  Internas e num bloco próprio da COMUNICADO ("HORÁRIO A DEFINIR — 2ª TENTATIVA…", linhas em laranja). O título do
  bloco começa com "HORÁRIO" porque o robô do controle ignora essas linhas (outro texto seria lido como paciente).
Pedido de 17/11/2026 (retorno 23/11 Samambaia, 30 pacientes, "se atente à 2ª tentativa").
"""
import copy, datetime, json, os, re, sys
sys.stdout.reconfigure(encoding='utf-8')
# caminhos a partir deste arquivo (vale com python -I e em qualquer computador): otools\risco\retorno_cardio.py
OTOOLS = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OCI_DIR = os.path.join(OTOOLS, 'disparos', 'oci')
PLANILHAS = os.path.abspath(os.environ.get('IEV_PLANILHAS') or os.path.join(os.path.dirname(OTOOLS), 'planilhas'))
sys.path.insert(0, OCI_DIR)
import openpyxl
import oci

# opções: --excluir <Envios.xlsx> (repetível: tira quem já está nessas Envios) · --sufixo <TEXTO> (nome da Envios nova,
# ex. COMPLEMENTO) · --acrescentar (a OCI do dia já existe: acrescenta um bloco na COMUNICADO, com backup, em vez de criar)
# · --da-envios <Envios.xlsx> (19/11/2026: só a OCI, com os pacientes de uma Envios já gerada; posicionais = <Polo>
#   <dd/mm/aaaa> <pasta-saída>) · --vagas "13:00=1,13:30=3,…" (vagas por horário na CONFIRMADOS, ex. as livres na
#   planilha do polo; sem isso = grade do Risco com 2 por horário)
args, excluir, sufixo, acrescentar, da_envios, vagas_txt = [], [], '', False, None, None
it = iter(sys.argv[1:])
for a in it:
    if a == '--excluir': excluir.append(next(it))
    elif a == '--sufixo': sufixo = next(it).strip().upper()
    elif a == '--acrescentar': acrescentar = True
    elif a == '--da-envios': da_envios = next(it)
    elif a == '--vagas': vagas_txt = next(it)
    else: args.append(a)
if len(args) < (3 if da_envios else 6):  # faltou argumento: mostra o uso
    print(__doc__)
    sys.exit(1)
if da_envios:
    polo, data_br, saida = args[:3]
    vagas_pos = None
else:
    src, polo, data_br, maximo, saida, modelo = args[:6]
    maximo = int(maximo)
    vagas_pos = args[6] if len(args) > 6 else None  # vagas da CONFIRMADOS (7º posicional)
chave_nome = lambda s: re.sub(r'\s+', ' ', oci.chave(s)).upper()
ja_enviados = set()
for f in excluir:
    for r in openpyxl.load_workbook(f, read_only=True, data_only=True).active.iter_rows(min_row=2, values_only=True):
        if r and r[0]: ja_enviados.add(chave_nome(r[0]))
print('já nas Envios excluídas:', len(ja_enviados))
d = datetime.datetime.strptime(data_br, '%d/%m/%Y').date()
cfg = json.load(open(os.path.join(OCI_DIR, 'config.json'), encoding='utf-8'))
local = cfg['polos'][polo]
arq_oci = os.path.join(saida, f'OCI-RETORNO RISCO CIRÚRGICO {polo.upper()} {d:%d_%m_%Y}.xlsx')
if not acrescentar:
    if sufixo:  # OCI própria do disparo complementar (não mexe na OCI do dia)
        arq_oci = arq_oci[:-5] + f' {sufixo}.xlsx'
    if os.path.exists(arq_oci):
        sys.exit(f'já existe (não sobrescrevo): {arq_oci}')


def pacs_da_envios(path):
    """pacientes de uma Envios gerada por este script (Notas Internas = "Outros telefones: … | Nª TENTATIVA… — antes: …")"""
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
    rows = ws.iter_rows(values_only=True)
    ix = {str(h or '').strip(): i for i, h in enumerate(next(rows))}
    out = []
    for r in rows:
        if not r or not r[ix['Nome']]:
            continue
        partes = [s.strip() for s in str(r[ix['Notas Internas']] or '').split(' | ') if s.strip()]
        outros = next((re.sub(r'^Outros telefones:\s*', '', s).split(', ') for s in partes
                       if s.startswith('Outros telefones')), [])
        marca = next((s for s in partes if 'TENTATIVA' in s), None)
        m = re.match(r'(\d+)ª TENTATIVA', marca or '')
        p = dict(nome=str(r[ix['Nome']]).strip(), tel=str(r[ix['Telefone']]).strip(), outros=outros, cpf=None,
                 sit=None, cons=None, tent=int(m.group(1)) - 1 if m else 0,
                 disparos=marca.split('antes: ', 1)[-1] if marca else '')
        if marca:
            p['marca'] = marca
        out.append(p)
    return out


def gerar_envios():
    """escolhe os pacientes na APTOS do controle e salva a Envios; devolve a lista"""
    ws = openpyxl.load_workbook(src, data_only=True)['APTOS']
    rows = list(ws.iter_rows(values_only=True))
    cab = rows[0]
    pacs = []
    for r in rows[1:]:
        if not r[0]:
            continue
        x = dict(zip(cab, r))
        if chave_nome(x['PACIENTE']) in ja_enviados:
            continue
        tels =[t.strip() for t in re.split(r'[/,;]', str(x.get('TELEFONE') or '')) if re.sub(r'\D', '', t)]
        tels = list(dict.fromkeys(tels))
        if not tels:
            print('SEM TELEFONE (fora):', x['PACIENTE'])
            continue
        principal = next((t for t in tels if oci.eh_celular(t)), tels[0])  # celular como principal (WhatsApp)
        outros = [t for t in tels if t != principal]
        disparos = str(x.get('DISPAROS') or '').strip()
        aviso = None
        if re.search(r'OUTRA PESSOA|N[UÚ]MERO ERRADO|ENGANO', disparos, re.I) and outros:
            # 24/11/2026: o polo anotou que o número chamado é de outra pessoa → ele sai do disparo e o próximo
            # celular vira o principal (o aviso vai nas Notas Internas)
            aviso = f'{principal} é de outra pessoa (anotado no disparo anterior)'
            principal = next((t for t in outros if oci.eh_celular(t)), outros[0])
            outros = [t for t in outros if t != principal]
        m = re.match(r'\s*(\d+)', str(x.get('TENTATIVAS') or ''))
        pacs.append(dict(nome=str(x['PACIENTE']).strip(), tel=principal, outros=outros, cpf=x.get('CPF'),
                         sit=x.get('SITUAÇÃO'), cons=x.get('1ª CONSULTA'), tent=int(m.group(1)) if m else 0,
                         disparos=disparos, aviso=aviso))
    print('APTOS com telefone:', len(pacs))
    # a aba já vem em ordem de 1ª consulta (mais antigos primeiro); quem já foi chamado (2ª/3ª tentativa) vai na frente
    # (pedido de 17/11/2026: "se atente à 2ª tentativa")
    pacs = sorted(pacs, key=lambda p: -min(p['tent'], 1))[:maximo]
    for p in pacs:
        if p['tent']:
            n = p['tent'] + 1
            p['marca'] = f"{n}ª TENTATIVA{' (ÚLTIMA: depois vai para A TRATAR)' if n >= 3 else ''} — antes: {p['disparos']}"

    os.makedirs(saida, exist_ok=True)
    # ---- Envios (mesmo layout da Envios de retorno de 16/11: abre o modelo e troca as linhas)
    we = openpyxl.load_workbook(modelo)
    se = we.active
    estilo = [copy.copy(c._style) for c in se[2]]
    se.delete_rows(2, se.max_row)
    etq = f'{d.isoformat()}, Automação, Cardiologia, {polo}, Retorno'
    for i, p in enumerate(pacs, 2):
        notas = ' | '.join(filter(None, [('Outros telefones: ' + ', '.join(p['outros'])) if p['outros'] else None,
                                           p.get('aviso'), p.get('marca')])) or None
        vals = [p['nome'], p['tel'], notas, etq,
                p['nome'], data_br, 'HORÁRIO A DEFINIR', 'Retorno Cardiologia – Risco Cirúrgico', local['endereco'], local['link']]
        for j, v in enumerate(vals, 1):
            c = se.cell(i, j, v)
            if j - 1 < len(estilo):
                c._style = copy.copy(estilo[j - 1])
    arq_env = os.path.join(saida, f'{d:%d-%m-%Y}-RETORNO-CARDIOLOGIA-RISCO-CIRURGICO-{polo.upper()}{"-" + sufixo if sufixo else ""}-Envios.xlsx')
    if os.path.exists(arq_env):
        sys.exit(f'já existe (não sobrescrevo): {arq_env}')
    we.save(arq_env)
    print('salvo', arq_env, len(pacs))
    return pacs


pacs = pacs_da_envios(da_envios) if da_envios else gerar_envios()
print('pacientes na OCI:', len(pacs))
os.makedirs(saida, exist_ok=True)

# ---- OCI de retorno: COMUNICADO num bloco só "HORÁRIO A DEFINIR" + CONFIRMADOS com a grade do Risco (2 por horário)
wo = openpyxl.Workbook()
wo.remove(wo.active)
suf = f'{d:%d%m}'
dmy = f'{d:%d-%m-%Y}'
ja = [p for p in pacs if p['tent']]
novos = [p for p in pacs if not p['tent']]
# título do bloco tem que começar com "HORÁRIO" (o robô do controle ignora essas linhas; outro texto viraria paciente)
rot = '/'.join(f'{n}ª' for n in sorted({p['tent'] + 1 for p in ja}))
datas = sorted({m for p in ja for m in re.findall(r'\b\d{2}/\d{2}\b', p['disparos'])})
blocos = [(f"HORÁRIO A DEFINIR — {rot} TENTATIVA (já chamados em {', '.join(datas)} sem agendar)", ja),
          ('HORÁRIO A DEFINIR — 1ª TENTATIVA' if ja else 'HORÁRIO A DEFINIR', novos)]
blocos = [(t, ps) for t, ps in blocos if ps]
if acrescentar:
    # OCI do dia já existe (ex.: disparo complementar para o mesmo dia): backup + blocos novos no fim da COMUNICADO,
    # com o estilo das linhas que já estão lá; a CONFIRMADOS (vagas) não muda
    import shutil
    from openpyxl.formatting.rule import FormulaRule
    bk = os.path.join(PLANILHAS, 'consultas', 'cardio', 'robo', 'backup',
                      datetime.date.today().strftime('%d-%m'), 'antes-' + os.path.basename(arq_oci))
    os.makedirs(os.path.dirname(bk), exist_ok=True)
    shutil.copy2(arq_oci, bk)
    print('backup', bk)
    wo = openpyxl.load_workbook(arq_oci)
    com = wo[f'COMUNICADO {suf}']
    ult = max(r for r in range(1, com.max_row + 1) if com.cell(r, 1).value)
    est_tit = [copy.copy(com.cell(3, c)._style) for c in range(1, 9)]
    est_pac = [copy.copy(com.cell(ult, c)._style) for c in range(1, 9)]
    dv = next((v for v in com.data_validations.dataValidation if 'WHATSAPP' in str(v.formula1)), None)
    r = ult + 1
    rotulo = f' ({sufixo}, disparo de {datetime.date.today():%d/%m})' if sufixo else ''
    for titulo, ps in blocos:
        for c in range(1, 9):
            com.cell(r, c)._style = copy.copy(est_tit[c - 1])
        com.cell(r, 1, titulo + rotulo)
        ini = r + 1
        for k, p in enumerate(ps):
            vals = [p['nome'], ', '.join([p['tel']] + p['outros']), None, None, None, None, 'SIM', None]
            for c, v in enumerate(vals, 1):
                cell = com.cell(ini + k, c, v)
                cell._style = copy.copy(est_pac[c - 1])
                if ps is ja:
                    cell.fill = oci.fill('FFFCE4CC')
        fim = ini + len(ps) - 1
        if dv:
            dv.add(f'D{ini}:D{fim}')
        rng = f'A{ini}:H{fim}'
        com.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("REMARC",$E{ini}))'],
                                                        fill=oci.fill(oci.AMARELO), stopIfTrue=True))
        com.conditional_formatting.add(rng, FormulaRule(formula=[f'OR(ISNUMBER(SEARCH("CONFI",$E{ini})),LEFT(TRIM($H{ini}),3)="SIM")'],
                                                        fill=oci.fill(oci.VERDE)))
        r = fim + 1
    wo.save(arq_oci)
    print('acrescentado em', arq_oci, len(pacs), 'pacientes (CONFIRMADOS sem mudança)')
    for i, p in enumerate(pacs, 1):
        print(i, p['nome'], '|', p['tel'], '|', ', '.join(p['outros']), '|', p['sit'], '|', p['cons'] and p['cons'].strftime('%d/%m/%Y'), '|', p.get('marca') or '')
    sys.exit(0)
com = oci.aba_comunicado(wo,f'COMUNICADO {suf}',
                         f' COMUNICADOS RETORNO RISCO CIRÚRGICO {polo.upper()} {dmy} - HORÁRIO A DEFINIR'
                         f'{" - " + sufixo if sufixo else ""} ',
                         [(f'{7 + i:02d}:00H', [(p['nome'], ', '.join([p['tel']] + p['outros'])) for p in ps])
                          for i, (_, ps) in enumerate(blocos)])
r = 3
for titulo, ps in blocos:
    com.cell(r, 1, titulo).number_format = 'General'
    com.cell(r, 1).alignment = openpyxl.styles.Alignment(horizontal='left')
    if ps is ja:
        for k in range(len(ps)):  # linhas da 2ª tentativa em laranja (verde/amarelo da confirmação continuam valendo)
            for col in range(1, 9):
                com.cell(r + 1 + k, col).fill = oci.fill('FFFCE4CC')
    r += 1 + len(ps)
if vagas_txt:  # ex. as vagas livres da planilha do dia do polo: "13:00=1,13:30=3,…"
    vagas = [(oci.norm_hora(h), int(n)) for h, n in (x.split('=') for x in vagas_txt.split(','))]
else:
    horas = cfg['horarios_por_especialidade']['Risco Cirúrgico']
    vagas_total = int(vagas_pos) if vagas_pos else 2 * len(horas)
    q, resto = divmod(vagas_total, len(horas))
    vagas = [(h, q + (i < resto)) for i, h in enumerate(horas)]
oci.aba_confirmados(wo, f'CONFIRMADOS {suf}', f'PACIENTES CONFIRMADOS - RETORNO {dmy[:5]}{" - " + sufixo if sufixo else ""}',
                    vagas, oci.hora_time(oci.norm_hora(cfg.get('corte_tarde', '13:00'))))
wo.save(arq_oci)
print('salvo', arq_oci, 'vagas', sum(n for _, n in vagas), vagas)
for i, p in enumerate(pacs, 1):
    print(i, p['nome'], '|', p['tel'], '|', ', '.join(p['outros']), '|', p['sit'], '|', p['cons'] and p['cons'].strftime('%d/%m/%Y'), '|', p.get('marca') or '')
