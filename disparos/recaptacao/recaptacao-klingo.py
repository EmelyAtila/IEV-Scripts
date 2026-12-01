"""Recaptação: cruza a planilha do SISREG de NÃO CONSULTADOS (ortopedia) com as consultas do Klingo — pedido de 23/11/2026
("SISREG_NaoConsultados_Outubro_Ortopedia": quem já se consultou na OCI-GAMA / SOBRADINHO / SAMAMBAIA e quem não).

Passo a passo (rodar em otools\\disparos\\recaptacao, Chrome 9222 com o Klingo logado):
  1. node ..\\..\\acesso-google\\klingo.mjs agenda 01/08/2026 07/12/2026 --saida agenda.json            (todas as marcações do período, ~10 min)
  2. ..\\..\\.venv\\Scripts\\python.exe recaptacao-klingo.py <planilha.xlsx> agenda.json <saida.xlsx> --anotacoes anot.json
       1ª vez: o anot.json não existe -> grava anot.json.pedido.json (consultas cujo texto precisa ser lido) e para
  3. node ..\\..\\acesso-google\\anotacoes-lote.mjs anot.json.pedido.json anot.json                        (texto das consultas; retoma)
  4. repetir o passo 2 -> grava a planilha (RESUMO, JÁ CONSULTOU, CONSULTOU OCI-<polo>, NÃO CONSULTOU <polo>, CONFERIR, 2 CHAVES)

Regras: o Klingo não guarda CNS — paciente = nome + nascimento (ou nascimento + nome parecido; ou nascimento + 1º nome +
consulta no próprio dia da chave). Consulta = CONSULTA ORTOPEDIA nas unidades 4/3/5 (OCI-GAMA/SOBRADINHO/SAMAMBAIA).
No dia da chave = consultou (qualquer região); depois = só se o prontuário fala da região da chave (Coluna, Ombro...);
até 7 dias antes = consulta antecipada; resto = CONFERIR. Evasão no texto (Z53) = não consultou. A planilha precisa
da aba 'TODOS OS POLOS' com as colunas do relatório do SISREG (Paciente, CNS, Nascimento, Solicitação, Polo, Data Agenda,
Especialidade...). Para outra especialidade, trocar o filtro ORTOP e o dicionário REGIOES/CHAVE_REGIAO.
"""
import json, os, re, sys, unicodedata, collections, difflib, datetime as dt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

arq, agjson, saida = sys.argv[1:4]
op = lambda k, d=None: sys.argv[sys.argv.index(k) + 1] if k in sys.argv else d
HOJE = op('--hoje', dt.date.today().isoformat())
ANOT = op('--anotacoes')

UO = {4: 'OCI - GAMA', 5: 'OCI - SAMAMBAIA', 3: 'OCI - SOBRADINHO', 7: 'OCI - RETORNOS', 8: 'OCI - TELECONSULTA', 9: 'IADT',
      1: 'PROGRAMA MAIS SAÚDE - NG', 2: 'PROGRAMA SAÚDE DA GENTE - VP', 6: 'PROGRAMA SAÚDE NOS BAIRROS - AGL'}
POLOS_OCI = {4, 5, 3}
FEITO = {'finalizado', 'concluido', 'atendido', 'chamado', 'em atendimento'}
NAO = {'cancelado', 'nao-compareceu', 'faltoso'}


def norm(s):
    s = unicodedata.normalize('NFD', str(s or '')).encode('ascii', 'ignore').decode().upper()
    return re.sub(r'\s+', ' ', re.sub(r'[^A-Z0-9 ]', ' ', s)).strip()


def nome_norm(s):
    return re.sub(r'\d', '', norm(s)).strip()


def sem_conectivos(n):
    return ' '.join(t for t in n.split() if t not in {'DE', 'DA', 'DO', 'DAS', 'DOS', 'E', 'D'})


def iso(d):  # dd/mm/aaaa -> aaaa-mm-dd
    d = str(d or '').strip()
    m = re.match(r'(\d{2})/(\d{2})/(\d{4})', d)
    return f'{m[3]}-{m[2]}-{m[1]}' if m else d[:10]


def br(d):
    return '/'.join(reversed(d[:10].split('-'))) if d else ''


def data_parecida(a, b):
    """aaaa-mm-dd: 2 de 3 partes iguais, ou dia/mês trocados no mesmo ano (erro de digitação)"""
    if not a or not b: return False
    A, B = a.split('-'), b.split('-')
    return sum(x == y for x, y in zip(A, B)) == 2 or (A[0] == B[0] and A[1] == B[2] and A[2] == B[1])


# região do corpo pelo texto da consulta (anamnese, sem acento, maiúsculo)
REGIOES = {
    'COLUNA': r'COLUNA|LOMBA|LOMBO|CERVICA|CERVICO|DORSALG|TORACOLOMB|DISCOPAT|DISCAL|DISCO|HERNIA|ESPONDIL|CIATI|CIATALG|RADICUL|ESTENOSE DE CANAL|ESCOLIOS|SACRO|COCCI|\b[CLTS] ?\d\b|\bL\d ?L\d|\bC\d ?C\d',
    'OMBRO': r'OMBRO|MANGUITO|SUPRA ?ESPINH|INFRA ?ESPINH|SUBESCAPUL|SUBACROMI|ACROMI|GLENO|UMERAL|CAPSULITE|BICIPITAL|CLAVIC|ESCAPUL',
    'JOELHO': r'JOELHO|JOLHO|MENISC|PATEL|GONARTR|\bLCA\b|\bLCP\b|CRUZADO|PATA DE GANSO|FEMOROTIBIAL|FEMORO TIBIAL|TIBIO ?FEMORAL',
    'QUADRIL': r'QUADRI|COXOFEMOR|COXO FEMOR|COXARTR|TROCANT|GLUTE|ACETABUL|CABECA FEMORAL|COLO FEMORAL|FEMUR PROXIMAL',
    'PE/TORNOZELO': r'\bPE\b|\bPES\b|TORNOZEL|TONROZEL|CALCAN|PLANTAR|HALUX|AQUILE|METATARS|\bTALUS|TALAR\b|SUBTALAR|FASCITE|NEUROMA|ESPORAO|ANTEPE|RETROPE|TARSO|PODAL|TIBIAL POSTERIOR',
    'MAO/PUNHO/COTOVELO': r'PUNHO|\bMAO\b|\bMAOS\b|COTOVELO|EPICONDIL|\bDEDOS?\b|CARPO|QUERVAIN|TINEL|PHALEN|COZEN|DURKAN|FALANGE',
}
EVASAO = r'EVAS[AI]O|EVADE|Z53'
CHAVE_REGIAO = {'Ortopedia - Coluna': 'COLUNA', 'Ortopedia - Ombro': 'OMBRO', 'Ortopedia - Joelho': 'JOELHO',
                'Ortopedia - Quadril': 'QUADRIL', 'Ortopedia - Pe/Tornozelo': 'PE/TORNOZELO', 'Ortopedia - Traumatologia': None}


def regioes(texto):
    t = norm(texto)
    return [k for k, rx in REGIOES.items() if re.search(rx, t)]


# ---------- Klingo: marcações de ortopedia ----------
ag = json.load(open(agjson, encoding='utf-8'))
orto = [a for a in ag if re.search(r'ORTOP', a['procedimento'], re.I)]
print('marcações Klingo:', len(ag), '| ortopedia:', len(orto))
porpac = collections.defaultdict(list)
info = {}
for a in orto:
    porpac[a['id_paciente']].append(a)
    n = nome_norm(a['paciente'])
    info[a['id_paciente']] = {'nome': a['paciente'], 'n': n, 'nc': sem_conectivos(n), 'nasc': a.get('nasc') or '', 'cpf': a['cpf']}
por_nome = collections.defaultdict(set)
por_nasc = collections.defaultdict(set)
for pid, i in info.items():
    por_nome[i['n']].add(pid); por_nome[i['nc']].add(pid)
    if i['nasc']: por_nasc[i['nasc']].add(pid)


def achar(nome, nasc):
    """-> (ids, como, obs, conferir)"""
    n = nome_norm(nome); nc = sem_conectivos(n)
    exatos = por_nome.get(n, set()) | por_nome.get(nc, set())
    if exatos:
        mesmos = {p for p in exatos if info[p]['nasc'] == nasc}
        if mesmos: return mesmos, 'NOME + NASCIMENTO', '', False
        sem = {p for p in exatos if not info[p]['nasc']}
        if sem: return sem, 'SÓ NOME', 'Klingo sem data de nascimento', True
        quase = {p for p in exatos if data_parecida(info[p]['nasc'], nasc)}
        if quase:
            return quase, 'NOME + NASCIMENTO PARECIDO', 'mesmo nome, nascimento no Klingo ' + ', '.join(br(info[p]['nasc']) for p in quase) + \
                f' x SISREG {br(nasc)} (erro de digitação?)', True
        homs = {p for p in exatos if any(re.match(r'CONSULTA', m['procedimento']) for m in porpac[p])}
        return set(), '', ('homônimo no Klingo com outro nascimento (' + ', '.join(sorted({br(info[p]["nasc"]) for p in homs})) + ') — não é o mesmo paciente') if homs else '', False
    # mesmo nascimento + nome parecido (erro de digitação, sobrenome a mais/a menos)
    fortes, fracos = [], []
    for p in por_nasc.get(nasc, ()):
        k = info[p]['nc']
        t1, t2 = nc.split(), k.split()
        r = difflib.SequenceMatcher(None, nc, k).ratio()
        contido = set(t1) <= set(t2) or set(t2) <= set(t1)
        comuns = len(set(t1) & set(t2)) / max(1, min(len(set(t1)), len(set(t2))))
        if r >= 0.9 or (contido and t1[0] == t2[0]):
            fortes.append(p)
        elif r >= 0.85 or (t1 and t2 and t1[0] == t2[0] and comuns >= 0.75):
            fracos.append(p)
    if fortes:
        return set(fortes), 'NASCIMENTO + NOME PARECIDO', 'nome no Klingo: ' + ' / '.join(info[p]['nome'] for p in fortes), False
    if fracos:
        return set(fracos), 'NASCIMENTO + NOME PARECIDO', 'nome no Klingo: ' + ' / '.join(info[p]['nome'] for p in fracos) + ' (conferir se é a mesma pessoa)', True
    return set(), '', '', False


def marc_txt(m):
    return f"{br(m['data'])} {m['hora']} {UO.get(m['unidade'], m['unidade'])} — {m['procedimento']} ({m['status']}) {m['profissional']}"


# ---------- planilha ----------
wb = openpyxl.load_workbook(arq)
ws = wb['TODOS OS POLOS']
cab = [c.value for c in ws[1]]
linhas = [list(r) for r in ws.iter_rows(min_row=2, values_only=True) if any(v not in (None, '') for v in r)]
I = {k: i for i, k in enumerate(cab)}
iP, iCNS, iNasc, iPolo, iData, iEsp = I['Paciente'], I['CNS'], I['Nascimento'], I['Polo'], I['Data Agenda'], I['Especialidade']

achados = [achar(r[iP], iso(r[iNasc])) for r in linhas]
# sobrenome trocado: mesmo nascimento + consulta no próprio dia da chave + mesmo 1º nome
por_dia_nasc = collections.defaultdict(set)
for a in orto:
    if a['unidade'] in POLOS_OCI and a['procedimento'] == 'CONSULTA ORTOPEDIA' and a['status'] in FEITO:
        por_dia_nasc[(a['data'], a.get('nasc') or '')].add(a['id_paciente'])
for j, r in enumerate(linhas):
    ids, como, obs, conf = achados[j]
    if ids: continue
    prim = nome_norm(r[iP]).split()[:1]
    cand = {p for p in por_dia_nasc.get((iso(r[iData]), iso(r[iNasc])), ()) if info[p]['n'].split()[:1] == prim}
    if cand:
        achados[j] = (cand, 'NASCIMENTO + DIA + 1º NOME', 'nome no Klingo: ' + ' / '.join(info[p]['nome'] for p in cand), False)

# textos das consultas (pep.load)
pedido = collections.defaultdict(set)
for ids, *_ in achados:
    for p in ids:
        for m in porpac[p]:
            if re.match(r'CONSULTA', m['procedimento']) and m['status'] in FEITO and m['id_atendimento']:
                pedido[p].add(m['id_atendimento'])
if not ANOT or not os.path.exists(ANOT):
    alvo = (ANOT or saida) + '.pedido.json'
    json.dump([{'id_paciente': p, 'atendimentos': sorted(a)} for p, a in pedido.items()], open(alvo, 'w'))
    print('consultas para ler no Klingo:', sum(len(a) for a in pedido.values()), 'de', len(pedido), 'pacientes ->', alvo)
    sys.exit(0)
anot = json.load(open(ANOT, encoding='utf-8'))
texto = lambda m: (anot.get(str(m['id_atendimento'])) or {}).get('texto', '')

cont_cns = collections.Counter(r[iCNS] for r in linhas)
cont_nn = collections.Counter((nome_norm(r[iP]), r[iNasc]) for r in linhas)

res = []
for r, (ids, como, obs, conferir) in zip(linhas, achados):
    data_sis = iso(r[iData])
    chave = CHAVE_REGIAO.get(r[iEsp])
    obs_l = [obs] if obs else []
    ms = sorted([m for p in ids for m in porpac[p]], key=lambda m: (m['data'], m['hora']))
    cons = [m for m in ms if m['unidade'] in POLOS_OCI and re.match(r'CONSULTA', m['procedimento'], re.I)]
    evadiu = [m for m in cons if m['status'] in FEITO and re.search(EVASAO, norm(texto(m)))]
    feitas = [m for m in cons if m['status'] in FEITO and m['data'] <= HOJE and m not in evadiu]
    if evadiu:
        obs_l.append('evasão no Klingo (chamado e não respondeu / saiu sem consulta): ' + ', '.join(br(m['data']) for m in evadiu))
    futuras = [m for m in cons if m['data'] >= HOJE and m['status'] not in NAO and m not in feitas]
    tendas = [m for m in ms if m['unidade'] not in POLOS_OCI and re.match(r'CONSULTA', m['procedimento']) and m['status'] in FEITO]

    def bate(m):  # 'SIM' | 'OUTRA' | '?'
        regs = regioes(texto(m))
        if not texto(m): return '?', regs
        if chave is None or not regs: return ('SIM' if chave is None else '?'), regs
        return ('SIM' if chave in regs else 'OUTRA'), regs

    av = [(m, *bate(m)) for m in feitas]
    depois = [x for x in av if x[0]['data'] >= data_sis]
    antes = [x for x in av if x[0]['data'] < data_sis]
    # consulta NO DIA da chave = foi à consulta dessa chave (o médico pode ter anotado outra região)
    no_dia = [x for x in depois if x[0]['data'] == data_sis]
    d_ok = no_dia + [x for x in depois if x[1] in ('SIM', '?') and x not in no_dia]
    a_ok = [x for x in antes if x[1] == 'SIM']
    dias_antes = lambda x: (dt.date.fromisoformat(data_sis) - dt.date.fromisoformat(x[0]['data'])).days
    # mesma região até 7 dias antes da data do SISREG = consulta antecipada da mesma chave
    a_perto = [x for x in antes if x[1] in ('SIM', '?') and dias_antes(x) <= 7]
    if conferir and no_dia:  # nome/nascimento diferente, mas consultou no próprio dia da chave: é a mesma pessoa
        conferir = False
        obs_l.append('mesmo dia da chave confirma que é a mesma pessoa')
    regiao_txt = lambda x: '/'.join(x[2]) or 'sem região no texto'
    ref = None; bate_txt = ''
    if conferir and feitas + futuras:
        sit = 'CONFERIR'; x = (d_ok or depois or antes or [(futuras[0], '', [])])[0] if (feitas or futuras) else None
        ref = x[0]; bate_txt = x[1]
        obs_l.append(f'consulta no Klingo em {br(ref["data"])}')
    elif d_ok:
        sit = 'JÁ CONSULTOU'; ref, bate_txt = d_ok[0][0], d_ok[0][1]
        if d_ok[0] in no_dia:
            obs_l.append('consultou no dia marcado no SISREG')
            if bate_txt == 'OUTRA':
                obs_l.append(f'prontuário fala de {regiao_txt(d_ok[0])} (chave: {chave})')
        if bate_txt == '?':
            obs_l.append('texto da consulta não diz a região' if texto(ref) else 'consulta sem texto no prontuário')
    elif depois:  # consultou depois, mas de outra região
        sit = 'CONFERIR'; ref, bate_txt = depois[0][0], 'OUTRA'
        obs_l.append('consulta(s) depois da data do SISREG foram de outra região: ' + '; '.join(f'{br(x[0]["data"])} {regiao_txt(x)}' for x in depois) + f' (chave: {chave})')
    elif futuras:
        sit = 'AGENDADO NO KLINGO'; ref = futuras[0]
    elif a_perto:
        sit = 'JÁ CONSULTOU'; ref, bate_txt = a_perto[-1][0], a_perto[-1][1]
        obs_l.append(f'consultou {dias_antes(a_perto[-1])} dia(s) ANTES da data do SISREG ({br(data_sis)}) — consulta antecipada')
    elif a_ok:
        sit = 'CONFERIR'; ref, bate_txt = a_ok[-1][0], 'SIM'
        obs_l.append(f'consultou a mesma região em {br(ref["data"])}, ANTES da data do SISREG ({br(data_sis)}) — provavelmente já consultou')
    elif antes:
        sit = 'NÃO CONSULTOU'
        obs_l.append('só tem consulta ANTES da data do SISREG e de outra região/sem região: ' + '; '.join(f'{br(x[0]["data"])} {regiao_txt(x)}' for x in antes))
    else:
        sit = 'NÃO CONSULTOU'
        if cons:
            obs_l.append('marcação de consulta no Klingo sem atendimento (' + ', '.join(f'{br(m["data"])} {m["status"]}' for m in cons) + ')')
    if tendas and sit != 'JÁ CONSULTOU':
        obs_l.append('consultou ortopedia em tenda/programa: ' + ', '.join(f'{UO.get(m["unidade"])} {br(m["data"])}' for m in tendas))
    dup = cont_cns[r[iCNS]] > 1 or cont_nn[(nome_norm(r[iP]), r[iNasc])] > 1
    k = info[next(iter(ids))] if ids else None
    res.append({
        'r': r, 'sit': sit, 'dup': dup, 'como': como, 'obs': '; '.join(obs_l),
        'data': br(ref['data']) if ref else '', 'hora': ref['hora'] if ref else '',
        'unidade': UO.get(ref['unidade'], '') if ref else '', 'proc': ref['procedimento'] if ref else '',
        'status': ref['status'] if ref else '', 'medico': ref['profissional'] if ref else '',
        'regiao': ('/'.join(regioes(texto(ref))) or ('sem texto' if not texto(ref) else '—')) if ref and ref in feitas else '',
        'bate': {'SIM': 'SIM', 'OUTRA': 'NÃO', '?': 'NÃO DÁ PARA SABER'}.get(bate_txt, '') if chave or bate_txt == 'OUTRA' else ('TRAUMATO (qualquer)' if ref else ''),
        'resumo': texto(ref)[:600] if ref and ref in feitas else '',
        'nome_k': k['nome'] if k else '', 'cpf': k['cpf'] if k else '',
        'todas': ' | '.join(marc_txt(m) for m in ms),
        'uo_ref': ref['unidade'] if ref else None,
    })

print(collections.Counter(x['sit'] for x in res))
print(collections.Counter(x['como'] for x in res))
print(collections.Counter((x['sit'], x['bate']) for x in res if x['sit'] != 'NÃO CONSULTOU'))
print('2 chaves:', sum(x['dup'] for x in res))


# ---------- saída ----------
def fmt_cpf(c):
    c = re.sub(r'\D', '', c or '')
    return f'{c[:3]}.{c[3:6]}.{c[6:9]}-{c[9:]}' if len(c) == 11 else c


EXTRA = ['SITUAÇÃO KLINGO', 'DATA CONSULTA KLINGO', 'HORA', 'UNIDADE KLINGO', 'MÉDICO', 'REGIÃO NO PRONTUÁRIO', 'BATE COM A CHAVE?',
         'NOME NO KLINGO', 'CPF (KLINGO)', 'COMO ACHOU', 'OBS', 'TRECHO DO PRONTUÁRIO', 'TODAS AS MARCAÇÕES DE ORTOPEDIA NO KLINGO']


def linha_saida(x):
    return list(x['r']) + [x['sit'], x['data'], x['hora'], x['unidade'], x['medico'], x['regiao'], x['bate'],
                           x['nome_k'], fmt_cpf(x['cpf']), x['como'], x['obs'], x['resumo'], x['todas']]


out = openpyxl.Workbook()
out.remove(out.active)
AZUL = PatternFill('solid', fgColor='1F4E78'); VERDE = PatternFill('solid', fgColor='E2EFDA'); AMAR = PatternFill('solid', fgColor='FFF2CC')
VERM = PatternFill('solid', fgColor='FCE4D6')
COR = {'JÁ CONSULTOU': VERDE, 'AGENDADO NO KLINGO': AMAR, 'CONFERIR': VERM, 'NÃO CONSULTOU': None}
LARG = {'Paciente': 38, 'CNS': 17, 'Nascimento': 11, 'Solicitação': 11, 'Unidade Solicitante': 30, 'Telefones Alternativos': 30,
        'Procedimento': 34, 'Situação Agenda': 26, 'Semana Original': 23, 'Especialidade': 24, 'Data Agenda': 11, 'Telefone Principal': 16,
        'SITUAÇÃO KLINGO': 20, 'DATA CONSULTA KLINGO': 13, 'UNIDADE KLINGO': 18, 'MÉDICO': 28, 'REGIÃO NO PRONTUÁRIO': 18,
        'BATE COM A CHAVE?': 14, 'NOME NO KLINGO': 34, 'CPF (KLINGO)': 15, 'COMO ACHOU': 24, 'OBS': 60, 'TRECHO DO PRONTUÁRIO': 60,
        'TODAS AS MARCAÇÕES DE ORTOPEDIA NO KLINGO': 90}


def aba(titulo, itens):
    w = out.create_sheet(titulo[:31])
    h = cab + EXTRA
    w.append(h)
    for x in itens:
        w.append(linha_saida(x))
        f = COR.get(x['sit'])
        if f:
            for c in w[w.max_row][len(cab):len(cab) + 2]: c.fill = f
    for c in w[1]:
        c.font = Font(bold=True, color='FFFFFF'); c.fill = AZUL; c.alignment = Alignment(wrap_text=True, vertical='center')
    w.freeze_panes = 'B2'
    w.auto_filter.ref = f'A1:{get_column_letter(len(h))}{max(w.max_row, 2)}'
    for j, k in enumerate(h, 1):
        w.column_dimensions[get_column_letter(j)].width = LARG.get(k, 10)
    return w


dups = [x for x in res if x['dup']]
simples = [x for x in res if not x['dup']]
ordem = lambda x: (x['r'][iPolo], iso(x['r'][iData]), x['r'][I['Horário']] or '', nome_norm(x['r'][iP]))
SITS = ['JÁ CONSULTOU', 'AGENDADO NO KLINGO', 'CONFERIR', 'NÃO CONSULTOU']

# RESUMO
w = out.create_sheet('RESUMO')
w.append([f'Recaptação Ortopedia — SISREG não consultados de outubro x Klingo (consultado em {br(HOJE)})'])
w['A1'].font = Font(bold=True, size=13)
w.append([])
cab_res = ['Polo (SISREG)', 'Chaves (linhas)'] + SITS + ['das quais 2 CHAVES']
w.append(cab_res)
for c in w[3]: c.font = Font(bold=True, color='FFFFFF'); c.fill = AZUL; c.alignment = Alignment(wrap_text=True)
for polo in ['Gama', 'Samambaia', 'Sobradinho']:
    xs = [x for x in res if x['r'][iPolo] == polo]
    w.append([polo, len(xs)] + [sum(x['sit'] == s for x in xs) for s in SITS] + [sum(x['dup'] for x in xs)])
w.append(['TOTAL', len(res)] + [sum(x['sit'] == s for x in res) for s in SITS] + [len(dups)])
for c in w[w.max_row]: c.font = Font(bold=True)
w.append([])
w.append(['Onde consultou (unidade no Klingo)', 'JÁ CONSULTOU'])
for c in w[w.max_row]: c.font = Font(bold=True, color='FFFFFF'); c.fill = AZUL
for uo in [4, 3, 5]:
    w.append([UO[uo], sum(1 for x in res if x['sit'] == 'JÁ CONSULTOU' and x['uo_ref'] == uo)])
w.append([])
w.append(['Pacientes (CNS diferentes)', len({x['r'][iCNS] for x in res})])
w.append(['Pacientes com 2 chaves', len({x['r'][iCNS] for x in dups}), 'chaves', len(dups)])
w.append([])
for t in [
    'Como foi feito:',
    '• Klingo: agenda de 01/08/2026 a 07/12/2026. Conta como consulta a CONSULTA ORTOPEDIA nas unidades OCI - GAMA, OCI - SOBRADINHO',
    '  e OCI - SAMAMBAIA com status finalizado/concluído/atendido. Tendas (Saúde da Gente, Mais Saúde, Saúde nos Bairros) não contam (só OBS).',
    '• O Klingo não guarda CNS: o paciente foi achado pelo NOME + DATA DE NASCIMENTO (ou nascimento + nome parecido; ver COMO ACHOU).',
    '• O texto de cada consulta (prontuário) foi lido para ver a região do corpo e comparar com a chave do SISREG (Coluna, Ombro, Joelho...).',
    'JÁ CONSULTOU = consultou no dia marcado no SISREG (qualquer região), ou depois com o prontuário falando da mesma região',
    '  (ou sem região no texto / chave de Traumatologia).',
    'CONFERIR = consultou depois mas de outra região (pode ser outra chave), consultou a mesma região antes da data do SISREG,',
    '  ou nascimento/nome diferente entre SISREG e Klingo. A coluna OBS explica cada caso.',
    'NÃO CONSULTOU = sem consulta no Klingo nessas 3 unidades (homônimos com outro nascimento e evasões ficam na OBS).',
    '2 CHAVES = paciente com 2 solicitações de ortopedia; ficam só na aba 2 CHAVES, uma linha por chave, cada uma com a sua situação.',
]:
    w.append([t])
w.column_dimensions['A'].width = 36
for col in 'BCDEFG': w.column_dimensions[col].width = 16

aba('JÁ CONSULTOU', sorted([x for x in simples if x['sit'] == 'JÁ CONSULTOU'], key=lambda x: ([4, 3, 5].index(x['uo_ref']), ordem(x))))
for uo, nome in [(4, 'CONSULTOU OCI-GAMA'), (3, 'CONSULTOU OCI-SOBRADINHO'), (5, 'CONSULTOU OCI-SAMAMBAIA')]:
    aba(nome, sorted([x for x in simples if x['sit'] == 'JÁ CONSULTOU' and x['uo_ref'] == uo], key=ordem))
if any(x['sit'] == 'AGENDADO NO KLINGO' for x in simples):
    aba('AGENDADO NO KLINGO', sorted([x for x in simples if x['sit'] == 'AGENDADO NO KLINGO'], key=ordem))
for polo in ['Gama', 'Samambaia', 'Sobradinho']:
    aba('NÃO CONSULTOU ' + polo.upper(), sorted([x for x in simples if x['sit'] == 'NÃO CONSULTOU' and x['r'][iPolo] == polo], key=ordem))
aba('CONFERIR', sorted([x for x in simples if x['sit'] == 'CONFERIR'], key=ordem))
aba('2 CHAVES', sorted(dups, key=lambda x: (nome_norm(x['r'][iP]), iso(x['r'][iData]))))
out.save(saida)
print('salvo', saida)
json.dump([{k: v for k, v in x.items() if k != 'r'} | {'paciente': x['r'][iP], 'cns': x['r'][iCNS], 'sol': x['r'][I['Solicitação']], 'esp': x['r'][iEsp], 'polo': x['r'][iPolo], 'data_sis': x['r'][iData]} for x in res],
          open(saida + '.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=0, default=str)
