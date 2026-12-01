"""Mais Saúde: Envios do laboratório a partir da "Relação Laboratório SMS" (guias AGUARDANDO/AUTORIZADO dos
laboratórios conveniados da SMS Novo Gama; aba "Pacientes": Laboratório | Nome | Telefone | Nascimento | ... | Qtd exames).

Regras (Mais Saúde 6ª ed., 23/11/2026 — "Todos nos 5 dias"):
- Mesma pessoa = mesmo nome e mesma data de nascimento (há quem esteja em 2 laboratórios): 1 mensagem.
- TODOS entram, divididos por igual pelos dias do config (passa das 400 vagas/dia do PDF de propósito).
- Quem já foi convocado no evento (--ja-convocados: Envios já disparadas; mesmo telefone + mesmo nome) vai no mesmo dia
  da convocação (o mais cedo, se tiver mais de um). Quem divide telefone com outro paciente (família) vai no mesmo dia:
  o de quem já foi convocado, se houver; senão os da família juntos. Número de mais de 5 pessoas (fixo da SMS/unidade,
  agente de saúde) não conta como família.
- O resto: sorteio com semente fixa (sem ordem alfabética, senão "só chama as ANAs"), cada família no dia com mais
  vaga sobrando.
- Telefone: tel.py (colados, sem DDD, +55, falsos "+55-61-900000001"); celular primeiro. Sem telefone também entra
  (linha vermelha, Telefone em branco); só fixo = linha amarela. Sem telefone com o nome completo igual ao de alguém
  já convocado (3+ palavras, um telefone só) usa o telefone e o dia dessa convocação.
- --geral outra-Envios.xlsx: junta esta Envios com outra(s) numa Envios geral; a mesma pessoa no mesmo dia (telefone +
  nome) vira uma linha só, "<procedimento da outra> + Exames laboratoriais".

Uso (na pasta de trabalho, a que tem otools e planilhas):
  uv run --project otools python otools/tendas/mais-saude/laboratorio.py <Relacao_Laboratorio.xlsx> <config.json>
      <pasta-saida> [--ja-convocados "a-Envios.xlsx|b-Envios.xlsx"] [--geral "c-Envios.xlsx"] [--semente 20261123]
      [--procedimento "Exames laboratoriais"] [--csv sim] [--resumo arquivo.json]
Saída: <nome_arquivo>-Laboratorio-Envios.xlsx e, com --geral, <nome_arquivo>-Geral-Correcao-e-Laboratorio-Envios.xlsx.
"""
import collections, csv, datetime as dt, difflib, json, random, re, sys, unicodedata
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
from tel import celular, fmt, ordem_tel, telefones  # noqa: E402

src, cfg_path, out_dir = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
opc = dict(zip(sys.argv[4::2], sys.argv[5::2]))
cfg = json.loads(cfg_path.read_text(encoding='utf-8-sig'))
DIAS, LOCAL = cfg['dias'], opc.get('--local', cfg.get('local', ''))
N = len(DIAS)
PROC = opc.get('--procedimento', 'Exames laboratoriais')
SEMENTE = int(opc.get('--semente', '20261123'))
SEMANA = ['segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado', 'domingo']
AMARELO = PatternFill('solid', fgColor='FFFFF2CC')
VERMELHO = PatternFill('solid', fgColor='FFF4CCCC')
POUCO = {'DA', 'DE', 'DO', 'DAS', 'DOS', 'E'}


def data_txt(d): return f'{DIAS[d]} ({SEMANA[dt.datetime.strptime(DIAS[d], "%d/%m/%Y").weekday()]})'
def sem_acento(s): return unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().upper()
def palavras(s): return [w for w in re.findall(r'[A-Z]+', sem_acento(s)) if w not in POUCO]
def digitos(s): return re.sub(r'\D', '', str(s or ''))


def mesmo_nome(a, b):
    """Mesmo primeiro nome e o resto igual/parecido (erro de digitação, sobrenome a menos)."""
    pa, pb = palavras(a), palavras(b)
    if not pa or not pb or pa[0] != pb[0]: return False
    curto, longo = sorted((pa, pb), key=len)
    return set(curto) <= set(longo) or difflib.SequenceMatcher(None, ' '.join(pa), ' '.join(pb)).ratio() >= 0.85


def dia_de(txt):
    """'24/11/2026 (terça-feira)' -> índice do dia no config (None se fora do evento)."""
    return next((i for i, d in enumerate(DIAS) if str(txt or '').startswith(d[:5])), None)


# ---------- leitura: 1 pessoa = nome + nascimento ----------
ws = openpyxl.load_workbook(src, read_only=True, data_only=True)['Pacientes']
it = ws.iter_rows(values_only=True)
cab = [str(c or '').strip().lower() for c in next(it)]
col = lambda k: next(i for i, h in enumerate(cab) if h.startswith(k))
cL, cN, cT, cB, cQ = col('laborat'), col('nome'), col('telefone'), col('nascimento'), col('qtd')
pessoas = {}
linhas = 0
for r in it:
    if not r[cN]: continue
    linhas += 1
    nome = re.sub(r'\s+', ' ', str(r[cN])).strip()
    p = pessoas.setdefault((' '.join(re.findall(r'[A-Z]+', sem_acento(nome))), r[cB]),
                           dict(nome=nome, labs=[], tels=[], corr=set(), fora=[], exames=0))
    if r[cL] not in p['labs']: p['labs'].append(r[cL])
    p['exames'] += r[cQ] or 0
    nums, fora, corr = telefones(r[cT])
    p['corr'] |= corr
    p['fora'] += fora
    for n in nums:
        if n not in p['tels']: p['tels'].append(n)
P = list(pessoas.values())
for p in P: p['tels'].sort(key=ordem_tel(p['corr']))

# ---------- quem já foi convocado no evento ----------
conv = collections.defaultdict(list)  # telefone -> [(nome, dia)]
for f in filter(None, opc.get('--ja-convocados', '').split('|')):
    wsj = openpyxl.load_workbook(f, read_only=True).worksheets[0]
    itj = wsj.iter_rows(values_only=True)
    cj = [str(c or '') for c in next(itj)]
    jt, jn, jd = cj.index('Telefone'), cj.index('Nome'), cj.index('Data')
    for r in itj:
        d = dia_de(r[jd])
        if digitos(r[jt]) and d is not None: conv[digitos(r[jt])].append((str(r[jn]), d))
# Número de mais de 5 pessoas diferentes não é de família (o fixo da SMS/unidade "(61) 3315-2425" tinha 89 pacientes
# na lista de 23/11 e juntava todos num dia só): não junta ninguém por ele.
LIMITE_FAMILIA = 5
nomes_do_tel = collections.defaultdict(set)
for p in P:
    for t in p['tels']: nomes_do_tel[t].add(' '.join(palavras(p['nome'])))
for t, hs in conv.items():
    for n, _ in hs: nomes_do_tel[t].add(' '.join(palavras(n)))
COLETIVO = {t for t, s in nomes_do_tel.items() if len(s) > LIMITE_FAMILIA}
# Sem telefone na lista da SMS, mas com o nome completo IGUAL ao de alguém já convocado (3+ palavras, um telefone só):
# é a mesma pessoa -> usa o telefone e o dia da convocação (23/11: 90 dos 536 sem telefone tinham nome igual).
tel_do_nome = collections.defaultdict(set)
for t, hs in conv.items():
    for n, _ in hs: tel_do_nome[' '.join(palavras(n))].add(t)
for p in P:
    chave_p = ' '.join(palavras(p['nome']))
    ts = tel_do_nome.get(chave_p, set())
    if not p['tels'] and len(chave_p.split()) >= 3 and len(ts) == 1 and not ts & COLETIVO:
        p['tels'], p['tel_pelo_nome'] = list(ts), True
for p in P:
    hits = [h for t in p['tels'] for h in conv.get(t, [])]
    p['dia_proprio'] = min((d for n, d in hits if mesmo_nome(p['nome'], n)), default=None)
    # alguém da família (mesmo telefone, outro nome) já convocado
    p['dia_tel'] = min((d for t in p['tels'] if t not in COLETIVO for _, d in conv.get(t, [])), default=None)

# ---------- famílias: pacientes desta lista que dividem telefone (menos os números coletivos) ----------
pai = list(range(len(P)))
def raiz(i):
    while pai[i] != i: pai[i] = pai[pai[i]]; i = pai[i]
    return i
por_tel = collections.defaultdict(list)
for i, p in enumerate(P):
    for t in p['tels']:
        if t not in COLETIVO: por_tel[t].append(i)
for idx in por_tel.values():
    for j in idx[1:]: pai[raiz(j)] = raiz(idx[0])
familias = collections.defaultdict(list)
for i, p in enumerate(P): familias[raiz(i)].append(p)

# ---------- dias ----------
alvo = [len(P) // N + (1 if d < len(P) % N else 0) for d in range(N)]
cont = [0] * N
livres = []
for fam in familias.values():
    proprio = [p['dia_proprio'] for p in fam if p['dia_proprio'] is not None]
    tel_ = [p['dia_tel'] for p in fam if p['dia_tel'] is not None]
    d = min(proprio) if proprio else (min(tel_) if tel_ else None)
    if d is None: livres.append(fam); continue
    for p in fam: p['dia'], p['motivo'] = d, ('já convocado' if p['dia_proprio'] is not None else 'família convocada')
    cont[d] += len(fam)
random.Random(SEMENTE).shuffle(livres)
for fam in livres:
    d = max(range(N), key=lambda d: (alvo[d] - cont[d], -d))
    for p in fam: p['dia'], p['motivo'] = d, ('família' if len(fam) > 1 else 'sorteio')
    cont[d] += len(fam)


# ---------- Envios ----------
def cor(tel): return 2 if not tel else (1 if not celular(digitos(tel)) else 0)


def gravar(linhas_, caminho):
    """linhas_: dicts tel (formatado ou ''), nome, dia, proc. Vermelho = sem telefone, amarelo = só fixo."""
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook(); w = wb.active; w.title = 'Envios'
    w.append(['Telefone', 'Nome', 'Data', 'Procedimento', 'Local'])
    for c_ in w[1]: c_.font, c_.fill = Font(bold=True), PatternFill('solid', fgColor='FFD9D9D9')
    for i, larg in enumerate((18, 45, 26, 62, 50)): w.column_dimensions[get_column_letter(i + 1)].width = larg
    w.freeze_panes = 'A2'
    for e in sorted(linhas_, key=lambda e: (e['dia'], cor(e['tel']), sem_acento(e['nome']))):
        w.append([e['tel'], e['nome'], data_txt(e['dia']), e['proc'], LOCAL])
        if cor(e['tel']):
            for c_ in w[w.max_row]: c_.fill = VERMELHO if cor(e['tel']) == 2 else AMARELO
    w.auto_filter.ref = w.dimensions
    wb.save(caminho)
    if opc.get('--csv'):  # mesma Envios em CSV (vírgula, UTF-8, igual ao otools/utilitarios/xlsx-to-csv)
        with open(caminho.with_suffix('.csv'), 'w', encoding='utf-8', newline='') as f:
            csv.writer(f).writerows([['' if v is None else v for v in r] for r in w.iter_rows(values_only=True)])


lab = [dict(tel=fmt(p['tels'][0]) if p['tels'] else '', nome=p['nome'], dia=p['dia'], proc=PROC, p=p) for p in P]
saida = out_dir / f"{cfg['nome_arquivo']}-Laboratorio-Envios.xlsx"
gravar(lab, saida)
print('Laboratório:', saida)

# ---------- Envios geral (--geral) ----------
juntados = []
if opc.get('--geral'):
    outras = []
    for f in opc['--geral'].split('|'):
        wsg = openpyxl.load_workbook(f, read_only=True).worksheets[0]
        itg = wsg.iter_rows(values_only=True)
        cg = [str(c or '') for c in next(itg)]
        for r in itg:
            if r[cg.index('Nome')]:
                outras.append(dict(tel=r[cg.index('Telefone')] or '', nome=r[cg.index('Nome')],
                                   dia=dia_de(r[cg.index('Data')]), proc=r[cg.index('Procedimento')]))
    geral, usados = [], set()
    idx_out = collections.defaultdict(list)
    for o in outras: idx_out[(digitos(o['tel']), o['dia'])].append(o)
    for e in lab:
        o = next((o for t in e['p']['tels'] for o in idx_out.get((t, e['dia']), [])
                  if id(o) not in usados and mesmo_nome(o['nome'], e['nome'])), None)
        if o:
            usados.add(id(o))
            o['proc'] = f"{o['proc']} + {PROC}"
            juntados.append((o['nome'], DIAS[e['dia']][:5], o['proc']))
        else: geral.append(e)
    geral += outras
    saida_g = out_dir / f"{cfg['nome_arquivo']}-Geral-Correcao-e-Laboratorio-Envios.xlsx"
    gravar(geral, saida_g)
    print('Geral:', saida_g, len(geral), 'linhas')

# ---------- resumo ----------
rel = dict(arquivo=str(saida), linhas_planilha=linhas, pessoas=len(P),
           em_mais_de_um_laboratorio=sum(1 for p in P if len(p['labs']) > 1),
           por_dia={DIAS[d]: dict(pessoas=sum(1 for p in P if p['dia'] == d),
                                  celular=sum(1 for e in lab if e['dia'] == d and cor(e['tel']) == 0),
                                  so_fixo=sum(1 for e in lab if e['dia'] == d and cor(e['tel']) == 1),
                                  sem_telefone=sum(1 for e in lab if e['dia'] == d and cor(e['tel']) == 2),
                                  exames=sum(p['exames'] for p in P if p['dia'] == d)) for d in range(N)},
           motivo_do_dia=collections.Counter(p['motivo'] for p in P),
           telefone_pelo_nome_da_convocacao=[(p['nome'], fmt(p['tels'][0]), DIAS[p['dia']][:5]) for p in P
                                             if p.get('tel_pelo_nome')],
           telefones_descartados=sum(1 for p in P if p['fora']),
           exemplos_descartados=[(p['nome'], p['fora']) for p in P if p['fora']][:15],
           familias_mesmo_telefone=sum(1 for f in familias.values() if len(f) > 1),
           maior_familia=max(len(f) for f in familias.values()),
           numeros_coletivos={fmt(t): dict(pessoas=len(nomes_do_tel[t]),
                                           so_esse_numero=sum(1 for p in P if p['tels'] and p['tels'][0] == t))
                              for t in COLETIVO},
           semente=SEMENTE)
if opc.get('--geral'):
    rel['geral'] = dict(linhas=len(geral), juntados_numa_linha=len(juntados), exemplos_juntados=juntados[:10],
                        por_dia={DIAS[d]: sum(1 for e in geral if e['dia'] == d) for d in range(N)})
texto = json.dumps(rel, ensure_ascii=False, indent=1, default=str)
if '--resumo' in opc: Path(opc['--resumo']).write_text(texto, encoding='utf-8')
else: print(texto)
