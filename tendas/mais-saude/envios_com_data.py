"""Mais Saúde (tenda): Envios de uma lista que JÁ VEM COM A DATA (ex.: "mais saude 22.11 - Ressonância.xls").

Entrada: planilha .xls/.xlsx com as colunas Data, Nome, Telefone, Procedimentos (1 linha por exame) + o config JSON
do evento (só usa "local" e "evento").
Regras:
- A data da planilha é respeitada (não troca ninguém de dia).
- Mesma pessoa no mesmo dia = 1 linha, com as áreas juntas ("Ressonância Magnética (coluna lombo-sacra e coluna
  torácica)"); a mesma área repetida no dia (2 linhas iguais) aparece uma vez só.
- Mesma pessoa em dias diferentes recebe uma mensagem por dia (lista no resumo para ela decidir).
- Telefone: separa números colados ("61992...61996..."), tira o 55, põe o 61 em quem veio sem DDD e o 9 no celular
  antigo; celular primeiro e, entre os celulares, o do DF/Entorno (61/62/64). Número cortado/inválido fica de fora.
  Sem telefone entra com o Telefone em branco (linha vermelha); só fixo entra em amarelo.

Uso (na pasta de trabalho, a que tem otools e planilhas; o .xls precisa do xlrd):
  uv run --project otools --with xlrd python otools/tendas/mais-saude/envios_com_data.py <planilha> \
      <config.json> <pasta-saida> --procedimento "Ressonância Magnética" --nome 24-a-26-11-2026-MaisSaude-6edicao-RM \
      [--ja-convocados "a-Envios.xlsx|b-Envios.xlsx"] [--csv sim] [--resumo arquivo.json]
--csv sim: grava também <nome>-Envios.csv (mesmas colunas; vírgula, UTF-8).
--ja-convocados: Envios já disparadas do evento; o resumo lista quem desta planilha já foi chamado (pelo telefone) e
para qual dia/procedimento.
"""
import collections, datetime as dt, json, re, sys, unicodedata
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

src, cfg_path, out_dir = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
opc = dict(zip(sys.argv[4::2], sys.argv[5::2]))
cfg = json.loads(cfg_path.read_text(encoding='utf-8-sig'))
PROC, NOME_ARQ, LOCAL = opc['--procedimento'], opc['--nome'], opc.get('--local', cfg.get('local', ''))
SEMANA = ['segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado', 'domingo']
AMARELO = PatternFill('solid', fgColor='FFFFF2CC')
VERMELHO = PatternFill('solid', fgColor='FFF4CCCC')

# palavras da área sem acento na planilha -> como vai na mensagem
ACENTO = {'CRANIO': 'crânio', 'TORACICA': 'torácica', 'ABDOMEN': 'abdômen', 'CORACAO': 'coração', 'TURCICA': 'túrcica',
          'COLANGIORRESSONANCIA': 'colangiorressonância', 'TORAX': 'tórax', 'MAO': 'mão', 'PE': 'pé', 'PESCOCO': 'pescoço',
          'ABDOMINAL': 'abdominal', 'PELVICA': 'pélvica', 'ARTICULACAO': 'articulação', 'COXOFEMORAL': 'coxofemoral'}


# ---------- leitura ----------
def linhas_planilha(caminho):
    """-> lista de (nº da linha, data, nome, telefone em texto, procedimento)."""
    if caminho.suffix.lower() == '.xls':
        import xlrd
        wb = xlrd.open_workbook(str(caminho))
        sh = wb.sheet_by_index(0)
        brutas = []
        for r in range(sh.nrows):
            vals = []
            for c in range(sh.ncols):
                cel = sh.cell(r, c)
                v = cel.value
                if cel.ctype == xlrd.XL_CELL_DATE: v = xlrd.xldate_as_datetime(v, wb.datemode).date()
                vals.append(v)
            brutas.append(vals)
    else:
        ws = openpyxl.load_workbook(caminho, read_only=True, data_only=True).worksheets[0]
        brutas = [list(r) for r in ws.iter_rows(values_only=True)]
    cab = [str(v or '').strip().lower() for v in brutas[0]]
    col = {k: next(i for i, h in enumerate(cab) if h.startswith(k)) for k in ('data', 'nome', 'telefone', 'procedimento')}
    out = []
    for n, r in enumerate(brutas[1:], 2):
        if not any(str(v or '').strip() for v in r): continue
        out.append((n, r[col['data']], str(r[col['nome']] or '').strip(), r[col['telefone']], str(r[col['procedimento']] or '').strip()))
    return out


def data_iso(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    if isinstance(v, (int, float)): return (dt.datetime(1899, 12, 30) + dt.timedelta(days=v)).date()
    d, m, a = re.findall(r'\d+', str(v))[:3]
    return dt.date(int(a) + (2000 if int(a) < 100 else 0), int(m), int(d))


def data_txt(d): return f'{d:%d/%m/%Y} ({SEMANA[d.weekday()]})'


# ---------- telefones: tel.py (mesma pasta) ----------
sys.path.insert(0, str(Path(__file__).resolve().parent))
from tel import REGIAO, celular, fmt, ordem_tel, telefones  # noqa: E402


# ---------- áreas ----------
def area(proc):
    s = re.sub(r'\s+', ' ', proc.upper()).strip()
    s = re.sub(r'^(RESSONANCIA|RESSONÂNCIA|TOMOGRAFIA)( MAGNETICA| MAGNÉTICA| COMPUTADORIZADA)?( DE| DO| DA)?\s*', '', s)
    s = re.sub(r'\s*\(UNILATERAL\)', '', s)
    s = re.sub(r'\bC/\s*', 'COM ', s)
    s = re.sub(r'\s*/\s*', '/', s)
    s = re.sub(r'[A-ZÀ-Ý]+', lambda m: ACENTO.get(m.group(), m.group().lower()), s)
    if ',' in s: s = ', '.join(s.split(', ')[:-1]) + ' e ' + s.split(', ')[-1]  # "cervical, dorsal e lombar"
    return s


def sem_acento(s): return unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode().upper()
def chave(nome): return re.sub(r'\s+', ' ', sem_acento(nome)).strip()
def juntar(itens): return itens[0] if len(itens) == 1 else ', '.join(itens[:-1]) + ' e ' + itens[-1]


# ---------- montagem ----------
linhas = linhas_planilha(src)
grupos = collections.OrderedDict()  # (nome, data) -> grupo
for n, data, nome, tel, proc in linhas:
    d = data_iso(data)
    g = grupos.setdefault((chave(nome), d), dict(nome=re.sub(r'\s+', ' ', nome), data=d, areas=[], linhas=[],
                                                 tels=[], fora=[], tels_brutos=[]))
    nums, fora, corr = telefones(tel)
    g.setdefault('corrigidos', set()).update(corr)
    g['linhas'].append(n)
    g['tels_brutos'].append(tel)
    a = area(proc)
    g.setdefault('contagem', collections.Counter())[a] += 1
    if a not in g['areas']: g['areas'].append(a)
    for x in nums:
        if x not in g['tels']: g['tels'].append(x)
    for f in fora:
        if f not in g['fora']: g['fora'].append(f)
for g in grupos.values():
    g['tels'].sort(key=ordem_tel(g['corrigidos']))

envios = sorted(grupos.values(), key=lambda g: (g['data'], g['linhas'][0]))
out_dir.mkdir(parents=True, exist_ok=True)
saida = out_dir / f'{NOME_ARQ}-Envios.xlsx'
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Envios'
ws.append(['Telefone', 'Nome', 'Data', 'Procedimento', 'Local'])
for cel in ws[1]: cel.font, cel.fill = Font(bold=True), PatternFill('solid', fgColor='FFD9D9D9')
for i, w in enumerate((18, 45, 26, 62, 50)): ws.column_dimensions[get_column_letter(i + 1)].width = w
ws.freeze_panes = 'A2'
for g in envios:
    tel = g['tels'][0] if g['tels'] else ''
    ws.append([fmt(tel) if tel else '', g['nome'], data_txt(g['data']), f"{PROC} ({juntar(g['areas'])})", LOCAL])
    if not tel or not celular(tel):
        for cel in ws[ws.max_row]: cel.fill = VERMELHO if not tel else AMARELO
ws.auto_filter.ref = ws.dimensions
wb.save(saida)
if opc.get('--csv'):  # mesma Envios em CSV (vírgula, UTF-8, igual ao otools/utilitarios/xlsx-to-csv)
    import csv
    with open(saida.with_suffix('.csv'), 'w', encoding='utf-8', newline='') as f:
        csv.writer(f).writerows([['' if v is None else v for v in r] for r in ws.iter_rows(values_only=True)])

# ---------- resumo ----------
por_pessoa = collections.defaultdict(list)
for g in envios: por_pessoa[chave(g['nome'])].append(g)
tel_rep = collections.defaultdict(list)
for g in envios:
    if g['tels']: tel_rep[g['tels'][0]].append(f"{g['nome']} ({g['data']:%d/%m})")
rel = dict(arquivo=str(saida), local=LOCAL, linhas_planilha=len(linhas), mensagens=len(envios),
           pessoas=len(por_pessoa),
           mensagens_por_dia={f'{d:%d/%m}': sum(1 for g in envios if g['data'] == d) for d in sorted({g['data'] for g in envios})},
           exames_por_dia={f'{d:%d/%m}': sum(len(g['linhas']) for g in envios if g['data'] == d) for d in sorted({g['data'] for g in envios})},
           areas=collections.Counter(a for n, _, _, _, p in linhas for a in [area(p)]),
           mais_de_uma_area_no_dia=[(g['nome'], f"{g['data']:%d/%m}", g['areas']) for g in envios if len(g['areas']) > 1],
           area_repetida_no_dia=[(g['nome'], f"{g['data']:%d/%m}", a, k) for g in envios for a, k in g['contagem'].items() if k > 1],
           em_mais_de_um_dia=[(gs[0]['nome'], [(f"{g['data']:%d/%m}", juntar(g['areas'])) for g in gs])
                              for gs in por_pessoa.values() if len(gs) > 1],
           sem_telefone=[(g['nome'], f"{g['data']:%d/%m}", g['fora']) for g in envios if not g['tels']],
           so_fixo=[(g['nome'], fmt(g['tels'][0]), f"{g['data']:%d/%m}") for g in envios if g['tels'] and not celular(g['tels'][0])],
           fora_da_regiao=[(g['nome'], fmt(g['tels'][0])) for g in envios if g['tels'] and g['tels'][0][:2] not in REGIAO],
           numeros_descartados=[(g['nome'], g['fora']) for g in envios if g['fora']],
           telefone_compartilhado={fmt(t): v for t, v in tel_rep.items() if len(v) > 1},
           telefones=[(g['nome'], [str(b) for b in dict.fromkeys(g['tels_brutos'])], [fmt(t) for t in g['tels']]) for g in envios])

if opc.get('--ja-convocados'):
    ja = collections.defaultdict(list)
    for f in opc['--ja-convocados'].split('|'):
        wsj = openpyxl.load_workbook(f, read_only=True).worksheets[0]
        it = wsj.iter_rows(values_only=True)
        cab = [str(c or '') for c in next(it)]
        it_t, it_n, it_d, it_p = (cab.index(k) for k in ('Telefone', 'Nome', 'Data', 'Procedimento'))
        for r in it:
            t = re.sub(r'\D', '', str(r[it_t] or ''))
            if t: ja[t].append((r[it_n], str(r[it_d])[:5], r[it_p], Path(f).name))
    cruz = []
    for g in envios:
        achou = [x for t in g['tels'] for x in ja.get(t, []) if chave(str(x[0]))[:12] == chave(g['nome'])[:12]]
        if achou: cruz.append((g['nome'], f"{g['data']:%d/%m}", sorted(set((d, p) for _, d, p, _ in achou))))
    rel['ja_convocados_no_evento'] = cruz

texto = json.dumps(rel, ensure_ascii=False, indent=1, default=str)
if '--resumo' in opc: Path(opc['--resumo']).write_text(texto, encoding='utf-8')
else: print(texto)
