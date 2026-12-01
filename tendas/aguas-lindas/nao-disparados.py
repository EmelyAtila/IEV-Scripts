"""Compara a Base Unificada de pacientes com Envios já feitas e gera a Envios só com quem ainda NÃO foi disparado.

Mesmo paciente = nome igual (sem acento/maiúsculas, também sem DE/DA/DO) ou mesmo telefone + mesmo primeiro nome.
Só telefone igual com outro nome = outra pessoa da família: continua como não disparado.
Ninguém é eliminado: telefone vazio ou incompleto entra com o Telefone em branco (linha em vermelho claro).

Uso (na pasta de trabalho, a que tem otools e planilhas):
  uv run --project otools python otools/tendas/aguas-lindas/nao-disparados.py <Base_Unificada.xlsx> <saida-prefixo> \
      --procedimento "Exames laboratoriais" --local "..." --link "..." [--data ""] <Envios-ja-disparada.xlsx> [...]
  Sorteio + lote (lista inteira numerada Nº em ordem aleatória; os primeiros recebem as datas do lote):
      ... --sorteio 20261109 --lote "10/11/2026:100,11/11/2026:100,12/11/2026:252,13/11/2026:500" --lote-num 1
  --conferencia sim: também grava <prefixo>-lista.xlsx (CPF, telefone do sistema, observações, já disparados).
"""
import collections, random, re, sys, unicodedata
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

base_arq, prefixo = Path(sys.argv[1]), Path(sys.argv[2])
resto = sys.argv[3:]
opc, envios_arqs = {}, []
while resto:
    if resto[0].startswith('--'): opc[resto[0]] = resto[1]; resto = resto[2:]
    else: envios_arqs.append(Path(resto[0])); resto = resto[1:]
PROC, LOCAL, LINK, DATA = opc['--procedimento'], opc['--local'], opc['--link'], opc.get('--data', '')
VERMELHO = PatternFill('solid', fgColor='FFF4CCCC')
PREP = {'DE', 'DA', 'DO', 'DAS', 'DOS', 'E'}


def nn(s):
    s = unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().upper()
    return ' '.join(re.sub(r'[^A-Z ]', ' ', s).split())


def sem_prep(s): return ' '.join(w for w in nn(s).split() if w not in PREP)


def tel_base(t):
    """'61 - 99859 - 1174' -> ('61998591174', None); vazio/incompleto -> ('', motivo).
    O sistema agrupa número de 8 dígitos como 5-3 ('61 - 98136 - 170' = 9813-6170): é celular antigo, põe o 9
    (conferido com a Envios: bate com o telefone já disparado)."""
    if t is None or not str(t).strip(): return '', 'SEM TELEFONE'
    g = [re.sub(r'\D', '', x) for x in str(t).split('-')]
    ddd, n = g[0], ''.join(g[1:])
    if len(ddd) == 2 and ddd[0] != '0':
        if len(n) == 9 and n[0] == '9': return ddd + n, None
        if len(n) == 8 and n[0] in '6789': return ddd + '9' + n, 'CELULAR ANTIGO - 9 INSERIDO'
        if len(n) == 8 and n[0] in '2345': return ddd + n, 'SÓ TELEFONE FIXO'
    return '', f'TELEFONE INCOMPLETO ({t})'


def mesmo_tel(a, b):
    """Telefones que podem ser da mesma pessoa: um deles vazio, iguais ou só 1 dígito diferente (erro de digitação)."""
    return not a or not b or (len(a) == len(b) and sum(x != y for x, y in zip(a, b)) <= 1)


def fmt(n): return f'({n[:2]}) {n[2:-4]}-{n[-4:]}' if n else ''


# já disparados: nome -> (arquivo, telefone); telefone -> nomes
disp_nome, disp_sp, disp_tel = {}, {}, collections.defaultdict(list)
for arq in envios_arqs:
    ws = openpyxl.load_workbook(arq, read_only=True).active
    rows = ws.iter_rows(values_only=True)
    cab = [str(c or '').strip().upper() for c in next(rows)]
    ci_t, ci_n = cab.index('TELEFONE'), cab.index('NOME')
    for r in rows:
        if not r[ci_n]: continue
        k, t = nn(r[ci_n]), re.sub(r'\D', '', str(r[ci_t] or ''))
        item = (arq.name, r[ci_n], r[ci_t] or '', t)
        disp_nome.setdefault(k, []).append(item)
        disp_sp.setdefault(sem_prep(r[ci_n]), []).append(item)
        if t: disp_tel[t].append(k)

wb = openpyxl.load_workbook(base_arq, read_only=True)
pendentes, ja, achados = [], [], set()
for aba, ci_id, ci_nome in (('Base Unificada', 0, 1), ('Sem CPF', 1, 0)):
    if aba not in wb.sheetnames: continue
    rows = wb[aba].iter_rows(values_only=True)
    cab = [str(c or '').strip() for c in next(rows)]
    ci_tel, ci_idade, ci_ano = cab.index('TELEFONE'), cab.index('IDADE (ÚLTIMO PEDIDO)'), cab.index('ANO')
    for r in rows:
        if not r[ci_nome]: continue
        nome, k = str(r[ci_nome]).strip(), nn(r[ci_nome])
        num, obs = tel_base(r[ci_tel])
        par, como = None, None
        mesmo_nome = disp_nome.get(k) or disp_sp.get(sem_prep(nome)) or []
        par = next((p for p in mesmo_nome if mesmo_tel(num, p[3])), None)
        if par: como = 'nome igual'
        elif mesmo_nome:  # homônimo com outro telefone: não elimina, marca para conferir
            obs = '; '.join(filter(None, [obs, 'MESMO NOME DE QUEM JÁ FOI DISPARADO, TELEFONE DIFERENTE ('
                                          + ', '.join(p[2] for p in mesmo_nome) + ') - CONFERIR']))
        if not par and not mesmo_nome and num in disp_tel:
            mesmos = [x for x in disp_tel[num] if x.split()[0] == k.split()[0]]
            if mesmos: par, como = disp_nome[mesmos[0]][0], 'telefone + primeiro nome'
            else: obs = '; '.join(filter(None, [obs, 'TELEFONE IGUAL AO DE OUTRO PACIENTE JÁ DISPARADO (' + ', '.join(disp_tel[num]) + ')']))
        ident = ('CPF ' if aba == 'Base Unificada' else 'CNS ') + str(r[ci_id] or '')
        linha = [ident, nome, fmt(num), r[ci_tel] or '', obs or '', r[ci_idade], r[ci_ano]]
        if par:
            ja.append(linha[:4] + [como, par[1], par[2], par[0]]); achados.add(nn(par[1]))
        else:
            pendentes.append((linha, fmt(num)))


def cabecalho(ws, titulos, larguras):
    ws.append(titulos)
    for c in ws[1]: c.font, c.fill = Font(bold=True), PatternFill('solid', fgColor='FFD9D9D9')
    for i, w in enumerate(larguras): ws.column_dimensions[get_column_letter(i + 1)].width = w
    ws.freeze_panes = 'A2'


# Sequência (Nº): com --sorteio, os pacientes com celular vão em ordem aleatória (semente fixa = mesma ordem sempre);
# depois só fixo, homônimos para CONFERIR e sem telefone válido. Sem --sorteio, fica na ordem da base.
if '--sorteio' in opc:
    celular = lambda l, tel: len(re.sub(r'\D', '', tel)) == 11 and 'CONFERIR' not in l[4]
    pool = [p for p in pendentes if celular(*p)]
    random.Random(int(opc['--sorteio'])).shuffle(pool)
    pendentes = pool + [p for p in pendentes if not celular(*p)]
# --lote "10/11/2026:100,11/11/2026:100,...": os primeiros da sequência recebem essas datas (lote --lote-num)
lote = [(d, int(n)) for d, n in (x.split(':') for x in opc.get('--lote', '').split(',') if x)]
datas = [d for d, n in lote for _ in range(n)]
LOTE_NUM = opc.get('--lote-num', '1')

prefixo.parent.mkdir(parents=True, exist_ok=True)
COLS = (['Nº', 'Telefone', 'Nome', 'Data', 'Procedimento', 'Local', 'Link', 'Lote'], (8, 18, 45, 14, 22, 42, 42, 10))
env = openpyxl.Workbook(); ws = env.active; ws.title = 'Envios'
cabecalho(ws, *COLS)
lt = openpyxl.Workbook(); wl = lt.active; wl.title = 'Envios'
cabecalho(wl, *COLS)
for i, (linha, tel) in enumerate(pendentes, 1):
    data = datas[i - 1] if i <= len(datas) else (DATA or None)
    nova = [i, tel, linha[1], data, PROC, LOCAL, LINK, f'Lote {LOTE_NUM}' if i <= len(datas) else None]
    for w in ([ws, wl] if i <= len(datas) else [ws]):
        w.append(nova)
        if not tel:
            for c in w[w.max_row]: c.fill = VERMELHO
ws.auto_filter.ref = ws.dimensions
env.save(f'{prefixo}-Envios.xlsx')
if datas: lt.save(f'{prefixo}-Lote{LOTE_NUM}-Envios.xlsx')

lst = openpyxl.Workbook(); ws = lst.active; ws.title = 'Não disparados'
cabecalho(ws, ['Nº', 'CPF/CNS', 'Nome', 'Telefone', 'Telefone no sistema', 'Observação', 'Idade (último pedido)', 'Ano',
               'Data', 'Lote'], (8, 20, 45, 18, 20, 50, 12, 12, 14, 10))
for i, (linha, tel) in enumerate(pendentes, 1):
    ws.append([i] + linha + ([datas[i - 1], f'Lote {LOTE_NUM}'] if i <= len(datas) else [None, None]))
    if not tel:
        for c in ws[ws.max_row]: c.fill = VERMELHO
ws.auto_filter.ref = ws.dimensions
ws = lst.create_sheet('Já disparados')
cabecalho(ws, ['CPF/CNS', 'Nome na base', 'Telefone', 'Telefone no sistema', 'Como bateu', 'Nome na Envios',
               'Telefone na Envios', 'Envios'], (20, 45, 18, 20, 24, 45, 18, 50))
for l in ja: ws.append(l)
ws.auto_filter.ref = ws.dimensions
if '--conferencia' in opc:  # ela só quer originais + Envios na pasta (09/11); lista só quando pedir
    lst.save(f'{prefixo}-lista.xlsx')

obs = collections.Counter()
for linha, tel in pendentes:
    o = linha[4]
    obs['sem telefone' if o.startswith('SEM TELEFONE') else 'telefone incompleto' if 'INCOMPLETO' in o
        else 'só fixo' if 'FIXO' in o else 'com celular'] += 1
print('Base:', len(pendentes) + len(ja), '| já disparados:', len(ja), collections.Counter(l[4] for l in ja),
      '| não disparados:', len(pendentes))
print('Telefone dos não disparados:', dict(obs))
print('Ano dos não disparados:', dict(collections.Counter(l[6] for l, _ in pendentes)))
print('Mesmo telefone de alguém já disparado:', sum('IGUAL AO DE OUTRO' in l[4] for l, _ in pendentes))
print('Mesmo nome, telefone diferente (CONFERIR):', [(l[1], l[2]) for l, _ in pendentes if 'CONFERIR' in l[4]])
print('Celular antigo (9 inserido):', sum('9 INSERIDO' in l[4] for l, _ in pendentes))
print('Disparados que não estão na base:', len(set(disp_nome) - achados))
if datas:
    print(f'Lote {LOTE_NUM}: Nº 1 a {len(datas)}', dict(collections.Counter(datas)))
