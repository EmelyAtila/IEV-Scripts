"""Saúde nos Bairros (Águas Lindas): arruma a planilha "a disparar" e gera a Envios.

- Separa telefones colados ("6198...6199..." -> um número por vez), põe o 9 nos celulares antigos de 8 dígitos,
  celular primeiro (WhatsApp); número incompleto (ex.: 619917870) não vai para o disparo e fica marcado.
- Envios: Telefone, Nome, Data, Procedimento, Local, Link (as variáveis da mensagem), com todos os pacientes;
  quem não tem telefone válido entra com o Telefone em branco (linha em vermelho claro).
- Lista arrumada (só com --conferencia sim): Data, Paciente, Telefone, Outros telefones, Observação + demais colunas.
- Sem coluna DATA_ATENDIMENTO: divide na ordem da planilha, --por-dia pacientes em cada data de --datas.

Uso (na pasta de trabalho, a que tem otools e planilhas):
  uv run --project otools python otools/tendas/aguas-lindas/gerar.py <planilha.xlsx> <pasta-saida> \
      --abas "RM a disparar" --procedimento "Ressonância" --local "..." --link "..." --nome 10-a-13-11-2026-AguasLindas-RM
  ... --datas 10/11/2026,11/11/2026,12/11/2026,13/11/2026 --por-dia 400   (planilha sem data, ex.: Laboratório)
  --abas: prefixos dos nomes das abas que entram na Envios (separados por |; vazio = todas); as outras só vão na arrumada.
"""
import collections, re, sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

src, out_dir = Path(sys.argv[1]), Path(sys.argv[2])
opc = dict(zip(sys.argv[3::2], sys.argv[4::2]))
ABAS = [a.strip().lower() for a in opc.get('--abas', '').split('|') if a.strip()]
PROC, LOCAL, LINK, NOME = opc['--procedimento'], opc['--local'], opc['--link'], opc['--nome']
DATAS = [d.strip() for d in opc.get('--datas', '').split(',') if d.strip()]
POR_DIA = int(opc.get('--por-dia', 0))
DDD_REGIAO = {'61', '62', '64'}
IGNORAR = {'TELEFONE', 'PACIENTE', 'DATA_ATENDIMENTO', 'NOME_EVENTO', 'INFO_EVENTO', 'LOCAL_EVENTO'}
VERMELHO = PatternFill('solid', fgColor='FFF4CCCC')


def segmentos(d):
    """Todas as formas de cortar a sequência em telefones DDD+9 dígitos (celular) ou DDD+8 dígitos."""
    if not d: return [[]]
    res = []
    if len(d) >= 10 and d[0] != '0' and d[1] != '0':
        if len(d) >= 11 and d[2] == '9':
            res += [[d[:11]] + r for r in segmentos(d[11:])]
        if d[2] in '23456789':
            res += [[d[:10]] + r for r in segmentos(d[10:])]
    return res


def telefones(v):
    """-> (números, problema). Celular primeiro; entre celulares, o da região (evento no Entorno do DF)."""
    d = re.sub(r'\D', '', str(v or ''))
    if not d: return [], 'SEM TELEFONE'
    if len(d) in (8, 9):
        if d.startswith('61') or (len(d) == 9 and d[0] != '9'):
            return [], f'TELEFONE INCOMPLETO ({d})'
        d = '61' + d
    opcoes = segmentos(d)
    if not opcoes: return [], f'TELEFONE INVÁLIDO ({d})'
    melhor = max(opcoes, key=lambda s: (sum(n[:2] in DDD_REGIAO for n in s), sum(len(n) == 11 for n in s)))
    nums = []
    for n in melhor:
        if len(n) == 10 and n[2] in '6789': n = n[:2] + '9' + n[2:]  # celular antigo: põe o 9
        if n not in nums: nums.append(n)
    return sorted(nums, key=lambda n: (not (len(n) == 11 and n[2] == '9'), n[:2] not in DDD_REGIAO)), None


def fmt(n): return f'({n[:2]}) {n[2:-4]}-{n[-4:]}' if len(n) in (10, 11) else n


def ordem_data(s): return tuple(reversed(s.split('/')))


wb = openpyxl.load_workbook(src)
envios, arrumada, avisos = [], {}, collections.defaultdict(list)
n_sem_data = 0
for ws in wb.worksheets:
    entra = not ABAS or any(ws.title.lower().startswith(a) for a in ABAS)
    cab_orig = [str(c or '').strip() for c in next(ws.iter_rows(max_row=1, values_only=True))]
    cab = [c.upper() for c in cab_orig]
    col = {c: i for i, c in enumerate(cab)}
    extras = [i for i, c in enumerate(cab) if c and c not in IGNORAR]
    linhas = arrumada.setdefault(ws.title, ([cab_orig[i] for i in extras], []))[1]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not any(r): continue
        nome = re.sub(r'\s+', ' ', str(r[col['PACIENTE']] or '')).strip()
        bruto = str(r[col['TELEFONE']] or '').strip()
        nums, problema = telefones(bruto)
        if 'DATA_ATENDIMENTO' in col:
            data = str(r[col['DATA_ATENDIMENTO']] or '').strip()
        else:  # divide na ordem da planilha: POR_DIA em cada data
            data = DATAS[min(n_sem_data // POR_DIA, len(DATAS) - 1)]
            n_sem_data += 1
        obs = []
        if problema: obs.append(problema + ' - NÃO DISPARADO')
        else:
            if len(nums[0]) == 10: obs.append('SÓ TELEFONE FIXO')
            digitos = re.sub(r'\D', '', bruto)
            if len(digitos) == 10 and digitos[2] in '6789':  # único número, celular antigo de 8 dígitos
                obs.append('CELULAR ANTIGO - 9 INSERIDO')
            fora = [n[:2] for n in nums if n[:2] not in DDD_REGIAO]
            if fora: obs.append('DDD DE FORA: ' + ', '.join(fora))
        for o in obs: avisos[o.split(' (')[0]].append((ws.title, nome, bruto))
        linhas.append([data, nome, fmt(nums[0]) if nums else '', ', '.join(map(fmt, nums[1:])), '; '.join(obs)]
                      + [r[i] for i in extras])
        if entra:
            envios.append([fmt(nums[0]) if nums else '', nome, data, PROC, LOCAL, LINK])

out_dir.mkdir(parents=True, exist_ok=True)


def cabecalho(ws, titulos, larguras):
    ws.append(titulos)
    for c in ws[1]: c.font, c.fill = Font(bold=True), PatternFill('solid', fgColor='FFD9D9D9')
    for i, w in enumerate(larguras): ws.column_dimensions[get_column_letter(i + 1)].width = w
    ws.freeze_panes = 'A2'


env = openpyxl.Workbook(); ws = env.active; ws.title = 'Envios'
cabecalho(ws, ['Telefone', 'Nome', 'Data', 'Procedimento', 'Local', 'Link'], (18, 45, 14, 22, 42, 42))
for l in sorted(envios, key=lambda l: ordem_data(l[2])):
    ws.append(l)
    if not l[0]:
        for c in ws[ws.max_row]: c.fill = VERMELHO
env.save(out_dir / f'{NOME}-Envios.xlsx')

arr = openpyxl.Workbook(); arr.remove(arr.active)
for aba, (extras, linhas) in arrumada.items():
    ws = arr.create_sheet(aba.strip()[:31])
    cabecalho(ws, ['Data', 'Paciente', 'Telefone', 'Outros telefones', 'Observação'] + extras,
              (12, 42, 18, 36, 40) + (30,) * len(extras))
    for l in sorted(linhas, key=lambda l: ordem_data(l[0])):
        ws.append(l)
        if 'NÃO DISPARADO' in l[4]:
            for c in ws[ws.max_row]: c.fill = VERMELHO
    ws.auto_filter.ref = ws.dimensions
if '--conferencia' in opc:  # ela só quer originais + Envios na pasta (09/11); lista só quando pedir
    arr.save(out_dir / f'{NOME}-lista-arrumada.xlsx')

print('Envios:', len(envios), '| por data:',
      dict(sorted(collections.Counter(l[2] for l in envios).items(), key=lambda kv: ordem_data(kv[0]))))
for aba, (_, linhas) in arrumada.items():
    print(f'Aba {aba!r}: {len(linhas)} pacientes', '' if not ABAS or any(aba.lower().startswith(a) for a in ABAS) else '(fora da Envios)')
for o, ps in avisos.items():
    print(f'\n{o}: {len(ps)}')
    for p in ps: print('  ', *p)
