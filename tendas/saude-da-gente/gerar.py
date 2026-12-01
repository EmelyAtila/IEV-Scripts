"""Saúde da Gente: gera a Envios geral (Nome, Telefone, Data, Procedimento) e uma planilha tipo OCI por
especialidade (uma aba COMUNICADO por dia, sem CONFIRMADOS). Quem não tem telefone fica fora da Envios e
vai no topo do COMUNICADO, marcado como não disparado.

Uso (na pasta de trabalho, a que tem otools\\ e planilhas\\):
  uv run --project otools python otools/tendas/saude-da-gente/gerar.py <pasta-baixada> planilhas/tendas/13-saudeDaGente
  uv run --project otools python otools/tendas/saude-da-gente/gerar.py <pasta-baixada> saida --esp LABORATORIO --dia 2910
     (o segundo: só uma especialidade/dia)
"""
import collections, datetime, os, re, sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'disparos', 'oci'))
from oci import aba_comunicado, fill, norm_hora  # noqa: E402

PROC = {'DERMATOLOGIA': 'Dermatologia', 'CARDIOLOGIA': 'Cardiologia', 'MAMOGRAFIA': 'Mamografia',
        'GINECOLOGIA': 'Ginecologia', 'ENDOCRINOLOGIA': 'Endocrinologia', 'PEDIATRIA': 'Pediatria',
        'ECOCARDIOGRAMA': 'Ecocardiograma', 'TOMOGRAFIA': 'Tomografia'}
POLO = 'SAÚDE DA GENTE IPIRANGA'
# parâmetros da mensagem (sem quebra de linha: o WhatsApp não aceita em parâmetro)
NOME_EVENTO = '13ª EDIÇÃO SAÚDE DA GENTE'
INFO_EVENTO = 'Saúde da Gente (13ª Edição) de 26 a 29/10, no Bairro Ipiranga'
LOCAL_EVENTO = 'Bairro Ipiranga, próximo ao Condomínio Belle Nature B. 📌 https://maps.app.goo.gl/zjUFezGd6DxyB3kZ7'
OBS_SEM_TEL ='NÃO DISPARADO - MOTIVO: SEM TELEFONE'
VERMELHO_CLARO = 'FFF4CCCC'
# fora da Envios geral; só com --esp
EXTRAS = {'LABORATORIO': 'Laboratório'}
src, out_dir = Path(sys.argv[1]), Path(sys.argv[2])
opc = dict(zip(sys.argv[3::2], sys.argv[4::2]))
ESP, DIA = opc.get('--esp'), opc.get('--dia')  # DIA = 'ddmm'
if ESP:
    PROC = {ESP: {**PROC, **EXTRAS}[ESP]}


def telefones(v):
    nums = []
    for p in re.split(r'[/,;]|\s{2,}', str(v or '')):
        d = re.sub(r'\D', '', p)
        if d.startswith('55') and len(d) in (12, 13): d = d[2:]
        if len(d) in (8, 9): d = '61' + d
        if len(d) in (10, 11) and d not in nums: nums.append(d)
    # celular primeiro (WhatsApp)
    return sorted(nums, key=lambda n: not (len(n) == 11 and n[2] == '9'))


def fmt(d): return f'({d[:2]}) {d[2:-4]}-{d[-4:]}'


TURNOS = {'MAT': ('07:00H', 'MANHÃ'), 'MAN': ('07:00H', 'MANHÃ'), 'VES': ('13:00H', 'TARDE'), 'TAR': ('13:00H', 'TARDE')}


def limpa(v): return re.sub(r'\s+', ' ', str(v or '')).strip().upper()


def ler(arq):
    """-> {data 'dd/mm/aaaa': [(hora 'HH:MMH', nome, [telefones], exame)]}; rótulos: {hora: 'MANHÃ'} quando a
    planilha só tem turno (Tomografia)"""
    dias, rotulos = {}, {}
    wb = openpyxl.load_workbook(src / f'{arq}.xlsx', data_only=True)
    for ws in wb.worksheets:
        dd, mm = re.search(r'(\d{2})(\d{2})', ws.title).groups()
        pacs = dias.setdefault(f'{dd}/{mm}/2026', [])
        cab = None
        for r in ws.iter_rows(values_only=True):
            cel = [limpa(c) for c in r]
            if 'TELEFONE' in cel and ('NOME' in cel or 'PACIENTE' in cel):
                col = lambda pref: next((i for i, c in enumerate(cel) if c.startswith(pref)), None)
                cab = {'nome': col('NOME') if 'NOME' in cel else col('PACIENTE'), 'tel': col('TELEFONE'),
                       'hora': col('HORA'), 'turno': col('TURNO'), 'exame': col('EXAME')}
                continue
            if not cab: continue
            nome = limpa(re.sub(r'\(?\d{2}\)?\s*\d{4,5}-?\d{4}', ' ', str(r[cab['nome']] or '')))
            if not nome or nome in ('NOME', 'PACIENTE'): continue
            hora = norm_hora(r[cab['hora']]) if cab['hora'] is not None else None
            if not hora and cab['turno'] is not None:
                hora, rot = TURNOS.get(limpa(r[cab['turno']])[:3], ('07:00H', 'MANHÃ'))
                rotulos[hora] = rot
            exame = limpa(r[cab['exame']]) if cab['exame'] is not None else ''
            pacs.append((hora or '00:00H', nome, telefones(r[cab['tel']]), exame))
    return dias, rotulos


envios, sem_tel = [], []
os.makedirs(out_dir, exist_ok=True)
for arq, proc in PROC.items():
    dias, rotulos = ler(arq)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for data, pacs in dias.items():
        dd, mm, aaaa = data.split('/')
        if DIA and f'{dd}{mm}' != DIA: continue
        com =[p for p in pacs if p[2]]
        sem = [p for p in pacs if not p[2]]
        # Tomografia: o exame de cada paciente fica só no COMUNICADO (coluna INFORMAÇÕES)
        envios += [(nome, fmt(nums[0]), data, proc) for _, nome, nums, _ in com]
        sem_tel += [(nome, data, proc) for _, nome, _, _ in sem]

        por_hora, exames = {}, {}
        for hora, nome, nums, exame in com:
            por_hora.setdefault(hora, []).append((nome, ', '.join(map(fmt, nums))))
            exames[nome] = exame
        blocos = sorted(por_hora.items(), key=lambda b: b[0])
        if sem:
            blocos.insert(0, ('00:00H', [(nome, None) for _, nome, _, _ in sem]))
        ws = aba_comunicado(wb, f'COMUNICADO {dd}{mm}', f' COMUNICADOS {arq} {POLO} {dd}-{mm}-{aaaa} ', blocos)
        r = 3
        for hora, ps in blocos:
            if hora in rotulos and not (sem and r == 3):
                ws.cell(r, 1).value, ws.cell(r, 1).number_format = rotulos[hora], 'General'
            for i, (nome, _) in enumerate(ps, r + 1):
                if exames.get(nome):
                    ws.cell(i, 5).value = exames[nome]
            r += 1 + len(ps)
        if sem:
            # bloco do topo: rótulo no lugar do horário e linhas marcadas como não disparadas
            ws['A3'] = 'SEM TELEFONE'
            ws['A3'].number_format = 'General'
            ws['A3'].font = Font(name='Arial', bold=True, color='FFC00000')
            for i, (hora, _, _, exame) in enumerate(sem):
                r = 4 + i
                quando = rotulos.get(hora) or f'agendado {hora[:5]}'
                ws.cell(r, 4).value = None
                ws.cell(r, 5, f'{OBS_SEM_TEL} ({quando}{" - " + exame if exame else ""})')
                ws.cell(r, 7, 'NÃO')
                ws.cell(r, 5).alignment = Alignment(horizontal='center', wrap_text=True)
                for col in range(1, 9):
                    ws.cell(r, col).fill = fill(VERMELHO_CLARO)
    periodo = f'{DIA[:2]}_{DIA[2:]}_2026' if DIA else '26_a_29_10_2026'
    wb.save(out_dir / f'OCI-{arq} SAUDE DA GENTE {periodo}.xlsx')

ordem = list(PROC.values())
envios.sort(key=lambda l: (l[2], ordem.index(l[3])))
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Envios'
ws.append(['Telefone', '[PACIENTE]', '[DATA_ATENDIMENTO]', '[PROCEDIMENTO]', '[NOME_EVENTO]', '[INFO_EVENTO]',
           '[LOCAL_EVENTO]'])
for nome, tel, data, proc in envios:
    ws.append([tel, nome, data, proc, NOME_EVENTO, INFO_EVENTO, LOCAL_EVENTO])
for col, w in zip('ABCDEFG', (18, 45, 18, 18, 30, 55, 80)): ws.column_dimensions[col].width = w
ws.freeze_panes = 'A2'
nome_envios = '26-a-29-10-2026-SaudeDaGente'
if DIA: nome_envios = f'{DIA[:2]}-{DIA[2:]}-2026-SaudeDaGente'
if ESP: nome_envios += f'-{ESP}'
wb.save(out_dir / f'{nome_envios}-Envios.xlsx')

print('Envios:', len(envios), '| sem telefone:', len(sem_tel))
print(collections.Counter((l[2], l[3]) for l in envios))
print('Sem telefone:', sem_tel)
