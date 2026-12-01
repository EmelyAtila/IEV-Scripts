# Planilha de registro da atualização da plataforma Agendas com as respostas do ChatFast (3ª edição).
import json, sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

D = Path(sys.argv[1]); SAIDA = Path(sys.argv[2])
plano = json.loads((D / 'plano.json').read_text(encoding='utf-8'))
log = [json.loads(l) for l in (D / 'executado.jsonl').read_text(encoding='utf-8').splitlines() if l.strip()]
ok = {x['id']: x for x in log if x.get('ok')}
fresco = {p['id']: p for p in json.loads((D / 'plataforma.json').read_text(encoding='utf-8'))}
NOME = {'confirmado': 'Confirmado', 'cancelado': 'Cancelado', 'retornar': 'Revisar', 'nao_alcancado': 'Não alcançado'}
CAT = {'NP': 'Não pode comparecer', 'NE': 'Não é o paciente / número errado', 'FA': 'Falecido', 'JR': 'Já realizou / já atendido',
       'SP': 'Sem pedido médico', 'NN': 'Não precisa mais', 'AU': 'Resposta automática (número de outra pessoa)',
       'MU': 'Mudou de cidade', 'DT': 'Não pode na data (pediu outra)', 'botão': 'Botão Confirmar', 'texto': 'Por texto',
       'botão+texto': 'Botão + texto contraditório'}

wb = Workbook()
cab = Font(bold=True, color='FFFFFF'); fundo = PatternFill('solid', fgColor='1F3864')
cores = {'Confirmado': 'E2EFDA', 'Cancelado': 'FCE4D6', 'Revisar': 'FFF2CC'}

def tabela(ws, titulos, linhas, larg):
    ws.append(titulos)
    for c in ws[1]: c.font = cab; c.fill = fundo; c.alignment = Alignment(vertical='center', wrap_text=True)
    for l in linhas: ws.append(l)
    for i, w in enumerate(larg, 1): ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions

# ATUALIZADOS
ws = wb.active; ws.title = 'ATUALIZADOS'
linhas = []
for a in plano['aplicar']:
    if a['id'] not in ok: continue
    agora = NOME.get(fresco.get(a['id'], {}).get('sit'), '?')
    if a['status'] == 'retornar' and agora == 'Não alcançado': agora = 'Não alcançado (a plataforma fecha "Revisar" de evento encerrado)'
    linhas.append([a['nome'], a['tel'], a['esp'], a['dia'], 'Não alcançado', NOME[a['status']], CAT.get(a['base'], a['base']), a['motivo'], a['campanha'], a['id'], agora])
linhas.sort(key=lambda l: (['Confirmado', 'Cancelado', 'Revisar'].index(l[5]), l[0]))
tabela(ws, ['PACIENTE', 'TELEFONE', 'ESPECIALIDADE', 'DIA', 'ANTES', 'GRAVADO', 'TIPO', 'MOTIVO GRAVADO (resposta no ChatFast)', 'CAMPANHA', 'ID', 'NA PLATAFORMA AGORA'],
       linhas, [38, 14, 26, 12, 14, 12, 30, 90, 26, 8, 30])
for r in ws.iter_rows(min_row=2):
    cor = cores.get(r[5].value)
    if cor: r[5].fill = PatternFill('solid', fgColor=cor)

# NÃO GRAVADOS (pulados/falhas)
nao = [a for a in plano['aplicar'] if a['id'] not in ok]
ws2 = wb.create_sheet('NAO GRAVADOS')
tabela(ws2, ['PACIENTE', 'TELEFONE', 'ESPECIALIDADE', 'DIA', 'SITUAÇÃO NA PLATAFORMA', 'IA FICAR', 'MOTIVO'],
       [[a['nome'], a['tel'], a['esp'], a['dia'], NOME.get(fresco.get(a['id'], {}).get('sit'), '?'), NOME[a['status']], a['motivo']] for a in nao],
       [38, 14, 26, 12, 22, 12, 90])

# JÁ ESTAVAM (equipe/integração) — inclusive os 5 em que a equipe cancelou e a pessoa tinha apertado Confirmar
ws3 = wb.create_sheet('JA ESTAVAM')
tabela(ws3, ['PACIENTE', 'TELEFONE', 'ESPECIALIDADE', 'DIA', 'SITUAÇÃO (equipe/integração)', 'RESPOSTA NO CHATFAST'],
       [[a['nome'], a['tel'], a['esp'], a['dia'], NOME.get(a['sitAtual'], a['sitAtual']), a['motivo']] for a in plano['iguais'] + plano['conflitos']],
       [38, 14, 26, 12, 26, 90])

# RESUMO
from collections import Counter
cnt = Counter((l[5], l[6]) for l in linhas)
ws0 = wb.create_sheet('RESUMO', 0)
ws0.append(['Saúde nos Bairros – 3ª Edição · respostas do ChatFast lançadas na plataforma Agendas (16/11/2026)']); ws0['A1'].font = Font(bold=True, size=13)
ws0.append([])
ws0.append(['SITUAÇÃO GRAVADA', 'TIPO', 'PACIENTES'])
for c in ws0[3]: c.font = cab; c.fill = fundo
for (s, t), n in sorted(cnt.items(), key=lambda x: (['Confirmado', 'Cancelado', 'Revisar'].index(x[0][0]), -x[1])): ws0.append([s, t, n])
ws0.append(['TOTAL GRAVADO', '', len(linhas)]); ws0.cell(ws0.max_row, 1).font = Font(bold=True); ws0.cell(ws0.max_row, 3).font = Font(bold=True)
ws0.append([])
ws0.append(['Já estavam com a situação certa (equipe ou integração)', '', len(plano['iguais']) + len(plano['conflitos'])])
ws0.append(['Não gravados (mudaram na plataforma antes / falha)', '', len(nao)])
tot = Counter(p['sit'] for p in fresco.values())
ws0.append([]); ws0.append(['PLATAFORMA AGORA (4.533 pacientes)'])
ws0.cell(ws0.max_row, 1).font = Font(bold=True)
for k in ['confirmado', 'cancelado', 'retornar', 'nao_alcancado']: ws0.append([NOME[k], '', tot.get(k, 0)])
ws0.column_dimensions['A'].width = 52; ws0.column_dimensions['B'].width = 44; ws0.column_dimensions['C'].width = 12
wb.save(SAIDA)
print('salvo', SAIDA, '| gravados', len(linhas), '| não gravados', len(nao), dict(tot))
