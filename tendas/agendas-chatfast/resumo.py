# Planilha: gerais por campanha (números oficiais do ChatFast) + resumo das 1.092 interações + lista completa.
import json, sys
from collections import Counter, defaultdict
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

D = Path(sys.argv[1]); SAIDA = Path(sys.argv[2])
R = json.loads((D / 'resumo.json').read_text(encoding='utf-8'))
inter, gerais, unicos = R['inter'], R['gerais'], R['unicos']

AZUL = PatternFill('solid', fgColor='1F3864'); CAB = Font(bold=True, color='FFFFFF'); NEG = Font(bold=True)
TOT = PatternFill('solid', fgColor='D9E1F2')
COR = {'CONFIRMOU': 'E2EFDA', 'NÃO VAI': 'FCE4D6', 'SEM DEFINIÇÃO': 'FFF2CC'}
fina = Side(style='thin', color='BFBFBF'); BORDA = Border(top=fina, bottom=fina, left=fina, right=fina)
pct = lambda a, b: (a / b) if b else 0

def cabecalho(ws, linha, titulos):
    for i, t in enumerate(titulos, 1):
        c = ws.cell(linha, i, t); c.font = CAB; c.fill = AZUL; c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center'); c.border = BORDA

def larguras(ws, ls):
    for i, w in enumerate(ls, 1): ws.column_dimensions[get_column_letter(i)].width = w

def titulo(ws, texto, sub=None):
    ws['A1'] = texto; ws['A1'].font = Font(bold=True, size=13, color='1F3864')
    if sub: ws['A2'] = sub; ws['A2'].font = Font(italic=True, color='595959')

wb = Workbook()

# 1) GERAIS
ws = wb.active; ws.title = 'GERAIS POR CAMPANHA'
titulo(ws, 'Saúde nos Bairros – 3ª Edição · campanhas do ChatFast (números oficiais do relatório de cada campanha)',
       'Entregues inclui as lidas; "Interagiram" = o ChatFast conta quem respondeu qualquer coisa à mensagem. Confirmou / Não vai / Sem definição = leitura de cada resposta.')
cols = ['CAMPANHA', 'DISPARO', 'DESTINATÁRIOS', 'ENVIADAS', 'SEM WHATSAPP', 'ENTREGUES', 'LIDAS', 'INTERAGIRAM', '% INTERAGIU (das entregues)',
        'CONFIRMOU', 'NÃO VAI', 'SEM DEFINIÇÃO', '% CONFIRMOU (das entregues)']
cabecalho(ws, 4, cols)
r = 5
for g in gerais:
    vals = [g['campanha'], g['disparo'], g['destinatarios'], g['enviadas'], g['semWhatsapp'], g['entregues'], g['lidas'], g['interagiram'],
            pct(g['interagiram'], g['entregues']), g['confirmaram'], g['naoVao'], g['semDef'], pct(g['confirmaram'], g['entregues'])]
    for i, v in enumerate(vals, 1): c = ws.cell(r, i, v); c.border = BORDA
    r += 1
soma = lambda k: sum(g[k] for g in gerais)
tot = ['TOTAL', '', soma('destinatarios'), soma('enviadas'), soma('semWhatsapp'), soma('entregues'), soma('lidas'), soma('interagiram'),
       pct(soma('interagiram'), soma('entregues')), soma('confirmaram'), soma('naoVao'), soma('semDef'), pct(soma('confirmaram'), soma('entregues'))]
for i, v in enumerate(tot, 1): c = ws.cell(r, i, v); c.font = NEG; c.fill = TOT; c.border = BORDA
for row in ws.iter_rows(min_row=5, max_row=r):
    row[8].number_format = '0.0%'; row[12].number_format = '0.0%'
r += 2
ws.cell(r, 1, 'Pessoas (telefones) diferentes').font = NEG; r += 1
for rot, v in [('Envios (soma das 9 campanhas)', unicos['envios']), ('Telefones diferentes que receberam', unicos['telefones']),
               ('Interações (envios com resposta)', len(inter)), ('Telefones diferentes que interagiram', unicos['telefonesInteragiram'])]:
    ws.cell(r, 1, rot); ws.cell(r, 3, v).font = NEG; r += 1
ws.cell(r, 1, 'Um mesmo telefone pode estar em mais de uma campanha (ex.: Especialidades + Laboratório, ou os dois "Disparos Extras 12/11").').font = Font(italic=True, color='595959')
larguras(ws, [42, 13, 14, 11, 13, 11, 9, 12, 14, 11, 10, 13, 14]); ws.freeze_panes = 'B5'

# 2) RESUMO DAS INTERAÇÕES
ws = wb.create_sheet('RESUMO 1092 INTERACOES')
titulo(ws, f'As {len(inter)} interações — o que cada pessoa respondeu', 'Classificação lida resposta a resposta (botão "Confirmar" e texto).')
cabecalho(ws, 4, ['GRUPO', 'RESPOSTA', 'QTDE', '% DAS INTERAÇÕES'])
ordem = ['Confirmou (botão "Confirmar")', 'Confirmou por mensagem', 'Não pode comparecer', 'Não pode na data / pediu outra', 'Já realizou / já foi atendido',
         'Não é o paciente / número errado', 'Resposta automática (WhatsApp de empresa/outra pessoa)', 'Paciente falecido', 'Sem pedido médico',
         'Não precisa / não quer mais', 'Mudou de cidade', 'Respondeu sem confirmar (dúvida, áudio, "oi", "ok"...)']
cnt = Counter(i['resultado'] for i in inter); grp = {i['resultado']: i['grupo'] for i in inter}
r = 5
for g in ['CONFIRMOU', 'NÃO VAI', 'SEM DEFINIÇÃO']:
    itens = [o for o in ordem if grp.get(o) == g]
    for o in itens:
        for i, v in enumerate([g, o, cnt[o], pct(cnt[o], len(inter))], 1):
            c = ws.cell(r, i, v); c.border = BORDA; c.fill = PatternFill('solid', fgColor=COR[g])
        ws.cell(r, 4).number_format = '0.0%'; r += 1
    sub = sum(cnt[o] for o in itens)
    for i, v in enumerate([f'Subtotal {g}', '', sub, pct(sub, len(inter))], 1):
        c = ws.cell(r, i, v); c.font = NEG; c.border = BORDA; c.fill = TOT
    ws.cell(r, 4).number_format = '0.0%'; r += 1
for i, v in enumerate(['TOTAL', '', len(inter), 1], 1): c = ws.cell(r, i, v); c.font = NEG; c.border = BORDA; c.fill = TOT
ws.cell(r, 4).number_format = '0.0%'
r += 2
ws.cell(r, 1, 'Observações').font = NEG; r += 1
for t in ['"Confirmou (botão)": apertou o botão Confirmar da mensagem. Quem apertou e depois escreveu que não ia (ex.: "confirmei sem querer", "faleceu") conta pelo que escreveu.',
          '"Confirmou por mensagem": escreveu "sim, vou", "estarei lá", "confirmado"... sem apertar o botão.',
          '"Resposta automática": a mensagem caiu no WhatsApp de uma empresa/outra pessoa que respondeu sozinho (número não é do paciente).',
          '"Sem definição": dúvidas ("que exame?", "onde fica?"), áudio, figurinha, "oi", "ok" — não dá para dizer se vai.']:
    ws.cell(r, 1, t).alignment = Alignment(wrap_text=False); r += 1
larguras(ws, [24, 56, 10, 18])

# 3) POR CAMPANHA x RESPOSTA
ws = wb.create_sheet('POR CAMPANHA')
titulo(ws, 'Interações por campanha e tipo de resposta')
camps = [g['campanha'] for g in gerais]
# nome da campanha nas interações = rótulo do coletor; casar pela ordem
rot_coletor = ['Especialidades', 'Ressonância', 'Laboratório', 'Laboratório Parcial 2', 'Endocrinologia Reagendamento', 'TC Densito Mamografia Espiro',
               'Extras 12/11 (a)', 'Extras 12/11 (b)', 'RM e Densito C. Clínico Samambaia 14/11']
nome_c = dict(zip(rot_coletor, camps))
tab = defaultdict(Counter)
for i in inter: tab[nome_c.get(i['campanha'], i['campanha'])][i['resultado']] += 1
usados = [o for o in ordem if cnt[o]]
cabecalho(ws, 3, ['CAMPANHA'] + usados + ['TOTAL'])
r = 4
for cp in camps:
    linha = [cp] + [tab[cp][o] or None for o in usados] + [sum(tab[cp].values())]
    for k, v in enumerate(linha, 1): c = ws.cell(r, k, v); c.border = BORDA
    r += 1
linha = ['TOTAL'] + [cnt[o] for o in usados] + [len(inter)]
for k, v in enumerate(linha, 1): c = ws.cell(r, k, v); c.font = NEG; c.fill = TOT; c.border = BORDA
for k, o in enumerate(usados, 2): ws.cell(3, k).fill = PatternFill('solid', fgColor={'CONFIRMOU': '548235', 'NÃO VAI': 'C55A11', 'SEM DEFINIÇÃO': 'BF8F00'}[grp[o]])
larguras(ws, [42] + [15] * len(usados) + [9]); ws.row_dimensions[3].height = 60

# 4) POR ESPECIALIDADE
ws = wb.create_sheet('POR ESPECIALIDADE')
titulo(ws, 'Interações por especialidade/exame (procedimento da mensagem enviada)')
cabecalho(ws, 3, ['ESPECIALIDADE', 'INTERAÇÕES', 'CONFIRMOU', 'NÃO VAI', 'SEM DEFINIÇÃO', '% CONFIRMOU'])
esp = defaultdict(Counter)
for i in inter: esp[i['especialidade']][i['grupo']] += 1
r = 4
for e, c in sorted(esp.items(), key=lambda x: -sum(x[1].values())):
    t = sum(c.values())
    for k, v in enumerate([e, t, c['CONFIRMOU'], c['NÃO VAI'], c['SEM DEFINIÇÃO'], pct(c['CONFIRMOU'], t)], 1):
        cc = ws.cell(r, k, v); cc.border = BORDA
    ws.cell(r, 6).number_format = '0.0%'; r += 1
g = Counter(i['grupo'] for i in inter)
for k, v in enumerate(['TOTAL', len(inter), g['CONFIRMOU'], g['NÃO VAI'], g['SEM DEFINIÇÃO'], pct(g['CONFIRMOU'], len(inter))], 1):
    cc = ws.cell(r, k, v); cc.font = NEG; cc.fill = TOT; cc.border = BORDA
ws.cell(r, 6).number_format = '0.0%'
larguras(ws, [26, 13, 12, 10, 15, 13])

# 5) LISTA COMPLETA
ws = wb.create_sheet('LISTA 1092 INTERACOES')
cabecalho(ws, 1, ['CAMPANHA', 'PACIENTE', 'TELEFONE', 'ESPECIALIDADE', 'PROCEDIMENTO NA MENSAGEM', 'DATA NA MENSAGEM', 'GRUPO', 'RESPOSTA (classificação)', '1ª RESPOSTA EM', 'O QUE A PESSOA RESPONDEU'])
for i in sorted(inter, key=lambda i: (rot_coletor.index(i['campanha']) if i['campanha'] in rot_coletor else 99, i['nome'].upper())):
    ws.append([nome_c.get(i['campanha'], i['campanha']), i['nome'], i['telefone'], i['especialidade'], i['procedimento'], i['data'], i['grupo'], i['resultado'], i['quando'], i['resposta']])
    ws.cell(ws.max_row, 7).fill = PatternFill('solid', fgColor=COR[i['grupo']])
larguras(ws, [34, 40, 14, 18, 30, 14, 15, 44, 14, 90]); ws.freeze_panes = 'C2'; ws.auto_filter.ref = ws.dimensions

wb.save(SAIDA)
print('salvo', SAIDA)
