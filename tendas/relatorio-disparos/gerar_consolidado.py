# Relatório de Disparos a partir SÓ do relatório consolidado das campanhas (abas 1 a 6), no layout do relatório da 2ª/3ª edição.
# python gerar_consolidado.py <consolidada.xlsx> <logo.png> <saida.html> <config.json>
import sys, json, re, base64, unicodedata
from collections import Counter
from pathlib import Path
from openpyxl import load_workbook
sys.stdout.reconfigure(encoding='utf-8')
ARQ, LOGO_ARQ, SAIDA, CFG_ARQ = sys.argv[1:5]
CFG = json.load(open(CFG_ARQ, encoding='utf-8'))
LOGO = base64.b64encode(open(LOGO_ARQ, 'rb').read()).decode()
CSS = re.search(r"CSS = '''(.*?)'''", Path(__file__).with_name('gerar_html.py').read_text(encoding='utf-8'), re.S).group(1)

wb = load_workbook(ARQ, read_only=True, data_only=True)
aba = lambda pre: next(ws for ws in wb.worksheets if ws.title.startswith(pre))
linhas = lambda pre: [r for r in aba(pre).iter_rows(values_only=True) if any(v is not None for v in r)]

# ---- aba 1: funil técnico por campanha
r1 = linhas('1.'); c1 = list(r1[0]); camp = [dict(zip(c1, r)) for r in r1[1:]]
TOT1 = next(c for c in camp if str(c['Campanha / Serviço']).upper().startswith('TOTAL'))
SUB1 = [c for c in camp if str(c['Campanha / Serviço']).upper().startswith('SUBTOTAL')]
CAMP = [c for c in camp if c not in SUB1 and c is not TOT1]
# ---- abas 2 e 3: resumo por especialidade / por dia (mesmas colunas)
def resumo(pre):
    r = linhas(pre); c = list(r[0]); d = [dict(zip(c, x)) for x in r[1:]]
    return [x for x in d if not str(x[c[0]]).upper().startswith('TOTAL')], next(x for x in d if str(x[c[0]]).upper().startswith('TOTAL')), c[0]
ESP, TOTE, kE = resumo('2.')
DIAS, TOTD, kD = resumo('3.')
# ---- aba 4: classificação dos desfechos
r4 = linhas('4.'); CLS = {r[0]: r[1] for r in r4[1:] if not str(r[0]).upper().startswith('TOTAL')}
T = sum(CLS.values())
# ---- aba 5: motivos
r5 = linhas('5.'); MOT = [(r[0], r[1]) for r in r5[1:] if not str(r[0]).upper().startswith('TOTAL') and r[0] != 'Confirmado pelo paciente']
# ---- aba 6: base (só para contar pacientes)
r6 = linhas('6.'); c6 = list(r6[0]); B = [dict(zip(c6, x)) for x in r6[1:]]
nome_n = lambda s: re.sub(r'\s+', ' ', re.sub(r'[^A-Z ]', ' ', unicodedata.normalize('NFD', str(s or '')).encode('ascii', 'ignore').decode().upper())).strip()
PAC = len({nome_n(b['Paciente']) for b in B if b['Paciente']})
assert len(B) == T == TOTE['Total Agendados'] == TOTD['Total Agendados'], (len(B), T, TOTE['Total Agendados'])

# ---- comparecimento (opcional): lista de atendidos da prestação de contas
LISTA = sys.argv[5] if len(sys.argv) > 5 else None
COMP = None
if LISTA:
    PART = {'DE', 'DA', 'DO', 'DAS', 'DOS', 'E'}
    nome_c = lambda s: ' '.join(x for x in nome_n(s).split() if x not in PART)
    def tel_n(s):
        d = re.sub(r'\D', '', str(s or ''))
        if d.startswith('55') and len(d) >= 12: d = d[2:]
        if len(d) == 10 and d[2] in '6789': d = d[:2] + '9' + d[2:]
        if len(d) != 11 or len(set(d[2:])) == 1: return None
        return d
    for b in B: b['_nn'] = nome_n(b['Paciente']); b['_tel'] = tel_n(b['Telefone'])
    pac = {}
    for b in B:
        q = pac.setdefault(b['_nn'], {'tels': set(), 'nc': nome_c(b['Paciente'])}); q['tels'].add(b['_tel'])
    por_nc, por_tel = {}, {}
    for k, q in pac.items():
        por_nc.setdefault(q['nc'], []).append(k)
        for t in q['tels']:
            if t: por_tel.setdefault(t, set()).add(k)
    wl = load_workbook(LISTA, read_only=True, data_only=True)
    rl = list(wl.worksheets[0].iter_rows(values_only=True)); cl = list(rl[0]); LL = [dict(zip(cl, r)) for r in rl[1:] if r[0]]
    col_fora = next(c for c in cl if str(c).upper().startswith('SÓ FORA'))
    PER = set(CFG['periodo'])
    A, fora = [], 0
    for a in LL:
        datas = {d.strip() for d in str(a['DATAS'] or '').split(',') if d.strip()}
        if not datas & PER: fora += 1; continue
        a['_abas'] = {x.strip() for x in str(a['ABAS DA PRESTAÇÃO'] or '').split(',') if x.strip()}
        a['_tels'] = sorted({t for t in (tel_n(a.get(f'TELEFONE {i}')) for i in range(1, 5)) if t})
        nomes = [a['NOME']] + [x.strip() for x in re.findall(r'outras grafias na planilha: ([^;|]+)', str(a['OBSERVAÇÃO'] or ''))]
        a['_nns'] = list(dict.fromkeys(nome_n(x) for x in nomes)); a['_ncs'] = list(dict.fromkeys(nome_c(x) for x in nomes))
        A.append(a)
    A.sort(key=lambda a: (nome_n(a['NOME']), str(a['CPF'])))
    vinc, como = {}, Counter()
    for a in A:
        achou = next((x for x in a['_nns'] if x in pac), None)
        if achou: como['nome'] += 1
        if not achou:
            achou = next((por_nc[x][0] for x in a['_ncs'] if len(por_nc.get(x, [])) == 1), None)
            if achou: como['sem DE/DA'] += 1
        if not achou:
            prim = {x.split()[0] for x in a['_nns'] if x}
            cands = sorted(k for t in a['_tels'] for k in por_tel.get(t, ()) if k.split()[0] in prim)
            if len(set(cands)) == 1:
                achou = cands[0]; como['telefone'] += 1
                if '--detalhe' in sys.argv: print('TEL', a['NOME'], '->', achou)
        if achou:
            vinc.setdefault(achou, set()).update(a['_abas'])
    ABAS = CFG['abas']
    veio = lambda b: b['_nn'] in vinc
    fez = lambda b: veio(b) and bool(vinc[b['_nn']] & set(ABAS.get(b['Especialidade'], [])))
    sem_abas = sorted({b['Especialidade'] for b in B} - set(ABAS))
    assert not sem_abas, f'especialidades sem aba da prestação no config: {sem_abas}'
    COMP = {'atendidos': len(A), 'fora': fora, 'pac_conv': len(vinc), 'como': como,
            'cls': {c: (CLS[c], sum(1 for b in B if b['Classificação Desfecho'] == c and veio(b))) for c in CLS},
            'agend_veio': sum(1 for b in B if veio(b)),
            'esp': {e[kE]: (sum(1 for b in B if b['Especialidade'] == e[kE] and fez(b)),
                           sum(1 for b in B if b['Especialidade'] == e[kE] and fez(b) and b['Classificação Desfecho'] == 'Confirmado'),
                           sum(1 for b in B if b['Especialidade'] == e[kE] and fez(b) and b['Classificação Desfecho'].startswith('Ignorou'))) for e in ESP}}
    print('comparecimento:', {k: v for k, v in COMP.items() if k not in ('esp',)})

def n(x): return f'{int(x):,}'.replace(',', '.')
def p(a, b, casas=1):
    if not b: return '0%'
    v = 100 * a / b
    return (f'{v:.{casas}f}' if casas else f'{round(v)}').replace('.', ',') + '%'
COR = {'CONF': '#2340a8', 'RESP': '#6f9ae8', 'REC': '#c8102e', 'SEM': '#e0a030', 'NAO': '#a3a8c3'}
GRUPO = lambda c: ('CONF' if c == 'Confirmado' else 'RESP' if c.startswith('Interagiu') else 'SEM' if c.startswith('Ignorou')
                   else 'REC' if c.startswith(('Recusou', 'Cancelado', 'Faltou')) else 'NAO')
ROT = {'Ignorou / Sem retorno (Entregue/Lido)': 'Ignorou / sem retorno (lida ou entregue, sem resposta)',
       'Recusou / Impedimento declarado': 'Recusou / impedimento declarado', 'Sem WhatsApp (Número Inválido)': 'Sem WhatsApp (número inválido)',
       'Não alcançado (Sem disparo clínico)': 'Não alcançado (sem disparo clínico)', 'Não alcançado (Falha no envio)': 'Não alcançado (falha no envio)',
       'Sem Telefone Cadastrado': 'Sem telefone cadastrado'}
CURTO = {'Não alcançado (Sem disparo clínico)': 'sem disparo clínico', 'Não alcançado (Falha no envio)': 'falha no envio', 'Cancelado': 'cancelado',
         'Faltou ao agendamento': 'faltou', 'Sem Telefone Cadastrado': 'sem telefone'}
ORDEM = ['CONF', 'RESP', 'REC', 'SEM', 'NAO']
CLS_ORD = sorted(CLS, key=lambda c: (ORDEM.index(GRUPO(c)), -CLS[c]))
G = {k: sum(v for c, v in CLS.items() if GRUPO(c) == k) for k in ORDEM}
NPAG = 5 if COMP else 4
PG = {'esp': 2, 'comp': 3, 'camp': 4 if COMP else 3, 'mot': 5 if COMP else 4}
def cab(sub): return f'<div class="topo"><img src="data:image/png;base64,{LOGO}"><div><div class="inst">INSTITUTO ESPORTE E VIDA — IEV</div><div class="sub">{sub}</div></div></div>'
def rod(i): return f'<div class="rodape"><span>{CFG["rodape"]}</span><span>Página {i} de {NPAG}</span></div>'
SUB = f'Relatório de Disparos · {CFG["evento_curto"]}'

# ================= página 1 =================
L, E, W, S, I, D = (TOT1['Lida'], TOT1['Entregue'], TOT1['Sem WhatsApp'], TOT1['Enviado'], TOT1['Houve Interação'], TOT1['Total Disparos'])
conf, sem = CLS.get('Confirmado', 0), CLS.get('Ignorou / Sem retorno (Entregue/Lido)', 0)
inter = TOTE['Total c/ Interação']
kpis = [('azul', n(D), 'Mensagens disparadas', f'{len(CAMP)} campanhas'),
        ('azul', n(L), 'Lidas', f'{p(L, D)} dos disparos'),
        ('azul', n(E), 'Entregues, não lidas', f'{p(E, D)} dos disparos'),
        ('azul', n(conf), 'Confirmados', f'{p(conf, T)} dos {n(T)} agendados'),
        ('vermelho', n(sem), 'Ignorou / sem retorno', f'{p(sem, T)} dos agendados')]
if COMP:
    kpis.append(('azul', n(COMP['pac_conv']), 'Pacientes convocados atendidos', f'de {n(COMP["atendidos"])} atendidos no mutirão'))
else:
    kpis.insert(3, ('azul', n(T), 'Agendados', 'vagas de consulta/exame'))
html_kpis = '<div class="kpis k6">' + ''.join(f'<div class="kpi {c}"><b>{v}</b><span>{t}</span><small>{s}</small></div>' for c, v, t, s in kpis) + '</div>'
STATUS = [('Lida', L, '#2340a8'), ('Entregue, não lida', E, '#6f9ae8'), ('Sem WhatsApp (número inválido)', W, '#a3a8c3'), ('Enviada, não entregue', S, '#cfd3e3')]
html_status = ''.join(f'<div class="funil"><span>{r}</span><div class="trilho"><i style="width:{100*v/D:.2f}%;background:{cor}"></i></div><em><b>{n(v)}</b> {p(v, D)}</em></div>' for r, v, cor in STATUS)
html_status += f'<div class="funil tot"><span>Total de disparos</span><div></div><em><b>{n(D)}</b> 100,0%</em></div>'
sub_txt = ' e '.join(f'{n(s["Total Disparos"])} {s["Tipo / Escopo"].split("/")[0].strip().lower()}s' for s in SUB1)
com = [c for c in CAMP if 'Comunit' in str(c.get('Tipo / Escopo', ''))]
html_status += (f'<p class="obs">Houve interação (o paciente respondeu algo) em <b>{n(I)}</b> disparos ({p(I, D)}). '
                + (f'Dos {n(D)} disparos, {n(SUB1[0]["Total Disparos"])} são das campanhas clínicas (ligadas aos agendamentos) e {n(sum(c["Total Disparos"] for c in com))} da convocação geral por bairros.' if SUB1 and com else '') + '</p>')
html_desf = '<div class="pilha">' + ''.join(f'<i style="width:{100*G[k]/T:.2f}%;background:{COR[k]}"></i>' for k in ORDEM if G[k]) + '</div>'
html_desf += '<table class="t compacta"><tr><th>CLASSIFICAÇÃO DO DESFECHO</th><th class="d">TOTAL</th><th class="d">% DO TOTAL</th></tr>' + ''.join(
    f'<tr><td><i class="q" style="background:{COR[GRUPO(c)]}"></i>{ROT.get(c, c)}</td><td class="d b">{n(CLS[c])}</td><td class="d">{p(CLS[c], T)}</td></tr>' for c in CLS_ORD) + \
    f'<tr class="tot"><td>Total de agendados</td><td class="d">{n(T)}</td><td class="d">100,0%</td></tr></table>'
e50 = sorted([e for e in ESP if e['Total Agendados'] >= 50], key=lambda e: -e['Confirmados'] / e['Total Agendados'])[:3]
maiores = ', '.join(f"{CFG['nomes'].get(e[kE], e[kE].title())} ({p(e['Confirmados'], e['Total Agendados'], 0)})" for e in e50)
rec, canc, falt = CLS.get('Recusou / Impedimento declarado', 0), CLS.get('Cancelado', 0), CLS.get('Faltou ao agendamento', 0)
clin = SUB1[0] if SUB1 else None
const = [
    f'Foram <b>{n(D)} mensagens</b> em {len(CAMP)} campanhas: <b>{n(L)} lidas</b> ({p(L, D)}) e <b>{n(E)} entregues sem leitura</b> ({p(E, D)}); não chegaram {n(W)} por número sem WhatsApp e {n(S)} por falha na entrega.',
    f'Dos <b>{n(T)} agendados</b>, <b>{n(conf)}</b> foram confirmados ({p(conf, T)}) e {n(inter)} tiveram interação ({p(inter, T)}). Maiores taxas de confirmação (especialidades com 50+ agendados): {maiores}.',
    f'<b>{n(sem)}</b> agendados ({p(sem, T)}) ignoraram / ficaram sem retorno: a mensagem foi lida ou entregue e não houve resposta.',
    f'<b>{n(rec)}</b> recusaram ou declararam impedimento, <b>{n(canc)}</b> foram cancelados e {n(falt)} faltaram ao agendamento.',
]
if COMP:
    cc, cs = COMP['cls']['Confirmado'], COMP['cls']['Ignorou / Sem retorno (Entregue/Lido)']
    const.append(f'Comparecimento: <b>{p(cc[1], cc[0])}</b> dos {n(cc[0])} confirmados foram atendidos, contra <b>{p(cs[1], cs[0])}</b> dos {n(cs[0])} sem retorno '
                 f'({n(cs[1])} vieram mesmo sem responder). Detalhes na página {PG["comp"]}.')
elif clin and com:
    ic, dc = clin['Houve Interação'], clin['Total Disparos']; ib, db = sum(c['Houve Interação'] for c in com), sum(c['Total Disparos'] for c in com)
    const.append(f'As campanhas clínicas tiveram interação em <b>{p(ic, dc)}</b> dos disparos ({n(ic)} de {n(dc)}), contra <b>{p(ib, db)}</b> na convocação geral por bairros ({n(ib)} de {n(db)}).')
pag1 = f'''<section class="pag">{cab('Relatório de Disparos · Regulação Municipal')}
<h1>{CFG["titulo"]}</h1>
<p class="intro">{CFG["intro"]}</p>
<p class="base">Base: <b>{n(T)} agendados</b> e <b>{n(D)} disparos</b> · relatório consolidado &nbsp;&nbsp; Especialidades: <b>{len(ESP)}</b> &nbsp;&nbsp; Campanhas: <b>{len(CAMP)}</b> &nbsp;&nbsp; Emissão: <b>{CFG["emissao"]}</b></p>
{html_kpis}
<h2>Status das mensagens no WhatsApp <small>(disparos)</small></h2>{html_status}
<h2>Desfecho dos agendamentos</h2>{html_desf}
<h2>Principais constatações</h2><ul class="const">{''.join(f'<li>{c}</li>' for c in const)}</ul>
{rod(1)}</section>'''

# ================= página 2: especialidade =================
def cab_cons(primeira):
    return (f'<tr><th>{primeira}</th><th class="d">TOTAL AGEN&shy;DADOS</th><th class="d">CONFIR&shy;MADOS</th><th class="d">SEM RE&shy;TORNO</th>'
            '<th class="d">SEM WHATS&shy;APP</th><th class="d">RECU&shy;SOU</th><th class="d">INTERA&shy;GIU S/ CONFIR&shy;MAR</th><th class="d">OU&shy;TROS*</th><th class="d">COM INTERA&shy;ÇÃO</th></tr>')
def linha_cons(rot, e, tot=False):
    cls = ' class="tot"' if tot else ''
    t = e['Total Agendados']
    return (f'<tr{cls}><td>{rot}</td><td class="d b">{n(t)}</td><td class="d b">{n(e["Confirmados"])} <s>{p(e["Confirmados"], t, 0)}</s></td>'
            f'<td class="d">{n(e["Ignorou / Sem Retorno"])}</td><td class="d">{n(e["Sem WhatsApp"])}</td><td class="d">{n(e["Recusou / Impedimento"])}</td>'
            f'<td class="d">{n(e["Interagiu s/ Confirmar"])}</td><td class="d">{n(e["Outros Desfechos"])}</td><td class="d">{n(e["Total c/ Interação"])} <s>{p(e["Total c/ Interação"], t, 0)}</s></td></tr>')
outros = [c for c in CLS_ORD if c not in ('Confirmado', 'Ignorou / Sem retorno (Entregue/Lido)', 'Sem WhatsApp (Número Inválido)', 'Recusou / Impedimento declarado', 'Interagiu sem confirmar')]
outros.sort(key=lambda c: -CLS[c])
NOTA_OUTROS = '*Outros = ' + ' + '.join(f'{CURTO.get(c, c.lower())} ({n(CLS[c])})' for c in outros) + f' = {n(sum(CLS[c] for c in outros))}, como na consolidada.'
pag2 = f'''<section class="pag">{cab(SUB)}
<h1 class="m">Resultado por especialidade</h1>
<p class="intro">Agendados por especialidade/exame e o desfecho do contato. Mesmos números do relatório consolidado (aba “Resumo por Especialidade”);
percentuais sobre o total agendado de cada especialidade.</p>
<table class="t cons esp">{cab_cons('ESPECIALIDADE')}
{''.join(linha_cons(CFG['nomes'].get(e[kE], e[kE].title()), e) for e in ESP)}{linha_cons('Total', TOTE, True)}</table>
<p class="nota">{NOTA_OUTROS} “Com interação” = o paciente respondeu algo (botão ou texto).</p>
{rod(2)}</section>'''

# ================= página 3: campanhas e dias =================
tcamp = ('<table class="t cons"><tr><th>CAMPANHA</th><th class="d">DISPA&shy;ROS</th><th class="d">LIDAS</th><th class="d">ENTREGUES (NÃO LIDAS)</th>'
         '<th class="d">SEM WHATS&shy;APP</th><th class="d">ENVIADA, NÃO ENTREGUE</th><th class="d">HOUVE INTERA&shy;ÇÃO</th></tr>')
def lcamp(c, cls=''):
    d = c['Total Disparos']
    return (f'<tr{cls}><td>{c["Campanha / Serviço"]}</td><td class="d b">{n(d)}</td><td class="d">{n(c["Lida"])}</td><td class="d">{n(c["Entregue"])}</td>'
            f'<td class="d">{n(c["Sem WhatsApp"])}</td><td class="d">{n(c["Enviado"])}</td><td class="d">{n(c["Houve Interação"])} <s>{p(c["Houve Interação"], d, 0)}</s></td></tr>')
clinicas = [c for c in CAMP if c not in com]
tcamp += ''.join(lcamp(c) for c in clinicas)
if SUB1: tcamp += lcamp({**SUB1[0], 'Campanha / Serviço': 'Subtotal campanhas clínicas'}, ' class="sub"')
tcamp += ''.join(lcamp(c) for c in com) + lcamp({**TOT1, 'Campanha / Serviço': 'Total'}, ' class="tot"') + '</table>'
pag3 = f'''<section class="pag">{cab(SUB)}
<h1 class="m">Resultado por campanha e por dia</h1>
<h2>Mensagens por campanha <small>(aba “Funil Técnico por Campanha”; % de interação sobre os disparos)</small></h2>{tcamp}
<h2>Por dia do evento <small>(agendados)</small></h2>
<table class="t cons">{cab_cons('DIA')}{''.join(linha_cons(d[kD], d) for d in DIAS)}{linha_cons('Total', TOTD, True)}</table>
<p class="nota">*Outros = sem disparo clínico, falha no envio, cancelado, faltou e sem telefone. Lidas e entregues são status diferentes do WhatsApp e não se somam.</p>
{rod(PG['camp'])}</section>'''

# ================= página de comparecimento =================
pag_comp = ''
if COMP:
    At, Pc = COMP['atendidos'], COMP['pac_conv']; FORA = At - Pc
    cc, cs = COMP['cls']['Confirmado'], COMP['cls']['Ignorou / Sem retorno (Entregue/Lido)']
    tx = lambda t: t[1] / t[0] if t[0] else 0
    k3 = [('azul', n(At), 'Pacientes atendidos no mutirão', f'prestação de contas, {CFG["periodo_txt"]}'),
          ('azul', n(Pc), 'Pacientes convocados atendidos', f'{p(Pc, At)} dos atendidos'),
          ('azul', n(FORA), 'Atendidos fora da base de convocação', f'{p(FORA, At)} dos atendidos'),
          ('vermelho', n(cs[1]), 'Sem retorno, mas compareceram', f'{p(cs[1], cs[0])} dos {n(cs[0])} sem retorno')]
    html_k3 = '<div class="kpis k4">' + ''.join(f'<div class="kpi {c}"><b>{v}</b><span>{t}</span><small>{s}</small></div>' for c, v, t, s in k3) + '</div>'
    vezes = tx(cc) / tx(cs) if tx(cs) else 0
    dest = (f'<div class="destaque"><b>{n(cs[1])}</b><p><strong>dos {n(cs[0])} que ignoraram / ficaram sem retorno foram atendidos mesmo assim:</strong> a mensagem chegou e '
            f'produziu efeito mesmo sem resposta. Ainda assim, a confirmação pelo WhatsApp é o melhor indicador de presença: entre os confirmados, o comparecimento foi '
            f'<strong>{"quase " if vezes % 1 < .5 and vezes > 1 else ""}{round(vezes)} vezes maior</strong> ({p(cc[1], cc[0])} contra {p(cs[1], cs[0])}).</p></div>')
    mx = max(tx(v) for v in COMP['cls'].values()) or 1
    tdes = ('<table class="t compacta"><tr><th>CLASSIFICAÇÃO DO DESFECHO (RELATÓRIO CONSOLIDADO)</th><th class="d">TOTAL</th><th class="d">ATENDIDOS NO MUTIRÃO</th><th class="d" style="width:190px">TAXA DE COMPARECIMENTO</th></tr>'
            + ''.join(f'<tr><td><i class="q" style="background:{COR[GRUPO(c)]}"></i>{ROT.get(c, c)}</td><td class="d">{n(COMP["cls"][c][0])}</td><td class="d b">{n(COMP["cls"][c][1])}</td>'
                      f'<td class="d"><div class="taxa"><div class="trilho2"><i style="width:{100*tx(COMP["cls"][c])/mx:.1f}%;background:{COR[GRUPO(c)]}"></i></div>{p(COMP["cls"][c][1], COMP["cls"][c][0])}</div></td></tr>' for c in CLS_ORD)
            + f'<tr class="tot"><td>Total</td><td class="d">{n(T)}</td><td class="d">{n(COMP["agend_veio"])}</td><td class="d">{p(COMP["agend_veio"], T)}</td></tr></table>')
    tot_fez = sum(v[0] for v in COMP['esp'].values()); tot_cf = sum(v[1] for v in COMP['esp'].values()); tot_sf = sum(v[2] for v in COMP['esp'].values())
    tcomp = ('<table class="t compacta"><tr><th>ESPECIALIDADE</th><th class="d">AGENDADOS</th><th class="d">CONFIRMADOS</th><th class="d">COMPARECERAM</th><th class="d">% COMPARE&shy;CIMENTO</th><th class="d">CONFIRMADOS QUE COMPARECERAM</th><th class="d">SEM RETORNO QUE COMPARECERAM</th></tr>'
             + ''.join(f'<tr><td>{CFG["nomes"].get(e[kE], e[kE].title())}</td><td class="d">{n(e["Total Agendados"])}</td><td class="d">{n(e["Confirmados"])}</td><td class="d b">{n(COMP["esp"][e[kE]][0])}</td>'
                       f'<td class="d">{p(COMP["esp"][e[kE]][0], e["Total Agendados"], 0)}</td><td class="d">{n(COMP["esp"][e[kE]][1])}</td><td class="d">{n(COMP["esp"][e[kE]][2])}</td></tr>' for e in ESP)
             + f'<tr class="tot"><td>Total</td><td class="d">{n(T)}</td><td class="d">{n(conf)}</td><td class="d">{n(tot_fez)}</td><td class="d">{p(tot_fez, T, 0)}</td><td class="d">{n(tot_cf)}</td><td class="d">{n(tot_sf)}</td></tr></table>')
    cv = COMP['como']
    pag_comp = f'''<section class="pag p3">{cab(SUB)}
<h1 class="m">Comparecimento no mutirão</h1>
<p class="intro">Cruzamento da lista de {n(At)} pacientes atendidos (prestação de contas, {CFG["periodo_txt"]}; {n(COMP["fora"])} atendidos só fora do período ficaram de fora) com a base de agendados do relatório consolidado, por nome e por telefone.</p>
{html_k3}{dest}
<h2>Comparecimento por desfecho <small>(mesmas classificações e totais do relatório consolidado)</small></h2>{tdes}
<h2>Comparecimento por especialidade <small>(veio e realizou o exame/consulta agendado)</small></h2>{tcomp}
<p class="nota">Vínculo por nome ({n(cv.get('nome', 0))}), nome sem DE/DA/DOS ({n(cv.get('sem DE/DA', 0))}) ou telefone + 1º nome ({n(cv.get('telefone', 0))}); grafias muito
diferentes podem não ter sido ligadas — os números são um piso. Por especialidade, “compareceram” = fez o exame/consulta agendado ({CFG["nota_abas"]}).</p>
{rod(PG['comp'])}</section>'''

# ================= página 4: motivos, não alcançados, definições =================
tmot = '<table class="t"><tr><th>MOTIVO</th><th class="d">OCORRÊNCIAS</th></tr>' + ''.join(f'<tr><td>{m}</td><td class="d b">{n(q)}</td></tr>' for m, q in MOT) + '</table>'
nao = [c for c in CLS_ORD if GRUPO(c) == 'NAO']
NAO_ROT = {'Sem WhatsApp (Número Inválido)': 'Número sem WhatsApp / inválido', 'Não alcançado (Falha no envio)': 'Enviada, não entregue (falha no envio)',
           'Não alcançado (Sem disparo clínico)': 'Sem disparo clínico localizado', 'Sem Telefone Cadastrado': 'Sem telefone cadastrado'}
tnao = '<table class="t"><tr><th>CAUSA</th><th class="d">AGENDADOS</th></tr>' + ''.join(f'<tr><td>{NAO_ROT.get(c, c)}</td><td class="d b">{n(CLS[c])}</td></tr>' for c in nao) + \
       f'<tr class="tot"><td>Total</td><td class="d">{n(G["NAO"])}</td></tr></table>'
pag4 = f'''<section class="pag">{cab(SUB)}
<h1 class="m">Motivos informados e definições</h1>
<div class="duas"><div><h2>Motivos declarados pelos pacientes</h2>{tmot}</div><div><h2>Por que a mensagem não chegou</h2>{tnao}</div></div>
<div class="duas caixas"><div class="caixa"><h3>Definições</h3><ul>
<li><b>Disparo:</b> mensagem enviada pelo WhatsApp em uma das campanhas.</li>
<li><b>Agendado:</b> uma vaga (consulta/exame) agendada para um paciente; um paciente pode ter mais de uma.</li>
<li><b>Lida / Entregue (não lida):</b> status da mensagem no WhatsApp — categorias diferentes, que não se somam.</li>
<li><b>Houve interação:</b> o paciente respondeu algo (botão ou texto).</li>
<li><b>Confirmado:</b> o paciente confirmou o comparecimento.</li>
<li><b>Sem retorno:</b> mensagem lida ou entregue, sem nenhuma resposta.</li>
<li><b>Sem disparo clínico:</b> agendamento sem mensagem localizada nas campanhas clínicas.</li></ul></div>
<div class="caixa"><h3>Mensagem enviada aos pacientes</h3><blockquote>{CFG["mensagem"]}</blockquote>
<p class="fonte">Fonte: {CFG["fonte"]}{CFG.get("fonte_lista", "") if COMP else ""}</p></div></div>
{rod(PG['mot'])}</section>'''

CSS2 = CSS + '''
table.t tr.sub td { background: #f7f8fc; font-weight: 600; }
table.t.esp td { padding: 7px 4px; }
.p3 table.t.compacta td { padding: 1.6px 6px; font-size: 7.9pt; }
.p3 table.t.compacta th { padding: 3px 6px; }
.p3 .kpi { min-height: 66px; padding: 6px 9px 7px; }
.p3 .kpi b { font-size: 16pt; }
.p3 .destaque { padding: 6px 12px; margin: 8px 0 0; }
.p3 .destaque > b { font-size: 16pt; }
.p3 .destaque p { font-size: 8.3pt; }
.p3 h2 { margin: 8px 0 3px; font-size: 11.5pt; }
.p3 .trilho2 { height: 7px; }
'''
html = f'<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><title>{CFG["titulo_doc"]}</title><style>{CSS2}</style></head><body>{pag1}{pag2}{pag_comp}{pag3}{pag4}</body></html>'
open(SAIDA, 'w', encoding='utf-8').write(html)
print('ok', SAIDA, '| agendados', T, '| pacientes', PAC, '| disparos', D, '| confirmados', conf, '| interação agendados', inter, '| desfechos', CLS)
