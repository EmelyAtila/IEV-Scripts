# Monta o HTML do relatório da 3ª edição no layout do relatório da 2ª edição. python gerar_html.py metricas.json logo.png saida.html
import sys, json, base64
M = json.load(open(sys.argv[1], encoding='utf-8'))
LOGO = base64.b64encode(open(sys.argv[2], 'rb').read()).decode()
G = M['geral']; T = G['total']; NPAG = 5
EMISSAO = '17/11/2026'

def n(x): return f'{x:,}'.replace(',', '.')
def p(a, b, casas=1):
    if not b: return '0%'
    v = 100 * a / b
    return (f'{v:.{casas}f}' if casas else f'{round(v)}').replace('.', ',') + '%'

COR = {'CONF': '#2340a8', 'RESP': '#6f9ae8', 'REC': '#c8102e', 'SEM': '#e0a030', 'NAO': '#a3a8c3'}
ROT = {'CONF': 'Confirmaram presença', 'RESP': 'Responderam, sem confirmar', 'REC': 'Recusaram / impedimento',
       'SEM': 'Sem retorno (receberam e não responderam)', 'NAO': 'Não alcançados'}
ORD = ['CONF', 'RESP', 'REC', 'SEM', 'NAO']

def legenda(): return '<div class="legenda">' + ''.join(f'<span><i style="background:{COR[k]}"></i>{ROT[k]}</span>' for k in ORD) + '</div>'
def barra_dist(r, alt=10):
    tot = r['total'] or 1
    return f'<div class="dist" style="height:{alt}px">' + ''.join(f'<i style="width:{100*r[k]/tot:.2f}%;background:{COR[k]}"></i>' for k in ORD if r[k]) + '</div>'

def cab(sub):
    return f'''<div class="topo"><img src="data:image/png;base64,{LOGO}"><div><div class="inst">INSTITUTO ESPORTE E VIDA — IEV</div>
<div class="sub">{sub}</div></div></div>'''
def rod(i): return f'<div class="rodape"><span>Mutirão Saúde nos Bairros · Águas Lindas de Goiás · 3ª Edição</span><span>Página {i} de {NPAG}</span></div>'

# ---------- página 1 ----------
C = M['convocados_compareceram']
kpis = [
    ('azul', n(T), 'Total de disparos', 'um por agendamento'),
    ('azul', n(G['lida']), 'Lidas', f'{p(G["lida"], T)} do total'),
    ('azul', n(G['entregue']), 'Entregues, não lidas', f'{p(G["entregue"], T)} do total'),
    ('azul', n(G['c_conf']), 'Confirmados', f'{p(G["c_conf"], T)} do total'),
    ('vermelho', n(G['c_sem']), 'Ignorou / sem retorno', f'{p(G["c_sem"], T)} · lida ou entregue, sem resposta'),
    ('azul', n(C), 'Pacientes convocados atendidos', f'{p(C, M["pacientes"])} dos {n(M["pacientes"])} pacientes da lista'),
]
html_kpis = '<div class="kpis k6">' + ''.join(f'<div class="kpi {c}"><b>{v}</b><span>{t}</span><small>{s}</small></div>' for c, v, t, s in kpis) + '</div>'
# status do WhatsApp: as 4 categorias da consolidada, cada uma sobre o total (nada somado)
STATUS = [('Lida', G['lida'], '#2340a8'), ('Entregue, não lida', G['entregue'], '#6f9ae8'),
          ('Sem WhatsApp (número inválido)', G['st_semwa'], '#a3a8c3'), ('Enviada, não entregue', G['enviado'], '#cfd3e3')]
html_status = ''.join(f'<div class="funil"><span>{r}</span><div class="trilho"><i style="width:{100*v/T:.2f}%;background:{cor}"></i></div><em><b>{n(v)}</b> {p(v, T)}</em></div>' for r, v, cor in STATUS)
html_status += f'<div class="funil tot"><span>Total de disparos</span><div></div><em><b>{n(T)}</b> 100,0%</em></div>'
html_status += f'<p class="obs">Houve interação (o paciente respondeu algo — botão ou texto): <b>{n(G["inter"])}</b> ({p(G["inter"], T)}).</p>'
DESF7 = [('CONF', 'Confirmado', G['c_conf']), ('RESP', 'Interagiu sem confirmar', G['c_resp']),
         ('REC', 'Recusou / impedimento declarado', G['c_rec']), ('REC', 'Cancelado', G['c_canc']),
         ('SEM', 'Sem retorno (lida ou entregue, sem resposta)', G['c_sem']),
         ('NAO', 'Sem WhatsApp (número inválido)', G['c_semwa']), ('NAO', 'Não alcançado (falha no envio)', G['c_falha'])]
html_desf = '<div class="pilha">' + ''.join(f'<i style="width:{100*G[k]/T:.2f}%;background:{COR[k]}"></i>' for k in ORD) + '</div>'
html_desf += '<table class="t"><tr><th>CLASSIFICAÇÃO DO DESFECHO</th><th class="d">TOTAL</th><th class="d">% DO TOTAL</th></tr>' + ''.join(
    f'<tr><td><i class="q" style="background:{COR[k]}"></i>{r}</td><td class="d b">{n(v)}</td><td class="d">{p(v, T)}</td></tr>' for k, r, v in DESF7) + \
    f'<tr class="tot"><td>Total</td><td class="d">{n(T)}</td><td class="d">100,0%</td></tr></table>'

esp50 = sorted([e for e in M['esp'] if e['total'] >= 50], key=lambda e: -e['CONF'] / e['total'])[:3]
maiores = ', '.join(f"{e['esp']} ({p(e['CONF'], e['total'], 0)})" for e in esp50)
# comparecimento por disparo, nas classificações da consolidada
CC = {c['cls']: c for c in M['comp_cls']}
CF, SR = CC['Confirmado'], CC['Ignorou / Sem retorno (Entregue/Lido)']
txc = lambda c: c['compareceram'] / c['disparos']
SR_PAC = {d['d']: d for d in M['comp_desf']}['SEM']['compareceram']  # pacientes distintos entre os disparos sem retorno
const = [
    f'<b>{n(G["lida"])} lidas</b> ({p(G["lida"], T)}) e <b>{n(G["entregue"])} entregues sem leitura</b> ({p(G["entregue"], T)}); não chegaram {n(G["st_semwa"])} por número sem WhatsApp e {n(G["enviado"])} por falha na entrega.',
    f'Houve interação em <b>{n(G["inter"])}</b> ({p(G["inter"], T)}) e <b>{n(G["c_conf"])}</b> foram confirmados ({p(G["c_conf"], T)}). Maiores taxas de confirmação (especialidades com 50+ agendados): {maiores}.',
    f'<b>{n(G["c_sem"])}</b> ({p(G["c_sem"], T)}) ignoraram / ficaram sem retorno (mensagem lida ou entregue, sem resposta), com um único envio por agendamento.',
    f'<b>{n(G["c_rec"])}</b> recusaram ou declararam impedimento (desistência, número de terceiro, já realizou o procedimento, sem pedido médico, falecimento, entre outros) e <b>{n(G["c_canc"])}</b> foram cancelados.',
    f'Comparecimento: <b>{p(CF["compareceram"], CF["disparos"])}</b> dos {n(CF["disparos"])} confirmados foram atendidos, contra <b>{p(SR["compareceram"], SR["disparos"])}</b> dos {n(SR["disparos"])} sem retorno ({n(SR["compareceram"])} vieram mesmo sem responder). Detalhes na página 3.',
]
pag1 = f'''<section class="pag">{cab('Relatório de Disparos · Regulação Municipal')}
<h1>Mutirão Saúde nos Bairros — Águas Lindas de Goiás (GO)</h1>
<p class="intro">Resultado da convocação dos pacientes via WhatsApp para a <b>3ª Edição</b>, realizada de <b>10 a 13 de novembro de 2026</b> no
Estacionamento do Atacadão, com atendimento complementar de ressonância e densitometria em <b>14/11</b> no Centro Clínico de Samambaia.</p>
<p class="base">Base: <b>{n(T)} agendados</b> ({n(M['pacientes'])} pacientes · relatório consolidado) &nbsp;&nbsp; Especialidades: <b>{len(M['esp'])}</b> &nbsp;&nbsp; Campanhas: <b>8</b> &nbsp;&nbsp; Emissão: <b>{EMISSAO}</b></p>
{html_kpis}
<h2>Status das mensagens no WhatsApp</h2>{html_status}
<h2>Desfecho de cada convocação</h2>{html_desf}
<h2>Principais constatações</h2><ul class="const">{''.join(f'<li>{c}</li>' for c in const)}</ul>
{rod(1)}</section>'''

# ---------- página 2 ----------
# mesmas colunas da consolidada (abas 2 e 3) + LIDAS e ENTREGUES separadas (nunca somadas)
def cab_cons(primeira):
    return (f'<tr><th>{primeira}</th><th class="d">TOTAL AGEN&shy;DADOS</th><th class="d">LIDAS</th><th class="d">ENTRE&shy;GUES (NÃO LIDAS)</th>'
            '<th class="d">CONFIR&shy;MADOS</th><th class="d">SEM RE&shy;TORNO</th><th class="d">SEM WHATS&shy;APP</th><th class="d">RECU&shy;SOU</th>'
            '<th class="d">INTERA&shy;GIU S/ CONFIR&shy;MAR</th><th class="d">OU&shy;TROS*</th><th class="d">COM INTERA&shy;ÇÃO</th></tr>')
def linha_cons(rot, e, tot=False):
    cls = ' class="tot"' if tot else ''
    return (f'<tr{cls}><td>{rot}</td><td class="d b">{n(e["total"])}</td><td class="d">{n(e["lida"])}</td><td class="d">{n(e["entregue"])}</td>'
            f'<td class="d b">{n(e["c_conf"])} <s>{p(e["c_conf"], e["total"], 0)}</s></td><td class="d">{n(e["c_sem"])}</td><td class="d">{n(e["c_semwa"])}</td>'
            f'<td class="d">{n(e["c_rec"])}</td><td class="d">{n(e["c_resp"])}</td><td class="d">{n(e["c_falha"] + e["c_canc"])}</td>'
            f'<td class="d">{n(e["inter"])} <s>{p(e["inter"], e["total"], 0)}</s></td></tr>')
NOTA_OUTROS = (f'*Outros = mensagem enviada e não entregue ({n(G["c_falha"])}) + cancelado ({n(G["c_canc"])}), como na consolidada. Lidas e entregues '
               f'são status diferentes do WhatsApp e não se somam; “com interação” = o paciente respondeu algo (botão ou texto).')
pag2 = f'''<section class="pag">{cab('Relatório de Disparos · Águas Lindas de Goiás · 3ª Edição')}
<h1 class="m">Resultado por especialidade</h1>
<p class="intro">Agendados por especialidade/exame: status da mensagem no WhatsApp e desfecho do contato. Mesmos números do relatório consolidado
das campanhas (aba “Resumo por Especialidade”); percentuais sobre o total agendado de cada especialidade.</p>
<table class="t cons">{cab_cons('ESPECIALIDADE')}
{''.join(linha_cons(e['esp'], e) for e in M['esp'])}{linha_cons('Total', G, True)}</table>
<p class="nota">{NOTA_OUTROS} Ressonância magnética e Densitometria incluem os 37 agendados do atendimento de 14/11 no Centro Clínico de Samambaia;
exames laboratoriais reúnem os dois lotes de laboratório.</p>
{rod(2)}</section>'''

# ---------- página 3 ----------
A = M['atendidos']; C = M['convocados_compareceram']; FORA = A - C
k3 = [('azul', n(A), 'Pacientes atendidos no mutirão', 'prestação de contas, 10 a 14/11'),
      ('azul', n(C), 'Pacientes convocados atendidos', f'{p(C, A)} dos atendidos'),
      ('azul', n(FORA), 'Atendidos fora da base de convocação', f'{p(FORA, A)} dos atendidos'),
      ('vermelho', n(SR['compareceram']), 'Sem retorno, mas compareceram', f'{p(SR["compareceram"], SR["disparos"])} dos {n(SR["disparos"])} sem retorno')]
html_k3 = '<div class="kpis k4">' + ''.join(f'<div class="kpi {c}"><b>{v}</b><span>{t}</span><small>{s}</small></div>' for c, v, t, s in k3) + '</div>'
vezes = txc(CF) / txc(SR)
dest = (f'<div class="destaque"><b>{n(SR["compareceram"])}</b><p><strong>dos {n(SR["disparos"])} que ignoraram / ficaram sem retorno foram atendidos mesmo assim:</strong> '
        f'a mensagem chegou e produziu efeito mesmo sem resposta. Ainda assim, a confirmação pelo WhatsApp é o melhor indicador de presença: entre os confirmados, o '
        f'comparecimento foi <strong>quase {round(vezes)} vezes maior</strong> ({p(CF["compareceram"], CF["disparos"])} contra {p(SR["compareceram"], SR["disparos"])}).</p></div>')
COR7 = {'Confirmado': 'CONF', 'Interagiu sem confirmar': 'RESP', 'Recusou / Impedimento declarado': 'REC', 'Cancelado': 'REC',
        'Ignorou / Sem retorno (Entregue/Lido)': 'SEM', 'Sem WhatsApp (Número Inválido)': 'NAO', 'Não alcançado (Falha no envio)': 'NAO'}
ROT7 = {'Confirmado': 'Confirmado', 'Interagiu sem confirmar': 'Interagiu sem confirmar', 'Recusou / Impedimento declarado': 'Recusou / impedimento declarado',
        'Cancelado': 'Cancelado', 'Ignorou / Sem retorno (Entregue/Lido)': 'Sem retorno (lida ou entregue, sem resposta)',
        'Sem WhatsApp (Número Inválido)': 'Sem WhatsApp (número inválido)', 'Não alcançado (Falha no envio)': 'Não alcançado (falha no envio)'}
mx = max(txc(c) for c in M['comp_cls'])
tdes = '<table class="t compacta"><tr><th>CLASSIFICAÇÃO DO DESFECHO (RELATÓRIO CONSOLIDADO)</th><th class="d">TOTAL</th><th class="d">ATENDIDOS NO MUTIRÃO</th><th class="d" style="width:190px">TAXA DE COMPARECIMENTO</th></tr>' + ''.join(
    f'<tr><td><i class="q" style="background:{COR[COR7[c["cls"]]]}"></i>{ROT7[c["cls"]]}</td><td class="d">{n(c["disparos"])}</td><td class="d b">{n(c["compareceram"])}</td>'
    f'<td class="d"><div class="taxa"><div class="trilho2"><i style="width:{100*txc(c)/mx:.1f}%;background:{COR[COR7[c["cls"]]]}"></i></div>{p(c["compareceram"], c["disparos"])}</div></td></tr>' for c in M['comp_cls']) + \
    f'<tr class="tot"><td>Total</td><td class="d">{n(T)}</td><td class="d">{n(M["conv_comp"])}</td><td class="d">{p(M["conv_comp"], T)}</td></tr></table>'
tcomp = '<table class="t compacta"><tr><th>ESPECIALIDADE</th><th class="d">AGENDADOS</th><th class="d">CONFIRMADOS</th><th class="d">COMPARECERAM</th><th class="d">% COMPARE&shy;CIMENTO</th><th class="d">CONFIRMADOS QUE COMPARECERAM</th><th class="d">SEM RETORNO QUE COMPARECERAM</th></tr>' + ''.join(
    f'<tr><td>{e["esp"]}</td><td class="d">{n(e["total"])}</td><td class="d">{n(e["CONF"])}</td><td class="d b">{n(e["fez"])}</td><td class="d">{p(e["fez"], e["total"], 0)}</td>'
    f'<td class="d">{n(e["conf_fez"])}</td><td class="d">{n(e["sem_fez"])}</td></tr>' for e in M['esp']) + \
    f'<tr class="tot"><td>Total</td><td class="d">{n(T)}</td><td class="d">{n(G["CONF"])}</td><td class="d">{n(M["tot_fez"])}</td><td class="d">{p(M["tot_fez"], T, 0)}</td><td class="d">{n(M["conv_conf_fez"])}</td><td class="d">{n(M["conv_sem_fez"])}</td></tr></table>'
cv = M['como_vinculo']
pag3 = f'''<section class="pag p3">{cab('Relatório de Disparos · Águas Lindas de Goiás · 3ª Edição')}
<h1 class="m">Comparecimento no mutirão</h1>
<p class="intro">Cruzamento da lista de {n(A)} pacientes atendidos (prestação de contas, 10 a 14/11; {n(M['lista_fora'])} atendidos só em setembro ficaram de fora) com a base de agendados do relatório consolidado, por nome e por telefone.</p>
{html_k3}{dest}
<h2>Comparecimento por desfecho <small>(mesmas classificações e totais do relatório consolidado)</small></h2>{tdes}
<h2>Comparecimento por especialidade <small>(veio e realizou o exame/consulta agendado)</small></h2>{tcomp}
<p class="nota">Vínculo por nome ({n(cv.get('nome', 0))}), nome sem DE/DA/DOS ({n(cv.get('nome sem DE/DA', 0))}) ou telefone + 1º nome ({n(cv.get('telefone + 1º nome', 0))}); grafias muito
diferentes podem não ter sido ligadas — os números são um piso. Por especialidade, “compareceram” = fez o exame/consulta agendado (laboratório inclui PSA e beta-hCG;
ginecologia, HPV e citologia).</p>
{rod(3)}</section>'''

# ---------- página 4 ----------
tmot = '<table class="t"><tr><th>MOTIVO</th><th class="d">OCORRÊNCIAS</th></tr>' + ''.join(f'<tr><td>{m}</td><td class="d b">{n(q)}</td></tr>' for m, q in M['motivos']) + '</table>'
tnao = (f'<table class="t"><tr><th>CAUSA</th><th class="d">TOTAL</th></tr><tr><td>Número sem WhatsApp / inválido</td><td class="d b">{n(G["st_semwa"])}</td></tr>'
        f'<tr><td>Enviada, não entregue (falha no envio)</td><td class="d b">{n(G["enviado"])}</td></tr></table>')
rot_dia = lambda d: d['dia'] + (' · Samambaia' if d['dia'] == '14/11/2026' else '')
pag4 = f'''<section class="pag">{cab('Relatório de Disparos · Águas Lindas de Goiás · 3ª Edição')}
<h1 class="m">Resultado por dia e motivos informados</h1>
<h2>Por dia do evento</h2>
<table class="t cons">{cab_cons('DIA')}
{''.join(linha_cons(rot_dia(d), d) for d in M['dias'])}{linha_cons('Total', G, True)}</table>
<p class="nota">*Outros = enviada e não entregue + cancelado. Os 22 pacientes dos “Disparos Extras 12/11” receberam a mensagem duas vezes; o reenvio não entra na contagem.</p>
<div class="duas"><div><h2>Motivos declarados pelos pacientes</h2>{tmot}</div><div><h2>Por que a mensagem não chegou</h2>{tnao}</div></div>
<div class="duas caixas"><div class="caixa"><h3>Definições</h3><ul>
<li><b>Agendado:</b> uma vaga (consulta/exame) agendada para um paciente e convocada por WhatsApp; um paciente pode ter mais de uma.</li>
<li><b>Lida / Entregue (não lida):</b> status da mensagem no WhatsApp — categorias diferentes, que não se somam.</li>
<li><b>Houve interação:</b> o paciente respondeu algo (botão ou texto).</li>
<li><b>Confirmado:</b> paciente apertou “Confirmar” ou respondeu confirmando o comparecimento.</li>
<li><b>Sem retorno:</b> mensagem lida ou entregue, sem nenhuma resposta.</li></ul></div>
<div class="caixa"><h3>Mensagem enviada aos pacientes</h3><blockquote>Convocação pela Central de Regulação Municipal para a 3ª Edição do Saúde nos Bairros (10 a 13/11, terça a sexta), com nome, data,
procedimento e local (Estacionamento do Atacadão, com link de localização). Atendimento por ordem de chegada, com distribuição de senhas até as 07h e sem horário
individual; documentos obrigatórios: pedido médico original, documentos pessoais e Cartão SUS. A mensagem trazia o botão “Confirmar”; pacientes
impossibilitados foram orientados a avisar a Regulação.</blockquote>
<p class="fonte">Fontes: base consolidada das 8 campanhas (ChatFast/WhatsApp), situação dos pacientes na plataforma Agendas e lista de pacientes atendidos
(prestação de contas) de 10 a 14/11/2026.</p></div></div>
{rod(4)}</section>'''

# ---------- página 5: comparativo ----------
ED2 = {'conv': 6137, 'pac': 3483, 'esp': 19, 'msg': 15364, 'alc': 4713, 'semwa': 1061, 'ret': 2512, 'conf': 1308, 'sem': 2201, 'nao': 1424,
       'atend': 2918, 'comp': 478, 'conf_comp': (308, 837), 'sem_comp': (65, 1224)}
def var(a, b, pp=True):
    d = b - a
    s = ('+' if d > 0 else '−' if d < 0 else '') + f'{abs(d):.1f}'.replace('.', ',')
    return s + (' p.p.' if pp else '')
linhas5 = [
    ('Período', '08 a 12/09/2026', '10 a 14/11/2026', ''),
    ('Agendados (convocados)', n(ED2['conv']), n(T), ''),
    ('Pacientes', n(ED2['pac']), n(M['pacientes']), ''),
    ('Especialidades / exames', str(ED2['esp']), str(len(M['esp'])), ''),
    ('Mensagens enviadas', f"{n(ED2['msg'])} <s>2,5 por agendado</s>", f"{n(T)} <s>1 por agendado</s>", ''),
    ('Sem WhatsApp (número inválido)', f"{n(ED2['semwa'])} <s>{p(ED2['semwa'], ED2['conv'])}</s>", f"{n(G['c_semwa'])} <s>{p(G['c_semwa'], T)}</s>", var(100*ED2['semwa']/ED2['conv'], 100*G['c_semwa']/T)),
    ('Responderam / houve interação', f"{n(ED2['ret'])} <s>{p(ED2['ret'], ED2['conv'])}</s>", f"{n(G['inter'])} <s>{p(G['inter'], T)}</s>", var(100*ED2['ret']/ED2['conv'], 100*G['inter']/T)),
    ('Confirmados', f"{n(ED2['conf'])} <s>{p(ED2['conf'], ED2['conv'])}</s>", f"{n(G['c_conf'])} <s>{p(G['c_conf'], T)}</s>", var(100*ED2['conf']/ED2['conv'], 100*G['c_conf']/T)),
    ('Ignorou / sem retorno', f"{n(ED2['sem'])} <s>{p(ED2['sem'], ED2['conv'])}</s>", f"{n(G['c_sem'])} <s>{p(G['c_sem'], T)}</s>", var(100*ED2['sem']/ED2['conv'], 100*G['c_sem']/T)),
    ('Pacientes atendidos no mutirão', n(ED2['atend']), n(A), ''),
    ('Pacientes convocados atendidos', f"{n(ED2['comp'])} <s>{p(ED2['comp'], ED2['pac'])} dos pacientes</s>", f"{n(C)} <s>{p(C, M['pacientes'])} dos pacientes</s>", var(100*ED2['comp']/ED2['pac'], 100*C/M['pacientes'])),
    ('Comparecimento dos confirmados', p(*ED2['conf_comp']), p(CF['compareceram'], CF['disparos']), var(100*ED2['conf_comp'][0]/ED2['conf_comp'][1], 100*txc(CF))),
    ('Comparecimento dos sem retorno', p(*ED2['sem_comp']), p(SR['compareceram'], SR['disparos']), var(100*ED2['sem_comp'][0]/ED2['sem_comp'][1], 100*txc(SR))),
]
t5 = '<table class="t comp"><tr><th>INDICADOR</th><th class="d">2ª EDIÇÃO</th><th class="d">3ª EDIÇÃO</th><th class="d">VARIAÇÃO</th></tr>' + ''.join(
    f'<tr><td>{a}</td><td class="d">{b}</td><td class="d b">{c}</td><td class="d">{d}</td></tr>' for a, b, c, d in linhas5) + '</table>'
c5 = [
    f'<b>Base de telefones melhor:</b> os números sem WhatsApp caíram de {p(ED2["semwa"], ED2["conv"])} para {p(G["c_semwa"], T)} dos agendados.',
    f'<b>Menos respostas:</b> houve interação em {p(G["inter"], T)} dos agendados (na 2ª edição, {p(ED2["ret"], ED2["conv"])} responderam). Na 2ª edição cada agendado recebeu em média 2,5 mensagens; na 3ª, uma só — o que ajuda a explicar a diferença.',
    f'<b>A confirmação segue sendo o melhor indicador de presença:</b> {p(CF["compareceram"], CF["disparos"])} dos confirmados compareceram (eram {p(*ED2["conf_comp"])}), contra {p(SR["compareceram"], SR["disparos"])} dos sem retorno.',
    f'<b>O mutirão atende muito além da lista convocada:</b> {p(FORA, A, 0)} dos {n(A)} atendidos não estavam na base de convocação pelo WhatsApp (na 2ª edição, 84%).',
]
pag5 = f'''<section class="pag">{cab('Relatório de Disparos · Águas Lindas de Goiás · 3ª Edição')}
<h1 class="m">Comparativo com a 2ª edição</h1>
<p class="intro">3ª edição pelo relatório consolidado das campanhas; 2ª edição pelo Relatório de Disparos de 04/11/2026. Comparecimento pela lista de atendidos cruzada com a base de agendados.</p>
{t5}
<h2>Leitura</h2><ul class="const">{''.join(f'<li>{c}</li>' for c in c5)}</ul>
<p class="nota">2ª edição: Relatório de Disparos de 04/11/2026 (Estacionamento do Mercadão Goiano). Na 3ª edição não houve convocação de ultrassonografia,
eletrocardiograma, ecocardiograma, pequenas cirurgias e varizes pelo WhatsApp.</p>
{rod(5)}</section>'''

CSS = '''
@page { size: A4; margin: 0; }
* { box-sizing: border-box; }
body { margin: 0; font-family: "Segoe UI", "Noto Sans", Arial, sans-serif; color: #2b2f3a; font-size: 9.6pt; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
.pag { width: 210mm; height: 297mm; padding: 12mm 15mm 20mm; position: relative; page-break-after: always; overflow: hidden; }
.pag:last-child { page-break-after: auto; }
.topo { display: flex; align-items: center; gap: 14px; padding-bottom: 9px; border-bottom: 2.5px solid #1e3a8a; margin-bottom: 14px; }
.topo img { height: 42px; border-radius: 6px; }
.inst { color: #c8102e; font-weight: 700; font-size: 8.8pt; letter-spacing: .4px; }
.sub { color: #4a5068; font-size: 10.5pt; }
h1 { color: #1e3a8a; font-size: 18pt; margin: 4px 0 5px; font-weight: 700; white-space: nowrap; letter-spacing: -.2px; }
h1.m { font-size: 16pt; margin-bottom: 6px; }
h2 { color: #1e3a8a; font-size: 12pt; margin: 14px 0 6px; }
h2 small { font-size: 8.6pt; color: #6b7080; font-weight: 400; }
h3 { color: #1e3a8a; font-size: 10.5pt; margin: 0 0 8px; }
.intro { color: #4a5068; margin: 0 0 8px; line-height: 1.45; }
.base { font-size: 8.8pt; color: #4a5068; margin: 6px 0 12px; }
.kpis { display: grid; grid-template-columns: repeat(5, 1fr); gap: 8px; }
.kpis.k4 { grid-template-columns: repeat(4, 1fr); margin-top: 6px; }
.kpi { background: #f2f3f9; border-radius: 8px; border-top: 3px solid #1e3a8a; padding: 8px 10px 9px; min-height: 84px; }
.kpi.vermelho { border-top-color: #c8102e; }
.kpi.vermelho b { color: #c8102e; }
.kpi b { display: block; font-size: 17.5pt; color: #1e3a8a; line-height: 1.15; }
.kpi span { display: block; font-size: 8.4pt; color: #3a3f52; margin-top: 2px; line-height: 1.25; }
.kpi small { display: block; font-size: 7.4pt; color: #7a7f93; margin-top: 2px; line-height: 1.3; }
.funil { display: grid; grid-template-columns: 185px 1fr 90px; align-items: center; gap: 10px; margin: 4px 0; font-size: 9.2pt; }
.trilho { height: 15px; background: #eef0f6; border-radius: 4px; overflow: hidden; }
.trilho i { display: block; height: 100%; background: #2340a8; border-radius: 4px; }
.funil em { font-style: normal; text-align: right; color: #7a7f93; font-size: 8.5pt; }
.funil em b { color: #2b2f3a; font-size: 9.5pt; }
.pilha { display: flex; height: 20px; border-radius: 3px; overflow: hidden; gap: 2px; margin-top: 4px; }
.pilha i { display: block; height: 100%; }
.legenda { display: flex; flex-wrap: wrap; gap: 3px 16px; font-size: 8.3pt; color: #4a5068; margin: 7px 0 6px; }
.legenda i { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: 5px; vertical-align: -1px; }
table.t { width: 100%; border-collapse: collapse; font-size: 8.8pt; }
table.t th { text-align: left; font-size: 7.3pt; color: #4a5068; font-weight: 600; padding: 5px 6px; border-bottom: 2px solid #1e3a8a; letter-spacing: .2px; vertical-align: bottom; }
table.t td { padding: 5px 6px; border-bottom: 1px solid #e3e5ee; }
table.t .d { text-align: right; }
table.t td.d { white-space: nowrap; }
table.t td:first-child { white-space: nowrap; }
table.t.compacta td { padding: 3px 6px; font-size: 8.3pt; }
.kpis.k6 { grid-template-columns: repeat(6, 1fr); gap: 6px; }
.k6 .kpi { padding: 7px 8px 8px; }
.k6 .kpi b { font-size: 15.5pt; }
table.t.cons th { font-size: 6.9pt; padding: 5px 4px; }
table.t.cons td { padding: 6px 4px; font-size: 8.4pt; }
.obs { font-size: 8.2pt; color: #4a5068; margin: 6px 0 0; line-height: 1.4; }
.funil.tot span, .funil.tot em b { font-weight: 700; }
.funil.tot { border-top: 1px solid #e3e5ee; padding-top: 4px; }
.p3 h2 { margin: 10px 0 4px; }
.p3 .kpi { min-height: 74px; }
.p3 .intro { margin-bottom: 4px; }
table.t .b { font-weight: 700; }
table.t s { text-decoration: none; color: #8a8fa3; font-size: 8pt; font-weight: 400; }
table.t tr.tot td { background: #f2f3f9; font-weight: 700; border-bottom: none; }
table.esp td { padding: 7px 6px; }
.q { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: 7px; vertical-align: -1px; }
.dist { display: flex; width: 105px; border-radius: 5px; overflow: hidden; gap: 1.5px; }
.dist i { display: block; height: 100%; }
.const { margin: 0; padding-left: 18px; line-height: 1.42; font-size: 9pt; }
.const li { margin-bottom: 3px; }
.nota { font-size: 7.5pt; color: #7a7f93; line-height: 1.4; margin-top: 7px; }
.destaque { display: flex; gap: 16px; align-items: center; background: #fdeef0; border-left: 4px solid #c8102e; border-radius: 6px; padding: 8px 14px; margin: 10px 0 2px; }
.destaque > b { color: #c8102e; font-size: 19pt; }
.destaque p { margin: 0; font-size: 8.8pt; line-height: 1.4; }
.taxa { display: flex; align-items: center; gap: 8px; justify-content: flex-end; }
.trilho2 { width: 110px; height: 8px; background: #eef0f6; border-radius: 4px; overflow: hidden; }
.trilho2 i { display: block; height: 100%; border-radius: 4px; }
.duas { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }
.caixas { margin-top: 16px; }
.caixa { background: #f2f3f9; border-radius: 8px; padding: 11px 13px; font-size: 8.3pt; line-height: 1.4; }
.caixa ul { margin: 0; padding-left: 16px; }
.caixa li { margin-bottom: 3px; }
blockquote { margin: 0; background: #fff; border-left: 3px solid #c8102e; padding: 8px 12px; color: #4a5068; }
.fonte { font-size: 7.8pt; color: #7a7f93; margin: 8px 0 0; }
table.comp td { padding: 7px 8px; }
.rodape { position: absolute; left: 15mm; right: 15mm; bottom: 9mm; border-top: 1px solid #e3e5ee; padding-top: 6px; display: flex; justify-content: space-between; font-size: 7.4pt; color: #8a8fa3; }
'''
html = f'<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><title>Relatório de Disparos — Águas Lindas 3ª Edição</title><style>{CSS}</style></head><body>{pag1}{pag2}{pag3}{pag4}{pag5}</body></html>'
open(sys.argv[3], 'w', encoding='utf-8').write(html)
print('ok', sys.argv[3])
