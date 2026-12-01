# Métricas do relatório de disparos da 3ª edição (Águas Lindas) a partir da consolidada + lista de atendidos.
import sys, json, re, unicodedata
from collections import Counter, defaultdict
from openpyxl import load_workbook
sys.stdout.reconfigure(encoding='utf-8')
CONS, LISTA, SAIDA = sys.argv[1], sys.argv[2], sys.argv[3]

def sem_acento(s): return unicodedata.normalize('NFD', str(s or '')).encode('ascii', 'ignore').decode()
def nome_n(s): return re.sub(r'\s+', ' ', re.sub(r'[^A-Z ]', ' ', sem_acento(s).upper())).strip()
PART = {'DE', 'DA', 'DO', 'DAS', 'DOS', 'E'}
def nome_c(s): return ' '.join(p for p in nome_n(s).split() if p not in PART)
def tel_n(s):
    d = re.sub(r'\D', '', str(s or ''))
    if d.startswith('55') and len(d) >= 12: d = d[2:]
    if len(d) == 10 and d[2] in '6789': d = d[:2] + '9' + d[2:]
    if len(d) != 11 or d[2:] == '0' * 9 or len(set(d[2:])) == 1: return None
    return d

# ---------------- base de convocação ----------------
wb = load_workbook(CONS, read_only=True, data_only=True)
ws = wb['6. Base Completa Agendamentos']
rows = list(ws.iter_rows(values_only=True)); cab = list(rows[0]); B = [dict(zip(cab, r)) for r in rows[1:] if r[0]]
DESF = {'Confirmado': 'CONF', 'Interagiu sem confirmar': 'RESP', 'Recusou / Impedimento declarado': 'REC', 'Cancelado': 'REC',
        'Ignorou / Sem retorno (Entregue/Lido)': 'SEM', 'Sem WhatsApp (Número Inválido)': 'NAO', 'Não alcançado (Falha no envio)': 'NAO'}
ORD = ['CONF', 'RESP', 'REC', 'SEM', 'NAO']
for b in B:
    b['d'] = DESF[b['Classificação Desfecho']]
    b['nn'] = nome_n(b['Paciente']); b['nc'] = nome_c(b['Paciente']); b['tel'] = tel_n(b['Telefone'])
    b['alc'] = b['Status WhatsApp'] in ('Lida', 'Entregue')
    assert b['alc'] == (b['d'] != 'NAO'), (b['Paciente'], b['Status WhatsApp'], b['d'])

def resumo(lista):
    c = Counter(b['d'] for b in lista); t = len(lista)
    s = Counter(b['Status WhatsApp'] for b in lista); cl = Counter(b['Classificação Desfecho'] for b in lista)
    return {'total': t, **{k: c[k] for k in ORD}, 'alc': t - c['NAO'], 'retorno': c['CONF'] + c['RESP'] + c['REC'],
            # status do WhatsApp e classificação exatamente como na consolidada (categorias separadas, nada somado)
            'lida': s['Lida'], 'entregue': s['Entregue'], 'st_semwa': s['O número de telefone não possui WhatsApp'], 'enviado': s['Enviado'],
            'inter': sum(1 for b in lista if b['Interagiu WhatsApp'] == 'Sim'),
            'c_conf': cl['Confirmado'], 'c_sem': cl['Ignorou / Sem retorno (Entregue/Lido)'], 'c_semwa': cl['Sem WhatsApp (Número Inválido)'],
            'c_rec': cl['Recusou / Impedimento declarado'], 'c_resp': cl['Interagiu sem confirmar'], 'c_falha': cl['Não alcançado (Falha no envio)'],
            'c_canc': cl['Cancelado']}

geral = resumo(B)
geral['interagiram'] = sum(1 for b in B if b['Interagiu WhatsApp'] == 'Sim')
geral['semwa'] = sum(1 for b in B if b['Classificação Desfecho'].startswith('Sem WhatsApp'))
geral['falha'] = sum(1 for b in B if b['Classificação Desfecho'].startswith('Não alcançado'))
geral['lidas'] = sum(1 for b in B if b['Status WhatsApp'] == 'Lida')

ESP_NOME = {'LABORATÓRIO': 'Exames laboratoriais', 'ORTOPEDIA': 'Ortopedia', 'CARDIOLOGIA': 'Cardiologia', 'RESSONÂNCIA': 'Ressonância magnética',
            'MAMOGRAFIA': 'Mamografia', 'ENDOCRINOLOGIA': 'Endocrinologia', 'GINECOLOGIA': 'Ginecologia', 'DERMATOLOGIA': 'Dermatologia',
            'PEDIATRIA': 'Pediatria', 'TOMOGRAFIA': 'Tomografia', 'OTORRINO': 'Otorrinolaringologia', 'REUMATOLOGIA': 'Reumatologia',
            'ESPIROMETRIA': 'Espirometria', 'DENSITOMETRIA': 'Densitometria', 'CLÍNICA MÉDICA': 'Clínica médica', 'ULTRASSOM': 'Ultrassonografia'}
por_esp = defaultdict(list)
for b in B: por_esp[b['Especialidade Macro']].append(b)
esp = sorted(({'esp': ESP_NOME.get(k, k), 'chave': k, **resumo(v)} for k, v in por_esp.items()), key=lambda x: -x['total'])
por_dia = defaultdict(list)
for b in B: por_dia[b['Data Agendada']].append(b)
dias = [{'dia': k, **resumo(v)} for k, v in sorted(por_dia.items(), key=lambda x: x[0][3:5] + x[0][:2])]

motivos = Counter(b['Categoria Motivo'] for b in B if b['Categoria Motivo'] and b['Categoria Motivo'] != 'Confirmado pelo paciente')
camp = Counter(b['Campanha Fasterisk'] for b in B)

# taxa de confirmação entre alcançados, por especialidade (para constatações)
for e in esp: e['conf_alc'] = e['CONF'] / e['alc'] if e['alc'] else 0

# ---------------- pacientes (por nome) ----------------
pac = defaultdict(lambda: {'convs': [], 'tels': set()})
for b in B:
    p = pac[b['nn']]; p['convs'].append(b)
    if b['tel']: p['tels'].add(b['tel'])
for k, p in pac.items():
    p['d'] = min((b['d'] for b in p['convs']), key=ORD.index)
    p['nc'] = p['convs'][0]['nc']; p['primeiro'] = k.split()[0] if k else ''

# ---------------- atendidos ----------------
wl = load_workbook(LISTA, read_only=True, data_only=True)
rows = list(wl['PACIENTES'].iter_rows(values_only=True)); cl = list(rows[0]); L = [dict(zip(cl, r)) for r in rows[1:] if r[0]]
PER = {'10/11/2026', '11/11/2026', '12/11/2026', '13/11/2026', '14/11/2026'}
for a in L:
    a['datas'] = {d.strip() for d in str(a['DATAS'] or '').split(',') if d.strip()}
    a['abas'] = {x.strip() for x in str(a['ABAS DA PRESTAÇÃO'] or '').split(',') if x.strip()}
    a['tels'] = {t for t in (tel_n(a.get(f'TELEFONE {i}')) for i in range(1, 5)) if t}
    nomes = [a['NOME']] + [x.strip() for x in re.findall(r'outras grafias na planilha: ([^;|]+)', str(a['OBSERVAÇÃO'] or ''))]
    # listas (não conjuntos): o nome principal vem primeiro e a ordem não muda de uma execução para outra
    a['nns'] = list(dict.fromkeys(nome_n(n) for n in nomes)); a['ncs'] = list(dict.fromkeys(nome_c(n) for n in nomes))
A = sorted((a for a in L if a['datas'] & PER), key=lambda a: (nome_n(a['NOME']), str(a['CPF'])))
fora = len(L) - len(A)
por_nn = {k: p for k, p in pac.items()}
por_nc = defaultdict(list)
for k, p in pac.items(): por_nc[p['nc']].append(k)
por_tel = defaultdict(set)
for k, p in pac.items():
    for t in p['tels']: por_tel[t].add(k)
vinc = {}  # chave paciente convocado -> atendido
como = Counter()
for a in A:
    achou = None
    for n in a['nns']:
        if n in por_nn: achou = n; como['nome'] += 1; break
    if not achou:
        for n in a['ncs']:
            if len(por_nc.get(n, [])) == 1: achou = por_nc[n][0]; como['nome sem DE/DA'] += 1; break
    if not achou:
        prim = {n.split()[0] for n in a['nns'] if n}
        cands = {k for t in a['tels'] for k in por_tel.get(t, ())}
        cands = sorted(k for k in cands if pac[k]['primeiro'] in prim)
        if len(cands) == 1: achou = cands[0]; como['telefone + 1º nome'] += 1
    if achou:
        a['pac'] = achou
        if achou in vinc: vinc[achou]['abas'] |= a['abas']
        else: vinc[achou] = {'abas': set(a['abas'])}

# comparecimento por desfecho (paciente)
comp_desf = []
for d in ORD:
    ks = [k for k, p in pac.items() if p['d'] == d]
    comp_desf.append({'d': d, 'pacientes': len(ks), 'compareceram': sum(1 for k in ks if k in vinc)})
tot_pac = len(pac); tot_comp = len(vinc)
# comparecimento por disparo, nas 7 classificações da consolidada (totais iguais aos da consolidada)
CLS7 = ['Confirmado', 'Interagiu sem confirmar', 'Recusou / Impedimento declarado', 'Cancelado', 'Ignorou / Sem retorno (Entregue/Lido)',
        'Sem WhatsApp (Número Inválido)', 'Não alcançado (Falha no envio)']
comp_cls = [{'cls': c, 'disparos': sum(1 for b in B if b['Classificação Desfecho'] == c),
             'compareceram': sum(1 for b in B if b['Classificação Desfecho'] == c and b['nn'] in vinc)} for c in CLS7]
conv_comp = sum(1 for b in B if b['nn'] in vinc)

# comparecimento por especialidade (convocação): veio e fez o procedimento convocado
ABAS = {'LABORATÓRIO': {'LABORATÓRIO', 'PSA', 'BETA'}, 'ORTOPEDIA': {'ORTOPEDIA'}, 'CARDIOLOGIA': {'CARDIOLOGIA'}, 'RESSONÂNCIA': {'RESSONÂNCIA'},
        'MAMOGRAFIA': {'MAMOGRAFIA'}, 'ENDOCRINOLOGIA': {'ENDOCRINO'}, 'GINECOLOGIA': {'GINECOLOGIA', 'HPV E CITOLOGIA'},
        'DERMATOLOGIA': {'DERMATOLOGIA', 'CIRURGIAS DERMATO'}, 'PEDIATRIA': {'PEDIATRA'}, 'TOMOGRAFIA': {'TOMOGRAFIA'}, 'OTORRINO': {'OTORRINO'},
        'REUMATOLOGIA': {'REUMATOLOGIA'}, 'ESPIROMETRIA': {'ESPIROMETRIA'}, 'DENSITOMETRIA': {'DENSITOMETRIA'}, 'CLÍNICA MÉDICA': {'CLINICA MEDICA'},
        'ULTRASSOM': {'ULTRASSOM'}}
for e in esp:
    cv = por_esp[e['chave']]
    veio = [b for b in cv if b['nn'] in vinc]
    fez = [b for b in veio if vinc[b['nn']]['abas'] & ABAS[e['chave']]]
    e['veio'] = len(veio); e['fez'] = len(fez)
    e['conf_fez'] = sum(1 for b in fez if b['d'] == 'CONF'); e['sem_fez'] = sum(1 for b in fez if b['d'] == 'SEM')
tot_fez = sum(e['fez'] for e in esp)

dados = {
    'geral': geral, 'esp': esp, 'dias': dias, 'motivos': motivos.most_common(), 'camp': camp.most_common(),
    'pacientes': tot_pac, 'atendidos': len(A), 'lista_total': len(L), 'lista_fora': fora, 'atendidos_14': sum(1 for a in A if a['datas'] == {'14/11/2026'}),
    'vinculados_atendidos': sum(1 for a in A if 'pac' in a), 'convocados_compareceram': tot_comp, 'comp_desf': comp_desf,
    'como_vinculo': dict(como), 'tot_fez': tot_fez, 'comp_cls': comp_cls, 'conv_comp': conv_comp,
    'conv_conf_fez': sum(e['conf_fez'] for e in esp), 'conv_sem_fez': sum(e['sem_fez'] for e in esp),
}
json.dump(dados, open(SAIDA, 'w', encoding='utf-8'), ensure_ascii=False, indent=1, default=list)
print(json.dumps({k: v for k, v in dados.items() if k not in ('esp', 'dias')}, ensure_ascii=False, indent=1, default=list))
for e in esp: print(e['esp'], e['total'], e['alc'], e['CONF'], e['RESP'], e['REC'], e['SEM'], e['NAO'], '| veio', e['veio'], 'fez', e['fez'], 'conf_fez', e['conf_fez'], 'sem_fez', e['sem_fez'])
for d in dias: print(d)
