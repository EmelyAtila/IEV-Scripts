"""Mais Saúde (tenda): distribui a base normalizada nas vagas de cada dia e gera a Envios.

Entrada: base_pacientes_normalizada_para_disparo.xlsx (aba "2. Base Completa Normalizada") + config JSON com dias,
vagas por dia de cada especialidade, especialidades seguradas, nomes dos procedimentos e o Local.

Regras (Mais Saúde 6ª ed., 20/11/2026):
- Ordem dentro da especialidade: pedido mais antigo primeiro (Data_Agendada); sem data, a ordem da planilha (ID).
- Enche os primeiros dias: completa o dia 1, depois o 2...; o que sobra de vaga fica no fim para os próximos lotes.
- Mesma pessoa = mesmo nome E (um telefone ou documento em comum); só o nome igual não junta (homônimo).
- USG: a mesma pessoa com vários exames vai no mesmo dia, numa linha só; cada exame ocupa 1 vaga.
  Tipos fora da lista do contrato entram como "abdômen total" (pedido dela).
- A mesma pessoa em várias especialidades: tenta deixar tudo no mesmo dia (vaga livre no dia ou troca de dia com
  quem só tem aquela especialidade, sem mudar as vagas de cada dia) e junta numa mensagem só.
- Telefone: celular primeiro (celular antigo de 8 dígitos ganha o 9); só fixo continua na Envios (linha amarela).
- Especialidades seguradas (TC, RM, Espirometria) não entram.

Uso (na pasta de trabalho, a que tem otools e planilhas):
  uv run --project otools python otools/tendas/mais-saude/gerar.py <base.xlsx> <config.json> <pasta-saida> [--local "texto"]
      [--sobras sim] [--lote2 sim] [--oci sim | --so-oci sim] [--correcoes divergencias.xlsx [--csv sim]]
      [--resumo arquivo.json]
Saída: <nome_arquivo>-Envios.xlsx (Telefone, Nome, Data, Procedimento, Local) + resumo em JSON no terminal.
--oci sim: OCI-<evento> <período>.xlsx com os disparos (1º lote e, com --lote2, o 2º): aba RESUMO + um COMUNICADO
por dia, pacientes em blocos por procedimento (layout do otools/disparos/oci, sem CONFIRMADOS: a tenda não tem horário).
--so-oci sim: só a OCI, sem regravar as Envios/Sobras já entregues.
--correcoes x.xlsx: planilha de exames divergentes (regulação x disparo) -> <nome_arquivo>-Correcao-Envios.xlsx só com
quem foi disparado errado (exame da regulação) e a OCI anotada "CORRIGIDO PELA REGULAÇÃO". --csv sim: também em .csv.
"""
import collections, datetime as dt, difflib, json, os, re, sys, unicodedata
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'disparos', 'oci'))
from oci import AZUL_CONF, BORDA, CENTRO, PALETA, aba_comunicado, fill  # noqa: E402

src, cfg_path, out_dir = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
opc = dict(zip(sys.argv[4::2], sys.argv[5::2]))
cfg = json.loads(cfg_path.read_text(encoding='utf-8-sig'))  # aceita json salvo com BOM (PowerShell/Bloco de Notas)
DIAS = cfg['dias']
N = len(DIAS)
LOCAL = opc.get('--local', cfg.get('local', ''))
ESCREVE = not opc.get('--so-oci')  # --so-oci: não regrava Envios/Sobras (já subidas no ChatFast)
SEMANA = ['segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado', 'domingo']
AMARELO = PatternFill('solid', fgColor='FFFFF2CC')
VERMELHO = PatternFill('solid', fgColor='FFF4CCCC')
ORDEM_ESP = list(cfg['vagas'])


def data_txt(d):
    return f'{d} ({SEMANA[dt.datetime.strptime(d, "%d/%m/%Y").weekday()]})'


def ordem_data(v, tolerante=True):
    """Data_Agendada -> data para ordenar (ano errado tipo 0226/1936 vira 2026); None se não tiver.
    Tolerante: lê datas digitadas errado ("06|08|2026", "14/10//26", "03/111/26", "09/112026", "2808/2028").
    Estrita (como na 1ª geração da 6ª edição): só dd/mm/aa(aa); o resto vai para o fim da fila."""
    s = str(v or '')
    if not tolerante:
        m = re.match(r'\s*(\d{1,2})/(\d{1,2})/(\d{2,4})', s)
        if not m: return None
        d, mth, a = m.groups()
    else:
        g = re.findall(r'\d+', s)
        if len(g) >= 3: d, mth, a = g[0], g[1], g[-1]
        elif len(g) == 2 and len(g[0]) == 4: d, mth, a = g[0][:2], g[0][2:], g[1]
        elif len(g) == 2 and len(g[1]) >= 6: d, mth, a = g[0], g[1][:2], g[1][2:]
        else: return None
        if len(mth) > 2: mth = mth[-2:] if 1 <= int(mth[-2:]) <= 12 else mth[:2]
        d = d[:2]
    d, mth, a = int(d), int(mth), int(a)
    if a < 100: a += 2000
    if a not in (2025, 2026): a = 2026
    try: return dt.date(a, mth, d)
    except ValueError: return None


def numeros(*campos):
    """Telefones com DDD (10/11 dígitos); celular antigo (8 dígitos começando com 6-9) ganha o 9."""
    out = []
    for campo in campos:
        for parte in re.split(r'[;,/|]', str(campo or '')):
            d = re.sub(r'\D', '', parte)
            if d.startswith('55') and len(d) in (12, 13): d = d[2:]
            if len(d) == 10 and d[2] in '6789': d = d[:2] + '9' + d[2:]
            ok = (len(d) == 11 and d[2] == '9') or (len(d) == 10 and d[2] in '2345')
            if ok and d[0] != '0' and d not in out: out.append(d)
    return out


def celular(n): return len(n) == 11 and n[2] == '9'
def fmt(n): return f'({n[:2]}) {n[2:-4]}-{n[-4:]}'
def nome_limpo(s): return re.sub(r'\s+', ' ', re.sub(r'\d', '', str(s or ''))).strip()


def doc_valido(v):
    """CPF de 11 dígitos ou CNS de 15 que não sejam zeros/truncados (a base tem CNS cortado tipo 702803000000000)."""
    d = re.sub(r'\D', '', str(v or ''))
    if len(d) == 11 and not d.startswith('00000'): return d
    if len(d) == 15 and not d.endswith('00000'): return d
    return None


# ---------- leitura ----------
wb = openpyxl.load_workbook(src, read_only=True)
ws = wb['2. Base Completa Normalizada']
it = ws.iter_rows(values_only=True)
c = {k: i for i, k in enumerate(next(it))}
recs, segurados, fora_cfg = [], collections.Counter(), collections.Counter()
for r in it:
    if not any(r): continue
    esp = r[c['Macro_Especialidade']]
    if esp in cfg['segurar']: segurados[esp] += 1; continue
    if esp not in cfg['vagas']: fora_cfg[esp] += 1; continue
    recs.append(dict(esp=esp, id=r[c['ID_Paciente']], nome=nome_limpo(r[c['Nome_Completo']]),
                     chave=nome_limpo(r[c['Nome_Normalizado']]).upper(),
                     data=ordem_data(r[c['Data_Agendada']], tolerante=not cfg.get('datas_estritas')),
                     data_tol=ordem_data(r[c['Data_Agendada']]),
                     tels=numeros(r[c['Telefone_Formatado']], r[c['Telefone_Secundario']]),
                     doc=doc_valido(r[c['Documento_Formatado']]), proc=r[c['Procedimento_Padronizado']],
                     doc_txt=str(r[c['Documento_Formatado']] or '').strip(), tipo_doc=r[c['Tipo_Documento']],
                     data_txt=str(r[c['Data_Agendada']] or '').strip()))

# ---------- quem é a mesma pessoa ----------
# Telefone ou documento em comum E nome igual/parecido (erro de digitação, sobrenome a mais); nome em branco ou
# número (a base tem um "1322476152") só junta pelo documento. Só o nome igual, sem nada em comum, é homônimo.
POUCO = {'DA', 'DE', 'DO', 'DAS', 'DOS', 'E'}


def sem_acento(s): return unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode().upper()


def palavras(s): return [w for w in re.findall(r'[A-Z]+', sem_acento(s)) if w not in POUCO]


def razao(a, b): return difflib.SequenceMatcher(None, a, b).ratio()


def mesma_palavra(t, u):
    if t == u: return True
    if len(t) == 1 or len(u) == 1: return t[0] == u[0]  # inicial abreviada: "DA C. DE GOIS"
    return min(len(t), len(u)) >= 4 and razao(t, u) >= 0.8


def parecido(a, b):
    """Nome igual com erro de digitação (razão >= 0,9 sem espaços) ou o mais curto contido no mais longo,
    palavra por palavra (cada palavra usada uma vez; aceita inicial e pequena troca de letras)."""
    pa, pb = palavras(a), palavras(b)
    if not pa or not pb: return False
    ca, cb = ''.join(pa), ''.join(pb)
    if ca == cb or razao(ca, cb) >= 0.9: return True
    curto, longo = sorted((pa, pb), key=len)
    if len(curto) < 2 or not (curto[0] == longo[0] or razao(curto[0], longo[0]) >= 0.85): return False
    livres = list(longo[1:])
    for t in curto[1:]:
        u = next((u for u in livres if mesma_palavra(t, u)), None)
        if u is None: return False
        livres.remove(u)
    return True


pai = list(range(len(recs)))
def raiz(i):
    while pai[i] != i: pai[i] = pai[pai[i]]; i = pai[i]
    return i
baldes = collections.defaultdict(list)
for i, x in enumerate(recs):
    for n in x['tels']: baldes['t' + n].append(i)
    if x['doc']: baldes['d' + x['doc']].append(i)
for chave, idx in baldes.items():
    for a in range(len(idx)):
        for b in range(a + 1, len(idx)):
            x, y = recs[idx[a]], recs[idx[b]]
            sem_nome = not palavras(x['nome']) or not palavras(y['nome'])
            if parecido(x['nome'], y['nome']) or (sem_nome and chave.startswith('d')):
                pai[raiz(idx[a])] = raiz(idx[b])
por_nome = collections.defaultdict(set)
for i, x in enumerate(recs): por_nome[x['chave']].add(raiz(i))
homonimos = sum(1 for k, v in por_nome.items() if k and len(v) > 1)
nome_pessoa = {}
for i, x in enumerate(recs):
    x['pessoa'] = raiz(i)
    atual = nome_pessoa.get(x['pessoa'], '')
    if (len(palavras(x['nome'])), len(x['nome'])) > (len(palavras(atual)), len(atual)): nome_pessoa[x['pessoa']] = x['nome']
nomes_da_pessoa = collections.defaultdict(set)
for x in recs:
    nomes_da_pessoa[x['pessoa']].add(x['nome'])
    x['nome'] = nome_pessoa[x['pessoa']]
nomes_juntados = sorted(sorted(v) for v in nomes_da_pessoa.values() if len(v) > 1)

# ---------- grupo = pessoa numa especialidade ----------
grupos = {}
for x in recs:
    g = grupos.setdefault((x['esp'], x['pessoa']), dict(esp=x['esp'], pessoa=x['pessoa'], nome=x['nome'], data=None,
                                                        id=x['id'], exames=[], originais=[], tels=[], linhas=0,
                                                        recs=[]))
    g['linhas'] += 1
    g['recs'].append(x)
    if x['data'] and (g['data'] is None or x['data'] < g['data']): g['data'] = x['data']
    g['id'] = min(g['id'], x['id'])
    for n in x['tels']:
        if n not in g['tels']: g['tels'].append(n)
    if x['esp'] == 'ULTRASSOM':
        g['originais'].append(x['proc'])
        ex = cfg['usg'].get(x['proc'], cfg['usg_fora_da_lista'])
        if ex not in g['exames']: g['exames'].append(ex)
for g in grupos.values():
    g['vagas'] = max(1, len(g['exames']))
    g['tels'].sort(key=lambda n: not celular(n))

# ---------- distribuição: enche os primeiros dias ----------
por_esp = collections.defaultdict(list)
for g in grupos.values(): por_esp[g['esp']].append(g)
resto = {esp: list(v) for esp, v in cfg['vagas'].items()}
sobra = collections.defaultdict(list)
for esp, gs in por_esp.items():
    gs.sort(key=lambda g: (g['data'] is None, g['data'] or dt.date.min, g['id']))
    for g in gs:
        g['dia'] = next((d for d in range(N) if resto[esp][d] >= g['vagas']), None)
        if g['dia'] is None: sobra[esp].append(g)
        else: resto[esp][g['dia']] -= g['vagas']


def mapa_pessoas():
    m = collections.defaultdict(list)
    for g in grupos.values():
        if g['dia'] is not None: m[g['pessoa']].append(g)
    return m


# ---------- alinhamento: a mesma pessoa no mesmo dia ----------
desalinhados_antes = sum(1 for gs in mapa_pessoas().values() if len({g['dia'] for g in gs}) > 1)
for _ in range(5):
    mudou = False
    pessoas = mapa_pessoas()
    for gs in pessoas.values():
        if len({g['dia'] for g in gs}) == 1: continue
        for alvo in sorted({g['dia'] for g in gs}):  # tenta o dia mais cedo; se não der, o seguinte
            plano = []
            for g in gs:
                if g['dia'] == alvo: continue
                esp = g['esp']
                if resto[esp][alvo] >= g['vagas'] + sum(p[0]['vagas'] for p in plano if p[0]['esp'] == esp and not p[1]):
                    plano.append((g, [])); continue
                # troca com quem só tem essa especialidade no dia alvo, somando exatamente as mesmas vagas
                usados = {id(o) for p in plano for o in p[1]}
                cands = sorted((o for o in por_esp[esp] if o['dia'] == alvo and len(pessoas[o['pessoa']]) == 1
                                and id(o) not in usados), key=lambda o: -o['vagas'])
                troca, soma = [], 0
                for o in cands:
                    if soma + o['vagas'] <= g['vagas']: troca.append(o); soma += o['vagas']
                    if soma == g['vagas']: break
                if soma != g['vagas']: plano = None; break
                plano.append((g, troca))
            if plano is None: continue
            for g, trocas in plano:
                if not trocas:
                    resto[g['esp']][alvo] -= g['vagas']; resto[g['esp']][g['dia']] += g['vagas']
                for o in trocas: o['dia'] = g['dia']
                g['dia'] = alvo
            mudou = True
            break
    if not mudou: break

pessoas = mapa_pessoas()
desalinhados = [gs for gs in pessoas.values() if len({g['dia'] for g in gs}) > 1]


# ---------- Envios: 1 linha por pessoa por dia ----------
def juntar(itens): return itens[0] if len(itens) == 1 else ', '.join(itens[:-1]) + ' e ' + itens[-1]


def proc_txt(g):
    base = cfg['procedimento'][g['esp']]
    return f"{base} ({juntar(g['exames'])})" if g['esp'] == 'ULTRASSOM' else base


def montar_envios(grupos_com_dia, campo_dia='dia'):
    """1 linha por pessoa por dia, com os procedimentos juntos e o celular como principal."""
    por = collections.defaultdict(list)
    for g in grupos_com_dia: por[(g['pessoa'], g[campo_dia])].append(g)
    out = []
    for (_, dia), gd in por.items():
        gd.sort(key=lambda g: ORDEM_ESP.index(g['esp']))
        tels = []
        for g in gd:
            for n in g['tels']:
                if n not in tels: tels.append(n)
        tels.sort(key=lambda n: not celular(n))
        out.append(dict(dia=dia, tel=tels[0] if tels else '', nome=gd[0]['nome'], proc=juntar([proc_txt(g) for g in gd]),
                        esps=[g['esp'] for g in gd], so_fixo=bool(tels) and not celular(tels[0]), tels=tels, gs=gd))
    return sorted(out, key=lambda e: (e['dia'], ORDEM_ESP.index(e['esps'][0]), e['nome']))


def gravar_envios(linhas, caminho):
    out_dir.mkdir(parents=True, exist_ok=True)
    wb_ = openpyxl.Workbook(); ws_ = wb_.active; ws_.title = 'Envios'
    ws_.append(['Telefone', 'Nome', 'Data', 'Procedimento', 'Local'])
    for cel in ws_[1]: cel.font, cel.fill = Font(bold=True), PatternFill('solid', fgColor='FFD9D9D9')
    for i, w in enumerate((18, 45, 26, 62, 50)): ws_.column_dimensions[get_column_letter(i + 1)].width = w
    ws_.freeze_panes = 'A2'
    for e in linhas:
        ws_.append([fmt(e['tel']) if e['tel'] else '', e['nome'], data_txt(DIAS[e['dia']]), e['proc'], LOCAL])
        if not e['tel'] or e['so_fixo']:
            for cel in ws_[ws_.max_row]: cel.fill = VERMELHO if not e['tel'] else AMARELO
    ws_.auto_filter.ref = ws_.dimensions
    wb_.save(caminho)


envios = montar_envios([g for gs in pessoas.values() for g in gs])
saida = out_dir / f"{cfg['nome_arquivo']}-Envios.xlsx"
if ESCREVE: gravar_envios(envios, saida)

# fila de quem ficou sem vaga: pedido mais antigo primeiro, já com as datas digitadas errado lidas certo
fila_sobra = {}
for esp in ORDEM_ESP:
    for g in sobra[esp]: g['data_tol'] = min((x['data_tol'] for x in g['recs'] if x['data_tol']), default=None)
    fila_sobra[esp] = sorted(sobra[esp], key=lambda g: (g['data_tol'] is None, g['data_tol'] or dt.date.min, g['id']))

# ---------- Lote 2 (só com --lote2 sim): TODAS as sobras, divididas pelos dias na proporção das vagas do dia ----------
# (ginecologia continua sem o dia 25; otorrino com menos nos dias 24/25). Quem já foi convocado para outra
# especialidade vai no mesmo dia da 1ª convocação; a mesma pessoa com 2 sobras fica num dia só.
lote2 = []
if opc.get('--lote2'):
    dia_pessoa = {}
    for gs in pessoas.values():
        for g in gs: dia_pessoa.setdefault(g['pessoa'], set()).add(g['dia'])
    for esp in ORDEM_ESP:
        fila = fila_sobra[esp]
        if not fila: continue
        cap = cfg['vagas'][esp]
        total = sum(g['vagas'] for g in fila)
        quota = [total * c / sum(cap) for c in cap]
        alvo = [int(q) for q in quota]
        for d in sorted(range(N), key=lambda d: -(quota[d] - alvo[d]))[:total - sum(alvo)]: alvo[d] += 1
        livre = list(alvo)
        pend = []
        for g in fila:
            ja = sorted(d for d in dia_pessoa.get(g['pessoa'], ()) if cap[d] > 0)
            if ja: g['dia2'] = ja[0]; livre[ja[0]] -= g['vagas']
            else: pend.append(g)
        for g in pend:
            d = next((d for d in range(N) if cap[d] > 0 and livre[d] >= g['vagas']), None)
            if d is None: d = max((d for d in range(N) if cap[d] > 0), key=lambda d: livre[d])
            g['dia2'] = d; livre[d] -= g['vagas']
            dia_pessoa.setdefault(g['pessoa'], set()).add(d)
        lote2 += fila
    if ESCREVE: gravar_envios(montar_envios(lote2, 'dia2'), out_dir / f"{cfg['nome_arquivo']}-Lote2-Envios.xlsx")

# ---------- correções da regulação (só com --correcoes planilha.xlsx) ----------
# Planilha "Exame divergente" (Nome | Dia dd/mm | Exame correto (regulação SES) | ... | Status no WhatsApp), 23/11:
# a USG da regulação substitui a que foi disparada (os tipos fora da lista tinham virado "abdômen total"; exames que a
# regulação não tem saem). Na OCI só muda a USG (anotada "CORRIGIDO PELA REGULAÇÃO").
# Envios de correção = TODAS as linhas da planilha, na ordem dela, Procedimento = texto da regulação SES tal como está
# ("USG ARTICULAÇÃO", "USG MAMÁRIA + USG ARTICULAÇÃO"), sem as consultas do dia (pedido dela, 23/11: "tem que estar
# igual à regulação SES", "todos"). Telefone = o do disparo; número sem WhatsApp ou que não é do paciente vai para o
# próximo telefone. Sem outro número: sem WhatsApp continua (com o mesmo número); "não é do paciente" fica fora (não
# mandar exame de paciente para número de outra pessoa) e a OCI marca "LIGAR".
corrigidos, corr_fora, corr_envios, corr_homonimos = [], [], [], []
if opc.get('--correcoes'):
    USG_NOMES = {**cfg['usg'], **cfg.get('usg_regulacao', {})}
    RUINS = ('Número sem WhatsApp', 'Número não é do paciente')
    todos = [g for gs in pessoas.values() for g in gs] + lote2
    for g in todos: g['dia_ef'] = g['dia'] if g['dia'] is not None else g['dia2']
    msg_de = {}  # id(grupo) -> mensagem em que foi disparado
    for e in envios + (montar_envios(lote2, 'dia2') if lote2 else []):
        for g in e['gs']: msg_de[id(g)] = e
    chave_nome = lambda s: ' '.join(palavras(s))
    pessoas_do_nome = collections.defaultdict(set)
    usg_por = collections.defaultdict(list)
    for g in todos:
        pessoas_do_nome[chave_nome(g['nome'])].add(g['pessoa'])
        if g['esp'] == 'ULTRASSOM': usg_por[(chave_nome(g['nome']), g['dia_ef'])].append(g)
    wbc = openpyxl.load_workbook(opc['--correcoes'], read_only=True)
    itc = wbc.worksheets[0].iter_rows(values_only=True)
    cc = {str(k).strip(): i for i, k in enumerate(next(itc)) if k}
    col = lambda nome: next(i for k, i in cc.items() if k.lower().startswith(nome))
    cN, cD, cE, cS = col('nome'), col('dia'), col('exame correto'), col('status')
    for r in itc:
        if not r[cN]: continue
        nome, dia, ses, status = str(r[cN]).strip(), str(r[cD]).strip(), str(r[cE] or ''), str(r[cS] or '')
        d = next((i for i, x in enumerate(DIAS) if x.startswith(dia[:5])), None)
        gs = usg_por.get((chave_nome(nome), d), [])
        if len(gs) != 1:
            corr_fora.append((nome, dia, 'não achei a USG desse dia' if not gs else 'mais de um paciente com esse nome no dia'))
            continue
        g = gs[0]
        exs = [p.strip() for p in ses.split('+') if p.strip()]
        sem_nome = [p for p in exs if p not in USG_NOMES]
        if sem_nome: raise SystemExit(f'Exame sem nome no config (usg_regulacao): {sem_nome} - {nome}')
        novos = list(dict.fromkeys(USG_NOMES[p] for p in exs))
        if len(pessoas_do_nome[chave_nome(nome)]) > 1: corr_homonimos.append((nome, dia))  # só para avisar no resumo
        if not g.get('corrigido'): g['corrigido'] = juntar(g['exames'])
        g['exames'], g['vagas'], g['status_wpp'], g['ses_txt'] = novos, len(novos), status, ' + '.join(exs)
        corrigidos.append(g)
        # Envios: uma linha por linha da planilha, exame igual ao da regulação
        msg = msg_de[id(g)]
        tels = list(msg['tels'])
        if status in RUINS:
            outros = [t for t in tels if t != msg['tel']]
            g['tel_correcao'] = outros[0] if outros else None
            if outros: tels = outros
            elif status == 'Número não é do paciente': tels = []
        corr_envios.append(dict(dia=d, tel=tels[0] if tels else '', nome=g['nome'], proc=g['ses_txt'], tels=tels,
                                so_fixo=bool(tels) and not celular(tels[0]), status=status))
    enviar = [e for e in corr_envios if e['tel']]
    saida_c = out_dir / f"{cfg['nome_arquivo']}-Correcao-Envios.xlsx"
    gravar_envios(enviar, saida_c)
    if opc.get('--csv'):  # mesma Envios em CSV (vírgula, UTF-8, igual ao otools/utilitarios/xlsx-to-csv)
        import csv
        wsc = openpyxl.load_workbook(saida_c).active
        with open(saida_c.with_suffix('.csv'), 'w', encoding='utf-8', newline='') as f:
            csv.writer(f).writerows([['' if v is None else v for v in r] for r in wsc.iter_rows(values_only=True)])
    print('Correção:', saida_c)

# ---------- OCI (só com --oci sim / --so-oci sim): planilha de visualização da equipe com os disparos ----------
# Uma aba COMUNICADO por dia, um bloco por procedimento (no lugar do horário), em ordem alfabética. Quem recebeu uma
# mensagem com dois procedimentos aparece nos dois blocos ("também: ..."). Telefone: o do disparo primeiro.
# RESUMO: vagas do PDF x convocados (1º/2º lote) e confirmados contados direto do COMUNICADO (mesma regra da cor
# verde: INFORMAÇÕES com "CONFI" ou CONF. PELO WPP começando com SIM).
if opc.get('--oci') or opc.get('--so-oci'):
    def curto(esp): return cfg['procedimento'][esp].replace('Consulta em ', '')

    lotes = [(1, envios)] + ([(2, montar_envios(lote2, 'dia2'))] if lote2 else [])
    linhas_dia = collections.defaultdict(lambda: collections.defaultdict(list))  # dia -> esp -> [(nome, tel, info, lote)]
    for lote, ens in lotes:
        for e in ens:
            for g in e['gs']:
                info = []
                if g.get('corrigido'):
                    info.append(f"{g['ses_txt']} - CORRIGIDO PELA REGULAÇÃO (antes: {g['corrigido']})")
                    if g.get('tel_correcao'): info.append(f"correção enviada p/ {fmt(g['tel_correcao'])}")
                    elif 'tel_correcao' in g: info.append(f"{g['status_wpp'].upper()} - LIGAR PARA AVISAR A CORREÇÃO")
                elif g['esp'] == 'ULTRASSOM': info.append(juntar(g['exames']))
                outros = [curto(o['esp']) for o in e['gs'] if o is not g]
                if outros: info.append('também ' + juntar(outros))
                if lote == 2: info.append('2º LOTE')
                if e['so_fixo']: info.append('SÓ TELEFONE FIXO')
                if not e['tel']: info.append('NÃO DISPARADO - SEM TELEFONE')
                linhas_dia[e['dia']][g['esp']].append((e['nome'], ', '.join(map(fmt, e['tels'])), '; '.join(info),
                                                       lote, g['vagas']))
    oci = openpyxl.Workbook()
    res = oci.active; res.title = 'RESUMO'
    faixas = {}  # (dia, esp) -> (aba, 1ª linha, última linha)
    for d in range(N):
        dd, mm, aaaa = DIAS[d].split('/')
        blocos = [('00:00H', sorted([(n, t) for n, t, *_ in linhas_dia[d][esp]], key=lambda p: p[0]))
                  for esp in ORDEM_ESP if linhas_dia[d][esp]]
        esps = [esp for esp in ORDEM_ESP if linhas_dia[d][esp]]
        aba = f'COMUNICADO {dd}{mm}'
        ws = aba_comunicado(oci, aba, f" COMUNICADOS {cfg['evento'].upper()} - {data_txt(DIAS[d]).upper()} ", blocos)
        ws.freeze_panes = 'A3'
        r = 3
        for i, esp in enumerate(esps):
            pacs = sorted(linhas_dia[d][esp], key=lambda p: p[0])
            exames = sum(p[4] for p in pacs)
            rot = f"{curto(esp).upper()} ({len(pacs)}{f' pacientes / {exames} exames' if esp == 'ULTRASSOM' else ''})"
            cor = fill(PALETA[i % len(PALETA)])
            for col in range(1, 9):
                ws.cell(r, col).fill, ws.cell(r, col).border = cor, BORDA
            a = ws.cell(r, 1, rot)
            a.number_format, a.font, a.alignment = 'General', Font(name='Arial', bold=True), Alignment(horizontal='left')
            for j, (_, _, info, _, _) in enumerate(pacs, r + 1):
                if info: ws.cell(j, 5, info)
            faixas[(d, esp)] = (aba, r + 1, r + len(pacs))
            r += 1 + len(pacs)

    # RESUMO
    cab = ['DIA', 'PROCEDIMENTO', 'VAGAS NO PDF', '1º LOTE', '2º LOTE', 'TOTAL CONVOCADOS', 'CONFIRMADOS',
           'FALTAM CONFIRMAR']
    for k, w in zip('ABCDEFGH', (26, 34, 14, 11, 11, 18, 15, 18)): res.column_dimensions[k].width = w
    res.merge_cells('A1:H1')
    res['A1'] = f"OCI {cfg['evento'].upper()} - DISPAROS"
    res['A1'].font, res['A1'].alignment = Font(name='Cambria', size=14, bold=True, color='FFFFFFFF'), CENTRO
    for i, h in enumerate(cab, 1):
        res.cell(1, i).fill = fill(AZUL_CONF)
        c_ = res.cell(2, i, h)
        c_.font = Font(name='Cambria', size=11, bold=True, color='FFFFFFFF')
        c_.fill, c_.alignment, c_.border = fill(AZUL_CONF), Alignment(horizontal='center', wrap_text=True), BORDA
    res.freeze_panes = 'A3'

    def linha_res(r_, valores, cor, negrito):
        for col, v in enumerate(valores, 1):
            c_ = res.cell(r_, col, v)
            c_.fill, c_.border = fill(cor), BORDA
            c_.font = Font(name='Arial', bold=negrito)
            c_.alignment = Alignment(horizontal='left' if col <= 2 else 'center')

    r = 3
    subtotais = []
    for d in range(N):
        ini = r
        for esp in ORDEM_ESP:
            pacs = linhas_dia[d][esp]
            if not pacs and not cfg['vagas'][esp][d]: continue
            l1, l2 = sum(1 for p in pacs if p[3] == 1), sum(1 for p in pacs if p[3] == 2)
            proc = curto(esp) + (f" ({sum(p[4] for p in pacs)} exames)" if esp == 'ULTRASSOM' else '')
            if (d, esp) in faixas:
                aba, a1, a2 = faixas[(d, esp)]
                E, H = f"'{aba}'!E{a1}:E{a2}", f"'{aba}'!H{a1}:H{a2}"
                conf = f'=SUMPRODUCT(--((ISNUMBER(SEARCH("CONFI",{E}))+(LEFT(TRIM({H}),3)="SIM"))>0))'
            else: conf = 0
            linha_res(r, [data_txt(DIAS[d]), proc, cfg['vagas'][esp][d], l1, l2, f'=D{r}+E{r}', conf, f'=F{r}-G{r}'],
                      'FFFFFFFF', False)
            r += 1
        linha_res(r, [f'TOTAL {DIAS[d][:5]}', 'pacientes por procedimento', f'=SUM(C{ini}:C{r - 1})',
                      f'=SUM(D{ini}:D{r - 1})', f'=SUM(E{ini}:E{r - 1})', f'=SUM(F{ini}:F{r - 1})',
                      f'=SUM(G{ini}:G{r - 1})', f'=SUM(H{ini}:H{r - 1})'], 'FFFCE4CC', True)
        subtotais.append(r)
        r += 2
    soma = lambda col: '=' + '+'.join(f'{col}{s}' for s in subtotais)
    linha_res(r, ['TOTAL GERAL', 'pacientes por procedimento'] + [soma(c_) for c_ in 'CDEFGH'], 'FFD9E6F5', True)
    nota = ("Ultrassonografia: VAGAS NO PDF em exames; convocados em pacientes (exames entre parênteses). Quem recebeu "
            "uma mensagem com 2 procedimentos conta nos dois. CONFIRMADOS = linhas verdes do COMUNICADO do dia "
            "(INFORMAÇÕES com \"CONFIRMADO\" ou CONF. PELO WPP = SIM).")
    res.merge_cells(start_row=r + 2, start_column=1, end_row=r + 2, end_column=8)
    res.cell(r + 2, 1, nota).font = Font(name='Arial', size=9)
    res.cell(r + 2, 1).alignment = Alignment(vertical='top', wrap_text=True)
    res.row_dimensions[r + 2].height = 42
    d1, d2 = DIAS[0].split('/'), DIAS[-1].split('/')
    nome_oci = f"OCI-{sem_acento(cfg['evento'].replace('ª', ''))} {d1[0]}_a_{d2[0]}_{d2[1]}_{d2[2]}.xlsx"
    out_dir.mkdir(parents=True, exist_ok=True)
    oci.save(out_dir / nome_oci)
    print('OCI:', out_dir / nome_oci)

# ---------- sobras (só com --sobras sim): quem ficou sem vaga, na ordem da fila, uma aba por especialidade ----------
if opc.get('--sobras') and ESCREVE:
    sob = openpyxl.Workbook(); sob.remove(sob.active)
    for esp in ORDEM_ESP:
        if not sobra[esp]: continue
        ws = sob.create_sheet(cfg['procedimento'][esp].replace('Consulta em ', '')[:31])
        usg_ = esp == 'ULTRASSOM'
        cab = (['Nº', 'Nome', 'Telefone', 'Outros telefones', 'Documento', 'Tipo doc.', 'Data do pedido', 'Procedimento']
               + (['Vagas (exames)', 'Exames na base'] if usg_ else []) + ['Já convocado no Mais Saúde', 'Observação'])
        ws.append(cab)
        for cel in ws[1]: cel.font, cel.fill = Font(bold=True), PatternFill('solid', fgColor='FFD9D9D9')
        larg = [6, 42, 17, 36, 18, 12, 14, 46] + ([10, 60] if usg_ else []) + [60, 22]
        for i, w in enumerate(larg): ws.column_dimensions[get_column_letter(i + 1)].width = w
        ws.freeze_panes = 'C2'
        for n, g in enumerate(fila_sobra[esp], 1):
            outros = [o for o in pessoas.get(g['pessoa'], []) if o is not g]
            ja = '; '.join(f"{proc_txt(o)} - {DIAS[o['dia']]}" for o in outros)
            docs = list(dict.fromkeys(x['doc_txt'] for x in g['recs'] if x['doc_txt']))
            tipos = list(dict.fromkeys(x['tipo_doc'] for x in g['recs'] if x['doc_txt']))
            datas = list(dict.fromkeys(x['data_txt'] for x in g['recs'] if x['data_txt']))
            obs = 'SÓ TELEFONE FIXO' if g['tels'] and not celular(g['tels'][0]) else ('SEM TELEFONE' if not g['tels'] else '')
            if g['data_tol'] and g['data'] != g['data_tol']:
                obs = '; '.join(filter(None, [obs, f"DATA DIGITADA ERRADA (lida como {g['data_tol']:%d/%m/%Y})"]))
            linha = [n, g['nome'], fmt(g['tels'][0]) if g['tels'] else '', ', '.join(map(fmt, g['tels'][1:])),
                     ', '.join(docs), ', '.join(tipos), ', '.join(datas), proc_txt(g)]
            if usg_: linha += [g['vagas'], ', '.join(g['originais'])]
            ws.append(linha + [ja, obs])
            if obs:
                for cel in ws[ws.max_row]: cel.fill = AMARELO
        ws.auto_filter.ref = ws.dimensions
    sob.save(out_dir / f"{cfg['nome_arquivo']}-Sobras.xlsx")

# ---------- resumo ----------
tel_rep = collections.Counter(e['tel'] for e in envios if e['tel'])
rel = dict(arquivo=str(saida), local=LOCAL, mensagens=len(envios),
           mensagens_por_dia={DIAS[d]: sum(1 for e in envios if e['dia'] == d) for d in range(N)},
           mensagens_com_mais_de_um_procedimento=sum(1 for e in envios if len(e['esps']) > 1),
           pessoas=len(pessoas), pessoas_em_mais_de_um_dia_antes=desalinhados_antes,
           pessoas_em_mais_de_um_dia=len(desalinhados), homonimos_separados=homonimos,
           em_mais_de_um_dia=[(gs[0]['nome'], [(g['esp'], DIAS[g['dia']]) for g in gs]) for gs in desalinhados],
           nomes_juntados=nomes_juntados,
           so_fixo=[(e['nome'], fmt(e['tel']), DIAS[e['dia']]) for e in envios if e['so_fixo']],
           sem_tel=[(e['nome'], e['proc'], DIAS[e['dia']]) for e in envios if not e['tel']],
           tel_compartilhado={fmt(t): [e['nome'] for e in envios if e['tel'] == t] for t, n in tel_rep.items() if n > 1},
           segurados=dict(segurados), fora_da_config=dict(fora_cfg), esp={})
for esp in ORDEM_ESP:
    gs = por_esp.get(esp, [])
    rel['esp'][esp] = dict(linhas_base=sum(g['linhas'] for g in gs), pacientes=len(gs), vagas_dia=cfg['vagas'][esp],
                           vagas_usadas=[sum(g['vagas'] for g in gs if g['dia'] == d) for d in range(N)],
                           pacientes_dia=[sum(1 for g in gs if g['dia'] == d) for d in range(N)],
                           sobra_pacientes=len(sobra[esp]), sobra_vagas=sum(g['vagas'] for g in sobra[esp]))
if lote2:
    env2 = montar_envios(lote2, 'dia2')
    rel['lote2'] = dict(mensagens=len(env2), mensagens_por_dia={DIAS[d]: sum(1 for e in env2 if e['dia'] == d) for d in range(N)},
                        mesmo_dia_da_1a_convocacao=sum(1 for g in lote2 if g['dia2'] in {o['dia'] for o in pessoas.get(g['pessoa'], [])}),
                        so_fixo=sum(1 for e in env2 if e['so_fixo']), sem_tel=sum(1 for e in env2 if not e['tel']), esp={})
    for esp in ORDEM_ESP:
        gs = [g for g in lote2 if g['esp'] == esp]
        if gs: rel['lote2']['esp'][esp] = dict(pacientes_dia=[sum(1 for g in gs if g['dia2'] == d) for d in range(N)],
                                               vagas_dia=[sum(g['vagas'] for g in gs if g['dia2'] == d) for d in range(N)])
if opc.get('--correcoes'):
    rel['correcoes'] = dict(
        linhas_corrigidas=len(corrigidos), mensagens=len(corr_envios),
        mensagens_na_envios=sum(1 for e in corr_envios if e['tel']),
        mensagens_por_dia={DIAS[d]: sum(1 for e in corr_envios if e['tel'] and e['dia'] == d) for d in range(N)},
        trocou_numero=[(g['nome'], DIAS[g['dia_ef']][:5], g['status_wpp'], fmt(g['tel_correcao']))
                       for g in corrigidos if g.get('tel_correcao')],
        fora_da_envios=[(e['nome'], DIAS[e['dia']][:5], e['status'], e['proc']) for e in corr_envios if not e['tel']],
        sem_whatsapp_mesmo_numero=[(g['nome'], DIAS[g['dia_ef']][:5]) for g in corrigidos
                                   if 'tel_correcao' in g and not g['tel_correcao'] and g['status_wpp'] == 'Número sem WhatsApp'],
        homonimos=corr_homonimos, fora=corr_fora,
        exames_antes_depois=collections.Counter(f"{g['corrigido']} -> {juntar(g['exames'])}" for g in corrigidos),
        # comparado com o pedido da base (já com o nome certo do tipo): o que a regulação tirou ou pôs
        regulacao_tirou=[(g['nome'], DIAS[g['dia_ef']][:5], sorted(set(USG_NOMES.get(o, o) for o in g['originais'])
                                                                     - set(g['exames']))) for g in corrigidos
                         if set(USG_NOMES.get(o, o) for o in g['originais']) - set(g['exames'])],
        regulacao_pos=[(g['nome'], DIAS[g['dia_ef']][:5], sorted(set(g['exames'])
                                                                 - set(USG_NOMES.get(o, o) for o in g['originais'])))
                       for g in corrigidos if set(g['exames']) - set(USG_NOMES.get(o, o) for o in g['originais'])])
usg = [g for g in por_esp.get('ULTRASSOM', []) if g['dia'] is not None]
rel['usg_exames_disparados'] = collections.Counter(e for g in usg for e in g['exames'])
rel['usg_fora_da_lista_disparados'] = collections.Counter(p for g in usg for p in g['originais'] if p not in cfg['usg'])
rel['usg_linhas_que_viraram_repetidas'] = sum(len(g['originais']) - len(g['exames']) for g in usg)
texto = json.dumps(rel, ensure_ascii=False, indent=1, default=str)
if '--resumo' in opc: Path(opc['--resumo']).write_text(texto, encoding='utf-8')  # ex.: no scratchpad, nunca na pasta dela
else: print(texto)
