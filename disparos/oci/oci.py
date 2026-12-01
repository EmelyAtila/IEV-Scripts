"""OCI: gera a planilha de visualização (COMUNICADO + CONFIRMADOS) por polo/especialidade
a partir das planilhas *-Envios.xlsx. Layout copiado de "planilhas/modelos/OCI-ORTOPEDIA SOBRADINHO 08_10_2026".

Uso (na pasta de trabalho, a que tem otools e planilhas):
  uv run --project otools python otools/disparos/oci/oci.py planilhas/disparos/08-10 --geral-unica
      # usa nao_consultados_*.xlsx; Envios geral única + uma OCI por polo/especialidade (sem --geral-unica: MANHÃ e TARDE)
  uv run --project otools python otools/disparos/oci/oci.py arquivo-Envios.xlsx --out-dir saida
  uv run --project otools python otools/disparos/oci/oci.py --modelo --out-dir planilhas/modelos   # modelo vazio
"""
import argparse, datetime, glob, json, os, re, sys, unicodedata

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))

AZUL_TIT = "FF1D5084"   # COMUNICADO: título/cabeçalho
AZUL_CONF = "FF1F4E78"  # CONFIRMADOS: título/cabeçalho
AZUL_PAC = "FFCFE2F3"   # linha de paciente no COMUNICADO
VERDE = "FF00FF00"      # confirmado
AMARELO = "FFFFFF00"    # remarcado
# cor por horário (mesma ordem da planilha original), repete se houver mais horários
PALETA = ["FFD6E4F5", "FFDDF0D3", "FFFCE4CC", "FFE4DBF2", "FFFFF3BF", "FFCFEDE8", "FFF8D9E2", "FFE2E8CB",
          "FFF3D6C4", "FFD3EBD9", "FFFAE3B4", "FFD0E4F7", "FFF1D3E6", "FFDFEAC4", "FFD7DFE8"]

COM_HDR = ["NOME", "TELEFONE", "ATENDIDO", "MEIO DE COMUNICAÇÃO", "INFORMAÇÕES", "QT. LIGAÇÃO ", "MSG WPP", "CONF. PELO WPP"]
COM_W = {"A": 44.25, "B": 76.25, "C": 11.25, "D": 22.75, "E": 44.75, "F": 12.63, "G": 12.63, "H": 19.63}
CONF_HDR = ["HORÁRIO", "PACIENTE", "TELEFONE", "ORIGEM DA CONFIRMAÇÃO", "OBSERVAÇÃO"]
CTRL_HDR = ["HORÁRIO", "VAGAS", "PREENCHIDAS", "FALTAM", "SITUAÇÃO"]
CONF_W = {"A": 12.63, "B": 41.89, "C": 41.78, "D": 33.78, "E": 36.22, "F": 6.89, "H": 14.0, "I": 10.0,
          "J": 14.33, "K": 14.66, "L": 18.0}
MANHA_COR = "FFFCE4CC"
GERAL_COR = "FFD9E6F5"
NOTA = ("PREENCHIDAS = vagas com o nome do paciente. COMPLETO = todas as vagas do horário com paciente. "
        "Telefone, origem e observação não entram na contagem.")

THIN = Side(style="thin")
BORDA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTRO = Alignment(horizontal="center", vertical="center")


def fill(rgb):
    return PatternFill("solid", fgColor=rgb)


def norm_hora(h):
    """'07:30H' / '07:30' / time -> '07:30H'"""
    if isinstance(h, (datetime.time, datetime.datetime)):
        return f"{h.hour:02d}:{h.minute:02d}H"
    m = re.match(r"\s*(\d{1,2})[:h](\d{2})", str(h or ""), re.I)
    return f"{int(m.group(1)):02d}:{m.group(2)}H" if m else None


def hora_time(h):
    hh, mm = h[:5].split(":")
    return datetime.time(int(hh), int(mm))


def telefones(tel, notas):
    out = [str(tel).strip()] if tel else []
    if notas:
        resto = re.sub(r"^\s*outros\s+telefones\s*:\s*", "", str(notas), flags=re.I)
        out += [t.strip() for t in resto.split(",") if t.strip()]
    return ", ".join(out)


def ler_envios(path, cfg=None):
    """-> {(data_iso, polo, esp): [(hora, nome, telefones)]}"""
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
    rows = ws.iter_rows(values_only=True)
    hdr = [str(c or "").strip() for c in next(rows)]
    ix = {h: i for i, h in enumerate(hdr)}
    for col in ("Nome", "Telefone", "Etiquetas", "[horario]"):
        if col not in ix:
            sys.exit(f"{path}: coluna '{col}' não encontrada")
    grupos = {}
    for r in rows:
        nome = r[ix["Nome"]]
        if not nome:
            continue
        etq = [p.strip() for p in str(r[ix["Etiquetas"]] or "").split(",")]
        if len(etq) < 4:
            sys.exit(f"{path}: etiqueta inválida para {nome}: {etq}")
        data_iso, polo = etq[0], etq[3]
        esp = especialidade(etq[2], f"{etq[2]} {r[ix['[especialidade]']] if '[especialidade]' in ix else ''}")
        hora = norm_hora(r[ix["[horario]"]])
        tel = telefones(r[ix["Telefone"]], r[ix["Notas Internas"]] if "Notas Internas" in ix else None)
        grupos.setdefault((data_iso, polo, esp), []).append((hora, str(nome).strip(), tel))
    if cfg:
        grupos = {k: padronizar_horarios(cfg, k[2], v) for k, v in grupos.items()}
    return grupos


def padronizar_horarios(cfg, esp, pacs):
    """Especialidade com horários fixos em config (horarios_por_especialidade, ex.: Cardiologia): mantém a ordem
    da agenda e redistribui os pacientes nesses horários, os primeiros com um a mais quando não divide exato."""
    horas = cfg.get("horarios_por_especialidade", {}).get(esp)
    if not horas or not pacs:
        return pacs
    pacs = sorted(pacs, key=lambda p: hora_time(p[0]))
    q, resto = divmod(len(pacs), len(horas))
    slots = [h for i, h in enumerate(horas) for _ in range(q + (i < resto))]
    return [(h, nome, tel) for h, (_, nome, tel) in zip(slots, pacs)]


def ler_nao_consultados(path, cfg=None):
    """nao_consultados_*.xlsx (horários reais da agenda) -> {(data_iso, polo, esp): [(hora, nome, telefones)]}"""
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
    rows = ws.iter_rows(values_only=True)
    hdr = [str(c or "").strip() for c in next(rows)]
    ix = {h: i for i, h in enumerate(hdr)}
    for col in ("Paciente", "Telefone", "Data", "Horário", "Unidade", "Especialidade"):
        if col not in ix:
            sys.exit(f"{path}: coluna '{col}' não encontrada")
    grupos = {}
    for r in rows:
        nome = r[ix["Paciente"]]
        if not nome:
            continue
        data = r[ix["Data"]]
        data_iso = (data.date().isoformat() if isinstance(data, datetime.datetime)
                    else datetime.datetime.strptime(str(data).strip(), "%d/%m/%Y").date().isoformat())
        esp_full = str(r[ix["Especialidade"]] or "")
        esp = especialidade(esp_full.split(" - ")[0].strip(), esp_full)
        polo = str(r[ix["Unidade"]] or "").strip()
        tels = list(dict.fromkeys(t.strip() for t in str(r[ix["Telefone"]] or "").split(",") if t.strip()))
        grupos.setdefault((data_iso, polo, esp), []).append(
            (norm_hora(r[ix["Horário"]]), str(nome).strip(), ", ".join(tels)))
    if cfg:
        grupos = {k: padronizar_horarios(cfg, k[2], v) for k, v in grupos.items()}
    return grupos


def turnos(cfg, pacientes):
    """separa em MANHÃ (antes do corte) e TARDE (a partir do corte); omite turno vazio"""
    corte = hora_time(norm_hora(cfg.get("corte_tarde", "13:00")))
    m = [p for p in pacientes if hora_time(p[0]) < corte]
    t = [p for p in pacientes if hora_time(p[0]) >= corte]
    return [(rot, ps) for rot, ps in (("MANHÃ", m), ("TARDE", t)) if ps]


def chave(s):
    """comparação sem acento/maiúscula: 'Risco Cirúrgico' == 'risco cirurgico'"""
    return unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower().strip()


def especialidade(base, detalhe):
    """Risco cirúrgico (ex.: 'Cardiologia - Risco Cirúrgico') vira especialidade própria: OCI e vagas separadas"""
    return "Risco Cirúrgico" if "risco" in chave(detalhe) else base


def vagas_de(cfg, polo, esp, horarios):
    """vagas por horário. Regra de vagas_por_turno (chave '<Polo>_<Esp>' ou '<Esp>', senão vagas_por_turno_padrao):
    o total do turno é dividido igual entre os horários do turno, os primeiros com 1 a mais; sem regra nenhuma,
    vagas_padrao por horário."""
    horas = sorted(set(horarios), key=hora_time)
    regras = {chave(k): v for k, v in cfg.get("vagas_por_turno", {}).items()}
    regra = regras.get(chave(f"{polo}_{esp}")) or regras.get(chave(esp)) or cfg.get("vagas_por_turno_padrao")
    if not regra:
        over = cfg.get("vagas", {}).get(f"{polo}_{esp}", {})
        return [(h, over.get(h, cfg["vagas_padrao"])) for h in horas]
    corte = hora_time(norm_hora(cfg.get("corte_tarde", "13:00")))
    out = []
    for turno, hs in (("MANHA", [h for h in horas if hora_time(h) < corte]),
                      ("TARDE", [h for h in horas if hora_time(h) >= corte])):
        if hs:
            q, resto = divmod(regra[turno], len(hs))
            out += [(h, q + (i < resto)) for i, h in enumerate(hs)]
    return out


def aba_comunicado(wb, titulo_aba, titulo, blocos):
    """blocos: [(hora, [(nome, tel)])]; tel=None gera linha vazia (modelo)."""
    ws = wb.create_sheet(titulo_aba)
    for k, w in COM_W.items():
        ws.column_dimensions[k].width = w
    ws.merge_cells("A1:E1")
    ws["A1"] = titulo
    ws["A1"].font = Font(name="Calibri", size=27, bold=True, color="FFFFFFFF")
    ws["A1"].alignment = CENTRO
    ws.row_dimensions[1].height = 36
    for c in range(1, 9):
        ws.cell(1, c).fill = fill(AZUL_TIT)
        ws.cell(1, c).border = BORDA
        h = ws.cell(2, c, COM_HDR[c - 1])
        h.font = Font(name="Cambria" if c <= 6 else "Arial", size=11, bold=True, color="FFFFFFFF")
        h.fill = fill(AZUL_CONF if c == 7 else AZUL_TIT)
        h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=(c == 5))
        h.border = BORDA
    # MEIO DE COMUNICAÇÃO: lista suspensa WHATSAPP/LIGAÇÃO em toda linha de paciente (pedido de 2026-11-05)
    meio = DataValidation(type="list", formula1='"WHATSAPP,LIGAÇÃO"', allow_blank=True)
    ws.add_data_validation(meio)
    r = 3
    for hora, pacs in blocos:
        c = ws.cell(r, 1, hora_time(hora))
        c.font = Font(name="Arial", bold=True)
        c.alignment = Alignment(horizontal="center")
        c.number_format = "hh:mm"
        r += 1
        if pacs:
            meio.add(f"D{r}:D{r + len(pacs) - 1}")
        for nome, tel in pacs:
            ws.cell(r, 1, nome)
            ws.cell(r, 2, tel)
            if nome:
                ws.cell(r, 7, "SIM")
            for col in range(1, 9):
                cell = ws.cell(r, col)
                cell.fill = fill(AZUL_PAC)
                if col <= 2:
                    cell.font = Font(name="Calibri", size=12)
                    cell.alignment = Alignment(vertical="bottom")
                else:
                    cell.font = Font(name="Arial")
                    cell.alignment = Alignment(horizontal="center")
            r += 1
    last = max(r - 1, 3)
    # pinta a linha: verde quando confirmado, amarelo quando remarcado
    rng = f"A3:H{last}"
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=['ISNUMBER(SEARCH("REMARC",$E3))'], fill=fill(AMARELO), stopIfTrue=True))
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=['OR(ISNUMBER(SEARCH("CONFI",$E3)),LEFT(TRIM($H3),3)="SIM")'], fill=fill(VERDE)))
    return ws


def aba_confirmados(wb, titulo_aba, titulo, vagas, corte=datetime.time(13)):
    ws = wb.create_sheet(titulo_aba)
    for k, w in CONF_W.items():
        ws.column_dimensions[k].width = w
    branco = Font(name="Cambria", size=14, bold=True, color="FFFFFFFF")
    ws.merge_cells("A1:E1")
    ws["A1"] = titulo
    for c in range(1, 6):
        ws.cell(1, c).fill = fill(AZUL_CONF)
        ws.cell(1, c).border = BORDA
    ws["A1"].font = branco
    ws["A1"].alignment = CENTRO
    for i, h in enumerate(CONF_HDR, 1):
        c = ws.cell(2, i, h)
        c.font = Font(name="Cambria", size=12, bold=True, color="FFFFFFFF")
        c.fill, c.alignment, c.border = fill(AZUL_CONF), CENTRO, BORDA

    # lista de confirmados: uma linha por vaga, horário já preenchido
    r = 3
    for i, (hora, n) in enumerate(vagas):
        cor = fill(PALETA[i % len(PALETA)])
        for _ in range(n):
            for col in range(1, 6):
                cell = ws.cell(r, col)
                cell.fill, cell.border = cor, BORDA
                cell.font = Font(name="Arial", bold=(col == 1))
            a = ws.cell(r, 1, hora)
            a.number_format, a.alignment = "@", Alignment(horizontal="center")
            r += 1
    fim = max(r - 1, 3)
    dv = DataValidation(type="list", formula1='"WHATSAPP,LIGAÇÃO"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"D3:D{fim}")
    controle_vagas(ws, [h for h, _ in vagas], corte)
    return ws


def controle_vagas(ws, horas, corte):
    """tabela de controle em H:L: título na linha 2, cabeçalho na 3, horários a partir da 4"""
    ws.merge_cells("H2:L2")
    ws["H2"] = "CONTROLE DE VAGAS POR HORÁRIO"
    for i, h in enumerate(CTRL_HDR, 8):
        ws.cell(2, i).fill, ws.cell(2, i).border = fill(AZUL_CONF), BORDA
        c = ws.cell(3, i, h)
        c.font = Font(name="Cambria", size=11, bold=True, color="FFFFFFFF")
        c.fill, c.border = fill(AZUL_CONF), BORDA
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws["H2"].font = Font(name="Cambria", size=13, bold=True, color="FFFFFFFF")
    ws["H2"].alignment = Alignment(horizontal="center")

    # vagas e preenchidas contadas direto da lista (vale para linhas acrescentadas depois)
    # preenchida = tem paciente (exigir telefone e origem fazia a contagem não subir — pedido de 2026-11-04)
    A, B = (f"${c}$3:${c}$1000" for c in "AB")

    def linha(r, valores, cor, negrito):
        for col, v in enumerate(valores, 8):
            cell = ws.cell(r, col, v)
            cell.fill, cell.border = fill(cor), BORDA
            cell.font = Font(name="Arial", bold=negrito)
            cell.alignment = Alignment(horizontal="center")

    r = 4
    subtotais = []
    for rot, hs in (("MANHÃ", [h for h in horas if hora_time(h) < corte]),
                    ("TARDE", [h for h in horas if hora_time(h) >= corte])):
        if not hs:
            continue
        ini = r
        for hora in hs:
            linha(r, [hora, f"=COUNTIF({A},H{r})", f'=COUNTIFS({A},H{r},{B},"<>")',
                      f"=I{r}-J{r}", f'=IF(J{r}>=I{r},"COMPLETO","EM ANDAMENTO")'], "FFFFFFFF", False)
            r += 1
        linha(r, [rot, f"=SUM(I{ini}:I{r - 1})", f"=SUM(J{ini}:J{r - 1})",
                  f"=I{r}-J{r}", f'=IF(J{r}>=I{r},"COMPLETO","EM ANDAMENTO")'], MANHA_COR, True)
        subtotais.append(r)
        r += 1
    if len(subtotais) > 1:
        m, t = subtotais
        linha(r, ["TOTAL GERAL", f"=I{m}+I{t}", f"=J{m}+J{t}",
                  f"=I{r}-J{r}", f'=IF(J{r}>=I{r},"COMPLETO","EM ANDAMENTO")'], GERAL_COR, True)
        r += 1
    r += 1
    ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=12)
    ws.cell(r, 8, NOTA).font = Font(name="Arial", size=9)
    ws.cell(r, 8).alignment = Alignment(vertical="top", wrap_text=True)
    ws.row_dimensions[r].height = 30


def gerar(cfg, data_iso, polo, esp, pacientes, out_dir, modelo=False, turno=None):
    d = datetime.date.fromisoformat(data_iso) if not modelo else None
    dmy = f"{d:%d-%m-%Y}" if d else "dd-mm-aaaa"
    sufixo = f"{d:%d%m}" if d else "ddmm"
    if modelo:
        horas = cfg["horarios_padrao"]
        blocos = [(h, [(None, None)] * cfg["vagas_padrao"]) for h in horas]
    else:
        por_hora = {}
        for hora, nome, tel in pacientes:
            por_hora.setdefault(hora, []).append((nome, tel))
        horas = sorted(por_hora, key=hora_time)
        blocos = [(h, por_hora[h]) for h in horas]
    tit_turno = f" - {turno}" if turno else ""
    # CONFIRMADOS sempre com a grade padrão completa 07:30→16:00, mesmo sem paciente no horário — inclusive
    # Cardiologia/Risco Cirúrgico, cujos pacientes vão só até 15:30 (pedido de 16/11/2026)
    grade = set(cfg["horarios_padrao"]) | set(cfg.get("horarios_por_especialidade", {}).get(esp) or [])
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    aba_comunicado(wb, f"COMUNICADO {sufixo}", f" COMUNICADOS {esp.upper()} {polo.upper()} {dmy}{tit_turno} ", blocos)
    aba_confirmados(wb, f"CONFIRMADOS {sufixo}", f"PACIENTES CONFIRMADOS - {dmy[:5]}{tit_turno}",
                    vagas_de(cfg, polo, esp, set(grade) | set(horas)),
                    hora_time(norm_hora(cfg.get("corte_tarde", "13:00"))))
    arq_turno = f" {turno.replace('Ã', 'A')}" if turno else ""
    nome = (f"(modelo)OCI-ESPECIALIDADE POLO dd_mm_aaaa.xlsx" if modelo
            else f"OCI-{esp.upper()} {polo.upper()} {d:%d_%m_%Y}{arq_turno}.xlsx")
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, nome)
    wb.save(path)
    return path


def eh_fixo(tel):
    d = re.sub(r"\D", "", str(tel or ""))
    return len(d) == 10 and d[2] in "2345"


def eh_celular(tel):
    d = re.sub(r"\D", "", str(tel or ""))
    return len(d) == 11 and d[2] == "9"


def trocar_fixo(tel, notas):
    """Telefone fixo com celular nos 'Outros telefones' -> celular vira o principal (mais chance de ter WhatsApp)
    e o fixo vai para as notas. Retorna (tel, notas, trocou)."""
    if not eh_fixo(tel) or not notas:
        return tel, notas, False
    outros = [t.strip() for t in re.sub(r"(?i)^\s*outros\s+telefones\s*:\s*", "", str(notas)).split(",") if t.strip()]
    cel = next((t for t in outros if eh_celular(t)), None)
    if not cel:
        return tel, notas, False
    resto = [str(tel).strip()] + [t for t in outros if t != cel]
    return cel, "Outros telefones: " + ", ".join(resto), True


ENV_HDR = ["Nome", "Telefone", "Notas Internas", "Etiquetas", "[paciente]", "[data]", "[horario]", "[especialidade]",
           "[local]", "[linkmaps]"]


def envios_de_nc(cfg, path):
    """Monta as linhas de Envios direto da nao_consultados (quando não há a *-Envios.xlsx)."""
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
    rows = ws.iter_rows(values_only=True)
    ix = {str(h or "").strip(): i for i, h in enumerate(next(rows))}
    corte = hora_time(norm_hora(cfg.get("corte_tarde", "13:00")))
    horas = {}
    for pacs in ler_nao_consultados(path, cfg).values():
        for hora, nome, _ in pacs:
            horas.setdefault(nome, []).append(hora)
    saida = {"MANHA": [], "TARDE": []}
    data = None
    for r in rows:
        nome = str(r[ix["Paciente"]] or "").strip()
        if not nome:
            continue
        d = r[ix["Data"]]
        d = d.date() if isinstance(d, datetime.datetime) else datetime.datetime.strptime(str(d).strip(), "%d/%m/%Y").date()
        data = data or f"{d:%d-%m-%Y}"
        hora = horas[nome].pop(0)
        polo = str(r[ix["Unidade"]] or "").strip()
        esp_full = str(r[ix["Especialidade"]] or "").strip()
        base, _, sub = esp_full.partition(" - ")
        esp = f"{base} {sub.strip() or 'Traumatologia'}" if base == "Ortopedia" else (f"{base} {sub.strip()}".strip())
        tels = list(dict.fromkeys(t.strip() for t in str(r[ix["Telefone"]] or "").split(",") if t.strip()))
        main = next((t for t in tels if eh_celular(t)), tels[0] if tels else None)
        outros = [t for t in tels if t != main]
        notas = ("Outros telefones: " + ", ".join(outros)) if outros else ""
        if polo not in cfg.get("polos", {}):
            sys.exit(f"{path}: polo sem endereço no config.json: {polo}")
        loc = cfg["polos"][polo]
        etq = f"{d.isoformat()}, Automação, {base}, {polo}, Agenda{hora[:2]}h{hora[3:5]}"
        linha = [nome, main, notas, etq, nome, f"{d:%d/%m/%Y}", hora, esp, loc["endereco"], loc["link"]]
        saida["MANHA" if hora_time(hora) < corte else "TARDE"].append(linha)
    for t in saida:
        saida[t].sort(key=lambda r: hora_time(r[6]))
    return data, ENV_HDR, saida


def envios_por_turno(cfg, path):
    """Linhas da *-Envios.xlsx separadas em MANHA/TARDE e ordenadas por horário -> (data, hdr, {turno: linhas}) ou None.
    path = nao_consultados_*.xlsx: usa a Envios correspondente com o horário/etiqueta da nao_consultados.
    path = *-Envios.xlsx: mantém o horário da própria Envios."""
    horas = None
    if os.path.basename(path).lower().startswith("nao_consultados"):
        m = re.match(r"nao_consultados_(\d{2}-\d{2}-\d{4})_(.+)\.xlsx$", os.path.basename(path), re.I)
        env_path = m and os.path.join(os.path.dirname(path), f"{m.group(1)}-{m.group(2)}-Envios.xlsx")
        if not env_path or not os.path.exists(env_path):
            return envios_de_nc(cfg, path)
        horas = {}
        for pacs in ler_nao_consultados(path, cfg).values():
            for hora, nome, _ in pacs:
                horas.setdefault(nome, []).append(hora)
    else:
        env_path = path
        if cfg.get("horarios_por_especialidade"):
            # Envios da agenda (ex.: Cardiologia): horários passam para o padrão da especialidade
            horas = {}
            for pacs in ler_envios(path, cfg).values():
                for hora, nome, _ in pacs:
                    horas.setdefault(nome, []).append(hora)
    rows = list(openpyxl.load_workbook(env_path, read_only=True, data_only=True).active.iter_rows(values_only=True))
    hdr = list(rows[0])
    ix = {str(h or "").strip(): i for i, h in enumerate(hdr)}
    corte = hora_time(norm_hora(cfg.get("corte_tarde", "13:00")))
    saida = {"MANHA": [], "TARDE": []}
    data = None
    for r in rows[1:]:
        r = list(r)
        nome = str(r[ix["Nome"]] or "").strip()
        if not nome:
            continue
        etq = str(r[ix["Etiquetas"]] or "")
        data = data or datetime.date.fromisoformat(etq.split(",")[0].strip()).strftime("%d-%m-%Y")
        if horas is not None:
            if not horas.get(nome):
                sys.exit(f"{env_path}: {nome} não está em {os.path.basename(path)}")
            hora = horas[nome].pop(0)
            r[ix["[horario]"]] = hora
        else:
            hora = norm_hora(r[ix["[horario]"]])
        if "Notas Internas" in ix:
            r[ix["Telefone"]], r[ix["Notas Internas"]], _ = trocar_fixo(r[ix["Telefone"]], r[ix["Notas Internas"]])
        r[ix["Etiquetas"]] = re.sub(r"Agenda\d{2}h\d{2}", f"Agenda{hora[:2]}h{hora[3:5]}", etq)
        saida["MANHA" if hora_time(hora) < corte else "TARDE"].append(r)
    for t in saida:
        saida[t].sort(key=lambda r: hora_time(norm_hora(r[ix["[horario]"]])))
    return data, hdr, saida


def salvar_envios_gerais(gerais, unica=False):
    """gerais: {(out_dir, data): {"hdr": [...], "MANHA": [...], "TARDE": [...]}} -> dd-mm-aaaa-Geral-<TURNO>-Envios.xlsx
    unica: uma só dd-mm-aaaa-Geral-Envios.xlsx com manhã e tarde, todos os polos ordenados por horário"""
    for (out_dir, data), g in gerais.items():
        if unica:
            h = g["hdr"].index("[horario]")
            g = {"hdr": g["hdr"], "": sorted(g["MANHA"] + g["TARDE"], key=lambda r: hora_time(norm_hora(r[h])))}
        for turno in ([""] if unica else ["MANHA", "TARDE"]):
            if not g[turno]:
                continue
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Envios"
            ws.append(g["hdr"])
            tel = g["hdr"].index("Telefone")
            for r in g[turno]:
                if not r[tel]:
                    print(f"  sem telefone (fica na Envios {turno or 'geral'} mesmo assim): {r[0]}")
                ws.append(r)
            path = os.path.join(out_dir, f"{data}-Geral-{turno + '-' if turno else ''}Envios.xlsx")
            wb.save(path)
            print(f"  {ws.max_row - 1:>3} pacientes -> {path}")


def ignorar(a):
    b = os.path.basename(a).lower()
    # a "Geral" repete os pacientes das específicas; MANHA/TARDE são saídas deste script
    return b.startswith("~$") or "geral" in b or "-manha-" in b or "-tarde-" in b


def coletar(entradas):
    """pasta: usa as nao_consultados_*.xlsx (horários reais); sem elas, cai nas *-Envios.xlsx"""
    arqs = []
    for e in entradas:
        if os.path.isdir(e):
            ncs = sorted(glob.glob(os.path.join(e, "nao_consultados_*.xlsx")))
            # aaaa-mm-dd_Polo_Especialidade-Envios.xlsx: especialidade que só veio como Envios (ex.: Cardiologia)
            arqs += (ncs + sorted(glob.glob(os.path.join(e, "[0-9][0-9][0-9][0-9]-*_*-Envios.xlsx")))
                     if ncs else sorted(glob.glob(os.path.join(e, "*-Envios.xlsx"))))
        else:
            arqs.append(e)
    return [a for a in arqs if not ignorar(a)]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("entradas", nargs="*", help="pastas ou arquivos nao_consultados_*.xlsx / *-Envios.xlsx")
    ap.add_argument("--config", default=os.path.join(HERE, "config.json"))
    ap.add_argument("--out-dir", help="padrão: mesma pasta de cada arquivo de entrada")
    ap.add_argument("--modelo", action="store_true", help="gera só o modelo vazio")
    ap.add_argument("--sem-turno", action="store_true", help="não gera as Envios gerais MANHA/TARDE")
    ap.add_argument("--geral-unica", action="store_true", help="uma Envios geral só (manhã+tarde) em vez de MANHA/TARDE")
    a = ap.parse_args()
    cfg = json.load(open(a.config, encoding="utf-8"))
    if a.modelo:
        print(gerar(cfg, None, "POLO", "ESPECIALIDADE", [], a.out_dir or ".", modelo=True))
        return
    arqs = coletar(a.entradas)
    if not arqs:
        ap.error("nenhum arquivo nao_consultados_*.xlsx ou *-Envios.xlsx encontrado")
    gerais = {}
    for arq in arqs:
        nc = os.path.basename(arq).lower().startswith("nao_consultados")
        ler = (lambda p: ler_nao_consultados(p, cfg)) if nc else (lambda p: ler_envios(p, cfg))
        out = a.out_dir or os.path.dirname(os.path.abspath(arq))
        env = envios_por_turno(cfg, arq) if not a.sem_turno else None
        if env:
            data, hdr, saida = env
            g = gerais.setdefault((out, data), {"hdr": hdr, "MANHA": [], "TARDE": []})
            for t in saida:
                g[t] += saida[t]
        for (data_iso, polo, esp), pacs in ler(arq).items():
            path = gerar(cfg, data_iso, polo, esp, pacs, out)
            print(f"  {len(pacs):>3} pacientes -> {path}")
    salvar_envios_gerais(gerais, unica=a.geral_unica)


if __name__ == "__main__":
    main()
