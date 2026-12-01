"""Monta uma Envios a partir da aba CONFIRMADOS de uma ou mais OCI (uma por polo).

Uso:
  python confirmados_envios.py saida-Envios.xlsx "OCI-ORTOPEDIA GAMA 28_10_2026.xlsx:Gama" "OCI-... SOBRADINHO ...xlsx:Sobradinho"

Especialidade vem do nome do arquivo (OCI-<ESPECIALIDADE> <POLO> ...); data do título da aba CONFIRMADOS.
Pula vagas vazias, paciente repetido no mesmo polo (fica o primeiro horário) e quem tem CANCELADO/CONSULTOU na observação; celular antigo de 8 dígitos ganha o 9; celular vira o principal.
"""
import collections, datetime, json, os, re, sys

import openpyxl

from oci import ENV_HDR, HERE, eh_celular, hora_time, norm_hora

FORA = []  # (polo, hora, nome, observação) cancelados / já consultados, que não entram na Envios


def tel_fmt(t):
    d = re.sub(r"\D", "", t)
    if len(d) == 8: d = "61" + d
    if len(d) == 10 and d[2] in "6789": d = d[:2] + "9" + d[2:]  # celular sem o 9
    return f"({d[:2]}) {d[2:-4]}-{d[-4:]}" if len(d) in (10, 11) else t.strip()


def ler(path, polo, cfg):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = next(w for w in wb.worksheets if w.title.strip().upper().startswith("CONFIRMADOS"))
    m = re.search(r"(\d{2})[-_/](\d{2})[-_/](\d{4})", str(ws["A1"].value or "")) or \
        re.search(r"(\d{2})_(\d{2})_(\d{4})", os.path.basename(path))
    d = datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    esp = re.match(r"OCI\s*-\s*(\w+)", os.path.basename(path), re.I).group(1).capitalize()
    loc = cfg["polos"][polo]
    linhas, vazias, obs = [], 0, []
    fora = FORA
    for hora, nome, tel, _, ob in ws.iter_rows(min_row=3, max_col=5, values_only=True):
        hora = norm_hora(hora)
        if not hora: continue
        nome = re.sub(r"\s+", " ", str(nome or "")).strip().upper()
        if not nome:
            vazias += 1
            continue
        if ob: obs.append((polo, hora[:5], nome, ob))
        if re.search(r"CANCEL|CONSU\w*TOU", str(ob or ""), re.I):
            fora.append((polo, hora[:5], nome, str(ob).strip()))
            continue
        tels = list(dict.fromkeys(tel_fmt(t) for t in str(tel or "").split(",") if t.strip()))
        main = next((t for t in tels if eh_celular(t)), tels[0] if tels else None)
        outros = [t for t in tels if t != main]
        linhas.append([nome, main, ("Outros telefones: " + ", ".join(outros)) if outros else "",
                       f"{d.isoformat()}, Automação, {esp}, {polo}, Agenda{hora[:2]}h{hora[3:5]}",
                       nome, f"{d:%d/%m/%Y}", hora[:5], esp, loc["endereco"], loc["link"]])
    return linhas, vazias, obs


def main():
    cfg = json.load(open(os.path.join(HERE, "config.json"), encoding="utf-8"))
    out, entradas = sys.argv[1], sys.argv[2:]
    todas, obs = [], []
    for e in entradas:
        path, polo = e.rsplit(":", 1)
        linhas, vazias, o = ler(path, polo, cfg)
        print(f"{polo}: {len(linhas)} pacientes, {vazias} vagas vazias")
        todas += [(polo, l) for l in linhas]
        obs += o
    vistos, final, dup = set(), [], []
    for polo, l in sorted(todas, key=lambda x: (entradas.index(next(e for e in entradas if e.endswith(":" + x[0]))),
                                                hora_time(x[1][6]))):
        k = (l[0], polo)  # mesmo paciente no mesmo polo: fica só no primeiro horário
        if k in vistos: dup.append((polo, l[6], l[0])); continue
        vistos.add(k)
        final.append(l)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Envios"
    ws.append(ENV_HDR)
    for l in final: ws.append(l)
    wb.save(out)
    print("total", len(final), "->", out)
    print("repetidos removidos", dup)
    print("fora (cancelado/consultou)", FORA)
    print("sem telefone", [l[0] for l in final if not l[1]])
    print("principal nao celular", [(l[0], l[1]) for l in final if l[1] and not eh_celular(l[1])])
    nomes = collections.Counter(l[0] for l in final)
    print("mesmo nome em horarios/polos diferentes", [n for n, c in nomes.items() if c > 1])
    print("observacoes", obs)


if __name__ == "__main__":
    main()
