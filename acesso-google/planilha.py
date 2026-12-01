"""planilha.py — leitura/gravação de xlsx para os scripts de otools/acesso-google, otools/risco e otools/disparos (openpyxl).

  planilha.py ler <arquivo.xlsx> [aba]        -> stdout JSON {"abas": [...], "aba": "...", "linhas": [[...], ...]}
  planilha.py gravar <saida.xlsx> <dados.json> <- JSON {"abas": [{"nome", "colunas", "linhas", "larguras"?, "quebrar"?}]}
  planilha.py pdf <a.pdf> [b.pdf ...]          -> stdout JSON [{"arquivo", "paginas", "chars", "texto", "erro"?}] (pypdf)

Não precisa de Python no PATH: os scripts .mjs chamam o do ambiente do otools (criado pelo instalar.cmd):
  ..\\.venv\\Scripts\\python.exe -I planilha.py ...
"""
import datetime as dt
import json
import sys
import unicodedata

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def texto(v):
    if v is None:
        return ''
    if isinstance(v, dt.datetime):
        if (v.hour, v.minute, v.second) == (0, 0, 0):
            return v.strftime('%d/%m/%Y')
        return v.strftime('%d/%m/%Y %H:%M')
    if isinstance(v, dt.date):
        return v.strftime('%d/%m/%Y')
    if isinstance(v, dt.time):
        return v.strftime('%H:%M')
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def sem_acento(s):
    return ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn').lower().strip()


def ler(arquivo, aba=None):
    wb = load_workbook(arquivo, read_only=True, data_only=True)
    if aba:
        nomes = {sem_acento(n): n for n in wb.sheetnames}
        if sem_acento(aba) not in nomes:
            sys.exit(f'aba "{aba}" não existe; abas: {", ".join(wb.sheetnames)}')
        ws = wb[nomes[sem_acento(aba)]]
    else:
        ws = wb.worksheets[0]
    linhas = [[texto(c) for c in row] for row in ws.iter_rows(values_only=True)]
    while linhas and not any(linhas[-1]):
        linhas.pop()
    saida = {'abas': wb.sheetnames, 'aba': ws.title, 'linhas': linhas}
    sys.stdout.buffer.write(json.dumps(saida, ensure_ascii=False).encode('utf-8'))


def gravar(saida, entrada):
    with open(entrada, encoding='utf-8') as f:
        dados = json.load(f)
    wb = Workbook()
    wb.remove(wb.active)
    for aba in dados['abas']:
        ws = wb.create_sheet(str(aba.get('nome') or 'Planilha')[:31])
        colunas = aba['colunas']
        linhas = aba.get('linhas') or []
        ws.append(colunas)
        for c in ws[1]:
            c.font = Font(bold=True, color='FFFFFF')
            c.fill = PatternFill('solid', fgColor='1F4E78')
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        for linha in linhas:
            ws.append(['' if v is None else v for v in linha])
        larguras = aba.get('larguras') or []
        for i, nome in enumerate(colunas, 1):
            if i <= len(larguras) and larguras[i - 1]:
                largura = larguras[i - 1]
            else:
                maior = max([len(str(nome))] + [len(str(l[i - 1])) for l in linhas[:1000] if i - 1 < len(l) and l[i - 1] is not None])
                largura = min(max(10, maior + 2), 60)
            ws.column_dimensions[get_column_letter(i)].width = largura
        quebrar = set(aba.get('quebrar') or [])
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical='top', wrap_text=colunas[c.column - 1] in quebrar)
        ws.freeze_panes = 'A2'
        if linhas:
            ws.auto_filter.ref = ws.dimensions
    wb.save(saida)
    print(saida)


def pdf(arquivos):
    # Texto de cada PDF (laudos de laboratório/RX/ECO). PDF só com imagem (escaneado, ECG) volta com chars = 0.
    import logging
    from pypdf import PdfReader
    logging.getLogger('pypdf').setLevel(logging.ERROR)
    saida = []
    for arquivo in arquivos:
        item = {'arquivo': arquivo, 'paginas': 0, 'chars': 0, 'texto': ''}
        try:
            leitor = PdfReader(arquivo)
            item['paginas'] = len(leitor.pages)
            texto = '\n'.join((p.extract_text() or '') for p in leitor.pages[:40])
            item['chars'] = len(texto.strip())
            item['texto'] = texto[:60000]
        except Exception as e:  # PDF corrompido/protegido: o robô manda para CONFERIR
            item['erro'] = f'{type(e).__name__}: {e}'[:300]
        saida.append(item)
    sys.stdout.buffer.write(json.dumps(saida, ensure_ascii=False).encode('utf-8'))


if __name__ == '__main__':
    if len(sys.argv) >= 3 and sys.argv[1] == 'ler':
        ler(sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
    elif len(sys.argv) == 4 and sys.argv[1] == 'gravar':
        gravar(sys.argv[2], sys.argv[3])
    elif len(sys.argv) >= 3 and sys.argv[1] == 'pdf':
        pdf(sys.argv[2:])
    else:
        sys.exit(__doc__)
