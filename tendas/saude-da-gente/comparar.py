"""Compara duas Envios do Saúde da Gente (antes x depois): pacientes novos, retirados e telefone alterado.

Uso: uv run --project ../.. python comparar.py antes-Envios.xlsx depois-Envios.xlsx
"""
import collections, sys

import openpyxl


def ler(p):
    """-> {(paciente, data, procedimento): telefone}"""
    ws = openpyxl.load_workbook(p).active
    return {(r[1], r[2], r[3]): r[0] for r in ws.iter_rows(min_row=2, values_only=True)}


a, b = ler(sys.argv[1]), ler(sys.argv[2])
chave = lambda k: (k[1], k[2], k[0])
novos = sorted(set(b) - set(a), key=chave)
sairam = sorted(set(a) - set(b), key=chave)
tel = sorted((k for k in set(a) & set(b) if a[k] != b[k]), key=chave)

print('NOVOS', len(novos), dict(collections.Counter((k[1], k[2]) for k in novos)))
for k in novos: print('  +', k[1], k[2], k[0], b[k])
print('SAIRAM', len(sairam))
for k in sairam: print('  -', k[1], k[2], k[0], a[k])
print('TELEFONE MUDOU', len(tel))
for k in tel: print('  ~', k[1], k[2], k[0], a[k], '->', b[k])
