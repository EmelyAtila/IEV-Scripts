"""Telefones das listas que a equipe manda (Mais Saúde): números colados, sem DDD, com +55, em notação científica.
Usado por envios_com_data.py e laboratorio.py."""
import re

REGIAO = {'61', '62', '64'}


def cortes(d):
    """Formas de cortar a sequência em telefones: DDD+9 (celular), DDD+8, ou 9 dígitos sem DDD começando com 9.
    -> lista de (números, sobra no fim). A sobra (< 8 dígitos) é número cortado."""
    if len(d) < 8: return [([], d)]
    res = []
    if d[0] != '0' and d[1] != '0' and len(d) >= 10:
        if len(d) >= 11 and d[2] == '9': res += [([d[:11]] + n, s) for n, s in cortes(d[11:])]
        if d[2] in '23456789': res += [([d[:10]] + n, s) for n, s in cortes(d[10:])]
    if d[0] == '9' and len(d) >= 9: res +=[(['61' + d[:9]] + n, s) for n, s in cortes(d[9:])]
    if len(d) == 8 and d[0] in '6789': res.append((['619' + d], ''))  # celular antigo sem DDD
    if len(d) == 8 and d[0] in '2345': res.append((['61' + d], ''))   # fixo sem DDD
    return res or [([], d)]


def falso(n):
    """Número de mentira: dígitos todos iguais, 1234567, ou o "+55-61-900000001" do sistema da SMS."""
    return len(set(n[-7:])) == 1 or n[-7:] in ('0000000', '1234567') or n[-8:].count('0') >= 6


def telefones(valor):
    """-> (números, descartados, celulares que vieram sem o 9). Float do Excel (número colado virou 6.19e+19) só vale
    até o 15º dígito."""
    if isinstance(valor, float):
        txt = repr(valor)
        if 'e' in txt:
            mant, exp = txt.split('e')
            digs = mant.replace('.', '')
            partes = [digs[:15]]  # o resto do número colado se perdeu no Excel
        else:
            partes = [str(int(valor))]
    else:
        partes = re.split(r'[/;,|]', str(valor or ''))
    nums, fora, corrigidos, completos = [], [], set(), set()
    for p in partes:
        d = re.sub(r'\D', '', p)
        if not d or d in REGIAO: continue  # "61" sozinho
        if d.startswith('55') and len(d) in (10, 11):
            # "(55) 61994-0675": o 55 do país virou DDD e o número ficou cortado -> não usa
            fora.append(f'{p.strip()} (cortado)'); continue
        if d.startswith('55') and len(d) >= 12: d = d[2:]
        melhor = None
        for ns, sobra in cortes(d):
            nota = (len(sobra) == 0, sum(n[:2] in REGIAO for n in ns), sum(len(n) == 11 for n in ns), -len(sobra))
            if ns and (melhor is None or nota > melhor[0]): melhor = (nota, ns, sobra)
        if melhor is None:
            fora.append(f'{p.strip()} (incompleto)'); continue
        _, ns, sobra = melhor
        if len(sobra) > 2: fora.append(f'{p.strip()} (sobrou {sobra})')
        for n in ns:
            if len(n) == 10 and n[2] in '6789':
                n = n[:2] + '9' + n[2:]  # celular antigo: põe o 9
                corrigidos.add(n)
            else: completos.add(n)
            if falso(n): fora.append(f'{p.strip()} (número falso)'); continue
            if n not in nums: nums.append(n)
    return nums, fora, corrigidos - completos


def ordem_tel(corrigidos):
    """Celular primeiro, depois o do DF/Entorno; o celular que só veio sem o 9 fica depois do que veio completo."""
    return lambda n: (not celular(n), n[:2] not in REGIAO, n in corrigidos)


def celular(n): return len(n) == 11 and n[2] == '9'
def fmt(n): return f'({n[:2]}) {n[2:-4]}-{n[-4:]}'
