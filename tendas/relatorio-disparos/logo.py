# Extrai as imagens da 1ª página do PDF sem Pillow: JPEG direto; Flate vira PNG montado à mão (com SMask = alfa).
import sys, zlib, struct
from pathlib import Path
from pypdf import PdfReader

def png(w, h, dados, canais):
    tipo = {1: 0, 3: 2, 4: 6, 2: 4}[canais]
    linhas = b''.join(b'\x00' + dados[y * w * canais:(y + 1) * w * canais] for y in range(h))
    ch = lambda t, d: struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    return b'\x89PNG\r\n\x1a\n' + ch(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, tipo, 0, 0, 0)) + ch(b'IDAT', zlib.compress(linhas, 9)) + ch(b'IEND', b'')

r = PdfReader(sys.argv[1]); out = Path(sys.argv[2]); out.mkdir(exist_ok=True)
xo = r.pages[0]['/Resources'].get('/XObject') or {}
for nome, ref in xo.items():
    o = ref.get_object()
    print(nome, o.get('/Subtype'), o.get('/Filter'), o.get('/Width'), o.get('/Height'), o.get('/ColorSpace'), 'SMask' if '/SMask' in o else '')
    if o.get('/Subtype') != '/Image': continue
    w, h = int(o['/Width']), int(o['/Height'])
    if o.get('/Filter') == '/DCTDecode':
        (out / f'{nome[1:]}.jpg').write_bytes(o._data); continue
    dados = o.get_data()
    canais = len(dados) // (w * h); print('canais', canais, 'bpc', o.get('/BitsPerComponent'))
    if '/SMask' in o:
        a = o['/SMask'].get_object().get_data()
        px = bytearray()
        for i in range(w * h):
            px += dados[i * canais:(i + 1) * canais] + a[i:i + 1]
        dados, canais = bytes(px), canais + 1
    (out / f'{nome[1:]}.png').write_bytes(png(w, h, dados, canais))
    print('salvo', nome, w, h)
