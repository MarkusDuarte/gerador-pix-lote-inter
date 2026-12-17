# -*- coding: utf-8 -*-
"""
Gera o icone.ico usado pelo executavel.

Rode uma vez (ou quando quiser mudar o desenho):  python gerar_icone.py
Requer Pillow:  pip install pillow
"""

import os

from PIL import Image, ImageDraw

DESTINO = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'icone.ico')

LARANJA = (255, 122, 0, 255)      # laranja do Inter
LARANJA_ESC = (214, 96, 0, 255)
BRANCO = (255, 255, 255, 255)


def desenhar(tam):
    """Quadrado arredondado laranja com o losango do Pix em branco."""
    escala = 8
    s = tam * escala
    img = Image.new('RGBA', (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    raio = int(s * 0.22)
    d.rounded_rectangle([0, 0, s - 1, s - 1], radius=raio, fill=LARANJA)
    # borda inferior um tom mais escuro, so para dar volume sem criar faixa
    d.rounded_rectangle([0, int(s * 0.90), s - 1, s - 1], radius=raio,
                        fill=LARANJA_ESC)
    d.rounded_rectangle([0, 0, s - 1, int(s * 0.93)], radius=raio,
                        fill=LARANJA)

    c = s / 2.0

    # losango central vazado (marca do Pix)
    r_ext = s * 0.285
    r_int = s * 0.125
    d.polygon([(c, c - r_ext), (c + r_ext, c), (c, c + r_ext), (c - r_ext, c)],
              fill=BRANCO)
    d.polygon([(c, c - r_int), (c + r_int, c), (c, c + r_int), (c - r_int, c)],
              fill=LARANJA)

    # quatro losangos menores nas diagonais, sem encostar na borda
    p = s * 0.325
    q = s * 0.085
    for dx, dy in ((-1, -1), (1, -1), (1, 1), (-1, 1)):
        cx, cy = c + dx * p, c + dy * p
        d.polygon([(cx, cy - q), (cx + q, cy), (cx, cy + q), (cx - q, cy)],
                  fill=BRANCO)

    return img.resize((tam, tam), Image.LANCZOS)


def main():
    tamanhos = [16, 24, 32, 48, 64, 128, 256]
    # a base precisa ser a MAIOR: o Pillow so reduz, nunca amplia, e um .ico
    # gerado a partir do 16x16 sai com uma resolucao so.
    base = desenhar(256)
    base.save(DESTINO, format='ICO', sizes=[(t, t) for t in tamanhos])
    print('icone gerado:', DESTINO)


if __name__ == '__main__':
    main()
