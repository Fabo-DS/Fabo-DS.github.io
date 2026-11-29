"""Genera los íconos PNG de la app instalable (PWA) a partir del logo "A".
Uso: python3 scripts/generar-iconos.py   (requiere Pillow)
SUPUESTO: no hay logo oficial de Absolute; se usa la "A" blanca sobre el azul de la marca.
"""
from pathlib import Path
from PIL import Image, ImageDraw

AZUL = (15, 76, 129, 255)
BLANCO = (255, 255, 255, 255)
OUT = Path(__file__).resolve().parent.parent / "public" / "icons"


def dibujar(size, maskable=False, radio=0.22):
    s = size * 4  # supermuestreo para bordes suaves
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    if maskable:
        d.rectangle([0, 0, s, s], fill=AZUL)
        escala = 0.62  # zona segura del 80 %
    else:
        d.rounded_rectangle([0, 0, s - 1, s - 1], radius=int(s * radio), fill=AZUL)
        escala = 0.78
    # "A" geométrica: dos patas y travesaño
    c = s / 2
    h = s * 0.56 * escala / 0.78
    w = h * 0.86
    top = c - h / 2
    base = c + h / 2
    grosor = h * 0.2
    d.polygon([
        (c - w / 2, base), (c - w / 2 + grosor * 1.1, base),
        (c, top + grosor * 1.25), (c + w / 2 - grosor * 1.1, base),
        (c + w / 2, base), (c + grosor * 0.55, top), (c - grosor * 0.55, top),
    ], fill=BLANCO)
    y = top + h * 0.6
    d.rectangle([c - w * 0.27, y, c + w * 0.27, y + grosor * 0.8], fill=BLANCO)
    return img.resize((size, size), Image.LANCZOS)


OUT.mkdir(parents=True, exist_ok=True)
dibujar(192).save(OUT / "icon-192.png")
dibujar(512).save(OUT / "icon-512.png")
dibujar(512, maskable=True).save(OUT / "icon-maskable-512.png")
dibujar(180, maskable=True).convert("RGB").save(OUT / "apple-touch-icon.png")
dibujar(32).save(OUT / "favicon-32.png")
print("Íconos generados en", OUT)
