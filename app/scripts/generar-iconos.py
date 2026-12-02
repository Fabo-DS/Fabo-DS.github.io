"""Genera los íconos de la app instalable (PWA) y el favicon a partir del logo
oficial de Absolute Control (/config/logo.svg, isotipo de abscontrol.cl).
Uso: python3 scripts/generar-iconos.py   (requiere: pip install cairosvg pillow)
"""
import io
from pathlib import Path

import cairosvg
from PIL import Image, ImageDraw

RAIZ = Path(__file__).resolve().parents[2]
LOGO = RAIZ / "config" / "logo.svg"
OUT = Path(__file__).resolve().parent.parent / "public" / "icons"
BLANCO = (255, 255, 255, 255)


def logo_png(lado):
    datos = cairosvg.svg2png(url=str(LOGO), output_width=lado, output_height=lado)
    return Image.open(io.BytesIO(datos)).convert("RGBA")


def icono(size, fondo="redondeado", escala=0.78, radio=0.22):
    """fondo: "redondeado" (blanco con esquinas), "cuadrado" (blanco completo) o None (transparente)."""
    s = size * 4  # supermuestreo para bordes suaves
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    if fondo == "redondeado":
        d.rounded_rectangle([0, 0, s - 1, s - 1], radius=int(s * radio), fill=BLANCO)
    elif fondo == "cuadrado":
        d.rectangle([0, 0, s, s], fill=BLANCO)
    lado = int(s * escala)
    logo = logo_png(lado)
    off = (s - lado) // 2
    img.alpha_composite(logo, (off, off))
    return img.resize((size, size), Image.LANCZOS)


OUT.mkdir(parents=True, exist_ok=True)
icono(192).save(OUT / "icon-192.png", optimize=True)
icono(512).save(OUT / "icon-512.png", optimize=True)
icono(512, fondo="cuadrado", escala=0.62).save(OUT / "icon-maskable-512.png", optimize=True)  # zona segura 80 %
icono(180, fondo="cuadrado", escala=0.76).convert("RGB").save(OUT / "apple-touch-icon.png", optimize=True)
icono(32, fondo=None, escala=1.0).save(OUT / "favicon-32.png", optimize=True)
(OUT / "favicon.svg").write_text(LOGO.read_text(encoding="utf-8"), encoding="utf-8")
print("Íconos generados en", OUT)
