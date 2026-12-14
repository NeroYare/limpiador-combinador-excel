"""Renderiza imágenes PNG para el README (hero + antes/después).

Compone el hero con Pillow y captura las hojas del Excel limpio con
PyMuPDF no (Excel no es PDF): en su lugar dibuja miniaturas fieles a
los datos reales de la demo. Todo reproducible con
`py -m scripts.make_images`.

Salidas (docs/images/):
    hero.png
    antes_despues.png
"""

from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs" / "images"

NAVY = (31, 56, 100)
NAVY_LIGHT = (46, 85, 150)
ACCENT = (237, 125, 49)
RED = (192, 0, 0)
GREY = (89, 89, 89)
BG = (247, 249, 252)
GREEN = (56, 118, 29)


def _font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    name = "arialbd.ttf" if bold else "arial.ttf"
    for base in (r"C:\Windows\Fonts", "/usr/share/fonts/truetype/dejavu"):
        p = Path(base) / name
        if p.exists():
            return ImageFont.truetype(str(p), size)
    return ImageFont.load_default()


def make_hero() -> Path:
    """Banner 1600x900: título + flujo sucios -> limpieza -> Excel limpio."""
    W, H = 1600, 900
    img = Image.new("RGB", (W, H), BG)
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, W, 210], fill=NAVY)
    d.rectangle([0, 210, W, 220], fill=ACCENT)
    d.text((60, 45), "🧹  Limpiador-Combinador", font=_font(54, bold=True), fill=(255, 255, 255))
    d.text((60, 115), "de Excel", font=_font(54, bold=True), fill=ACCENT)
    d.text((60, 250), "De Excel desordenado a un solo libro limpio y listo para analizar",
           font=_font(30, bold=True), fill=NAVY)
    d.text((60, 295), "Python  ·  openpyxl  ·  reglas YAML configurables (sin tocar código)",
           font=_font(24), fill=GREY)

    cards = [
        ("1 · SUCIOS", "4 sucursales (Lima, Arequipa,\nTrujillo, Cusco) con alias y duplicados"),
        ("2 · LIMPIEZA", "Fechas, importes, textos y\nduplicados normalizados"),
        ("3 · EXCEL LIMPIO", "Resumen Gerencial + Datos Limpios\n+ gráfico por sucursal"),
    ]
    cw, ch, gap, y0 = 420, 200, 40, 360
    x = 60
    for i, (title, body) in enumerate(cards):
        d.rounded_rectangle([x, y0, x + cw, y0 + ch], radius=18, fill=(255, 255, 255),
                            outline=(217, 226, 243), width=3)
        d.rectangle([x, y0, x + cw, y0 + 58], fill=NAVY_LIGHT)
        d.text((x + 24, y0 + 14), title, font=_font(28, bold=True), fill=(255, 255, 255))
        for j, line in enumerate(body.split("\n")):
            d.text((x + 24, y0 + 85 + j * 38), line, font=_font(24), fill=NAVY)
        if i < 2:
            ax = x + cw + 6
            d.line([ax, y0 + ch // 2, ax + 28, y0 + ch // 2], fill=ACCENT, width=8)
            d.polygon([(ax + 28, y0 + ch // 2 - 14), (ax + 28, y0 + ch // 2 + 14),
                       (ax + 48, y0 + ch // 2)], fill=ACCENT)
        x += cw + gap

    d.text((60, 615), "Demo en vivo:", font=_font(28, bold=True), fill=NAVY)
    kpis = [
        ("4", "sucursales combinadas"),
        ("62 → 60", "filas sucias → limpias"),
        ("2", "duplicados eliminados"),
        ("217", "celdas corregidas"),
    ]
    x = 60
    for value, label in kpis:
        d.rounded_rectangle([x, 665, x + 360, 790], radius=16, fill=NAVY)
        d.text((x + 24, 682), value, font=_font(40, bold=True), fill=(255, 255, 255))
        d.text((x + 24, 735), label, font=_font(20), fill=(200, 215, 240))
        x += 360 + 24

    d.text((60, 835), "github.com/NeroYare/limpiador-combinador-excel",
           font=_font(22), fill=GREY)
    OUT.mkdir(parents=True, exist_ok=True)
    out = OUT / "hero.png"
    img.save(out)
    return out


def make_before_after() -> Path:
    """Miniatura comparativa: tabla sucia (roja) vs limpia (verde)."""
    W, H = 1600, 760
    img = Image.new("RGB", (W, H), BG)
    d = ImageDraw.Draw(img)

    def table(x0: int, title: str, headers: list[str], rows: list[list[str]], color) -> None:
        d.rounded_rectangle([x0, 60, x0 + 720, 60 + 560], radius=16, fill=(255, 255, 255),
                            outline=(217, 226, 243), width=3)
        d.rectangle([x0, 60, x0 + 720, 120], fill=color)
        d.text((x0 + 24, 76), title, font=_font(28, bold=True), fill=(255, 255, 255))
        y = 140
        for h in headers:
            d.text((x0 + 24, y), h, font=_font(20, bold=True), fill=NAVY)
            y += 30
        d.line([x0 + 20, y, x0 + 700, y], fill=ACCENT, width=3)
        y += 14
        for row in rows:
            for cell in row:
                d.text((x0 + 24, y), cell, font=_font(19), fill=(40, 40, 40))
                y += 28
            y += 4

    table(40, "ANTES · sucio (Lima)", ["FECHA  ·  CLIENTE  ·  IMPORTE"], [
        ["05/01/2026 · minimarket andes · S/ 370,00"],
        ["2026-01-08 · CAFÉ CENTRAL · S/ 1.050,00"],
        ["12 de enero · Librería El Saber · S/ 325"],
        ["(2 filas vacías arriba) · CLIENTE"],
        ["05/01/2026 · Minimarket (duplicado)"],
    ], RED)
    table(840, "DESPUÉS · limpio", ["Fecha  ·  Sucursal  ·  Cliente  ·  Importe"], [
        ["05/01/2026 · Lima · Minimarket Andes · 370"],
        ["08/01/2026 · Lima · Café Central · 1050"],
        ["12/01/2026 · Lima · Librería El Saber · 325"],
        ["Ordenado por fecha · sin duplicados"],
        ["+ Resumen Gerencial e Informe"],
    ], GREEN)

    d.text((60, 665), "Mismo contenido, sin ruido: una sola tabla lista para pivotar, filtrar y analizar.",
           font=_font(26, bold=True), fill=NAVY)
    out = OUT / "antes_despues.png"
    img.save(out)
    return out


def main() -> None:
    print(f"Hero: {make_hero()}")
    print(f"Antes/Después: {make_before_after()}")


if __name__ == "__main__":
    main()
