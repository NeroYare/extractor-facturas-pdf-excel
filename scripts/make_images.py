"""Renderiza imágenes PNG para el README (hero + capturas de la demo).

Usa PyMuPDF para rasterizar los PDFs de ejemplo y Pillow/matplotlib
para componer el hero. Sin dependencias pesadas: todo se genera en
local con `py -m scripts.make_images`.

Salidas (docs/images/):
    hero.png        -> banner principal del README (PDF -> Excel)
    pdf_novatech.png
    pdf_oficina.png
    pdf_bright.png
    excel_resumen.png
"""

from __future__ import annotations

from pathlib import Path

import fitz  # PyMuPDF
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
PDF_DIR = ROOT / "samples" / "pdfs"
OUT = ROOT / "docs" / "images"

NAVY = (31, 56, 100)
NAVY_LIGHT = (46, 85, 150)
ACCENT = (237, 125, 49)
GREY = (89, 89, 89)
BG = (247, 249, 252)


def _font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    name = "arialbd.ttf" if bold else "arial.ttf"
    for base in (r"C:\Windows\Fonts", "/usr/share/fonts/truetype/dejavu"):
        p = Path(base) / name
        if p.exists():
            return ImageFont.truetype(str(p), size)
    return ImageFont.load_default()


def render_pdf_png(pdf_name: str, out_name: str, zoom: float = 1.6) -> Path:
    src = PDF_DIR / pdf_name
    doc = fitz.open(src)
    page = doc[0]
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
    OUT.mkdir(parents=True, exist_ok=True)
    out = OUT / out_name
    pix.save(out)
    doc.close()
    return out


def make_hero() -> Path:
    """Banner 1600x900: título + flujo PDF -> Python -> Excel + mini KPIs."""
    W, H = 1600, 900
    img = Image.new("RGB", (W, H), BG)
    d = ImageDraw.Draw(img)

    # Banda superior navy con acento naranja.
    d.rectangle([0, 0, W, 210], fill=NAVY)
    d.rectangle([0, 210, W, 220], fill=ACCENT)
    d.text((60, 45), "🧾  Extractor de Facturas", font=_font(54, bold=True), fill=(255, 255, 255))
    d.text((60, 115), "PDF a Excel", font=_font(54, bold=True), fill=ACCENT)
    d.text((60, 250), "Convierte facturas en PDF en un Excel listo para contabilidad",
           font=_font(30, bold=True), fill=NAVY)
    d.text((60, 295), "Python  ·  PyMuPDF  ·  openpyxl  —  sin plantillas por proveedor",
           font=_font(24), fill=GREY)

    # Flujo: tres tarjetas con flechas.
    cards = [
        ("1 · PDF", "15 facturas de ejemplo\n(5 proveedores · EUR/USD/PEN/GBP)"),
        ("2 · PYTHON", "Extrae nº, fechas, NIF,\nlíneas, IVA y totales"),
        ("3 · EXCEL", "Dashboard + Facturas + Detalle\ncon gráficos por proveedor y moneda"),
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

    # KPIs de la demo real.
    d.text((60, 615), "Demo en vivo:", font=_font(28, bold=True), fill=NAVY)
    kpis = [
        ("15", "facturas procesadas"),
        ("15 / 15", "válidas · 100% confianza"),
        ("4 monedas", "EUR · USD · PEN · GBP"),
        ("60", "líneas de detalle"),
    ]
    x = 60
    for value, label in kpis:
        d.rounded_rectangle([x, 665, x + 360, 790], radius=16, fill=NAVY)
        d.text((x + 24, 682), value, font=_font(40, bold=True), fill=(255, 255, 255))
        d.text((x + 24, 735), label, font=_font(20), fill=(200, 215, 240))
        x += 360 + 24

    d.text((60, 835), "github.com/NeroYare/extractor-facturas-pdf-excel",
           font=_font(22), fill=GREY)
    OUT.mkdir(parents=True, exist_ok=True)
    out = OUT / "hero.png"
    img.save(out)
    return out


def main() -> None:
    print(f"Hero: {make_hero()}")
    for pdf, png in [
        ("factura_novatech.pdf", "pdf_novatech.png"),
        ("factura_oficina_total.pdf", "pdf_oficina.png"),
        ("invoice_bright_media.pdf", "pdf_bright.png"),
        ("factura_andina_2026-03.pdf", "pdf_andina.png"),
        ("invoice_london_2026-05.pdf", "pdf_london.png"),
    ]:
        print(f"PDF -> PNG: {render_pdf_png(pdf, png)}")


if __name__ == "__main__":
    main()
