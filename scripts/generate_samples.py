"""Genera 3 facturas PDF de ejemplo con diseño profesional.

Cada emisor tiene su propia identidad (color, tipografía, layout), como
ocurriría con clientes reales. El texto sigue siendo extraíble por
PyMuPDF: etiquetas claras + tabla de líneas con columnas alineadas.

Ejecutar:  py -m scripts.generate_samples
"""

from __future__ import annotations

from pathlib import Path

import fitz  # PyMuPDF

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "samples" / "pdfs"
W, H = 595, 842  # A4

# Paleta compartida (RGB 0-1)
NAVY = (0.12, 0.22, 0.39)
NAVY_LIGHT = (0.18, 0.33, 0.59)
ACCENT = (0.93, 0.49, 0.12)
GREY = (0.35, 0.35, 0.35)
GREY_LIGHT = (0.92, 0.92, 0.92)
GREEN = (0.15, 0.45, 0.30)
PURPLE = (0.42, 0.20, 0.55)
WHITE = (1, 1, 1)
BLACK = (0.08, 0.08, 0.08)


def _save(doc: fitz.Document, name: str) -> Path:
    OUT.mkdir(parents=True, exist_ok=True)
    path = OUT / name
    doc.save(path)
    doc.close()
    return path


def _text(page, x, y, s, size=11, font="helv", color=BLACK):
    page.insert_text((x, y), s, fontsize=size, fontname=font, color=color)


def _header_band(page, title: str, subtitle: str, color) -> None:
    page.draw_rect(fitz.Rect(0, 0, W, 78), color=color, fill=color)
    page.draw_rect(fitz.Rect(0, 78, W, 82), color=ACCENT, fill=ACCENT)
    _text(page, 40, 38, title, size=22, font="hebo", color=WHITE)
    _text(page, 40, 60, subtitle, size=10, font="helv", color=(0.85, 0.88, 0.95))


def _meta_block(page, left_lines: list[str], right_lines: list[str], y: int = 115) -> int:
    """Dos columnas: emisor (izq) y datos de factura (der). Devuelve Y siguiente."""
    for i, line in enumerate(left_lines):
        bold = i == 0
        _text(page, 40, y + i * 17, line, size=11 if bold else 10,
              font="hebo" if bold else "helv", color=BLACK if bold else GREY)
    for i, line in enumerate(right_lines):
        _text(page, 330, y + i * 17, line, size=10, font="helv", color=BLACK)
    return y + max(len(left_lines), len(right_lines)) * 17 + 18


def _items_table(page, headers: list[str], rows: list[tuple[str, str, str, str]], y: int) -> int:
    """Tabla con cabecera de color, filas alternas y columnas alineadas."""
    x0, x1 = 40, W - 40
    col_x = [40, 300, 380, 460]  # descripción, cantidad, precio, importe
    row_h = 24
    # Cabecera
    page.draw_rect(fitz.Rect(x0, y - 16, x1, y + 8), color=NAVY, fill=NAVY)
    for j, h in enumerate(headers):
        align_right = j >= 2
        x = col_x[j] if not align_right else col_x[j] + (95 if j == 2 else 95)
        _text(page, x, y, h, size=10, font="hebo", color=WHITE)
    y += 8
    for i, (desc, qty, price, amount) in enumerate(rows):
        y += row_h
        if i % 2 == 0:
            page.draw_rect(fitz.Rect(x0, y - 16, x1, y + 8), color=(0.96, 0.97, 0.99), fill=(0.96, 0.97, 0.99))
        _text(page, col_x[0], y, desc, size=10)
        _text(page, col_x[1] + 55, y, qty, size=10)
        _text(page, col_x[2] + 40, y, price, size=10)
        _text(page, col_x[3] + 35, y, amount, size=10, font="hebo")
    # Línea inferior
    page.draw_line(fitz.Point(x0, y + 10), fitz.Point(x1, y + 10), color=NAVY, width=1.2)
    return y + 28


def _totals_box(page, lines: list[tuple[str, str]], y: int, color=NAVY) -> int:
    """Caja de totales alineada a la derecha."""
    x0, x1 = 330, W - 40
    page.draw_rect(fitz.Rect(x0, y - 18, x1, y + 20 + len(lines) * 22), color=GREY_LIGHT, fill=(0.97, 0.97, 0.97))
    for i, (label, value) in enumerate(lines):
        is_total = label.upper().startswith("TOTAL")
        yy = y + i * 22
        _text(page, x0 + 14, yy, label, size=11 if is_total else 10,
              font="hebo" if is_total else "helv", color=color if is_total else BLACK)
        _text(page, x1 - 90, yy, value, size=12 if is_total else 10,
              font="hebo" if is_total else "helv", color=color if is_total else BLACK)
        if is_total:
            page.draw_line(fitz.Point(x0 + 10, yy - 14), fitz.Point(x1 - 10, yy - 14), color=color, width=1.4)
    return y + len(lines) * 22 + 30


def _footer(page, text: str) -> None:
    page.draw_line(fitz.Point(40, H - 55), fitz.Point(W - 40, H - 55), color=GREY_LIGHT, width=1)
    _text(page, 40, H - 38, text, size=8, color=GREY)


def sample_tech() -> Path:
    """Nova Tech — corporativo azul, formato europeo."""
    doc = fitz.open()
    page = doc.new_page(width=W, height=H)
    _header_band(page, "NOVA TECH SL", "Soluciones de software para PYMES  ·  www.novatech.example", NAVY)
    y = _meta_block(
        page,
        ["Proveedor: Nova Tech SL", "Calle Innovación 12, 28001 Madrid", "NIF proveedor: B87654321"],
        ["Factura Nº: A-2026-0142", "Fecha de emisión: 12/03/2026", "Fecha de vencimiento: 11/04/2026", "Cliente: Taller Hermanos Ruiz", "NIF cliente: A12345678"],
    )
    y = _items_table(
        page,
        ["Descripción", "Cantidad", "Precio", "Importe"],
        [
            ("Licencias software anual", "10", "120,00", "1200,00"),
            ("Soporte técnico mensual", "12", "45,00", "540,00"),
            ("Instalación y configuración", "1", "350,00", "350,00"),
        ],
        y,
    )
    y = _totals_box(page, [("Subtotal", "2.090,00 €"), ("IVA (21%)", "438,90 €"), ("TOTAL A PAGAR", "2.528,90 €")], y)
    _text(page, 40, y + 6, "Método de pago: Transferencia bancaria", size=10, color=GREY)
    _footer(page, "Nova Tech SL · NIF B87654321 · Gracias por su confianza")
    return _save(doc, "factura_novatech.pdf")


def sample_office() -> Path:
    """Oficina Total — verde minimalista."""
    doc = fitz.open()
    page = doc.new_page(width=W, height=H)
    _header_band(page, "OFICINA TOTAL", "Material de oficina y papelería  ·  pedidos@oficinatotal.example", GREEN)
    y = _meta_block(
        page,
        ["Proveedor: Oficina Total SA", "Av. del Comercio 45, 08001 Barcelona", "NIF: B11223344"],
        ["Factura: F-2026-087", "Fecha: 2026-04-02", "Cliente: Café Central SL", "NIF cliente: B99887766"],
    )
    y = _items_table(
        page,
        ["Descripción", "Cantidad", "Precio", "Importe"],
        [
            ("Papel A4 caja 10 paquetes", "4", "28,50", "114,00"),
            ("Tóner láser negro", "2", "59,99", "119,98"),
            ("Sillas oficina ergonómicas", "6", "89,00", "534,00"),
        ],
        y,
    )
    y = _totals_box(page, [("Subtotal", "$767.98"), ("IVA (21%)", "$161.28"), ("Total", "$929.26")], y, color=GREEN)
    _text(page, 40, y + 6, "Método de pago: Tarjeta", size=10, color=GREY)
    _footer(page, "Oficina Total SA · NIF B11223344 · Precios con IVA incluido donde aplica")
    return _save(doc, "factura_oficina_total.pdf")


def sample_english() -> Path:
    """Bright Media — púrpura, en inglés, formato americano."""
    doc = fitz.open()
    page = doc.new_page(width=W, height=H)
    _header_band(page, "BRIGHT MEDIA LLC", "Video & motion design studio  ·  hello@brightmedia.example", PURPLE)
    y = _meta_block(
        page,
        ["Supplier: Bright Media LLC", "120 Creative Ave, Austin, TX", "VAT ID: US123456789"],
        ["Invoice Number: INV-2026-3301", "Issue date: 05/18/2026", "Due date: 06/17/2026", "Client: Greenfield Studios", "Tax ID cliente: GB998877665"],
    )
    y = _items_table(
        page,
        ["Description", "Quantity", "Price", "Amount"],
        [
            ("Video production hours", "20", "$150.00", "$3,000.00"),
            ("Motion graphics package", "1", "$1,250.00", "$1,250.00"),
            ("Licensed music track", "3", "$85.50", "$256.50"),
        ],
        y,
    )
    y = _totals_box(page, [("Subtotal", "$4,506.50"), ("Tax (10%)", "$450.65"), ("Total", "$4,957.15")], y, color=PURPLE)
    _text(page, 40, y + 6, "Payment method: Bank transfer", size=10, color=GREY)
    _footer(page, "Bright Media LLC · VAT US123456789 · Thank you for your business")
    return _save(doc, "invoice_bright_media.pdf")


def main() -> None:
    for fn in (sample_tech, sample_office, sample_english):
        print(f"Creado: {fn()}")


if __name__ == "__main__":
    main()
