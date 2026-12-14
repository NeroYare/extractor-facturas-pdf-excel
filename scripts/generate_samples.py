"""Genera 15 facturas PDF de ejemplo con diseño profesional.

Datos pensados como los de un cliente real:
    - 5 proveedores que se repiten en 3 meses (ene / mar / may 2026)
    - 4 monedas: EUR (€), USD ($), PEN (S/) y GBP (£)
    - Entre 3 y 6 líneas de detalle por factura
    - Impuestos: IVA 21% (ES), IGV 18% (PE), Tax 10% (US), VAT 20% (UK)
    - Formatos de fecha variados (dd/mm/aaaa, ISO, texto largo, US)

Cada emisor tiene su propia identidad (color, idioma, moneda), pero el
texto sigue siendo extraíble por PyMuPDF: etiquetas claras + tabla de
líneas. Los importes se calculan aquí (subtotal + impuesto = total)
para que las facturas de ejemplo cuadren al céntimo.

Ejecutar:  py -m scripts.generate_samples
"""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import fitz  # PyMuPDF

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "samples" / "pdfs"
W, H = 595, 842  # A4

# Paleta compartida (RGB 0-1)
NAVY = (0.12, 0.22, 0.39)
ACCENT = (0.93, 0.49, 0.12)
GREY = (0.35, 0.35, 0.35)
GREY_LIGHT = (0.92, 0.92, 0.92)
GREEN = (0.15, 0.45, 0.30)
PURPLE = (0.42, 0.20, 0.55)
RED_PE = (0.65, 0.18, 0.18)
SLATE = (0.25, 0.30, 0.38)
WHITE = (1, 1, 1)
BLACK = (0.08, 0.08, 0.08)

CENT = Decimal("0.01")


# ---------------------------------------------------------------------------
# Datos: proveedores y facturas
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Supplier:
    key: str
    name: str  # nombre comercial (cabecera)
    legal_name: str  # proveedor tal cual aparece en la factura
    address: str
    tax_label: str  # NIF proveedor / VAT ID / RUC...
    tax_id: str
    client_name: str
    client_tax_label: str
    client_tax_id: str
    currency: str  # EUR | USD | PEN | GBP
    style: str  # formato numérico: eu | us | pen | gbp
    tax_name: str  # IVA | IGV | Tax | VAT
    tax_rate: Decimal  # porcentaje
    color: tuple[float, float, float]
    subtitle: str
    lang: str  # es | en
    payment_method: str
    footer: str


@dataclass(frozen=True)
class Spec:
    supplier: Supplier
    filename: str
    number: str
    issue_str: str  # tal cual se imprime en la factura
    due_str: str
    lines: tuple[tuple[str, int, Decimal], ...]  # (descripción, cantidad, precio)


def _d(v: str) -> Decimal:
    return Decimal(v)


SUPPLIERS = {
    "novatech": Supplier(
        key="novatech",
        name="NOVA TECH SL",
        legal_name="Nova Tech SL",
        address="Calle Innovación 12, 28001 Madrid",
        tax_label="NIF proveedor",
        tax_id="B87654321",
        client_name="Taller Hermanos Ruiz",
        client_tax_label="NIF cliente",
        client_tax_id="A12345678",
        currency="EUR",
        style="eu",
        tax_name="IVA",
        tax_rate=Decimal("21"),
        color=NAVY,
        subtitle="Soluciones de software para PYMES  ·  www.novatech.example",
        lang="es",
        payment_method="Transferencia bancaria",
        footer="Nova Tech SL · NIF B87654321 · Gracias por su confianza",
    ),
    "oficina": Supplier(
        key="oficina",
        name="OFICINA TOTAL",
        legal_name="Oficina Total SA",
        address="Av. del Comercio 45, 08001 Barcelona",
        tax_label="NIF",
        tax_id="B11223344",
        client_name="Café Central SL",
        client_tax_label="NIF cliente",
        client_tax_id="B99887766",
        currency="EUR",
        style="eu",
        tax_name="IVA",
        tax_rate=Decimal("21"),
        color=GREEN,
        subtitle="Material de oficina y papelería  ·  pedidos@oficinatotal.example",
        lang="es",
        payment_method="Tarjeta",
        footer="Oficina Total SA · NIF B11223344 · Precios con IVA incluido donde aplica",
    ),
    "bright": Supplier(
        key="bright",
        name="BRIGHT MEDIA LLC",
        legal_name="Bright Media LLC",
        address="120 Creative Ave, Austin, TX",
        tax_label="VAT ID",
        tax_id="US123456789",
        client_name="Greenfield Studios",
        client_tax_label="Tax ID cliente",
        client_tax_id="GB998877665",
        currency="USD",
        style="us",
        tax_name="Tax",
        tax_rate=Decimal("10"),
        color=PURPLE,
        subtitle="Video & motion design studio  ·  hello@brightmedia.example",
        lang="en",
        payment_method="Bank transfer",
        footer="Bright Media LLC · VAT US123456789 · Thank you for your business",
    ),
    "andina": Supplier(
        key="andina",
        name="ANDINA SUMINISTROS SAC",
        legal_name="Andina Suministros SAC",
        address="Av. Colonial 1234, Callao, Lima",
        tax_label="RUC",
        tax_id="20123456789",
        client_name="Minimarket Los Andes EIRL",
        client_tax_label="RUC cliente",
        client_tax_id="10456789012",
        currency="PEN",
        style="pen",
        tax_name="IGV",
        tax_rate=Decimal("18"),
        color=RED_PE,
        subtitle="Suministros de oficina y papelería  ·  ventas@andina.example",
        lang="es",
        payment_method="Transferencia bancaria / Yape",
        footer="Andina Suministros SAC · RUC 20123456789 · Gracias por su compra",
    ),
    "london": Supplier(
        key="london",
        name="LONDON CREATIVE STUDIO",
        legal_name="London Creative Studio Ltd",
        address="14 Baker Street, London",
        tax_label="VAT ID",
        tax_id="GB123456789",
        client_name="Harbour Hotels Ltd",
        client_tax_label="Tax ID cliente",
        client_tax_id="GB987654321",
        currency="GBP",
        style="gbp",
        tax_name="VAT",
        tax_rate=Decimal("20"),
        color=SLATE,
        subtitle="Branding & digital design  ·  hello@londoncreative.example",
        lang="en",
        payment_method="Bank transfer",
        footer="London Creative Studio Ltd · VAT GB123456789 · Thank you for your business",
    ),
}


def _specs() -> list[Spec]:
    s = SUPPLIERS
    return [
        # --- Nova Tech (EUR, IVA 21%) --------------------------------------
        Spec(s["novatech"], "factura_novatech.pdf", "A-2026-0142", "15/01/2026", "14/02/2026", (
            ("Licencias software anual", 10, _d("120.00")),
            ("Soporte técnico mensual", 12, _d("45.00")),
            ("Instalación y configuración", 1, _d("350.00")),
        )),
        Spec(s["novatech"], "factura_novatech_2026-03.pdf", "A-2026-0167", "2026-03-10", "09/04/2026", (
            ("Licencias software anual", 12, _d("120.00")),
            ("Soporte técnico mensual", 12, _d("45.00")),
            ("Instalación y configuración", 2, _d("350.00")),
            ("Capacitación personalizada", 3, _d("85.00")),
        )),
        Spec(s["novatech"], "factura_novatech_2026-05.pdf", "A-2026-0193", "20 de mayo de 2026", "19/06/2026", (
            ("Licencias software anual", 15, _d("120.00")),
            ("Soporte técnico mensual", 12, _d("45.00")),
            ("Hosting cloud anual", 1, _d("480.00")),
            ("Mantenimiento correctivo", 4, _d("95.00")),
            ("Actualización de seguridad", 2, _d("150.00")),
        )),
        # --- Oficina Total (EUR, IVA 21%) -----------------------------------
        Spec(s["oficina"], "factura_oficina_total.pdf", "F-2026-087", "2026-01-22", "21/02/2026", (
            ("Papel A4 caja 10 paquetes", 4, _d("28.50")),
            ("Tóner láser negro", 2, _d("59.99")),
            ("Sillas oficina ergonómicas", 6, _d("89.00")),
        )),
        Spec(s["oficina"], "factura_oficina_total_2026-03.pdf", "F-2026-104", "08/03/2026", "07/04/2026", (
            ("Papel A4 caja 10 paquetes", 6, _d("28.50")),
            ("Tóner láser negro", 3, _d("59.99")),
            ("Carpetas archivadoras (pack)", 10, _d("4.75")),
            ("Bolígrafos caja 100 uds.", 2, _d("12.90")),
        )),
        Spec(s["oficina"], "factura_oficina_total_2026-05.pdf", "F-2026-121", "05/05/2026", "04/06/2026", (
            ("Papel A4 caja 10 paquetes", 8, _d("28.50")),
            ("Sillas oficina ergonómicas", 4, _d("89.00")),
            ("Mesa de oficina 120x60", 2, _d("149.00")),
            ("Archivadores metálicos", 3, _d("39.90")),
            ("Grapadoras y consumibles", 5, _d("9.99")),
        )),
        # --- Bright Media (USD, Tax 10%, EN) --------------------------------
        Spec(s["bright"], "invoice_bright_media.pdf", "INV-2026-3301", "01/20/2026", "02/19/2026", (
            ("Video production hours", 20, _d("150.00")),
            ("Motion graphics package", 1, _d("1250.00")),
            ("Licensed music track", 3, _d("85.50")),
        )),
        Spec(s["bright"], "invoice_bright_media_2026-03.pdf", "INV-2026-3345", "03/14/2026", "04/13/2026", (
            ("Video production hours", 30, _d("150.00")),
            ("Motion graphics package", 2, _d("1250.00")),
            ("Licensed music track", 5, _d("85.50")),
            ("Color grading session", 4, _d("200.00")),
        )),
        Spec(s["bright"], "invoice_bright_media_2026-05.pdf", "INV-2026-3398", "18 May 2026", "17 June 2026", (
            ("Video production hours", 25, _d("150.00")),
            ("Motion graphics package", 1, _d("1250.00")),
            ("Licensed music track", 4, _d("85.50")),
            ("Scriptwriting hours", 10, _d("95.00")),
            ("Subtitle translation", 6, _d("60.00")),
            ("Sound design session", 3, _d("180.00")),
        )),
        # --- Andina Suministros (PEN, IGV 18%) ------------------------------
        Spec(s["andina"], "factura_andina_2026-01.pdf", "F001-0000123", "18/01/2026", "17/02/2026", (
            ("Papel bond A4 millar", 20, _d("18.50")),
            ("Tinta impresora Epson pack", 6, _d("85.00")),
            ("Cuadernos universitarios", 50, _d("6.50")),
            ("Lapiceros caja x50", 10, _d("22.00")),
        )),
        Spec(s["andina"], "factura_andina_2026-03.pdf", "F001-0000145", "2026-03-15", "14/04/2026", (
            ("Papel bond A4 millar", 30, _d("18.50")),
            ("Archivadores de palanca", 40, _d("9.90")),
            ("Tinta impresora Epson pack", 4, _d("85.00")),
            ("Grapas 26/6 caja x1000", 15, _d("3.50")),
            ("Engrapadores metálicos", 8, _d("14.90")),
        )),
        Spec(s["andina"], "factura_andina_2026-05.pdf", "F001-0000168", "10 de mayo de 2026", "09/06/2026", (
            ("Papel bond A4 millar", 25, _d("18.50")),
            ("Toner láser HP 26A", 5, _d("210.00")),
            ("Cuadernos universitarios", 30, _d("6.50")),
        )),
        # --- London Creative (GBP, VAT 20%, EN) ------------------------------
        Spec(s["london"], "invoice_london_2026-01.pdf", "INV-2026-101", "2026-01-19", "18 February 2026", (
            ("Brand identity package", 1, _d("1800.00")),
            ("Website design (5 pages)", 1, _d("2400.00")),
            ("Photography session half day", 2, _d("350.00")),
        )),
        Spec(s["london"], "invoice_london_2026-03.pdf", "INV-2026-118", "16/03/2026", "15/04/2026", (
            ("Website design (5 pages)", 1, _d("2400.00")),
            ("SEO audit and setup", 1, _d("650.00")),
            ("Copywriting hours", 12, _d("75.00")),
            ("Photography session half day", 1, _d("350.00")),
        )),
        Spec(s["london"], "invoice_london_2026-05.pdf", "INV-2026-134", "09 May 2026", "08 June 2026", (
            ("Brand identity package", 1, _d("1800.00")),
            ("Social media content pack", 4, _d("420.00")),
            ("Video testimonial edit", 2, _d("550.00")),
            ("SEO audit and setup", 1, _d("650.00")),
        )),
    ]


# ---------------------------------------------------------------------------
# Formato de importes según moneda/estilo
# ---------------------------------------------------------------------------


def _fmt_us(v: Decimal) -> str:
    return f"{v:,.2f}"  # 1,234.56


def _fmt_eu(v: Decimal) -> str:
    return _fmt_us(v).replace(",", "§").replace(".", ",").replace("§", ".")  # 1.234,56


def _fmt_plain(v: Decimal, style: str) -> str:
    """Importe para la tabla (sin símbolo salvo USD/GBP/PEN compactos)."""
    if style == "eu":
        return _fmt_eu(v)
    if style == "us":
        return f"${_fmt_us(v)}"
    if style == "pen":
        return f"S/ {_fmt_us(v)}"
    return f"£{_fmt_us(v)}"  # gbp


def _fmt_total(v: Decimal, style: str) -> str:
    """Importe para la caja de totales (con símbolo de moneda)."""
    if style == "eu":
        return f"{_fmt_eu(v)} €"
    return _fmt_plain(v, style)


# ---------------------------------------------------------------------------
# Dibujo del PDF
# ---------------------------------------------------------------------------


def _save(doc: fitz.Document, name: str) -> Path:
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


def _items_table(page, headers: list[str], rows: list[tuple[str, str, str, str]], y: int, color=NAVY) -> int:
    """Tabla con cabecera de color, filas alternas y columnas alineadas."""
    x0, x1 = 40, W - 40
    col_x = [40, 300, 380, 460]  # descripción, cantidad, precio, importe
    row_h = 24
    page.draw_rect(fitz.Rect(x0, y - 16, x1, y + 8), color=color, fill=color)
    for j, h in enumerate(headers):
        x = col_x[j] if j < 2 else col_x[j] + 95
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
    page.draw_line(fitz.Point(x0, y + 10), fitz.Point(x1, y + 10), color=color, width=1.2)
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
        _text(page, x1 - 95, yy, value, size=12 if is_total else 10,
              font="hebo" if is_total else "helv", color=color if is_total else BLACK)
        if is_total:
            page.draw_line(fitz.Point(x0 + 10, yy - 14), fitz.Point(x1 - 10, yy - 14), color=color, width=1.4)
    return y + len(lines) * 22 + 30


def _footer(page, text: str) -> None:
    page.draw_line(fitz.Point(40, H - 55), fitz.Point(W - 40, H - 55), color=GREY_LIGHT, width=1)
    _text(page, 40, H - 38, text, size=8, color=GREY)


# ---------------------------------------------------------------------------
# Generación de una factura
# ---------------------------------------------------------------------------


def _render(spec: Spec) -> Path:
    sup = spec.supplier
    doc = fitz.open()
    page = doc.new_page(width=W, height=H)
    _header_band(page, sup.name, sup.subtitle, sup.color)

    if sup.lang == "es":
        left = [f"Proveedor: {sup.legal_name}", sup.address, f"{sup.tax_label}: {sup.tax_id}"]
        right = [
            f"Factura Nº: {spec.number}",
            f"Fecha de emisión: {spec.issue_str}",
            f"Fecha de vencimiento: {spec.due_str}",
            f"Cliente: {sup.client_name}",
            f"{sup.client_tax_label}: {sup.client_tax_id}",
        ]
        headers = ["Descripción", "Cantidad", "Precio", "Importe"]
        total_label = "TOTAL A PAGAR"
        pay_label = "Método de pago"
    else:
        left = [f"Supplier: {sup.legal_name}", sup.address, f"{sup.tax_label}: {sup.tax_id}"]
        right = [
            f"Invoice Number: {spec.number}",
            f"Issue date: {spec.issue_str}",
            f"Due date: {spec.due_str}",
            f"Client: {sup.client_name}",
            f"{sup.client_tax_label}: {sup.client_tax_id}",
        ]
        headers = ["Description", "Quantity", "Price", "Amount"]
        total_label = "Total"
        pay_label = "Payment method"

    y = _meta_block(page, left, right)

    rows: list[tuple[str, str, str, str]] = []
    subtotal = Decimal("0")
    for desc, qty, price in spec.lines:
        amount = (Decimal(qty) * price).quantize(CENT, rounding=ROUND_HALF_UP)
        subtotal += amount
        rows.append((desc, str(qty), _fmt_plain(price, sup.style), _fmt_plain(amount, sup.style)))

    y = _items_table(page, headers, rows, y, color=sup.color)

    tax_amount = (subtotal * sup.tax_rate / Decimal("100")).quantize(CENT, rounding=ROUND_HALF_UP)
    total = subtotal + tax_amount
    rate_str = format(sup.tax_rate.normalize(), "f") if sup.tax_rate == sup.tax_rate.to_integral() else str(sup.tax_rate)
    y = _totals_box(
        page,
        [
            ("Subtotal", _fmt_total(subtotal, sup.style)),
            (f"{sup.tax_name} ({rate_str}%)", _fmt_total(tax_amount, sup.style)),
            (total_label, _fmt_total(total, sup.style)),
        ],
        y,
        color=sup.color,
    )
    _text(page, 40, y + 6, f"{pay_label}: {sup.payment_method}", size=10, color=GREY)
    _footer(page, sup.footer)
    return _save(doc, spec.filename)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    # Limpiar PDFs anteriores para no mezclar demos (3 antiguas + 15 nuevas).
    for old in OUT.glob("*.pdf"):
        old.unlink()
    specs = _specs()
    assert len(specs) == 15, f"Se esperaban 15 facturas, hay {len(specs)}"
    for spec in specs:
        assert 3 <= len(spec.lines) <= 6, f"{spec.filename}: líneas fuera de rango"
        print(f"Creado: {_render(spec)}")
    print(f"Total: {len(specs)} facturas en {OUT}")


if __name__ == "__main__":
    main()
