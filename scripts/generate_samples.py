"""Genera 3 facturas PDF de ejemplo con estilos distintos.

Sirven para probar el extractor tal y como lo haría un cliente real:
cada emisor usa su propio diseño, pero el texto se extrae igual.

Ejecutar:  py -m scripts.generate_samples   (o doble clic / python script)
"""

from __future__ import annotations

from pathlib import Path

import fitz  # PyMuPDF

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "samples" / "pdfs"


def _save(doc: fitz.Document, name: str) -> Path:
    OUT.mkdir(parents=True, exist_ok=True)
    path = OUT / name
    doc.save(path)
    doc.close()
    return path


def _header(page: fitz.Page, title: str, accent: tuple[float, float, float]) -> None:
    page.draw_rect(fitz.Rect(0, 0, page.rect.width, 64), color=accent, fill=accent)
    page.insert_text((36, 40), title, fontsize=20, fontname="hebo", color=(1, 1, 1))


def sample_tech() -> Path:
    """Estilo corporativo azul, formato europeo 1.234,56."""
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    _header(page, "NOVA TECH SL", (0.12, 0.22, 0.39))
    y = 100
    for line in [
        "Factura Nº: A-2026-0142",
        "Fecha de emisión: 12/03/2026",
        "Fecha de vencimiento: 11/04/2026",
        "Proveedor: Nova Tech SL",
        "NIF proveedor: B87654321",
        "Cliente: Taller Hermanos Ruiz",
        "NIF cliente: A12345678",
        "",
        "Descripción                          Cantidad    Precio    Importe",
        "Licencias software anual                 10      120,00     1200,00",
        "Soporte técnico mensual                  12       45,00      540,00",
        "Instalación y configuración               1      350,00      350,00",
        "",
        "Subtotal: 2.090,00 €",
        "IVA (21%): 438,90 €",
        "TOTAL A PAGAR: 2.528,90 €",
        "",
        "Método de pago: Transferencia bancaria",
    ]:
        page.insert_text((36, y), line, fontsize=11, fontname="helv")
        y += 22
    return _save(doc, "factura_novatech.pdf")


def sample_office() -> Path:
    """Estilo minimalista verde, formato con símbolo antes de la cifra."""
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    _header(page, "OFICINA TOTAL", (0.15, 0.45, 0.30))
    y = 100
    for line in [
        "Factura: F-2026-087",
        "Fecha: 2026-04-02",
        "Proveedor: Oficina Total SA",
        "NIF: B11223344",
        "Cliente: Café Central SL",
        "NIF cliente: B99887766",
        "",
        "Descripción                          Cantidad    Precio    Importe",
        "Papel A4 caja 10 paquetes                 4       28,50      114,00",
        "Tóner láser negro                         2       59,99      119,98",
        "Sillas oficina ergonómicas                6       89,00      534,00",
        "",
        "Subtotal: $767.98",
        "IVA (21%): $161.28",
        "Total: $929.26",
        "",
        "Método de pago: Tarjeta",
    ]:
        page.insert_text((36, y), line, fontsize=11, fontname="helv")
        y += 22
    return _save(doc, "factura_oficina_total.pdf")


def sample_english() -> Path:
    """Estilo en inglés con formato americano 1,234.56."""
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    _header(page, "BRIGHT MEDIA LLC", (0.55, 0.25, 0.55))
    y = 100
    for line in [
        "Invoice Number: INV-2026-3301",
        "Issue date: 05/18/2026",
        "Due date: 06/17/2026",
        "Supplier: Bright Media LLC",
        "VAT ID: US123456789",
        "Client: Greenfield Studios",
        "Tax ID cliente: GB998877665",
        "",
        "Description                          Quantity    Price    Amount",
        "Video production hours                   20     $150.00   $3,000.00",
        "Motion graphics package                   1   $1,250.00   $1,250.00",
        "Licensed music track                      3      $85.50     $256.50",
        "",
        "Subtotal: $4,506.50",
        "Tax (10%): $450.65",
        "Total: $4,957.15",
        "Payment method: Bank transfer",
    ]:
        page.insert_text((36, y), line, fontsize=11, fontname="helv")
        y += 22
    return _save(doc, "invoice_bright_media.pdf")


def main() -> None:
    for fn in (sample_tech, sample_office, sample_english):
        print(f"Creado: {fn()}")


if __name__ == "__main__":
    main()
