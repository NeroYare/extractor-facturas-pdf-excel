"""Tests del parser: importes, fechas y extracción completa."""

from decimal import Decimal

from invoice_extractor.parser import parse_amount, parse_date, parse_invoice_text

SAMPLE_ES = """\
Factura Nº: A-2026-0142
Fecha de emisión: 12/03/2026
Fecha de vencimiento: 11/04/2026
Proveedor: Nova Tech SL
NIF proveedor: B87654321
Cliente: Taller Hermanos Ruiz
NIF cliente: A12345678

Descripción                          Cantidad    Precio    Importe
Licencias software anual                 10      120,00     1200,00
Soporte técnico mensual                  12       45,00      540,00

Subtotal: 1.740,00 €
IVA (21%): 365,40 €
TOTAL A PAGAR: 2.105,40 €
Método de pago: Transferencia bancaria
"""

SAMPLE_EN = """\
Invoice Number: INV-2026-3301
Issue date: 05/18/2026
Due date: 06/17/2026
Supplier: Bright Media LLC
VAT ID: US123456789
Client: Greenfield Studios

Description                          Quantity    Price    Amount
Video production hours                   20     $150.00   $3,000.00

Subtotal: $3,000.00
Tax (10%): $300.00
Total: $3,300.00
Payment method: Bank transfer
"""


def test_parse_amount_european():
    assert parse_amount("1.234,56") == Decimal("1234.56")
    assert parse_amount("1200,00") == Decimal("1200.00")
    assert parse_amount("2.090,00 €") == Decimal("2090.00")


def test_parse_amount_american():
    assert parse_amount("$3,000.00") == Decimal("3000.00")
    assert parse_amount("1,234.56") == Decimal("1234.56")


def test_parse_amount_thousands_only():
    assert parse_amount("1,234") == Decimal("1234")


def test_parse_date_formats():
    assert parse_date("12/03/2026").isoformat() == "2026-03-12"
    assert parse_date("2026-04-02").isoformat() == "2026-04-02"
    assert parse_date("12 de enero de 2026").isoformat() == "2026-01-12"


def test_parse_invoice_spanish():
    inv = parse_invoice_text(SAMPLE_ES, source_file="factura_novatech.pdf")
    assert inv.invoice_number == "A-2026-0142"
    assert inv.issue_date.isoformat() == "2026-03-12"
    assert inv.supplier_name == "Nova Tech SL"
    assert inv.supplier_tax_id == "B87654321"
    assert inv.client_name == "Taller Hermanos Ruiz"
    assert inv.subtotal == Decimal("1740.00")
    assert inv.tax_amount == Decimal("365.40")
    assert inv.tax_rate == Decimal("21")
    assert inv.total == Decimal("2105.40")
    assert inv.currency == "EUR"
    assert len(inv.line_items) == 2
    assert inv.is_valid


def test_parse_invoice_english():
    inv = parse_invoice_text(SAMPLE_EN, source_file="invoice_bright_media.pdf")
    assert inv.invoice_number == "INV-2026-3301"
    assert inv.supplier_name == "Bright Media LLC"
    assert inv.total == Decimal("3300.00")
    assert inv.currency == "USD"
    assert inv.is_valid


def test_empty_text_is_invalid():
    inv = parse_invoice_text("", source_file="vacio.pdf")
    assert not inv.is_valid
    assert inv.warnings
