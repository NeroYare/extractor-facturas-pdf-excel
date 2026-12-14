"""Tests de integración: PDF -> extracción -> Excel."""

from pathlib import Path

import fitz
import pytest
from openpyxl import load_workbook

from invoice_extractor import extract_invoice
from invoice_extractor.excel_exporter import export_to_excel


@pytest.fixture()
def sample_pdf(tmp_path: Path) -> Path:
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    y = 80
    for line in [
        "Factura Nº: T-001",
        "Fecha de emisión: 01/01/2026",
        "Proveedor: Empresa Test SL",
        "NIF proveedor: B00000001",
        "Cliente: Cliente Test",
        "Servicio de consultoría                 2      500,00     1000,00",
        "Subtotal: 1.000,00 €",
        "IVA (21%): 210,00 €",
        "TOTAL A PAGAR: 1.210,00 €",
    ]:
        page.insert_text((36, y), line, fontsize=11, fontname="helv")
        y += 22
    path = tmp_path / "factura_test.pdf"
    doc.save(path)
    doc.close()
    return path


def test_extract_invoice_from_pdf(sample_pdf):
    inv = extract_invoice(sample_pdf)
    assert inv.invoice_number == "T-001"
    assert inv.supplier_name == "Empresa Test SL"
    assert float(inv.total) == 1210.00
    assert inv.is_valid


def test_export_to_excel(sample_pdf, tmp_path):
    inv = extract_invoice(sample_pdf)
    out = export_to_excel([inv], tmp_path / "salida.xlsx")
    assert out.exists()

    wb = load_workbook(out)
    assert wb.sheetnames == ["Resumen", "Facturas", "Detalle"]
    ws = wb["Facturas"]
    assert ws["B2"].value == "T-001"
    assert float(ws["L2"].value) == 1210.00
    assert wb["Detalle"].max_row == 2  # cabecera + 1 línea
