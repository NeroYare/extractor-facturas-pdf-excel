"""Exportador de facturas a Excel con openpyxl.

Libro resultante:
    Facturas      -> una fila por factura (vista contable)
    Detalle       -> una fila por línea de producto/servicio
    Resumen       -> KPIs: nº facturas, válidas, total, por proveedor...

Diseño: cabecera corporativa, filtros, anchos ajustados, formatos
numéricos y de fecha reales de Excel (no texto).
"""

from __future__ import annotations

from collections import Counter
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .models import Invoice

# Paleta sobria y profesional (azul pizarra + acento).
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="1F3864", size=16)
SUBTITLE_FONT = Font(name="Calibri", color="595959", size=10)
ACCENT_FILL = PatternFill("solid", fgColor="D9E2F3")
WARN_FILL = PatternFill("solid", fgColor="FCE4E4")
MONEY_FMT = '#,##0.00'
PCT_FMT = '0.00"%"'
DATE_FMT = "dd/mm/yyyy"


def export_to_excel(invoices: list[Invoice], output_path: str | Path) -> Path:
    """Escribe el libro Excel y devuelve la ruta creada."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    _write_invoices_sheet(wb.active, invoices)
    _write_detail_sheet(wb.create_sheet("Detalle"), invoices)
    _write_summary_sheet(wb.create_sheet("Resumen"), invoices)
    wb.properties.creator = "Extractor de Facturas PDF a Excel"
    wb.properties.title = "Facturas extraídas"
    wb.save(out)
    return out


# ---------------------------------------------------------------------------
# Hojas
# ---------------------------------------------------------------------------


def _write_invoices_sheet(ws, invoices: list[Invoice]) -> None:
    ws.title = "Facturas"
    headers = [
        "Archivo", "Nº Factura", "Fecha emisión", "Fecha vencimiento",
        "Proveedor", "NIF proveedor", "Cliente", "NIF cliente",
        "Subtotal", "Imp. %", "Impuesto", "Total", "Moneda",
        "Método de pago", "Confianza", "Estado", "Avisos",
    ]
    ws.append(headers)
    _style_header(ws, len(headers))

    for inv in invoices:
        ws.append([
            inv.source_file,
            inv.invoice_number,
            inv.issue_date,
            inv.due_date,
            inv.supplier_name,
            inv.supplier_tax_id,
            inv.client_name,
            inv.client_tax_id,
            float(inv.subtotal) if inv.subtotal else None,
            float(inv.tax_rate) if inv.tax_rate is not None else None,
            float(inv.tax_amount) if inv.tax_amount else None,
            float(inv.total) if inv.total else None,
            inv.currency,
            inv.payment_method,
            round(inv.confidence, 2),
            "Válida" if inv.is_valid else "Revisar",
            "; ".join(inv.warnings),
        ])

    _format_money_columns(ws, cols={9, 11, 12})
    _format_percent_column(ws, col=10)
    _format_date_columns(ws, cols={3, 4})
    _auto_width(ws, max_width=42)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"

    # Resaltar en rojo las filas que necesitan revisión.
    last_row = ws.max_row
    ws.conditional_formatting.add(
        f"A2:Q{last_row}",
        FormulaRule(formula=['$P2="Revisar"'], fill=WARN_FILL),
    )
    # Totales en negrita.
    for row in ws.iter_rows(min_row=2, max_col=12, max_row=last_row):
        row[11].font = Font(name="Calibri", bold=True)


def _write_detail_sheet(ws, invoices: list[Invoice]) -> None:
    ws.title = "Detalle"
    headers = [
        "Archivo", "Nº Factura", "Proveedor", "Fecha emisión",
        "Descripción", "Cantidad", "Precio unitario", "Importe", "Moneda",
    ]
    ws.append(headers)
    _style_header(ws, len(headers))

    for inv in invoices:
        for li in inv.line_items:
            ws.append([
                inv.source_file,
                inv.invoice_number,
                inv.supplier_name,
                inv.issue_date,
                li.description,
                float(li.quantity),
                float(li.unit_price),
                float(li.amount),
                inv.currency,
            ])

    _format_money_columns(ws, cols={7, 8})
    _format_date_columns(ws, cols={4})
    _auto_width(ws, max_width=48)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"


def _write_summary_sheet(ws, invoices: list[Invoice]) -> None:
    ws.title = "Resumen"
    valid = [i for i in invoices if i.is_valid]
    total_amount = sum((i.total for i in invoices), Decimal("0"))
    valid_amount = sum((i.total for i in valid), Decimal("0"))
    by_supplier: Counter[str] = Counter()
    for inv in invoices:
        if inv.supplier_name:
            by_supplier[inv.supplier_name] += inv.total

    ws["A1"] = "Extractor de Facturas PDF a Excel — Resumen"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Generado automáticamente a partir de los PDFs procesados."
    ws["A2"].font = SUBTITLE_FONT

    rows = [
        ("Facturas procesadas", len(invoices)),
        ("Facturas válidas", len(valid)),
        ("Facturas a revisar", len(invoices) - len(valid)),
        ("Importe total (todas)", float(total_amount)),
        ("Importe total (válidas)", float(valid_amount)),
        ("Confianza media", round(sum(i.confidence for i in invoices) / len(invoices), 2) if invoices else 0),
    ]
    row = 4
    for label, value in rows:
        ws.cell(row=row, column=1, value=label).font = Font(name="Calibri", bold=True, color="1F3864")
        cell = ws.cell(row=row, column=2, value=value)
        if "Importe" in label:
            cell.number_format = MONEY_FMT
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="Total por proveedor").font = Font(name="Calibri", bold=True, color="1F3864", size=12)
    row += 1
    for col, title in enumerate(["Proveedor", "Total"], start=1):
        c = ws.cell(row=row, column=col, value=title)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center")
    row += 1
    for supplier, amount in by_supplier.most_common():
        ws.cell(row=row, column=1, value=supplier)
        c = ws.cell(row=row, column=2, value=float(amount))
        c.number_format = MONEY_FMT
        row += 1

    _auto_width(ws, max_width=55)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1


# ---------------------------------------------------------------------------
# Helpers de estilo
# ---------------------------------------------------------------------------


def _style_header(ws, n_cols: int) -> None:
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30


def _format_money_columns(ws, cols: set[int]) -> None:
    for row in ws.iter_rows(min_row=2, max_col=ws.max_column):
        for col in cols:
            if col <= ws.max_column:
                row[col - 1].number_format = MONEY_FMT


def _format_percent_column(ws, col: int) -> None:
    for row in ws.iter_rows(min_row=2, min_col=col, max_col=col):
        row[0].number_format = PCT_FMT


def _format_date_columns(ws, cols: set[int]) -> None:
    for row in ws.iter_rows(min_row=2, max_col=ws.max_column):
        for col in cols:
            cell = row[col - 1]
            if isinstance(cell.value, date):
                cell.number_format = DATE_FMT


def _auto_width(ws, max_width: int = 42) -> None:
    for col in range(1, ws.max_column + 1):
        letter = get_column_letter(col)
        width = 10
        for cell in ws[f"{letter}1:{letter}{ws.max_row}"]:
            for c in cell:
                if c.value is not None:
                    width = max(width, min(len(str(c.value)) + 2, max_width))
        ws.column_dimensions[letter].width = width
