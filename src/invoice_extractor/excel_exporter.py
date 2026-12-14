"""Exportador de facturas a Excel con openpyxl.

Libro resultante (orden pensado para portafolio):
    Resumen       -> dashboard: KPIs, gráfico por proveedor, top facturas
    Facturas      -> una fila por factura (vista contable)
    Detalle       -> una fila por línea de producto/servicio

Diseño: paleta azul pizarra corporativa, tarjetas KPI, gráfico de barras,
bandas alternas, filtros, formatos numéricos/de fecha reales y vistas
congeladas. Todo el estilo se genera con openpyxl (sin imágenes externas).
"""

from __future__ import annotations

from collections import Counter
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.fill import PatternFillProperties, ColorChoice
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .models import Invoice

# --- Paleta corporativa -----------------------------------------------------
NAVY = "1F3864"
NAVY_LIGHT = "2E5596"
ACCENT = "ED7D31"
GREY_DARK = "404040"
GREY_MID = "808080"
GREY_BG = "F2F2F2"
BLUE_PALE = "D9E2F3"
GREEN_OK = "E2EFDA"
GREEN_FONT = "375623"
RED_PALE = "FCE4E4"
RED_FONT = "9C0006"
WHITE = "FFFFFF"

HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(name="Calibri", bold=True, color=WHITE, size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=18)
SUBTITLE_FONT = Font(name="Calibri", color=GREY_MID, size=10)
KPI_LABEL_FONT = Font(name="Calibri", bold=True, color=GREY_MID, size=10)
KPI_VALUE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=16)
KPI_SUB_FONT = Font(name="Calibri", color=GREY_MID, size=9)
SECTION_FONT = Font(name="Calibri", bold=True, color=NAVY, size=13)
BAND_FILL = PatternFill("solid", fgColor="F7F9FC")
WARN_FILL = PatternFill("solid", fgColor=RED_PALE)
OK_FILL = PatternFill("solid", fgColor=GREEN_OK)
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
MONEY_FMT = '#,##0.00'
MONEY_EUR_FMT = '#,##0.00" €"'
PCT_FMT = '0.00"%"'
DATE_FMT = "dd/mm/yyyy"


def export_to_excel(invoices: list[Invoice], output_path: str | Path) -> Path:
    """Escribe el libro Excel y devuelve la ruta creada."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws_summary = wb.active
    _write_summary_sheet(ws_summary, invoices)
    _write_invoices_sheet(wb.create_sheet("Facturas"), invoices)
    _write_detail_sheet(wb.create_sheet("Detalle"), invoices)
    wb.active = wb["Resumen"]
    wb.properties.creator = "Extractor de Facturas PDF a Excel"
    wb.properties.title = "Facturas extraídas"
    wb.save(out)
    return out


# ---------------------------------------------------------------------------
# Resumen / Dashboard (primera hoja: impacto inmediato)
# ---------------------------------------------------------------------------


def _write_summary_sheet(ws, invoices: list[Invoice]) -> None:
    ws.title = "Resumen"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_options.horizontalCentered = True
    ws.sheet_view.showGridLines = False

    valid = [i for i in invoices if i.is_valid]
    total_amount = sum((i.total for i in invoices), Decimal("0"))
    valid_amount = sum((i.total for i in valid), Decimal("0"))
    avg_conf = (
        sum(i.confidence for i in invoices) / len(invoices) if invoices else 0.0
    )
    by_supplier: Counter[str] = Counter()
    for inv in invoices:
        if inv.supplier_name:
            by_supplier[inv.supplier_name] += inv.total

    # Desglose por moneda: nunca sumar monedas distintas en un solo KPI.
    by_currency: Counter[str] = Counter()
    count_by_currency: Counter[str] = Counter()
    for inv in invoices:
        by_currency[inv.currency] += inv.total
        count_by_currency[inv.currency] += 1

    # Anchos para un dashboard de 8 columnas (A:H).
    widths = {"A": 4, "B": 22, "C": 22, "D": 22, "E": 22, "F": 4, "G": 30, "H": 20}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    # --- Cabecera -----------------------------------------------------------
    ws.merge_cells("A1:H1")
    c = ws["A1"]
    c.value = "🧾  Extractor de Facturas PDF a Excel"
    c.font = TITLE_FONT
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:H2")
    c = ws["A2"]
    c.value = (
        "Dashboard automático generado tras extraer los datos de tus PDFs · "
        "Python + PyMuPDF + openpyxl"
    )
    c.font = SUBTITLE_FONT
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18

    # Línea decorativa naranja.
    ws.merge_cells("A3:H3")
    ws["A3"].fill = PatternFill("solid", fgColor=ACCENT)
    ws.row_dimensions[3].height = 6

    # --- Tarjetas KPI (B4:E5) -------------------------------------------------
    if by_currency:
        currency_sub = " · ".join(
            f"{cur} {float(amt):,.2f}" for cur, amt in by_currency.most_common()
        )
    else:
        currency_sub = "sin datos"
    kpis = [
        ("FACTURAS PROCESADAS", len(invoices), f"{len(valid)} válidas"),
        ("IMPORTE TOTAL", float(total_amount), currency_sub),
        ("A REVISAR", len(invoices) - len(valid), "requieren atención"),
        ("CONFIANZA MEDIA", round(avg_conf * 100, 1), "% de campos OK"),
    ]
    col_letters = ["B", "C", "D", "E"]
    for idx, (label, value, sub) in enumerate(kpis):
        col = col_letters[idx]
        # Fondo de la tarjeta (2 filas).
        for r in (4, 5):
            cell = ws[f"{col}{r}"]
            cell.fill = PatternFill("solid", fgColor=WHITE)
            cell.border = Border(
                left=Side(style="medium", color=ACCENT if idx == 1 else NAVY_LIGHT),
                right=Side(style="thin", color="D9D9D9"),
                top=Side(style="thin", color="D9D9D9"),
                bottom=Side(style="thin", color="D9D9D9"),
            )
        lab = ws[f"{col}4"]
        lab.value = label
        lab.font = KPI_LABEL_FONT
        lab.alignment = Alignment(horizontal="center", vertical="bottom")
        val = ws[f"{col}5"]
        val.value = value
        val.font = KPI_VALUE_FONT
        val.alignment = Alignment(horizontal="center", vertical="top")
        if label == "IMPORTE TOTAL":
            val.number_format = MONEY_EUR_FMT
        if label == "CONFIANZA MEDIA":
            val.number_format = '0.0"%"'
        # Subtítulo bajo la tarjeta.
        sub_cell = ws[f"{col}6"]
        sub_cell.value = sub
        sub_cell.font = KPI_SUB_FONT
        sub_cell.alignment = Alignment(horizontal="center")
    ws.row_dimensions[4].height = 16
    ws.row_dimensions[5].height = 26
    ws.row_dimensions[6].height = 14

    # --- Tabla: total por proveedor (G4:H...) ---------------------------------
    ws["G4"] = "TOTAL POR PROVEEDOR"
    ws["G4"].font = SECTION_FONT
    ws["G5"] = "Proveedor"
    ws["H5"] = "Total"
    for col in ("G", "H"):
        cell = ws[f"{col}5"]
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[5].height = 26

    row = 6
    for supplier, amount in by_supplier.most_common():
        ws.cell(row=row, column=7, value=supplier)
        c = ws.cell(row=row, column=8, value=float(amount))
        c.number_format = MONEY_FMT
        for col in (7, 8):
            cell = ws.cell(row=row, column=col)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if row % 2 == 0:
                cell.fill = BAND_FILL
        row += 1
    # Fila de total.
    ws.cell(row=row, column=7, value="TOTAL").font = Font(
        name="Calibri", bold=True, color=NAVY
    )
    tot = ws.cell(row=row, column=8, value=float(total_amount))
    tot.number_format = MONEY_FMT
    tot.font = Font(name="Calibri", bold=True, color=NAVY)
    for col in (7, 8):
        ws.cell(row=row, column=col).fill = PatternFill("solid", fgColor=BLUE_PALE)
        ws.cell(row=row, column=col).border = THIN_BORDER

    # --- Tabla: desglose por moneda (bajo proveedores) -------------------------
    row += 2
    ws.cell(row=row, column=7, value="DESGLOSE POR MONEDA").font = SECTION_FONT
    row += 1
    for col, title in ((7, "Moneda"), (8, "Total")):
        cell = ws.cell(row=row, column=col, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
    row += 1
    currency_start = row
    for currency, amount in by_currency.most_common():
        ws.cell(row=row, column=7, value=f"{currency} ({count_by_currency[currency]} fact.)")
        c = ws.cell(row=row, column=8, value=float(amount))
        c.number_format = MONEY_FMT
        for col in (7, 8):
            cell = ws.cell(row=row, column=col)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if row % 2 == 0:
                cell.fill = BAND_FILL
        row += 1

    # --- Tabla: facturas más altas (B8:E...) ----------------------------------
    ws.merge_cells("B8:E8")
    ws["B8"] = "🏆  FACTURAS DE MAYOR IMPORTE"
    ws["B8"].font = SECTION_FONT
    headers = ["Nº Factura", "Proveedor", "Fecha", "Total"]
    for i, h in enumerate(headers):
        cell = ws.cell(row=9, column=2 + i, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[9].height = 22

    top = sorted(invoices, key=lambda x: x.total, reverse=True)[:5]
    row = 10
    for inv in top:
        ws.cell(row=row, column=2, value=inv.invoice_number or "—")
        ws.cell(row=row, column=3, value=inv.supplier_name or "—")
        dcell = ws.cell(row=row, column=4, value=inv.issue_date)
        if isinstance(inv.issue_date, date):
            dcell.number_format = DATE_FMT
        tcell = ws.cell(row=row, column=5, value=float(inv.total))
        tcell.number_format = MONEY_FMT
        tcell.font = Font(name="Calibri", bold=True, color=NAVY)
        for col in range(2, 6):
            cell = ws.cell(row=row, column=col)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if row % 2 == 0:
                cell.fill = BAND_FILL
        ws.row_dimensions[row].height = 18
        row += 1

    # --- Gráfico de barras por proveedor (openpyxl) ---------------------------
    if by_supplier:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Importe total por proveedor"
        chart.y_axis.title = "Total (según moneda de cada factura)"
        chart.x_axis.title = None
        chart.height = 7.2
        chart.width = 13.5
        chart.legend = None
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showVal = True
        chart.dataLabels.showCatName = False
        data = Reference(ws, min_col=8, min_row=5, max_row=5 + len(by_supplier))
        cats = Reference(ws, min_col=7, min_row=6, max_row=5 + len(by_supplier))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.shape = 4
        # Color de barras corporativo.
        try:
            chart.series[0].graphicalProperties.solidFill = NAVY_LIGHT
            chart.series[0].graphicalProperties.line.solidFill = NAVY
        except Exception:
            pass
        ws.add_chart(chart, "B16")

    # --- Gráfico de barras por moneda -----------------------------------------
    if by_currency:
        chart2 = BarChart()
        chart2.type = "col"
        chart2.style = 10
        chart2.title = "Importe total por moneda"
        chart2.y_axis.title = "Total"
        chart2.x_axis.title = None
        chart2.height = 7.2
        chart2.width = 13.5
        chart2.legend = None
        chart2.dataLabels = DataLabelList()
        chart2.dataLabels.showVal = True
        chart2.dataLabels.showCatName = False
        data2 = Reference(ws, min_col=8, min_row=currency_start - 1, max_row=currency_start - 1 + len(by_currency))
        cats2 = Reference(ws, min_col=7, min_row=currency_start, max_row=currency_start - 1 + len(by_currency))
        chart2.add_data(data2, titles_from_data=True)
        chart2.set_categories(cats2)
        chart2.shape = 4
        try:
            chart2.series[0].graphicalProperties.solidFill = ACCENT
            chart2.series[0].graphicalProperties.line.solidFill = NAVY
        except Exception:
            pass
        ws.add_chart(chart2, "B32")

    # --- Pie -------------------------------------------------------------------
    ws.merge_cells("A48:H48")
    ws["A48"] = (
        "Generado automáticamente · Hojas: Resumen (este dashboard) · "
        "Facturas (vista contable) · Detalle (líneas por factura)"
    )
    ws["A48"].font = Font(name="Calibri", italic=True, color=GREY_MID, size=9)
    ws["A48"].alignment = Alignment(horizontal="center")


# ---------------------------------------------------------------------------
# Facturas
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

    # Bandas alternas + bordes.
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 20
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if r % 2 == 0:
                cell.fill = BAND_FILL
        # Total en negrita azul.
        tot = ws.cell(row=r, column=12)
        tot.font = Font(name="Calibri", bold=True, color=NAVY, size=11)
        tot.alignment = Alignment(horizontal="right", vertical="center")
        # Estado con pastilla de color.
        est = ws.cell(row=r, column=16)
        if est.value == "Válida":
            est.fill = OK_FILL
            est.font = Font(name="Calibri", bold=True, color=GREEN_FONT)
        else:
            est.fill = WARN_FILL
            est.font = Font(name="Calibri", bold=True, color=RED_FONT)
        est.alignment = Alignment(horizontal="center", vertical="center")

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
    ws.sheet_view.showGridLines = False

    last_row = ws.max_row
    ws.conditional_formatting.add(
        f"A2:Q{last_row}",
        FormulaRule(formula=['$P2="Revisar"'], fill=WARN_FILL),
    )


# ---------------------------------------------------------------------------
# Detalle
# ---------------------------------------------------------------------------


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

    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 20
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if r % 2 == 0:
                cell.fill = BAND_FILL
        imp = ws.cell(row=r, column=8)
        imp.font = Font(name="Calibri", bold=True, color=NAVY)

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
    ws.sheet_view.showGridLines = False


# ---------------------------------------------------------------------------
# Helpers de estilo
# ---------------------------------------------------------------------------


def _style_header(ws, n_cols: int) -> None:
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 32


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


# Anchos mínimos por encabezado: ningún título debe cortarse.
MIN_HEADER_WIDTHS = {
    "Subtotal": 13,
    "Impuesto": 13,
    "Moneda": 11,
    "Confianza": 13,
    "Nº Factura": 14,
    "Fecha emisión": 15,
    "Fecha vencimiento": 18,
    "Método de pago": 18,
    "Precio unitario": 17,
    "Descripción": 16,
    "Cantidad": 12,
    "Importe": 13,
    "Proveedor": 14,
    "Archivo": 16,
}


def _auto_width(ws, max_width: int = 42, margin: int = 4) -> None:
    """Ancho automático con margen extra (+4) y mínimos por encabezado.

    El margen evita que encabezados como «Subtotal», «Impuesto»,
    «Moneda» o «Confianza» queden cortados en Excel/LibreOffice.
    """
    for col in range(1, ws.max_column + 1):
        letter = get_column_letter(col)
        header = ws.cell(row=1, column=col).value
        width = MIN_HEADER_WIDTHS.get(str(header), 10) if header else 10
        for cell in ws[f"{letter}1:{letter}{ws.max_row}"]:
            for c in cell:
                if c.value is not None:
                    width = max(width, min(len(str(c.value)) + margin, max_width))
        ws.column_dimensions[letter].width = width
