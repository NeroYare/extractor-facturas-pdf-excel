"""Parser de texto de factura -> Invoice.

Estrategia deliberadamente tolerante: cada campo se busca con varias
expresiones regulares (sinónimos en español e inglés) y se acepta el
primer resultado válido. Así el mismo código funciona con facturas de
distintos emisores sin necesidad de plantillas por proveedor.

Formatos numéricos soportados:
    1.234,56   (europeo)      1,234.56   (americano)
    1234,56                   1234.56
    850 € / $850 / 850.00 USD
"""

from __future__ import annotations

import re
from datetime import date
from decimal import Decimal, InvalidOperation

from .models import Invoice, LineItem

# ---------------------------------------------------------------------------
# Utilidades de normalización
# ---------------------------------------------------------------------------

_MONTHS_ES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
    "january": 1, "february": 2, "march": 3, "april": 4, "may": 5, "june": 6,
    "july": 7, "august": 8, "september": 9, "october": 10, "november": 11,
    "december": 12,
}


def parse_amount(raw: str) -> Decimal | None:
    """Convierte '1.234,56', '1,234.56' o '1234.56' en Decimal. None si falla."""
    if raw is None:
        return None
    s = str(raw).strip().replace("€", "").replace("$", "").replace("USD", "")
    s = s.replace("EUR", "").replace("£", "").replace("PEN", "").replace("S/", "").replace(" ", "").strip()
    if not s:
        return None
    # Signo menos entre paréntesis contables: (1.234,56) -> -1234.56
    negative = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    if "," in s and "." in s:
        # El último separador es el decimal.
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        # '1234,56' decimal | '1,234' miles (un solo grupo de 3 dígitos)
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) == 3 and len(parts[0]) <= 3:
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    try:
        value = Decimal(s)
    except InvalidOperation:
        return None
    return -value if negative else value


def parse_date(raw: str) -> date | None:
    """Acepta dd/mm/yyyy, dd-mm-yyyy, yyyy-mm-dd y '12 de enero de 2026'."""
    if not raw:
        return None
    s = str(raw).strip().lower()

    m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m:
        y, mo, d = (int(x) for x in m.groups())
        try:
            return date(y, mo, d)
        except ValueError:
            return None

    m = re.search(r"(\d{1,2})[-/](\d{1,2})[-/](\d{4})", s)
    if m:
        d, mo, y = (int(x) for x in m.groups())
        # Formato americano m/d/Y cuando el mes sería inválido como día
        # europeo (p. ej. 05/18/2026): si el 2º número > 12, va primero el mes.
        if mo > 12 and d <= 12:
            d, mo = mo, d
        try:
            return date(y, mo, d)
        except ValueError:
            return None

    m = re.search(r"(\d{1,2})\s+de\s+(\w+)\s+de\s+(\d{4})", s)
    if m and m.group(2) in _MONTHS_ES:
        try:
            return date(int(m.group(3)), _MONTHS_ES[m.group(2)], int(m.group(1)))
        except ValueError:
            return None

    m = re.search(r"(\d{1,2})\s+(\w+)\s+(\d{4})", s)
    if m and m.group(2) in _MONTHS_ES:
        try:
            return date(int(m.group(3)), _MONTHS_ES[m.group(2)], int(m.group(1)))
        except ValueError:
            return None
    return None


# ---------------------------------------------------------------------------
# Expresiones regulares de campos
# ---------------------------------------------------------------------------

_AMOUNT = r"(?:S/\s*)?[$€£]?\s*\(?[\d\.\,]+\)?(?:\s*(?:€|EUR|USD|GBP|MXN|PEN|S/))?"
_DATE = r"\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{4}|\d{1,2}\s+(?:de\s+)?\w+(?:\s+de\s+\d{4}|\s+\d{4})"
_STOPWORDS = {"de", "del", "la", "el", "number", "numero", "número", "no", "nº"}


def _search(patterns: list[str], text: str) -> re.Match[str] | None:
    for pat in patterns:
        m = re.search(pat, text, flags=re.IGNORECASE)
        if m:
            return m
    return None


def _clean(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip(" :.-")


def _detect_currency(text: str) -> str:
    upper = text.upper()
    # PEN primero: el símbolo S/ no debe confundirse con $ (USD).
    if "PEN" in upper or "S/" in text:
        return "PEN"
    if "USD" in upper or "$" in text:
        return "USD"
    if "GBP" in upper or "£" in text:
        return "GBP"
    if "MXN" in upper:
        return "MXN"
    return "EUR"  # € o por defecto en facturas en español


# ---------------------------------------------------------------------------
# Parser principal
# ---------------------------------------------------------------------------


def parse_invoice_text(text: str, source_file: str = "") -> Invoice:
    """Extrae los campos de una factura a partir de su texto plano."""
    inv = Invoice(source_file=source_file)
    if not text or not text.strip():
        inv.warnings.append("Sin texto extraíble (¿PDF escaneado? requiere OCR)")
        return inv

    # --- Número de factura -------------------------------------------------
    # Primero las formas explícitas ("Nº factura:", "Invoice number:"),
    # después la forma corta ("Factura A-2026-001").
    m = _search(
        [
            r"(?:n[º°o]\s*factura|invoice\s*(?:number|no))[:\s]*([A-Za-z0-9\-/]+)",
            r"(?:factura|invoice|recibo|ticket)\s*(?:n[º°o\.]*|no\.?|num\.?|#)?\s*[:\-]?\s*([A-Za-z0-9][A-Za-z0-9\-/]*)",
        ],
        text,
    )
    if m:
        candidate = _clean(m.group(1))
        if candidate.lower() not in _STOPWORDS:
            inv.invoice_number = candidate

    # --- Fechas -------------------------------------------------------------
    m = _search(
        [
            rf"(?:fecha\s+de\s+emisi[oó]n|fecha\s+emisi[oó]n|issue\s+date|fecha\s+factura)[:\s]*({_DATE})",
            rf"(?:^|\n)\s*fecha[:\s]+({_DATE})",
            rf"(?:^|\n)\s*date[:\s]+({_DATE})",
        ],
        text,
    )
    if m:
        inv.issue_date = parse_date(m.group(1))

    m = _search(
        [
            rf"(?:fecha\s+de\s+vencimiento|vencimiento|due\s+date|pagar\s+antes\s+del)[:\s]*({_DATE})",
        ],
        text,
    )
    if m:
        inv.due_date = parse_date(m.group(1))

    # --- Proveedor / emisor y cliente ---------------------------------------
    m = _search(
        [
            r"(?:proveedor|emisor|vendedor|supplier|vendor|empresa\s+emisora)[:\s]*\n?\s*([^\n]{2,80})",
            r"(?:from|remitente|sender)[:\s]*\n?\s*([^\n]{2,80})",
        ],
        text,
    )
    if m:
        inv.supplier_name = _clean(m.group(1))

    m = _search(
        [
            r"(?:cliente|comprador|destinatario|facturar\s+a|bill\s+to|client|customer)[:\s]*\n?\s*([^\n]{2,80})",
        ],
        text,
    )
    if m:
        inv.client_name = _clean(m.group(1))

    # --- NIF / CIF / RUC / RFC ----------------------------------------------
    # Primero el NIF del cliente (más específico) para que no lo capture
    # el patrón genérico de proveedor.
    tax_id = r"([A-Z0-9]*\d[A-Z0-9\- ]{4,17})"
    m = _search(
        [
            rf"(?:nif|cif|ruc|rfc|vat\s*id|tax\s*id)\s*(?:de\s+)?cliente[:\s]*{tax_id}",
            rf"cliente[^\n]*?(?:nif|cif|ruc|rfc|vat|tax\s*id)[:\s]*{tax_id}",
            rf"(?:nif|cif|ruc|rfc|vat\s*id|tax\s*id)\s+cliente[:\s]*{tax_id}",
        ],
        text,
    )
    if m:
        inv.client_tax_id = _clean(m.group(1))

    m = _search(
        [
            rf"(?:proveedor|emisor)[^\n]*?(?:nif|cif|ruc|rfc|vat|tax\s*id)[:\s]*{tax_id}",
            rf"(?:nif|cif|ruc|rfc|vat\s*id|tax\s*id)\s*(?:proveedor|emisor)?[:\s]*{tax_id}",
            rf"(?:nif|cif|ruc|rfc|vat\s*id|tax\s*id)[:\s]*{tax_id}",
        ],
        text,
    )
    if m and _clean(m.group(1)) != inv.client_tax_id:
        inv.supplier_tax_id = _clean(m.group(1))

    # --- Totales -------------------------------------------------------------
    # Orden importante: 'TOTAL A PAGAR' antes que 'Total' a secas.
    m = _search(
        [
            rf"total\s+a\s+pagar[:\s]*({_AMOUNT})",
            rf"importe\s+total[:\s]*({_AMOUNT})",
            rf"(?:^|\n)\s*total[:\s]+({_AMOUNT})",
            rf"total[:\s]*({_AMOUNT})",
        ],
        text,
    )
    if m:
        val = parse_amount(m.group(1))
        if val is not None:
            inv.total = val

    m = _search(
        [
            rf"subtotal[:\s]*({_AMOUNT})",
            rf"base\s+imponible[:\s]*({_AMOUNT})",
            rf"neto[:\s]*({_AMOUNT})",
        ],
        text,
    )
    if m:
        val = parse_amount(m.group(1))
        if val is not None:
            inv.subtotal = val

    # Impuesto: buscar primero la forma con porcentaje "IVA (21%): 365,40 €"
    # y después la forma simple "IVA: 365,40 €". Acotar a la misma línea
    # evita capturar el % o los dígitos de un VAT ID como si fueran importe.
    m = _search(
        [
            rf"(?:iva|igv|impuesto|tax|vat)\s*\(?\s*\d{{1,2}}(?:[.,]\d+)?\s*%\s*\)?\s*[:\-]\s*({_AMOUNT})",
            rf"(?:iva|igv|impuesto|tax)\s*[:\-]\s*({_AMOUNT})",
        ],
        text,
    )
    tax_from_label = parse_amount(m.group(1)) if m else None

    m = _search([r"(?:iva|igv|impuesto|tax|vat)\s*\(?\s*(\d{1,2}(?:[.,]\d+)?)\s*%"], text)
    if m:
        val = parse_amount(m.group(1))
        if val is not None:
            inv.tax_rate = val

    # --- Líneas de detalle -----------------------------------------------------
    inv.line_items = _parse_line_items(text)

    # --- Método de pago ---------------------------------------------------------
    m = _search(
        [r"(?:m[eé]todo\s+de\s+pago|forma\s+de\s+pago|payment\s+method)[:\s]*([^\n]{2,60})"],
        text,
    )
    if m:
        inv.payment_method = _clean(m.group(1))

    inv.currency = _detect_currency(text)

    # --- Valores derivados y validación ----------------------------------------
    # Un importe de impuesto absurdo (p. ej. dígitos de un VAT ID capturados
    # por error) no debe usarse: se descarta si supera el propio total.
    if tax_from_label is not None and tax_from_label > inv.total and inv.total > 0:
        tax_from_label = None

    if inv.subtotal == 0 and inv.line_items:
        inv.subtotal = sum(li.amount for li in inv.line_items)

    if (
        inv.tax_amount == 0
        and tax_from_label is not None
        and tax_from_label > 0
        and tax_from_label != inv.total
        and tax_from_label != inv.subtotal
    ):
        inv.tax_amount = tax_from_label

    if inv.tax_amount == 0 and inv.subtotal > 0 and inv.total > inv.subtotal:
        inv.tax_amount = inv.total - inv.subtotal

    if inv.tax_rate is None and inv.subtotal > 0 and inv.tax_amount > 0:
        inv.tax_rate = (inv.tax_amount / inv.subtotal * 100).quantize(Decimal("0.01"))

    if inv.subtotal == 0 and inv.total > 0 and inv.tax_amount > 0:
        inv.subtotal = inv.total - inv.tax_amount

    inv.confidence = _confidence(inv)
    _add_warnings(inv)
    return inv


def _parse_line_items(text: str) -> list[LineItem]:
    """Detecta líneas de detalle en dos layouts:

    1. Clásico (una línea): 'Descripción    2    100,00    200,00'
    2. Por columnas (PDFs con tabla): PyMuPDF devuelve cada celda en su
       propia línea, así que se reconstruye agrupando de 4 en 4 tras la
       cabecera Descripción/Cantidad/Precio/Importe.
    """
    items: list[LineItem] = []
    line_re = re.compile(
        r"^(.{3,60}?)\s+(\d+(?:[.,]\d+)?)\s+(\(?[\d\.\,]+\)?)\s+(\(?[\d\.\,]+\)?)\s*$"
    )
    for raw in text.splitlines():
        m = line_re.match(raw.strip())
        if not m:
            continue
        desc = _clean(m.group(1))
        if desc.lower().startswith(("total", "subtotal", "iva", "fecha", "cantidad")):
            continue
        qty = parse_amount(m.group(2))
        price = parse_amount(m.group(3))
        amount = parse_amount(m.group(4))
        if qty is None or price is None or amount is None:
            continue
        items.append(LineItem(desc, qty, price, amount))
    if items:
        return items
    return _parse_columnar_items(text)


def _parse_columnar_items(text: str) -> list[LineItem]:
    """Reconstruye filas cuando cada celda ocupa su propia línea.

    Busca la cabecera (Descripción | Cantidad | Precio | Importe, en ES/EN)
    y agrupa las siguientes líneas no vacías de 4 en 4:
    descripción, cantidad, precio, importe.
    """
    lines = [ln.strip() for ln in text.splitlines()]
    header_words = {"descripción", "descripcion", "description"}
    start = None
    for i, ln in enumerate(lines):
        if ln.lower() in header_words:
            start = i + 4  # saltar la fila de cabecera (4 columnas)
            break
    if start is None:
        return []
    cells = [ln for ln in lines[start:] if ln]
    # Cortar al llegar a la caja de totales.
    stop_words = ("subtotal", "total", "iva", "tax", "importe total")
    end = len(cells)
    for i, cell in enumerate(cells):
        if cell.lower().startswith(stop_words):
            end = i
            break
    cells = cells[:end]
    items: list[LineItem] = []
    for i in range(0, len(cells) - 3, 4):
        desc, qty_s, price_s, amount_s = cells[i : i + 4]
        qty = parse_amount(qty_s)
        price = parse_amount(price_s)
        amount = parse_amount(amount_s)
        if qty is None or price is None or amount is None:
            continue
        items.append(LineItem(_clean(desc), qty, price, amount))
    return items


def _confidence(inv: Invoice) -> float:
    checks = [
        bool(inv.invoice_number),
        inv.issue_date is not None,
        bool(inv.supplier_name),
        inv.total > 0,
        inv.subtotal > 0,
        bool(inv.line_items),
    ]
    return sum(checks) / len(checks)


def _add_warnings(inv: Invoice) -> None:
    if not inv.invoice_number:
        inv.warnings.append("Sin número de factura")
    if inv.issue_date is None:
        inv.warnings.append("Sin fecha de emisión")
    if not inv.supplier_name:
        inv.warnings.append("Sin proveedor identificado")
    if inv.total <= 0:
        inv.warnings.append("Sin total válido")
    if inv.line_items and inv.subtotal > 0:
        lines_sum = sum(li.amount for li in inv.line_items)
        if abs(lines_sum - inv.subtotal) > Decimal("0.02"):
            inv.warnings.append(
                f"Suma de líneas ({lines_sum}) no coincide con subtotal ({inv.subtotal})"
            )
    if inv.subtotal > 0 and inv.tax_amount >= 0 and inv.total > 0:
        expected = inv.subtotal + inv.tax_amount
        if abs(expected - inv.total) > Decimal("0.02"):
            inv.warnings.append(
                f"Subtotal + impuesto ({expected}) no coincide con total ({inv.total})"
            )
