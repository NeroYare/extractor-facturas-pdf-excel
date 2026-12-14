"""Extractor de Facturas PDF a Excel.

Extrae los datos clave de facturas en PDF (número, fechas, proveedor,
líneas de detalle, impuestos y totales) y los consolida en un libro
de Excel listo para contabilidad.
"""

from .extractor import collect_pdfs, extract_invoice, extract_invoices
from .models import Invoice, LineItem

__version__ = "1.0.0"
__all__ = ["Invoice", "LineItem", "extract_invoice", "extract_invoices", "collect_pdfs"]
