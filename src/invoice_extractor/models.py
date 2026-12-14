"""Modelos de datos del extractor de facturas.

Tipos simples y sin dependencias para que el resto del proyecto
(parser, exportador, CLI) se apoye en una única fuente de verdad.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal


@dataclass(slots=True)
class LineItem:
    """Una línea de detalle dentro de una factura."""

    description: str
    quantity: Decimal = Decimal("1")
    unit_price: Decimal = Decimal("0")
    amount: Decimal = Decimal("0")

    def to_row(self) -> dict[str, object]:
        return {
            "descripcion": self.description,
            "cantidad": float(self.quantity),
            "precio_unitario": float(self.unit_price),
            "importe": float(self.amount),
        }


@dataclass(slots=True)
class Invoice:
    """Factura normalizada, lista para exportar a Excel."""

    source_file: str = ""
    invoice_number: str = ""
    issue_date: date | None = None
    due_date: date | None = None
    supplier_name: str = ""
    supplier_tax_id: str = ""
    client_name: str = ""
    client_tax_id: str = ""
    subtotal: Decimal = Decimal("0")
    tax_rate: Decimal | None = None  # porcentaje, ej. 21 = 21 %
    tax_amount: Decimal = Decimal("0")
    total: Decimal = Decimal("0")
    currency: str = "EUR"
    payment_method: str = ""
    notes: str = ""
    line_items: list[LineItem] = field(default_factory=list)
    # 0.0 - 1.0: proporción de campos clave encontrados.
    confidence: float = 0.0
    warnings: list[str] = field(default_factory=list)

    @property
    def is_valid(self) -> bool:
        """Una factura es válida si tiene número, fecha y total > 0."""
        return bool(self.invoice_number and self.issue_date and self.total > 0)

    def to_row(self) -> dict[str, object]:
        """Fila plana para la hoja 'Facturas' del Excel."""
        return {
            "archivo": self.source_file,
            "numero_factura": self.invoice_number,
            "fecha_emision": self.issue_date.isoformat() if self.issue_date else "",
            "fecha_vencimiento": self.due_date.isoformat() if self.due_date else "",
            "proveedor": self.supplier_name,
            "nif_proveedor": self.supplier_tax_id,
            "cliente": self.client_name,
            "nif_cliente": self.client_tax_id,
            "subtotal": float(self.subtotal),
            "tipo_impuesto_pct": float(self.tax_rate) if self.tax_rate is not None else "",
            "impuesto": float(self.tax_amount),
            "total": float(self.total),
            "moneda": self.currency,
            "metodo_pago": self.payment_method,
            "confianza": round(self.confidence, 2),
            "valida": "Sí" if self.is_valid else "Revisar",
            "avisos": "; ".join(self.warnings),
        }
