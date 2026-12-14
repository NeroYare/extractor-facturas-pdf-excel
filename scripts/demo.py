"""Demo de 30 segundos: genera PDFs de ejemplo y los convierte a Excel.

Uso:
    py -m scripts.demo
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT))

from scripts.generate_samples import main as generate  # noqa: E402

from invoice_extractor import extract_invoices  # noqa: E402
from invoice_extractor.excel_exporter import export_to_excel  # noqa: E402


def main() -> None:
    print("== 1. Generando facturas PDF de ejemplo ==")
    generate()

    pdfs = ROOT / "samples" / "pdfs"
    out = ROOT / "output" / "facturas_demo.xlsx"

    print("\n== 2. Extrayendo datos de los PDFs ==")
    invoices = extract_invoices([pdfs])
    for inv in invoices:
        print(
            f"  {inv.source_file}: nº={inv.invoice_number or '-'} "
            f"proveedor={inv.supplier_name or '-'} total={inv.total} {inv.currency} "
            f"confianza={inv.confidence:.0%}"
        )

    print("\n== 3. Exportando a Excel ==")
    export_to_excel(invoices, out)
    print(f"  Listo -> {out}")
    print("  Hojas: Facturas | Detalle | Resumen")


if __name__ == "__main__":
    main()
