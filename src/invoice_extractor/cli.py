"""CLI del extractor: `facturas` / `python -m invoice_extractor.cli`.

Ejemplos:
    facturas facturas_pdf/ -o salida.xlsx
    facturas factura1.pdf factura2.pdf --recursive
    facturas ./pdfs --json salida.json
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .excel_exporter import export_to_excel
from .extractor import extract_invoices


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="facturas",
        description="Extrae facturas PDF y las consolida en Excel.",
    )
    p.add_argument("inputs", nargs="+", help="Archivos PDF y/o carpetas con PDFs")
    p.add_argument("-o", "--output", default="facturas.xlsx", help="Excel de salida (defecto: facturas.xlsx)")
    p.add_argument("--recursive", action="store_true", help="Buscar PDFs en subcarpetas")
    p.add_argument("--json", metavar="PATH", help="Además, guardar la extracción en JSON")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    try:
        invoices = extract_invoices(args.inputs, recursive=args.recursive)
    except FileNotFoundError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2

    if not invoices:
        print("No se encontró ningún PDF en la ruta indicada.", file=sys.stderr)
        return 1

    out = export_to_excel(invoices, args.output)

    if args.json:
        payload = []
        for inv in invoices:
            row = inv.to_row()
            row["detalles"] = [li.to_row() for li in inv.line_items]
            payload.append(row)
        Path(args.json).write_text(
            json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        print(f"JSON guardado en: {args.json}")

    valid = sum(1 for i in invoices if i.is_valid)
    print(f"Procesadas: {len(invoices)} facturas ({valid} válidas, {len(invoices) - valid} a revisar)")
    for inv in invoices:
        flag = "OK " if inv.is_valid else "!! "
        print(f"  {flag}{inv.source_file}: {inv.invoice_number or '(sin nº)'}  total={inv.total} {inv.currency}  confianza={inv.confidence:.0%}")
        for w in inv.warnings:
            print(f"      aviso: {w}")
    print(f"Excel guardado en: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
