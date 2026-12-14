"""Extracción de texto desde PDFs.

Motor principal: PyMuPDF (rápido, sin dependencias del sistema).
Respaldo: pypdf si PyMuPDF no está instalado.
"""

from __future__ import annotations

from pathlib import Path

from .models import Invoice
from .parser import parse_invoice_text


def extract_text_from_pdf(pdf_path: str | Path) -> str:
    """Devuelve todo el texto de un PDF (todas las páginas)."""
    path = Path(pdf_path)
    try:
        import fitz  # PyMuPDF
    except ImportError:
        return _extract_with_pypdf(path)

    parts: list[str] = []
    with fitz.open(path) as doc:
        for page in doc:
            parts.append(page.get_text("text"))
    return "\n".join(parts)


def _extract_with_pypdf(path: Path) -> str:
    from pypdf import PdfReader  # importación tardía: solo si hace falta

    reader = PdfReader(str(path))
    return "\n".join((page.extract_text() or "") for page in reader.pages)


def extract_invoice(pdf_path: str | Path) -> Invoice:
    """Extrae y parsea una factura desde un archivo PDF."""
    path = Path(pdf_path)
    text = extract_text_from_pdf(path)
    return parse_invoice_text(text, source_file=path.name)


def extract_invoices(
    paths: list[str | Path], *, recursive: bool = False
) -> list[Invoice]:
    """Extrae varias facturas. Acepta archivos y/o carpetas."""
    pdfs = collect_pdfs(paths, recursive=recursive)
    invoices: list[Invoice] = []
    for pdf in pdfs:
        try:
            invoices.append(extract_invoice(pdf))
        except Exception as exc:  # un PDF corrupto no debe tumbar el lote
            inv = Invoice(source_file=Path(pdf).name)
            inv.warnings.append(f"Error al leer el PDF: {exc}")
            invoices.append(inv)
    return invoices


def collect_pdfs(paths: list[str | Path], *, recursive: bool = False) -> list[Path]:
    """Resuelve archivos/carpetas a una lista ordenada de PDFs."""
    found: list[Path] = []
    for raw in paths:
        p = Path(raw)
        if p.is_dir():
            pattern = "**/*.pdf" if recursive else "*.pdf"
            found.extend(sorted(p.glob(pattern)))
        elif p.is_file() and p.suffix.lower() == ".pdf":
            found.append(p)
        elif p.is_file():
            continue  # ignorar no-PDF con aviso silencioso en CLI
        else:
            raise FileNotFoundError(f"No existe: {p}")
    # Sin duplicados, preservando orden.
    seen: set[Path] = set()
    unique: list[Path] = []
    for p in found:
        key = p.resolve() if p.exists() else p
        if key not in seen:
            seen.add(key)
            unique.append(p)
    return unique
