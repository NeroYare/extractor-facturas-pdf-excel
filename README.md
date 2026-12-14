# 🧾 Extractor de Facturas PDF a Excel

![Hero](docs/images/hero.png)

> Convierte facturas en PDF en un Excel listo para contabilidad: una fila por
> factura, el detalle línea a línea y un **dashboard** con KPIs y gráfico por
> proveedor. **Python · PyMuPDF · openpyxl** — sin plantillas por proveedor.

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Tests](https://img.shields.io/badge/tests-9%20pasando-brightgreen)](#-tests)
[![Licencia](https://img.shields.io/badge/licencia-MIT-green)](LICENSE)

## ✨ Qué hace

- Lee PDFs de texto (digitales) con **PyMuPDF** (respaldo automático con `pypdf`).
- Extrae número de factura, fechas, proveedor/cliente y sus NIF, líneas de
  detalle, subtotal, impuesto (IVA/Tax) y total.
- Soporta formatos **europeo** (`1.234,56 €`), **americano** (`$1,234.56`) y
  facturas en **español e inglés**, sin plantillas por proveedor.
- Calcula la **confianza** de cada extracción y marca las facturas que
  necesitan revisión (sin número, sin fecha o con descuadres).
- Genera un `.xlsx` con 3 hojas: **Resumen** (dashboard con gráfico),
  **Facturas** y **Detalle**, con formato profesional (cabeceras, filtros,
  formatos numéricos reales, bandas alternas y pastillas de estado).

## 📸 Antes → Después

Tres emisores distintos, tres diseños distintos — el mismo extractor los
procesa sin tocar código:

| | | |
|---|---|---|
| ![Nova Tech](docs/images/pdf_novatech.png) | ![Oficina Total](docs/images/pdf_oficina.png) | ![Bright Media](docs/images/pdf_bright.png) |
| **Nova Tech SL** — azul corporativo, € | **Oficina Total SA** — verde, $ | **Bright Media LLC** — púrpura, EN/US$ |

**Resultado:** `output/facturas_demo.xlsx` con dashboard (KPIs + gráfico por
proveedor + top facturas), vista contable y detalle línea a línea.
Ábrelo y mira la primera hoja: es la captura que enseño a mis clientes.

## 🚀 Demo rápida (30 segundos)

```powershell
cd extractor-facturas-pdf-excel
py -m pip install -r requirements.txt
py -m scripts.demo
```

Esto genera 3 facturas PDF de ejemplo (`samples/pdfs/`) y el Excel resultante
en `output/facturas_demo.xlsx`.

## 💻 Uso como herramienta

```powershell
# Una carpeta de PDFs -> un Excel
py -m invoice_extractor samples/pdfs -o mi_salida.xlsx

# Varios PDFs sueltos, buscando también en subcarpetas
py -m invoice_extractor factura1.pdf carpeta/ --recursive -o salida.xlsx

# Además, guardar la extracción en JSON (útil para integraciones)
py -m invoice_extractor samples/pdfs --json extraccion.json
```

Tras instalar el paquete (`py -m pip install .`) también funciona el comando:

```powershell
facturas samples/pdfs -o salida.xlsx
```

## 📂 Estructura

```
extractor-facturas-pdf-excel/
├── src/invoice_extractor/
│   ├── models.py          # Invoice / LineItem (dataclasses)
│   ├── parser.py          # texto -> Invoice (regex tolerantes)
│   ├── extractor.py       # PDF -> texto (PyMuPDF / pypdf)
│   ├── excel_exporter.py  # Invoice -> Excel dashboard (openpyxl)
│   └── cli.py             # interfaz de línea de comandos
├── scripts/
│   ├── generate_samples.py  # crea las facturas PDF de ejemplo
│   ├── make_images.py       # genera hero + capturas para este README
│   └── demo.py              # demo completa en un comando
├── docs/images/           # hero.png + capturas de los PDFs
├── samples/pdfs/          # facturas de ejemplo (se generan con la demo)
├── output/                # Excel generado
└── tests/                 # pytest: parser + integración PDF->Excel
```

## 🧪 Tests

```powershell
py -m pytest
```

## 📋 Ejemplo de salida

| Archivo | Nº Factura | Proveedor | Total | Estado |
|---|---|---|---|---|
| factura_novatech.pdf | A-2026-0142 | Nova Tech SL | 2.528,90 € | Válida |
| factura_oficina_total.pdf | F-2026-087 | Oficina Total SA | 929,26 $ | Válida |
| invoice_bright_media.pdf | INV-2026-3301 | Bright Media LLC | 4.957,15 $ | Válida |

## ⚠️ Limitaciones conocidas

- **PDFs escaneados/imagen**: no tienen texto extraíble; haría falta OCR
  (Tesseract, Azure Document Intelligence…), fuera del alcance de esta demo.
- **Diseños muy libres**: si una factura no usa etiquetas como «Total» o
  «Subtotal», la extracción puede requerir ajuste de patrones.
- La columna **«Estado»** marca «Revisar» cuando falta un dato crítico o
  hay un descuadre aritmético — pensado para revisión humana rápida.

## 🛠️ Stack

Python 3.10+ · PyMuPDF · openpyxl · pypdf (respaldo) · pytest · Pillow (imágenes)

## 📄 Licencia

MIT — úsalo y adáptalo libremente.
