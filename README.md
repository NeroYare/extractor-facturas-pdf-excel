# 🧾 Extractor de Facturas PDF a Excel

![Hero](docs/images/hero.png)

> Convierte facturas en PDF en un Excel listo para contabilidad: una fila por
> factura, el detalle línea a línea y un **dashboard** con KPIs, gráficos por
> proveedor y por moneda. **Python · PyMuPDF · openpyxl** — sin plantillas
> por proveedor.

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Tests](https://img.shields.io/badge/tests-9%20pasando-brightgreen)](#-tests)
[![Licencia](https://img.shields.io/badge/licencia-MIT-green)](LICENSE)

## ✨ Qué hace

- Lee PDFs de texto (digitales) con **PyMuPDF** (respaldo automático con `pypdf`).
- Extrae número de factura, fechas, proveedor/cliente y sus NIF/RUC/VAT,
  líneas de detalle, subtotal, impuesto (IVA/IGV/Tax/VAT) y total.
- Soporta 4 monedas (**EUR €, USD $, PEN S/, GBP £**), formatos **europeo**
  (`1.234,56 €`), **americano** (`$1,234.56`) y facturas en **español e inglés**,
  sin plantillas por proveedor.
- Calcula la **confianza** de cada extracción y marca las facturas que
  necesitan revisión (sin número, sin fecha o con descuadres).
- Genera un `.xlsx` con 3 hojas: **Resumen** (dashboard con KPIs, desglose
  por moneda y gráficos por proveedor y por moneda), **Facturas** y
  **Detalle**, con formato profesional (cabeceras, filtros, anchos con
  margen para que ningún encabezado se corte, bandas alternas y pastillas
  de estado).

## 📸 Antes → Después

Cinco emisores distintos (ES · PE · US · UK), 15 facturas en 3 meses —
el mismo extractor las procesa sin tocar código:

| | | |
|---|---|---|
| ![Nova Tech](docs/images/pdf_novatech.png) | ![Oficina Total](docs/images/pdf_oficina.png) | ![Bright Media](docs/images/pdf_bright.png) |
| **Nova Tech SL** — azul, EUR € | **Oficina Total SA** — verde, EUR € | **Bright Media LLC** — púrpura, EN/US$ |

| | |
|---|---|
| ![Andina](docs/images/pdf_andina.png) | ![London Creative](docs/images/pdf_london.png) |
| **Andina Suministros SAC** — rojo, PEN S/ · IGV 18% | **London Creative Studio** — slate, EN/GBP £ · VAT 20% |

**Resultado:** `output/facturas_demo.xlsx` con dashboard (KPIs + desglose por
moneda + gráficos por proveedor y por moneda + top facturas), vista contable
y detalle línea a línea (60 líneas). Ábrelo y mira la primera hoja: es la
captura que enseño a mis clientes.

## 🚀 Demo rápida (30 segundos)

```powershell
cd extractor-facturas-pdf-excel
py -m pip install -r requirements.txt
py -m scripts.demo
```

Esto genera **15 facturas PDF** de ejemplo (5 proveedores × 3 meses,
EUR/USD/PEN/GBP, 3–6 líneas cada una) en `samples/pdfs/` y el Excel
resultante en `output/facturas_demo.xlsx`.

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
| factura_novatech.pdf | A-2026-0142 | Nova Tech SL | 2.528,90 EUR | Válida |
| factura_andina_2026-03.pdf | F001-0000145 | Andina Suministros SAC | 1.725,99 PEN | Válida |
| invoice_bright_media_2026-03.pdf | INV-2026-3345 | Bright Media LLC | 9.050,25 USD | Válida |
| invoice_london_2026-05.pdf | INV-2026-134 | London Creative Studio Ltd | 6.276,00 GBP | Válida |

…y 11 facturas más (15/15 válidas, confianza media 100%). El desglose por
moneda del dashboard suma cada moneda por separado (nunca se mezclan).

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
