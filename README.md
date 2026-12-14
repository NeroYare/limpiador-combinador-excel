# 🧹 Limpiador-Combinador de Excel

![Hero](docs/images/hero.png)

> Convierte varios Excel/CSV desordenados en **un solo libro limpio**, con
> informe auditable de cada corrección. **Python · openpyxl · reglas YAML**
> — adapts las reglas a tus datos sin tocar código.

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Tests](https://img.shields.io/badge/tests-10%20pasando-brightgreen)](#-tests)
[![Licencia](https://img.shields.io/badge/licencia-MIT-green)](LICENSE)

## ✨ Qué hace

- Combina **varios archivos Excel (.xlsx/.xlsm) y CSV** en una sola tabla.
- Normaliza **encabezados** con alias configurables (`FECHA`, `Fecha de
  emisión`, `Dia` → `Fecha`; `Customer` → `Cliente`…).
- Limpia celdas por tipo: **fechas** en 4+ formatos, **importes** europeos/
  americanos y con símbolo (`1.234,56 €`, `$3,000.00`, `S/ 1,050.00`,
  `£1,800.00`, negativos entre paréntesis) y **textos** (trim, espacios,
  capitalización).
- Descarta **filas vacías** y **duplicados** por claves configurables,
  ordena por fecha y genera un Excel con hojas **Datos** + **Informe**.
- Todo auditable: el informe cuenta archivos, filas, duplicados, vacías
  y celdas corregidas por columna. Nada se inventa: lo ilegible queda
  vacío y avisado.

## 📸 Antes → Después

![Antes y después](docs/images/antes_despues.png)

La demo parte de 3 archivos sucios (20 filas) y entrega una tabla limpia
(16 filas): fechas unificadas, importes numéricos reales, textos
normalizados y duplicados fuera — más el informe de auditoría.

## 🚀 Demo rápida (30 segundos)

```powershell
cd limpiador-combinador-excel
py -m pip install -r requirements.txt
py -m scripts.demo
```

Esto genera los archivos sucios de ejemplo (`samples/sucios/`) y el libro
limpio en `output/combinado_limpio.xlsx`.

## 💻 Uso como herramienta

```powershell
# Una carpeta de Excel/CSV sucios -> un libro limpio
py -m excel_cleaner datos_sucios/ -o combinado_limpio.xlsx

# Archivos sueltos, también en subcarpetas, con tus reglas
py -m excel_cleaner a.xlsx b.csv --recursive --config mis_reglas.yaml
```

Tras instalar el paquete (`py -m pip install .`) también funciona:

```powershell
limpiar datos_sucios/ -o salida.xlsx
```

## ⚙️ Reglas configurables (`config.example.yaml`)

```yaml
column_aliases:          # nombre canónico -> alias sucios
  Fecha: ["FECHA", "Fecha de emisión", "Dia"]
  Cliente: ["Customer", "Cliente / Razón Social"]
date_columns: ["Fecha"]
number_columns: ["Cantidad", "Precio", "Importe"]
text_columns: ["Cliente", "Proveedor", "Descripcion"]
dedupe_keys: ["Fecha", "Cliente", "Descripcion", "Importe"]
required_columns: ["Fecha", "Cliente", "Importe"]
```

## 📂 Estructura

```
limpiador-combinador-excel/
├── src/excel_cleaner/
│   ├── models.py        # CleanConfig (YAML) + CleanReport
│   ├── cleaning.py      # limpieza por celda (texto/número/fecha)
│   ├── engine.py        # leer -> normalizar -> deduplicar -> combinar
│   ├── excel_exporter.py# Datos + Informe (openpyxl)
│   └── cli.py           # interfaz de línea de comandos
├── scripts/
│   ├── generate_dirty.py  # crea los archivos sucios de ejemplo
│   ├── make_images.py     # hero + antes/después para este README
│   └── demo.py            # demo completa en un comando
├── config.example.yaml  # reglas de limpieza de ejemplo
├── docs/images/         # hero.png + antes_despues.png
├── samples/sucios/      # Excel/CSV sucios (se generan con la demo)
├── output/              # Excel limpio generado
└── tests/               # pytest: limpieza + integración
```

## 🧪 Tests

```powershell
py -m pytest
```

## 📋 Ejemplo de salida

| Archivo | Filas sucias | Limpias | Duplicados | Vacías |
|---|---|---|---|---|
| ventas_enero.xlsx | 7 | — | — | 1 |
| compras_marzo.xlsx | 6 | — | 1 | — |
| caja_mayo.csv | 7 | — | 1 | 1 |
| **Combinado** | **20** | **16** | **2** | **2** |

## ⚠️ Limitaciones conocidas

- La primera fila de cada archivo debe ser el encabezado; sin encabezado
  no hay combinación fiable.
- La deduplicación es exacta tras normalizar (no fuzzy): dos filas
  «casi iguales» con una letra distinta no se fusionan.
- Columnas sin tipo declarado solo reciben trim de texto.

## 🛠️ Stack

Python 3.10+ · openpyxl · PyYAML · pytest · Pillow (imágenes)

## 📄 Licencia

MIT — úsalo y adáptalo libremente.
