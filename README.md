# 🧹 Limpiador-Combinador de Excel

![Hero](docs/images/hero.png)

> Convierte los reportes Excel desordenados de tus sucursales en **un solo
> libro limpio y gerencial**, con informe auditable de cada corrección.
> **Python · openpyxl · reglas YAML** — adaptas las reglas a tus datos sin
> tocar código.

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Tests](https://img.shields.io/badge/tests-10%20pasando-brightgreen)](#-tests)
[![Licencia](https://img.shields.io/badge/licencia-MIT-green)](LICENSE)

## ✨ Qué hace

- Combina **varios archivos Excel (.xlsx/.xlsm) y CSV** de distintas
  sucursales en una sola tabla consolidada.
- Localiza el **encabezado real** aunque haya título y filas vacías antes
  (cada sucursal lo pone donde quiere) y lo normaliza con alias
  configurables (`FECHA`, `Nombre Cliente`, `Cliente / Razón Social`,
  `Customer` → `Cliente`…).
- Limpia celdas por tipo: **fechas** en 4+ formatos, **importes** con
  símbolo y coma decimal (`S/ 1.050,00`, `$3,000.00`, `£1,800.00`,
  negativos entre paréntesis) y **textos** (trim, espacios extra,
  capitalización por palabra).
- Descarta **filas vacías** y **duplicados** por claves configurables,
  añade la columna **Sucursal** (inferida del archivo), ordena por fecha
  y genera un Excel con hojas **Resumen Gerencial** (dashboard con KPIs,
  totales por sucursal y gráfico de barras), **Datos Limpios** e
  **Informe**.
- Todo auditable: el informe cuenta archivos, filas, duplicados, vacías
  y celdas corregidas por columna. Nada se inventa: lo ilegible queda
  vacío y avisado.

## 📸 Antes → Después

![Antes y después](docs/images/antes_despues.png)

La demo parte de **4 reportes de sucursales en Perú** (Lima, Arequipa,
Trujillo y Cusco; 62 filas sucias) y entrega **60 ventas limpias** por
S/ 48.141,60: fechas unificadas, importes numéricos reales, textos
normalizados y duplicados fuera — más el resumen gerencial y el informe
de auditoría.

## 🚀 Demo rápida (30 segundos)

```powershell
cd limpiador-combinador-excel
py -m pip install -r requirements.txt
py -3.13 -m scripts.demo
```

Esto genera los 4 reportes sucios de ejemplo (`samples/excel_sucios/`) y
el libro consolidado en `output/ventas_consolidadas.xlsx`.

## 💻 Uso como herramienta

```powershell
# Una carpeta de Excel/CSV sucios -> un libro limpio
py -m excel_cleaner datos_sucios/ -o ventas_consolidadas.xlsx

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
  Fecha: ["FECHA", "Fecha de venta", "Dia"]
  Cliente: ["Nombre Cliente", "Cliente / Razón Social", "Customer"]
date_columns: ["Fecha"]
number_columns: ["Cantidad", "Precio", "Importe"]
text_columns: ["Cliente", "Producto", "Vendedor"]
dedupe_keys: ["Fecha", "Cliente", "Producto", "Importe"]
required_columns: ["Fecha", "Cliente", "Importe"]
```

## 📂 Estructura

```
limpiador-combinador-excel/
├── src/excel_cleaner/
│   ├── models.py        # CleanConfig (YAML) + CleanReport
│   ├── cleaning.py      # limpieza por celda (texto/número/fecha)
│   ├── engine.py        # leer -> normalizar -> deduplicar -> combinar
│   ├── excel_exporter.py# Resumen Gerencial + Datos Limpios + Informe
│   └── cli.py           # interfaz de línea de comandos
├── scripts/
│   ├── generate_dirty.py  # crea los 4 reportes sucios (PE)
│   ├── make_images.py     # hero + antes/después para este README
│   └── demo.py            # demo completa en un comando
├── config.example.yaml  # reglas de limpieza de ejemplo
├── docs/images/         # hero.png + antes_despues.png
├── samples/excel_sucios/# reportes de Lima/Arequipa/Trujillo/Cusco
├── output/              # ventas_consolidadas.xlsx generado
└── tests/               # pytest: limpieza + integración
```

## 🧪 Tests

```powershell
py -m pytest
```

## 📋 Ejemplo de salida

| Sucursal | Ventas limpias | Total (S/) |
|---|---|---|
| Lima | 14 | 27.905,00 |
| Cusco | 15 | 7.179,80 |
| Arequipa | 16 | 6.795,50 |
| Trujillo | 15 | 6.261,30 |
| **Consolidado** | **60** | **48.141,60** |

62 filas sucias → 60 limpias (2 duplicados eliminados, 217 celdas
corregidas). El detalle completo queda en la hoja **Informe**.

## ⚠️ Limitaciones conocidas

- Se busca la primera fila que parezca encabezado (≥3 celdas, ≥2 alias
  conocidos); un archivo sin encabezado reconocible no se combina.
- La deduplicación es exacta tras normalizar (no fuzzy): dos filas
  «casi iguales» con una letra distinta no se fusionan.
- Columnas sin tipo declarado solo reciben trim de texto.

## 🛠️ Stack

Python 3.10+ · openpyxl · pandas · matplotlib · PyYAML · pytest · Pillow

## 📄 Licencia

MIT — úsalo y adáptalo libremente.
