# Automatización Contabilidad — Jugando y Educando SAS

## Contexto del negocio

**Jugando y Educando SAS** es una empresa colombiana de juguetes y material didáctico con **5 sedes**.
El contador de la empresa está automatizando procesos contables repetitivos mediante una app **Streamlit + Python**.
La app toma archivos de fuentes externas (banco, DIAN) y los transforma al formato que exige el sistema contable **Siigo Cloud** (antes llamado Sigo en algunas referencias del proyecto).

---

## Stack técnico

- **Python 3** + **Streamlit** para la app web
- **pandas** para procesamiento de datos
- **openpyxl** para generación de archivos Excel (.xlsx)
- **odfpy** para leer archivos .ods de la DIAN
- **Streamlit Cloud** para el deploy (conectado a GitHub)
- **GitHub** para control de versiones

---

## Repositorio Git

- **Repo:** `https://github.com/alejomeek/automatizacion-contabilidad`
- **Branch principal:** `main`
- **Deploy:** Streamlit Cloud apunta a `main`, se actualiza automáticamente con cada push
- **Carpeta local:** `/Users/alejomeek/Documents/automatizacion-contabilidad`

Flujo de trabajo:
```bash
cd /Users/alejomeek/Documents/automatizacion-contabilidad
# ... hacer cambios en app.py ...
git add app.py
git commit -m "descripción del cambio"
git push
# Streamlit Cloud se actualiza automáticamente en ~1 min
```

---

## Estructura del proyecto

```
automatizacion-contabilidad/
├── app.py                              # App principal (todos los módulos)
├── requirements.txt                    # streamlit, pandas, openpyxl, odfpy
├── CLAUDE.md                           # Este archivo
├── logo_transparente.png               # Logo Jugando y Educando (sidebar y headers)
└── Banco_de_Bogotá_logo.svg.png        # Logo Banco de Bogotá (módulo adquiriencias)
```

---

## Arquitectura de la app

La app tiene **navegación por sidebar** con radio buttons para cambiar entre módulos.
Cada módulo tiene su propia función `render_*()` que encapsula UI + lógica.

```
app.py
├── Constantes y utilidades compartidas
├── Módulo 1: Adquiriencias  →  render_adquiriencias()
├── Módulo 2: Ventas DIAN    →  render_ventas()
└── Navegación principal (sidebar + router)
```

---

## Módulo 1: Adquiriencias Banco de Bogotá ✅

### ¿Qué es?
Las "adquiriencias" son los pagos recibidos por datafono en las 5 sedes. El banco genera un CSV diario con todas las transacciones. El contador debe transformar esa data en asientos contables para subir a Siigo.

### Input
Archivo **CSV** del Banco de Bogotá (encoding latin-1, valores monetarios en formato `$1,234.56`).

### Columnas relevantes del CSV
`Código Establecimiento`, `Valor IVA`, `Valor Propina`, `Valor Total`, `Valor Descuento`,
`Iva Comisión`, `Valor Retefuente`, `Valor ReteIva`, `Valor Neto Abonado`, `Valor ReteICA`, `Valor Venta`

### Lógica de transformación

**Paso 1 — Tabla dinámica:** Agrupar por `Código Establecimiento` y sumar todas las columnas monetarias.
Los 5 establecimientos son: `16026445`, `16026452`, `17058611`, `63308613`, `66424953` (pueden variar).

**Paso 2 — Tabla contable (asientos para Siigo):**

| Cuenta | Código Siigo | Débito | Crédito | Ajuste Discriminación |
|---|---|---|---|---|
| Caja | 1105 | — | Total Valor Total | — |
| Reteiva | 135517 | Total ReteIva | — | ReteIva × 100/15 |
| Reteica | 135518 | Total ReteICA | — | ReteICA × 1000/4.14 |
| Retefuente | 135515 | Total Retefuente | — | Retefuente × 100/1.5 |
| Comisiones bancarias | 5305 | Total Descuento | — | — |
| Banco de Bogotá | 111050 | Caja − ReteIva − ReteICA − Retefuente − Comisiones | — | — |
| **Total** | | = suma débitos | = Caja | |

**Validación:** Total Débitos debe ser exactamente igual a Total Créditos (principio de causalidad).
El "Banco de Bogotá" calculado coincide exactamente con la suma de `Valor Neto Abonado` del CSV.

**Tasas de retención:**
- Retefuente = 1.5% sobre `Valor Venta` (base sin IVA, donde Valor Venta = Valor Total / 1.19)
- ReteIVA = 15% del IVA (el Ajuste reconstruye el IVA base)
- ReteICA = 4.14‰ de la base ICA

### Output Excel (3 hojas)
1. `data_cruda` — CSV tal como viene del banco
2. `tabla_dinamica` — agrupada por establecimiento con fila de totales
3. `sigo_output` — tabla contable lista para digitar en Siigo

---

## Módulo 2: Registro de Ventas DIAN → Siigo ✅

### ¿Qué es?
La DIAN (Dirección de Impuestos y Aduanas Nacionales de Colombia) registra todas las facturas electrónicas emitidas. Usando un token de la DIAN se descarga un archivo con todas las ventas. Ese archivo debe convertirse al formato de importación masiva de **Siigo Cloud**.

### Input
Archivo de la DIAN en `.ods`, `.xlsx` o `.csv`. La hoja/tabla principal tiene estas columnas clave:
`Tipo de documento`, `Folio`, `Prefijo`, `Forma de Pago`, `Fecha Emisión`, `NIT Receptor`,
`Nombre Receptor`, `IVA`, `Total`, `Estado`, `Grupo`

Solo se procesan registros con `Estado` = "Aprobado..." (se filtra automáticamente).

### Lógica de transformación (DIAN → Siigo)

| Campo Siigo | Origen | Notas |
|---|---|---|
| Tipo de comprobante | Hardcoded | Siempre `"FV"` |
| Consecutivo | DIAN `Folio` | Directo |
| Identificación tercero | DIAN `NIT Receptor` | Directo |
| Código centro/subcentro de costos | DIAN `Prefijo` | Identifica la sede (FEA, FEB, FEV, OVD, FEQ) |
| Fecha de elaboración | DIAN `Fecha Emisión` | Directo |
| Código producto | Hardcoded | Siempre `"VENTAS"` |
| Identificación vendedor | Hardcoded | Siempre `"MARIA LUISA"` |
| Cantidad producto | Hardcoded | Siempre `1` |
| Valor unitario | Calculado | `Total − IVA` (base sin IVA, verificado con precisión $0.00) |
| Código forma de pago | Hardcoded | Siempre `"CONTADO"` |
| Valor Forma de Pago | DIAN `Total` | Directo |
| Todos los demás campos | — | Vacíos (None) |

**Nota importante:** El IVA en Colombia es 19%. `Valor unitario = Total - IVA` da exactamente la base gravable.
Los Prefijos corresponden a las 5 sedes de la empresa.

### Output Excel (2 hojas)
1. `data_cruda_dian` — archivo DIAN tal como llega
2. `ventas_siigo` — tabla en formato exacto de importación de Siigo, con fila de totales

---

## Módulos futuros (por construir)

La app está diseñada para crecer. Cada nuevo módulo se agrega como una función `render_*()` y se registra en el sidebar. Los próximos módulos planeados serán definidos con el contador de la empresa.

---

## Cómo correr localmente

```bash
cd /Users/alejomeek/Documents/automatizacion-contabilidad
pip3 install -r requirements.txt
streamlit run app.py
```

## requirements.txt
```
streamlit>=1.35.0
pandas>=2.0.0
openpyxl>=3.1.0
odfpy>=1.4.0
```

---

## Notas importantes para el desarrollo

- Los archivos del banco usan encoding **latin-1** (no utf-8). Siempre leer con `encoding="latin-1"`.
- La columna `Valor IVA` del banco tiene un espacio no rompible (`\xa0`) antes de "IVA". Normalizar con `replace("\xa0", " ")`.
- Los valores monetarios del banco vienen como strings: `"$1,234.56"` y `"$.00"`. Usar `parse_currency()`.
- El `Código Establecimiento` del banco tiene espacios al final. Hacer `.str.strip()`.
- En Streamlit, evitar expresiones ternarias con `\` en el nivel de módulo — Streamlit las interpreta como `st.write()` mágico y genera error. Usar `if/else` normales.
- Los logos están en la raíz del proyecto. Usar `os.path.dirname(os.path.abspath(__file__))` para construir la ruta.
