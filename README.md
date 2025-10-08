# Sistema de Amortizaciones

Sistema para convertir archivos Excel con múltiples hojas de amortización a una base de datos SQLite para consultas rápidas.

## Requisitos

- Python 3.7+
- pandas
- openpyxl

```bash
pip install pandas openpyxl
```

## Uso

### Cargar datos

Convierte el archivo Excel a base de datos:

```bash
python load_pagos.py
```

O especifica un archivo:

```bash
python load_pagos.py archivo.xlsx
```

### Consultar datos

Script interactivo para consultas:

```bash
python consultar.py
```

Opciones disponibles:
- Ver resumen general
- Buscar cliente por ID o nombre
- Top 10 préstamos más grandes
- Listar todos los clientes
- Filtrar por banco
- Filtrar por monto mínimo
- Ver pagos detallados de un cliente

## Estructura de la base de datos

Tabla: `amortizaciones`

Campos principales:
- acreditado_id (TEXT) - ID del cliente
- ciclo (TEXT) - Ciclo del préstamo
- name (TEXT) - Nombre del cliente
- tasa_iva (REAL) - Tasa con IVA
- monto_prestado (REAL) - Monto del préstamo
- inicio (DATE) - Fecha de inicio
- fin (DATE) - Fecha de fin
- total_principal (REAL) - Total del capital
- total_interes (REAL) - Total de intereses
- grand_total (REAL) - Total a pagar
- pagos_json (TEXT) - Detalle de 16 pagos en formato JSON

Primary Key: (acreditado_id, ciclo)

## Otras formas de consultar

### DB Browser for SQLite

Herramienta gráfica gratuita para ver y consultar la base de datos sin programar.

Descargar: https://sqlitebrowser.org/

### Excel

Datos → Obtener datos → Base de datos SQLite → Seleccionar amortizaciones.db

### Power BI

Conectar a base de datos SQLite para crear dashboards y reportes visuales.

## Archivos

- `load_pagos.py` - Script de carga Excel a DB
- `consultar.py` - Script de consultas interactivas
- `amortizaciones.db` - Base de datos SQLite
- `PAGOS.xlsx` - Archivo Excel fuente

## Notas

- La carga usa INSERT OR REPLACE, por lo que actualiza registros existentes
- Los pagos se almacenan en formato JSON para mantener la estructura completa
- El script salta automáticamente hojas vacías o con nombre genérico (ej: "Hoja1")

