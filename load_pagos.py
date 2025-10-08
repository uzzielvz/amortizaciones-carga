#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Script para cargar tablas de amortización desde archivo Excel a base de datos SQLite.
Procesa múltiples hojas del archivo PAGOS.xlsx y las almacena en amortizaciones.db
"""

import pandas as pd
import sqlite3
import json
import sys
from datetime import datetime, timedelta


def serial_to_date(serial):
    """
    Convierte un número serial de Excel o un objeto datetime a formato de fecha 'YYYY-MM-DD'.
    
    Args:
        serial: Número serial de Excel (días desde 1899-12-30) o objeto datetime
    
    Returns:
        str: Fecha en formato 'YYYY-MM-DD' o None si el serial es inválido
    """
    try:
        if pd.isna(serial) or serial == '' or serial is None:
            return None
        # Si ya es un datetime, convertirlo directamente
        if isinstance(serial, datetime):
            return serial.strftime('%Y-%m-%d')
        # Si es un número serial de Excel, convertirlo
        base_date = datetime(1899, 12, 30)
        date_obj = base_date + timedelta(days=float(serial))
        return date_obj.strftime('%Y-%m-%d')
    except (ValueError, TypeError):
        return None


def safe_get(df, row, col, default=None):
    """
    Obtiene un valor de un DataFrame de forma segura, manejando índices fuera de rango.
    
    Args:
        df: DataFrame de pandas
        row: Índice de fila
        col: Índice de columna
        default: Valor por defecto si hay error
    
    Returns:
        Valor en la celda o default si hay error
    """
    try:
        if row >= len(df) or col >= len(df.columns):
            return default
        val = df.iloc[row, col]
        if pd.isna(val):
            return default
        return val
    except (IndexError, KeyError):
        return default


def extract_tasa(tasa_str):
    """
    Extrae el valor numérico de la tasa desde un string como '5.786 % mensual'.
    
    Args:
        tasa_str: String con la tasa
    
    Returns:
        float: Valor numérico de la tasa o None
    """
    try:
        if pd.isna(tasa_str) or tasa_str == '':
            return None
        # Buscar el primer número en el string
        parts = str(tasa_str).split()
        for part in parts:
            try:
                return float(part.replace(',', '.'))
            except ValueError:
                continue
        return None
    except:
        return None


def extract_base(base_str):
    """
    Extrae el valor numérico de la base desde un string como 'Base 0'.
    
    Args:
        base_str: String con la base
    
    Returns:
        int: Valor numérico de la base o 0
    """
    try:
        if pd.isna(base_str) or base_str == '':
            return 0
        # Buscar el número después de "Base"
        parts = str(base_str).split()
        for i, part in enumerate(parts):
            if 'base' in part.lower() and i + 1 < len(parts):
                try:
                    return int(parts[i + 1])
                except ValueError:
                    pass
        return 0
    except:
        return 0


def create_table(conn):
    """
    Crea la tabla 'amortizaciones' en la base de datos SQLite si no existe.
    
    Args:
        conn: Conexión a la base de datos SQLite
    """
    cursor = conn.cursor()
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS amortizaciones (
            acreditado_id TEXT,
            ciclo TEXT,
            name TEXT,
            tasa_iva REAL,
            monto_prestado REAL,
            monto_mov_bancario REAL,
            inicio DATE,
            fin DATE,
            periodicidad TEXT,
            metodo_calculo TEXT,
            base INTEGER,
            bank1 TEXT,
            bank2 TEXT,
            file_date DATE,
            total_principal REAL,
            total_interes REAL,
            grand_total REAL,
            pagos_json TEXT,
            PRIMARY KEY (acreditado_id, ciclo)
        )
    ''')
    conn.commit()


def process_sheet(df, sheet_name):
    """
    Procesa una hoja del Excel y extrae los datos de amortización.
    
    Args:
        df: DataFrame con los datos de la hoja
        sheet_name: Nombre de la hoja
    
    Returns:
        dict: Diccionario con los datos extraídos o None si hay error
    """
    try:
        # Verificar que la hoja tenga suficientes filas
        if len(df) < 7:
            print(f"  ⚠ Hoja '{sheet_name}' tiene muy pocas filas, se omite.")
            return None
        
        # Extraer metadatos de fila 2 (índice 2)
        acreditado_id = str(safe_get(df, 2, 1, '')).strip()
        name = str(safe_get(df, 2, 2, '')).strip()
        ciclo = str(safe_get(df, 2, 5, '')).strip()
        tasa_str = safe_get(df, 2, 8, '')
        tasa_iva = extract_tasa(tasa_str)
        bank1 = str(safe_get(df, 2, 10, '')).strip()
        
        # Extraer metadatos de fila 3 (índice 3)
        monto_prestado = safe_get(df, 3, 5, 0)
        monto_mov_bancario = safe_get(df, 3, 8, 0)
        bank2 = str(safe_get(df, 3, 10, '')).strip()
        
        # Convertir a float si es necesario
        try:
            monto_prestado = float(monto_prestado) if monto_prestado else 0
        except (ValueError, TypeError):
            monto_prestado = 0
            
        try:
            monto_mov_bancario = float(monto_mov_bancario) if monto_mov_bancario else 0
        except (ValueError, TypeError):
            monto_mov_bancario = 0
        
        # Extraer metadatos de fila 4 (índice 4)
        inicio_serial = safe_get(df, 4, 1, None)
        inicio = serial_to_date(inicio_serial)
        periodicidad = str(safe_get(df, 4, 5, '')).strip()
        metodo_calculo = str(safe_get(df, 4, 8, '')).strip()
        base_str = safe_get(df, 4, 10, 'Base 0')
        base = extract_base(base_str)
        
        # Extraer metadatos de fila 5 (índice 5)
        fin_serial = safe_get(df, 5, 1, None)
        fin = serial_to_date(fin_serial)
        
        # Validar que tengamos al menos el ID
        if not acreditado_id or acreditado_id == '' or acreditado_id == 'nan':
            print(f"  ⚠ Hoja '{sheet_name}' no tiene acreditado_id válido, se omite.")
            return None
        
        # Función auxiliar para convertir a float
        def to_float(val):
            try:
                return float(val) if val is not None and not pd.isna(val) else 0.0
            except (ValueError, TypeError):
                return 0.0
        
        # Función auxiliar para convertir datetime a string
        def datetime_to_str(val):
            try:
                if pd.isna(val) or val is None:
                    return None
                if isinstance(val, datetime):
                    return val.strftime('%Y-%m-%d')
                # Si es un número serial, convertirlo
                return serial_to_date(val)
            except:
                return None
        
        # Extraer pagos (empiezan en fila 9, índice 9)
        pagos = []
        for i in range(9, 50):  # Buscar hasta fila 50 para cubrir cualquier cantidad de pagos
            if i >= len(df):
                break
                
            no_pago = safe_get(df, i, 0, None)
            
            # Si no hay número de pago, probablemente terminaron los pagos
            if no_pago is None or no_pago == '' or pd.isna(no_pago):
                continue
            
            try:
                no_pago = int(float(no_pago))
            except (ValueError, TypeError):
                continue
            
            fecha_pago_val = safe_get(df, i, 1, None)
            fecha_pago = datetime_to_str(fecha_pago_val)
            
            pago = {
                'no_pago': no_pago,
                'fecha_pago': fecha_pago,
                'capital': to_float(safe_get(df, i, 2, 0)),
                'interes': to_float(safe_get(df, i, 3, 0)),
                'iva_interes': to_float(safe_get(df, i, 4, 0)),
                'comision': to_float(safe_get(df, i, 5, 0)),
                'iva_comision': to_float(safe_get(df, i, 6, 0)),
                'seguro': to_float(safe_get(df, i, 7, 0)),
                'iva_seguro': to_float(safe_get(df, i, 8, 0)),
                'saldo_capital': to_float(safe_get(df, i, 9, 0)),
                'cap_int_com_seg': to_float(safe_get(df, i, 10, 0)),
                'parcialidad': to_float(safe_get(df, i, 11, 0)),
                'credif': to_float(safe_get(df, i, 12, 0)),
                'total_pagar': to_float(safe_get(df, i, 13, 0))
            }
            
            pagos.append(pago)
        
        # Buscar fila de totales (buscar desde el final hasta encontrar totales válidos)
        total_principal = 0
        total_interes = 0
        grand_total = 0
        
        # La fila de totales generalmente está después de todos los pagos
        # Buscar desde el final hacia arriba
        for i in range(len(df) - 1, 8, -1):
            val_col2 = safe_get(df, i, 2, None)
            val_col3 = safe_get(df, i, 3, None)
            
            # La fila de totales tiene valores en col2 y col3, pero no tiene número de pago válido
            no_pago_check = safe_get(df, i, 0, None)
            if (val_col2 is not None and not pd.isna(val_col2) and 
                val_col3 is not None and not pd.isna(val_col3) and
                (no_pago_check is None or pd.isna(no_pago_check) or str(no_pago_check).strip() == '')):
                try:
                    total_principal = float(val_col2)
                    total_interes = float(val_col3)
                    # Grand total en col 13 (o col 11)
                    grand_total = to_float(safe_get(df, i, 13, 0))
                    if grand_total == 0:
                        grand_total = to_float(safe_get(df, i, 11, 0))
                    break
                except (ValueError, TypeError):
                    pass
        
        # Construir el registro
        record = {
            'acreditado_id': acreditado_id,
            'ciclo': ciclo if ciclo else '01',
            'name': name,
            'tasa_iva': tasa_iva,
            'monto_prestado': monto_prestado,
            'monto_mov_bancario': monto_mov_bancario,
            'inicio': inicio,
            'fin': fin,
            'periodicidad': periodicidad,
            'metodo_calculo': metodo_calculo,
            'base': base,
            'bank1': bank1,
            'bank2': bank2,
            'file_date': datetime.now().strftime('%Y-%m-%d'),
            'total_principal': total_principal,
            'total_interes': total_interes,
            'grand_total': grand_total,
            'pagos_json': json.dumps(pagos, ensure_ascii=False)
        }
        
        return record
        
    except Exception as e:
        print(f"  ✗ Error en hoja '{sheet_name}': {str(e)}")
        return None


def load_excel_to_db(excel_path, db_path='amortizaciones.db'):
    """
    Carga todas las hojas del archivo Excel a la base de datos SQLite.
    
    Args:
        excel_path: Ruta al archivo Excel
        db_path: Ruta a la base de datos SQLite (default: 'amortizaciones.db')
    """
    print(f"\n📊 Cargando datos desde '{excel_path}' a '{db_path}'...")
    
    try:
        # Leer todas las hojas del Excel
        excel_file = pd.ExcelFile(excel_path)
        sheet_names = excel_file.sheet_names
        
        print(f"📄 Hojas encontradas: {len(sheet_names)}")
        
        # Conectar a la base de datos
        conn = sqlite3.connect(db_path)
        create_table(conn)
        
        # Contador de hojas procesadas
        loaded_count = 0
        skipped_count = 0
        
        # Procesar cada hoja
        for sheet_name in sheet_names:
            # Saltar hojas vacías o con nombres genéricos
            if sheet_name.lower() in ['hoja1', 'sheet1', 'hoja 1', 'sheet 1']:
                print(f"  ⊘ Saltando hoja '{sheet_name}' (hoja genérica)")
                skipped_count += 1
                continue
            
            print(f"\n  → Procesando hoja '{sheet_name}'...")
            
            try:
                # Leer la hoja sin headers
                df = pd.read_excel(excel_path, sheet_name=sheet_name, header=None)
                
                # Procesar la hoja
                record = process_sheet(df, sheet_name)
                
                if record:
                    # Insertar o actualizar en la base de datos
                    cursor = conn.cursor()
                    cursor.execute('''
                        INSERT OR REPLACE INTO amortizaciones (
                            acreditado_id, ciclo, name, tasa_iva, monto_prestado,
                            monto_mov_bancario, inicio, fin, periodicidad,
                            metodo_calculo, base, bank1, bank2, file_date,
                            total_principal, total_interes, grand_total, pagos_json
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (
                        record['acreditado_id'],
                        record['ciclo'],
                        record['name'],
                        record['tasa_iva'],
                        record['monto_prestado'],
                        record['monto_mov_bancario'],
                        record['inicio'],
                        record['fin'],
                        record['periodicidad'],
                        record['metodo_calculo'],
                        record['base'],
                        record['bank1'],
                        record['bank2'],
                        record['file_date'],
                        record['total_principal'],
                        record['total_interes'],
                        record['grand_total'],
                        record['pagos_json']
                    ))
                    conn.commit()
                    
                    print(f"    ✓ Cargada amortización ID={record['acreditado_id']}, Ciclo={record['ciclo']}")
                    loaded_count += 1
                else:
                    skipped_count += 1
                    
            except Exception as e:
                print(f"  ✗ Error en hoja '{sheet_name}': {str(e)}")
                skipped_count += 1
                continue
        
        # Cerrar conexión
        conn.close()
        
        # Resumen
        print(f"\n{'='*60}")
        print(f"✓ Proceso completado:")
        print(f"  • Cargadas: {loaded_count} amortizaciones en '{db_path}'")
        print(f"  • Omitidas: {skipped_count} hojas")
        print(f"{'='*60}\n")
        
    except FileNotFoundError:
        print(f"✗ Error: No se encontró el archivo '{excel_path}'")
        sys.exit(1)
    except Exception as e:
        print(f"✗ Error fatal: {str(e)}")
        sys.exit(1)


if __name__ == '__main__':
    # Usar argumento de línea de comandos o archivo por defecto
    if len(sys.argv) > 1:
        excel_file = sys.argv[1]
    else:
        excel_file = 'PAGOS.xlsx'
    
    load_excel_to_db(excel_file)
