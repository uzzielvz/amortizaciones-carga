"""
Script simple para consultar la base de datos de amortizaciones
Uso: python consultar.py
"""

import sqlite3
import json

def menu():
    print("\n" + "="*70)
    print("CONSULTAS RÁPIDAS - Base de Datos Amortizaciones")
    print("="*70)
    print("\n1. Ver resumen general")
    print("2. Buscar cliente por ID o nombre")
    print("3. Top 10 préstamos más grandes")
    print("4. Listar todos los clientes")
    print("5. Clientes por banco")
    print("6. Préstamos mayores a cierto monto")
    print("7. Ver pagos de un cliente específico")
    print("8. Salir")
    return input("\nSelecciona una opción (1-8): ")

def resumen_general():
    conn = sqlite3.connect('amortizaciones.db')
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT 
            COUNT(*) as total,
            SUM(monto_prestado) as prestado,
            SUM(total_interes) as interes,
            SUM(grand_total) as total,
            AVG(monto_prestado) as promedio,
            MIN(monto_prestado) as minimo,
            MAX(monto_prestado) as maximo
        FROM amortizaciones
    """)
    
    datos = cursor.fetchone()
    
    print("\n" + "="*70)
    print("RESUMEN GENERAL DEL NEGOCIO")
    print("="*70)
    print(f"\n📊 Clientes activos      : {datos[0]}")
    print(f"💰 Total prestado        : ${datos[1]:,.2f}")
    print(f"💵 Total intereses       : ${datos[2]:,.2f}")
    print(f"💎 Total a recuperar     : ${datos[3]:,.2f}")
    print(f"📈 Promedio por préstamo : ${datos[4]:,.2f}")
    print(f"📉 Préstamo mínimo       : ${datos[5]:,.2f}")
    print(f"📈 Préstamo máximo       : ${datos[6]:,.2f}")
    
    conn.close()

def buscar_cliente():
    busqueda = input("\nIngresa ID o nombre del cliente: ").strip()
    
    conn = sqlite3.connect('amortizaciones.db')
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT acreditado_id, name, monto_prestado, inicio, fin, 
               total_principal, total_interes, grand_total, bank1, bank2
        FROM amortizaciones 
        WHERE acreditado_id LIKE ? OR name LIKE ?
    """, (f'%{busqueda}%', f'%{busqueda}%'))
    
    resultados = cursor.fetchall()
    
    if not resultados:
        print(f"\n❌ No se encontraron clientes con '{busqueda}'")
    else:
        for r in resultados:
            print("\n" + "="*70)
            print(f"ID: {r[0]} - {r[1]}")
            print("="*70)
            print(f"💰 Monto Prestado   : ${r[2]:,.2f}")
            print(f"📅 Inicio           : {r[3]}")
            print(f"📅 Fin              : {r[4]}")
            print(f"💵 Total Principal  : ${r[5]:,.2f}")
            print(f"💵 Total Interés    : ${r[6]:,.2f}")
            print(f"💎 TOTAL A PAGAR    : ${r[7]:,.2f}")
            print(f"🏦 Bancos           : {r[8]}, {r[9]}")
    
    conn.close()

def top_prestamos():
    conn = sqlite3.connect('amortizaciones.db')
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT name, monto_prestado, grand_total
        FROM amortizaciones 
        ORDER BY grand_total DESC
        LIMIT 10
    """)
    
    print("\n" + "="*70)
    print("TOP 10 PRÉSTAMOS MÁS GRANDES")
    print("="*70)
    print(f"\n{'#':<4} {'CLIENTE':<30} {'PRESTADO':<15} {'TOTAL':<15}")
    print("-"*70)
    
    for i, r in enumerate(cursor.fetchall(), 1):
        print(f"{i:<4} {r[0]:<30} ${r[1]:>12,.2f}  ${r[2]:>12,.2f}")
    
    conn.close()

def listar_todos():
    conn = sqlite3.connect('amortizaciones.db')
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT acreditado_id, name, monto_prestado, inicio, grand_total
        FROM amortizaciones 
        ORDER BY acreditado_id
    """)
    
    print("\n" + "="*70)
    print("TODOS LOS CLIENTES")
    print("="*70)
    print(f"\n{'ID':<8} {'NOMBRE':<25} {'PRESTADO':<15} {'INICIO':<12} {'TOTAL':<15}")
    print("-"*70)
    
    for r in cursor.fetchall():
        print(f"{r[0]:<8} {r[1]:<25} ${r[2]:>12,.2f}  {r[3]:<12} ${r[4]:>12,.2f}")
    
    conn.close()

def por_banco():
    conn = sqlite3.connect('amortizaciones.db')
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT bank1, COUNT(*) as cantidad, SUM(monto_prestado) as total
        FROM amortizaciones 
        GROUP BY bank1
        ORDER BY total DESC
    """)
    
    print("\n" + "="*70)
    print("PRÉSTAMOS POR BANCO")
    print("="*70)
    print(f"\n{'BANCO':<15} {'CLIENTES':<12} {'TOTAL PRESTADO':<20}")
    print("-"*70)
    
    for r in cursor.fetchall():
        if r[0]:  # Solo si hay banco
            print(f"{r[0]:<15} {r[1]:<12} ${r[2]:>17,.2f}")
    
    conn.close()

def por_monto():
    try:
        monto_min = float(input("\nMonto mínimo: $"))
        
        conn = sqlite3.connect('amortizaciones.db')
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT acreditado_id, name, monto_prestado, grand_total
            FROM amortizaciones 
            WHERE monto_prestado >= ?
            ORDER BY monto_prestado DESC
        """, (monto_min,))
        
        resultados = cursor.fetchall()
        
        print(f"\n" + "="*70)
        print(f"PRÉSTAMOS MAYORES A ${monto_min:,.2f}")
        print("="*70)
        print(f"\n{'ID':<8} {'CLIENTE':<25} {'PRESTADO':<15} {'TOTAL':<15}")
        print("-"*70)
        
        for r in resultados:
            print(f"{r[0]:<8} {r[1]:<25} ${r[2]:>12,.2f}  ${r[3]:>12,.2f}")
        
        print(f"\n✓ Total encontrados: {len(resultados)}")
        
        conn.close()
    except ValueError:
        print("❌ Monto inválido")

def ver_pagos():
    cliente_id = input("\nIngresa ID del cliente: ").strip()
    
    conn = sqlite3.connect('amortizaciones.db')
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT name, pagos_json
        FROM amortizaciones 
        WHERE acreditado_id = ?
    """, (cliente_id,))
    
    resultado = cursor.fetchone()
    
    if not resultado:
        print(f"\n❌ No se encontró cliente con ID '{cliente_id}'")
    else:
        nombre, pagos_json = resultado
        pagos = json.loads(pagos_json)
        
        print("\n" + "="*70)
        print(f"PAGOS DE: {nombre} (ID: {cliente_id})")
        print("="*70)
        print(f"\n{'#':<4} {'FECHA':<12} {'CAPITAL':<14} {'INTERÉS':<14} {'TOTAL':<14}")
        print("-"*70)
        
        for p in pagos:
            print(f"{p['no_pago']:<4} {p['fecha_pago']:<12} ${p['capital']:>11,.2f}  ${p['interes']:>11,.2f}  ${p['total_pagar']:>11,.2f}")
        
        print("-"*70)
        total_capital = sum(p['capital'] for p in pagos)
        total_interes = sum(p['interes'] for p in pagos)
        total_pagar = sum(p['total_pagar'] for p in pagos)
        
        print(f"{'TOTAL':<17} ${total_capital:>11,.2f}  ${total_interes:>11,.2f}  ${total_pagar:>11,.2f}")
    
    conn.close()

def main():
    while True:
        opcion = menu()
        
        if opcion == '1':
            resumen_general()
        elif opcion == '2':
            buscar_cliente()
        elif opcion == '3':
            top_prestamos()
        elif opcion == '4':
            listar_todos()
        elif opcion == '5':
            por_banco()
        elif opcion == '6':
            por_monto()
        elif opcion == '7':
            ver_pagos()
        elif opcion == '8':
            print("\n👋 ¡Hasta luego!\n")
            break
        else:
            print("\n❌ Opción inválida")
        
        input("\nPresiona ENTER para continuar...")

if __name__ == '__main__':
    print("\n🚀 Iniciando sistema de consultas...")
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n👋 ¡Hasta luego!\n")

