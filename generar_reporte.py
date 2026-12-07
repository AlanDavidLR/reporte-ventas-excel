#!/usr/bin/env python3
"""Uso:
    python generar_reporte.py ventas.csv                  # crea reporte_ventas.xlsx
    python generar_reporte.py ventas.xlsx -o mi_reporte.xlsx --titulo "Ventas 2025"
"""
import argparse
import sys

from reporte import ErrorDatos, cargar_ventas, construir_excel


def main():
    ap = argparse.ArgumentParser(description="Genera un reporte de ventas en Excel.")
    ap.add_argument("entrada", help="archivo de ventas (.csv o .xlsx)")
    ap.add_argument("-o", "--salida", default="reporte_ventas.xlsx")
    ap.add_argument("--titulo", default="Reporte de ventas")
    a = ap.parse_args()
    try:
        df, avisos = cargar_ventas(a.entrada)
    except ErrorDatos as e:
        print(f"Error: {e}")
        sys.exit(1)
    for aviso in avisos:
        print("Aviso:", aviso)
    r = construir_excel(df, a.salida, a.titulo)
    print(f"Reporte generado: {a.salida}")
    print(f"  Ventas totales: ${r['total']:,.2f} en {r['operaciones']} operaciones")
    print(f"  Mejor mes: {r['mejor_mes'][0]} · Producto estrella: {r['mejor_producto'][0]}")


if __name__ == "__main__":
    main()
