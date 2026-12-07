#!/usr/bin/env python3
"""Genera un archivo de ventas FICTICIO para probar el reporte.

Datos inventados (papelería), con una semilla fija para que sea reproducible.
Incluye a propósito unas pocas filas con errores para mostrar la validación.
"""
import csv
import os
import random
from datetime import date, timedelta

random.seed(42)
PRODUCTOS = {"Cuaderno profesional": 38, "Pluma azul (caja)": 55, "Lápiz HB (caja)": 42,
             "Marcatextos": 18, "Folder carta": 6, "Calculadora básica": 120,
             "Mochila escolar": 260, "Colores 24 pzas": 65, "Tijeras": 28,
             "Pegamento en barra": 15, "Hojas blancas (500)": 95, "Engrapadora": 85}
VENDEDORES = ["Ana", "Luis", "Marcela", "Jorge"]
# Temporada escolar: más ventas en agosto y enero
PESO_MES = {1: 1.4, 2: 0.9, 3: 0.9, 4: 0.8, 5: 0.8, 6: 0.8,
            7: 1.0, 8: 2.0, 9: 1.2, 10: 0.9, 11: 0.9, 12: 0.8}


def main():
    inicio = date(2025, 1, 1)
    filas = []
    for d in range(365):
        dia = inicio + timedelta(days=d)
        if dia.weekday() == 6:
            continue
        for _ in range(int(random.gauss(5, 1.5) * PESO_MES[dia.month]) + 1):
            prod = random.choices(list(PRODUCTOS), weights=[3, 3, 2, 2, 4, 1, 1, 2, 2, 2, 2, 1])[0]
            precio = round(PRODUCTOS[prod] * random.uniform(0.97, 1.05), 2)
            filas.append([dia.isoformat(), random.choice(VENDEDORES), prod,
                          random.randint(1, 6), precio])
    # filas con errores para demostrar la validación
    filas += [["fecha-mala", "Ana", "Tijeras", 2, 28], ["2025-03-10", "Luis", "Folder carta", -1, 6],
              ["2025-03-11", "", "Marcatextos", 1, 18]]
    ruta = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ejemplo", "ventas_ejemplo.csv")
    with open(ruta, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["fecha", "vendedor", "producto", "cantidad", "precio_unitario"])
        w.writerows(filas)
    print(f"{len(filas)} filas -> {ruta}")


if __name__ == "__main__":
    main()
