import os
import sys

import openpyxl
import pandas as pd
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from reporte import ErrorDatos, calcular_resumen, cargar_ventas, construir_excel


def _csv(tmp_path, filas, columnas="fecha,vendedor,producto,cantidad,precio_unitario"):
    ruta = tmp_path / "v.csv"
    ruta.write_text(columnas + "\n" + "\n".join(filas) + "\n", encoding="utf-8")
    return str(ruta)


def test_calcula_importes_y_totales(tmp_path):
    ruta = _csv(tmp_path, ["2025-01-05,Ana,Lápiz,2,10", "2025-01-06,Luis,Pluma,1,5.5",
                           "2025-02-01,Ana,Lápiz,3,10"])
    df, avisos = cargar_ventas(ruta)
    r = calcular_resumen(df)
    assert avisos == []
    assert r["total"] == pytest.approx(55.5)          # 20 + 5.5 + 30
    assert r["operaciones"] == 3
    assert r["mejor_producto"][0] == "Lápiz"
    assert r["mejor_vendedor"][0] == "Ana"
    assert r["mejor_mes"][0] == "Feb 2025"          # feb 30 > ene 25.5


def test_descarta_filas_invalidas_y_avisa(tmp_path):
    ruta = _csv(tmp_path, ["2025-01-05,Ana,Lápiz,2,10", "no-es-fecha,Ana,Lápiz,1,10",
                           "2025-01-06,Ana,Lápiz,-1,10", "2025-01-07,,Lápiz,1,10",
                           "2025-01-08,Ana,Lápiz,abc,10"])
    df, avisos = cargar_ventas(ruta)
    assert len(df) == 1
    assert "4 de 5" in avisos[0]


def test_columnas_con_mayusculas_y_acentos(tmp_path):
    ruta = _csv(tmp_path, ["2025-01-05,Ana,Lápiz,2,10"],
                columnas="Fecha, Vendedor ,Producto,Cantidad,Precio Unitario")
    df, _ = cargar_ventas(ruta)
    assert len(df) == 1


def test_error_claro_si_faltan_columnas(tmp_path):
    ruta = _csv(tmp_path, ["2025-01-05,Ana,2"], columnas="fecha,vendedor,cantidad")
    with pytest.raises(ErrorDatos, match="Faltan columnas"):
        cargar_ventas(ruta)


def test_error_si_no_existe_el_archivo(tmp_path):
    with pytest.raises(ErrorDatos, match="No existe"):
        cargar_ventas(str(tmp_path / "nada.csv"))


def test_excel_generado_correcto(tmp_path):
    ruta = _csv(tmp_path, ["2025-01-05,Ana,Lápiz,2,10", "2025-02-06,Luis,Pluma,1,5.5"])
    df, _ = cargar_ventas(ruta)
    salida = str(tmp_path / "r.xlsx")
    construir_excel(df, salida, "Prueba")
    wb = openpyxl.load_workbook(salida)
    assert wb.sheetnames == ["Resumen", "Por mes", "Por producto", "Por vendedor", "Datos"]
    datos = wb["Datos"]
    assert datos["A1"].value == "Fecha"
    assert datos["C2"].value == "Lápiz"                  # la 1ª fila de datos NO se pisa
    assert datos["F5"].value == "=SUM(F2:F3)"             # total como fórmula
    assert datos["E5"].value == "Total"
    assert wb["Resumen"]["B1"].value == "Prueba"
    assert len(wb["Resumen"]._charts) == 1
