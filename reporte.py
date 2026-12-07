"""reporte.py — Lee un archivo de ventas (CSV o Excel) y genera un reporte
profesional en Excel: resumen con indicadores, ventas por mes, por producto y
por vendedor, con gráficas, y los datos limpios para filtrar.

Columnas requeridas en el archivo de entrada:
    fecha, vendedor, producto, cantidad, precio_unitario
"""
import os
import unicodedata

import pandas as pd

COLUMNAS = ["fecha", "vendedor", "producto", "cantidad", "precio_unitario"]
MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun",
         "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]


class ErrorDatos(ValueError):
    """El archivo de entrada no se puede usar (con un mensaje claro)."""


def _normalizar(nombre):
    """'Precio Unitario ' -> 'precio_unitario' (sin acentos ni mayúsculas)."""
    s = unicodedata.normalize("NFKD", str(nombre)).encode("ascii", "ignore").decode()
    return s.strip().lower().replace(" ", "_")


def cargar_ventas(ruta):
    """Carga y valida el archivo. Devuelve (DataFrame limpio, [advertencias]).

    Las filas inválidas (fecha ilegible, cantidad o precio no numéricos o
    negativos) se descartan y se reportan en las advertencias, en vez de
    romper el reporte o falsear los totales en silencio.
    """
    if not os.path.exists(ruta):
        raise ErrorDatos(f"No existe el archivo: {ruta}")
    ext = os.path.splitext(ruta)[1].lower()
    try:
        crudo = pd.read_excel(ruta) if ext in (".xlsx", ".xls") else pd.read_csv(ruta)
    except Exception as e:
        raise ErrorDatos(f"No pude leer el archivo ({e})") from e

    crudo.columns = [_normalizar(c) for c in crudo.columns]
    faltan = [c for c in COLUMNAS if c not in crudo.columns]
    if faltan:
        raise ErrorDatos("Faltan columnas: " + ", ".join(faltan)
                         + ". Se esperan: " + ", ".join(COLUMNAS))

    df = crudo[COLUMNAS].copy()
    total = len(df)
    df["fecha"] = pd.to_datetime(df["fecha"], errors="coerce")
    df["cantidad"] = pd.to_numeric(df["cantidad"], errors="coerce")
    df["precio_unitario"] = pd.to_numeric(df["precio_unitario"], errors="coerce")
    df["vendedor"] = df["vendedor"].fillna("").astype(str).str.strip()
    df["producto"] = df["producto"].fillna("").astype(str).str.strip()

    valido = (df["fecha"].notna() & df["cantidad"].notna()
              & df["precio_unitario"].notna()
              & (df["cantidad"] > 0) & (df["precio_unitario"] >= 0)
              & (df["vendedor"] != "") & (df["producto"] != ""))
    descartadas = int((~valido).sum())
    df = df[valido].reset_index(drop=True)
    if df.empty:
        raise ErrorDatos("No hay filas válidas en el archivo.")

    df["importe"] = (df["cantidad"] * df["precio_unitario"]).round(2)
    avisos = []
    if descartadas:
        avisos.append(f"Se descartaron {descartadas} de {total} filas con datos inválidos.")
    return df.sort_values("fecha").reset_index(drop=True), avisos


def calcular_resumen(df):
    """Indicadores y tablas agregadas (todo calculado con pandas)."""
    por_mes = (df.assign(mes=df["fecha"].dt.to_period("M"))
                 .groupby("mes")
                 .agg(ventas=("importe", "sum"), unidades=("cantidad", "sum"),
                      operaciones=("importe", "size"))
                 .reset_index())
    por_mes["etiqueta"] = por_mes["mes"].apply(lambda p: f"{MESES[p.month - 1]} {p.year}")
    por_producto = (df.groupby("producto")
                      .agg(ventas=("importe", "sum"), unidades=("cantidad", "sum"))
                      .sort_values("ventas", ascending=False).reset_index())
    por_vendedor = (df.groupby("vendedor")
                      .agg(ventas=("importe", "sum"), operaciones=("importe", "size"))
                      .sort_values("ventas", ascending=False).reset_index())
    total = float(df["importe"].sum())
    mejor_mes = por_mes.loc[por_mes["ventas"].idxmax()]
    return {
        "total": total,
        "operaciones": int(len(df)),
        "unidades": float(df["cantidad"].sum()),
        "ticket_promedio": total / len(df),
        "desde": df["fecha"].min().date(),
        "hasta": df["fecha"].max().date(),
        "mejor_mes": (mejor_mes["etiqueta"], float(mejor_mes["ventas"])),
        "mejor_producto": (por_producto.iloc[0]["producto"], float(por_producto.iloc[0]["ventas"])),
        "mejor_vendedor": (por_vendedor.iloc[0]["vendedor"], float(por_vendedor.iloc[0]["ventas"])),
        "por_mes": por_mes, "por_producto": por_producto, "por_vendedor": por_vendedor,
    }


def construir_excel(df, salida, titulo="Reporte de ventas"):
    """Escribe el reporte en `salida` (.xlsx) y devuelve el resumen calculado."""
    r = calcular_resumen(df)
    with pd.ExcelWriter(salida, engine="xlsxwriter",
                        datetime_format="dd/mm/yyyy") as xl:
        wb = xl.book
        azul = "#2F4F7F"
        f_titulo = wb.add_format({"bold": True, "font_size": 20, "font_color": azul})
        f_sub = wb.add_format({"font_color": "#666666"})
        f_enc = wb.add_format({"bold": True, "bg_color": azul, "font_color": "white",
                               "border": 1, "align": "center"})
        f_dinero = wb.add_format({"num_format": "$#,##0.00", "border": 1})
        f_num = wb.add_format({"num_format": "#,##0", "border": 1})
        f_txt = wb.add_format({"border": 1})
        f_kpi_t = wb.add_format({"font_color": "#666666", "font_size": 10})
        f_kpi_v = wb.add_format({"bold": True, "font_size": 16, "font_color": azul,
                                 "num_format": "$#,##0.00"})
        f_kpi_n = wb.add_format({"bold": True, "font_size": 16, "font_color": azul,
                                 "num_format": "#,##0"})
        f_kpi_s = wb.add_format({"bold": True, "font_size": 12, "font_color": azul})

        # ---- Resumen
        ws = wb.add_worksheet("Resumen")
        xl.sheets["Resumen"] = ws
        ws.hide_gridlines(2)
        ws.set_column("A:A", 3)
        ws.set_column("B:G", 22)
        ws.write("B1", titulo, f_titulo)
        ws.write("B2", f"Periodo: {r['desde']:%d/%m/%Y} al {r['hasta']:%d/%m/%Y}", f_sub)
        kpis = [("B", "Ventas totales", r["total"], f_kpi_v),
                ("C", "Operaciones", r["operaciones"], f_kpi_n),
                ("D", "Unidades vendidas", r["unidades"], f_kpi_n),
                ("E", "Ticket promedio", r["ticket_promedio"], f_kpi_v)]
        for col, nombre, valor, fmt in kpis:
            ws.write(f"{col}4", nombre, f_kpi_t)
            ws.write(f"{col}5", valor, fmt)
        ws.write("B7", "Mejor mes", f_kpi_t)
        ws.write("B8", f"{r['mejor_mes'][0]}  (${r['mejor_mes'][1]:,.0f})", f_kpi_s)
        ws.write("C7", "Producto estrella", f_kpi_t)
        ws.write("C8", r["mejor_producto"][0], f_kpi_s)
        ws.write("E7", "Mejor vendedor", f_kpi_t)
        ws.write("E8", r["mejor_vendedor"][0], f_kpi_s)

        # ---- Por mes
        m = r["por_mes"]
        ws_m = wb.add_worksheet("Por mes")
        xl.sheets["Por mes"] = ws_m
        ws_m.set_column("A:A", 14); ws_m.set_column("B:D", 16)
        for j, h in enumerate(["Mes", "Ventas", "Unidades", "Operaciones"]):
            ws_m.write(0, j, h, f_enc)
        for i, fila in m.iterrows():
            ws_m.write(i + 1, 0, fila["etiqueta"], f_txt)
            ws_m.write(i + 1, 1, fila["ventas"], f_dinero)
            ws_m.write(i + 1, 2, fila["unidades"], f_num)
            ws_m.write(i + 1, 3, fila["operaciones"], f_num)
        n = len(m)
        graf = wb.add_chart({"type": "column"})
        graf.add_series({"name": "Ventas", "categories": ["Por mes", 1, 0, n, 0],
                         "values": ["Por mes", 1, 1, n, 1], "fill": {"color": azul}})
        graf.set_title({"name": "Ventas por mes"}); graf.set_legend({"none": True})
        graf.set_y_axis({"num_format": "$#,##0"}); graf.set_size({"width": 720, "height": 340})
        ws.insert_chart("B10", graf)

        # ---- Por producto
        p = r["por_producto"]
        ws_p = wb.add_worksheet("Por producto")
        xl.sheets["Por producto"] = ws_p
        ws_p.set_column("A:A", 30); ws_p.set_column("B:C", 16)
        for j, h in enumerate(["Producto", "Ventas", "Unidades"]):
            ws_p.write(0, j, h, f_enc)
        for i, fila in p.iterrows():
            ws_p.write(i + 1, 0, fila["producto"], f_txt)
            ws_p.write(i + 1, 1, fila["ventas"], f_dinero)
            ws_p.write(i + 1, 2, fila["unidades"], f_num)
        top = min(10, len(p))
        graf2 = wb.add_chart({"type": "bar"})
        graf2.add_series({"name": "Ventas", "categories": ["Por producto", 1, 0, top, 0],
                          "values": ["Por producto", 1, 1, top, 1], "fill": {"color": "#4F81BD"}})
        graf2.set_title({"name": f"Top {top} productos"}); graf2.set_legend({"none": True})
        graf2.set_y_axis({"reverse": True}); graf2.set_x_axis({"num_format": "$#,##0"})
        graf2.set_size({"width": 720, "height": 360})
        ws_p.insert_chart("E2", graf2)

        # ---- Por vendedor
        v = r["por_vendedor"]
        ws_v = wb.add_worksheet("Por vendedor")
        xl.sheets["Por vendedor"] = ws_v
        ws_v.set_column("A:A", 24); ws_v.set_column("B:C", 16)
        for j, h in enumerate(["Vendedor", "Ventas", "Operaciones"]):
            ws_v.write(0, j, h, f_enc)
        for i, fila in v.iterrows():
            ws_v.write(i + 1, 0, fila["vendedor"], f_txt)
            ws_v.write(i + 1, 1, fila["ventas"], f_dinero)
            ws_v.write(i + 1, 2, fila["operaciones"], f_num)
        graf3 = wb.add_chart({"type": "pie"})
        graf3.add_series({"name": "Ventas", "categories": ["Por vendedor", 1, 0, len(v), 0],
                          "values": ["Por vendedor", 1, 1, len(v), 1],
                          "data_labels": {"percentage": True}})
        graf3.set_title({"name": "Participación por vendedor"}); graf3.set_size({"width": 480, "height": 340})
        ws_v.insert_chart("E2", graf3)

        # ---- Datos (limpios, filtrables, con total por fórmula)
        datos = df[["fecha", "vendedor", "producto", "cantidad", "precio_unitario", "importe"]]
        datos.to_excel(xl, sheet_name="Datos", index=False, startrow=1, header=False)
        ws_d = xl.sheets["Datos"]
        for j, h in enumerate(["Fecha", "Vendedor", "Producto", "Cantidad",
                               "Precio unitario", "Importe"]):
            ws_d.write(0, j, h, f_enc)
        n_d = len(datos)
        ws_d.autofilter(0, 0, n_d, 5)
        ws_d.freeze_panes(1, 0)
        ws_d.set_column("A:A", 12)
        ws_d.set_column("B:C", 24)
        ws_d.set_column("D:D", 10, f_num)
        ws_d.set_column("E:F", 16, f_dinero)
        ws_d.write(n_d + 2, 4, "Total", wb.add_format({"bold": True}))
        ws_d.write_formula(n_d + 2, 5, f"=SUM(F2:F{n_d + 1})",
                           wb.add_format({"bold": True, "num_format": "$#,##0.00"}),
                           float(datos["importe"].sum()))
    return r
