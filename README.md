# reporte-ventas-excel

Convierte un archivo de ventas (CSV o Excel) en un **reporte profesional en Excel**, en segundos y sin trabajo manual: indicadores clave, ventas por mes, por producto y por vendedor, con gráficas y los datos limpios listos para filtrar.

Pensado para pequeños negocios que hoy arman este reporte a mano cada semana o cada mes.

📎 **Ejemplo ya generado:** [`ejemplo/reporte_ejemplo.xlsx`](ejemplo/reporte_ejemplo.xlsx) (datos ficticios de una papelería).

## Qué incluye el reporte

| Hoja | Contenido |
|---|---|
| **Resumen** | Ventas totales, operaciones, unidades, ticket promedio, mejor mes, producto estrella y mejor vendedor, con gráfica de ventas por mes |
| **Por mes** | Ventas, unidades y operaciones de cada mes |
| **Por producto** | Ranking completo y gráfica del Top 10 |
| **Por vendedor** | Ventas por persona y su participación |
| **Datos** | Los datos limpios con filtros, encabezado fijo y total calculado con fórmula |

## Uso

```bash
pip install -r requirements.txt
python generar_reporte.py ventas.csv                       # crea reporte_ventas.xlsx
python generar_reporte.py ventas.xlsx -o enero.xlsx --titulo "Ventas de enero"
```

**Formato de entrada** (CSV o Excel, una fila por venta):

| fecha | vendedor | producto | cantidad | precio_unitario |
|---|---|---|---|---|
| 2025-01-05 | Ana | Cuaderno profesional | 2 | 38.50 |

Los nombres de columna aceptan mayúsculas, espacios y acentos (`Precio Unitario` funciona).

## Cuida tus datos

- Las filas con **fecha ilegible, cantidad o precio inválido, o campos vacíos se descartan y se te avisa** cuántas fueron, para que los totales no se falseen en silencio.
- Si faltan columnas, el programa dice exactamente cuáles.

## Probarlo con datos de ejemplo

```bash
python generar_datos_ejemplo.py        # crea ejemplo/ventas_ejemplo.csv (ficticio, con 3 filas con errores a propósito)
python generar_reporte.py ejemplo/ventas_ejemplo.csv -o ejemplo/reporte_ejemplo.xlsx
python -m pytest -q tests              # 6 pruebas automáticas
```

## Tecnologías

Python · pandas · XlsxWriter · openpyxl · pytest

## ¿Necesitas algo parecido?

Puedo adaptarlo a tu formato de archivo, a tus indicadores o conectarlo a tu sistema, y dejarlo para que se genere solo cada semana.

## Autor

Alan David López Rojas — Ingeniero en Desarrollo de Software. Hecho con asistencia de IA; el diseño, las pruebas y la revisión son del autor.

## Licencia

MIT
