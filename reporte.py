import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo


ARCHIVO_DATOS = Path("datos_ventas.csv")
ARCHIVO_REPORTE = Path("reporte_profesional.xlsx")


def crear_datos_prueba():
    if ARCHIVO_DATOS.exists():
        return

    datos = {
        "fecha": [
            "2026-06-01", "2026-06-01", "2026-06-01",
            "2026-06-02", "2026-06-02", "2026-06-02",
            "2026-06-03", "2026-06-03", "2026-06-03",
            "2026-06-04", "2026-06-04", "2026-06-04",
            "2026-06-05", "2026-06-05", "2026-06-05"
        ],
        "producto": [
            "Aceite", "Filtro", "Bujia",
            "Aceite", "Llanta", "Filtro",
            "Bujia", "Aceite", "Llanta",
            "Filtro", "Aceite", "Bujia",
            "Llanta", "Filtro", "Aceite"
        ],
        "categoria": [
            "Lubricantes", "Filtros", "Encendido",
            "Lubricantes", "Llantas", "Filtros",
            "Encendido", "Lubricantes", "Llantas",
            "Filtros", "Lubricantes", "Encendido",
            "Llantas", "Filtros", "Lubricantes"
        ],
        "cantidad": [
            3, 2, 6,
            4, 2, 3,
            8, 5, 1,
            4, 6, 10,
            3, 6, 7
        ],
        "precio": [
            180, 120, 80,
            180, 950, 120,
            80, 180, 950,
            120, 180, 80,
            950, 120, 180
        ]
    }

    ventas = pd.DataFrame(datos)

    ventas["subtotal"] = ventas["cantidad"] * ventas["precio"]
    ventas["iva"] = ventas["subtotal"] * 0.16
    ventas["total"] = ventas["subtotal"] + ventas["iva"]

    ventas.to_csv(ARCHIVO_DATOS, index=False, encoding="utf-8")

    print(f"Archivo creado: {ARCHIVO_DATOS}")


def preparar_datos():
    ventas = pd.read_csv(ARCHIVO_DATOS)
    ventas["fecha"] = pd.to_datetime(ventas["fecha"])

    ventas_por_dia = (
        ventas.groupby("fecha", as_index=False)
        .agg({
            "cantidad": "sum",
            "subtotal": "sum",
            "iva": "sum",
            "total": "sum"
        })
    )

    ventas_por_dia["fecha"] = ventas_por_dia["fecha"].dt.strftime("%Y-%m-%d")

    ventas_por_producto = (
        ventas.groupby("producto", as_index=False)
        .agg({
            "cantidad": "sum",
            "subtotal": "sum",
            "iva": "sum",
            "total": "sum"
        })
        .sort_values("total", ascending=False)
    )

    ventas_por_categoria = (
        ventas.groupby("categoria", as_index=False)
        .agg({
            "cantidad": "sum",
            "total": "sum"
        })
        .sort_values("total", ascending=False)
    )

    total_vendido = ventas["total"].sum()
    subtotal_general = ventas["subtotal"].sum()
    iva_general = ventas["iva"].sum()
    cantidad_total = ventas["cantidad"].sum()
    producto_mas_vendido = ventas.groupby("producto")["cantidad"].sum().idxmax()
    producto_mayor_ingreso = ventas.groupby("producto")["total"].sum().idxmax()
    categoria_mayor_ingreso = ventas.groupby("categoria")["total"].sum().idxmax()
    ticket_promedio = ventas["total"].mean()

    resumen = pd.DataFrame({
        "Indicador": [
            "Subtotal general",
            "IVA general",
            "Total vendido",
            "Cantidad total vendida",
            "Ticket promedio",
            "Producto más vendido",
            "Producto con mayor ingreso",
            "Categoría con mayor ingreso"
        ],
        "Valor": [
            subtotal_general,
            iva_general,
            total_vendido,
            cantidad_total,
            ticket_promedio,
            producto_mas_vendido,
            producto_mayor_ingreso,
            categoria_mayor_ingreso
        ]
    })

    return ventas, ventas_por_dia, ventas_por_producto, ventas_por_categoria, resumen


def crear_excel(ventas, ventas_por_dia, ventas_por_producto, ventas_por_categoria, resumen):
    with pd.ExcelWriter(ARCHIVO_REPORTE, engine="openpyxl") as writer:
        resumen.to_excel(writer, sheet_name="Resumen", index=False)
        ventas.to_excel(writer, sheet_name="Ventas", index=False)
        ventas_por_dia.to_excel(writer, sheet_name="Ventas por dia", index=False)
        ventas_por_producto.to_excel(writer, sheet_name="Ventas por producto", index=False)
        ventas_por_categoria.to_excel(writer, sheet_name="Ventas por categoria", index=False)


def aplicar_formato():
    libro = load_workbook(ARCHIVO_REPORTE)

    relleno_encabezado = PatternFill("solid", fgColor="1F4E78")
    fuente_encabezado = Font(bold=True, color="FFFFFF")
    borde = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )

    for hoja in libro.worksheets:
        hoja.freeze_panes = "A2"

        for celda in hoja[1]:
            celda.font = fuente_encabezado
            celda.fill = relleno_encabezado
            celda.alignment = Alignment(horizontal="center")
            celda.border = borde

        for fila in hoja.iter_rows(min_row=2):
            for celda in fila:
                celda.border = borde

                encabezado = hoja.cell(row=1, column=celda.column).value

                if encabezado in ["precio", "subtotal", "iva", "total", "Valor"]:
                    if isinstance(celda.value, (int, float)):
                        celda.number_format = '$#,##0.00'

                if encabezado == "cantidad":
                    if isinstance(celda.value, (int, float)):
                        celda.number_format = '0'

        for columna in hoja.columns:
            ancho_maximo = 0
            letra = columna[0].column_letter

            for celda in columna:
                if celda.value is not None:
                    ancho_maximo = max(ancho_maximo, len(str(celda.value)))

            hoja.column_dimensions[letra].width = ancho_maximo + 8

    libro.save(ARCHIVO_REPORTE)


def agregar_tablas():
    libro = load_workbook(ARCHIVO_REPORTE)

    for hoja in libro.worksheets:
        max_fila = hoja.max_row
        max_columna = hoja.max_column

        if max_fila < 2:
            continue

        ultima_columna = hoja.cell(row=1, column=max_columna).column_letter
        rango = f"A1:{ultima_columna}{max_fila}"

        nombre_tabla = hoja.title.replace(" ", "_").replace("í", "i").replace("á", "a")

        tabla = Table(displayName=f"Tabla_{nombre_tabla}", ref=rango)

        estilo = TableStyleInfo(
            name="TableStyleMedium9",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False
        )

        tabla.tableStyleInfo = estilo
        hoja.add_table(tabla)

    libro.save(ARCHIVO_REPORTE)


def agregar_graficas():
    libro = load_workbook(ARCHIVO_REPORTE)

    hoja_dia = libro["Ventas por dia"]
    hoja_producto = libro["Ventas por producto"]
    hoja_categoria = libro["Ventas por categoria"]

    grafica_dia = LineChart()
    grafica_dia.title = "Total vendido por día"
    grafica_dia.y_axis.title = "Total vendido"
    grafica_dia.x_axis.title = "Fecha"

    datos_dia = Reference(
        hoja_dia,
        min_col=4,
        max_col=4,
        min_row=1,
        max_row=hoja_dia.max_row
    )

    categorias_dia = Reference(
        hoja_dia,
        min_col=1,
        min_row=2,
        max_row=hoja_dia.max_row
    )

    grafica_dia.add_data(datos_dia, titles_from_data=True)
    grafica_dia.set_categories(categorias_dia)
    grafica_dia.height = 10
    grafica_dia.width = 22

    hoja_dia.add_chart(grafica_dia, "G2")

    grafica_producto = BarChart()
    grafica_producto.title = "Total vendido por producto"
    grafica_producto.y_axis.title = "Total vendido"
    grafica_producto.x_axis.title = "Producto"

    datos_producto = Reference(
        hoja_producto,
        min_col=4,
        max_col=4,
        min_row=1,
        max_row=hoja_producto.max_row
    )

    categorias_producto = Reference(
        hoja_producto,
        min_col=1,
        min_row=2,
        max_row=hoja_producto.max_row
    )

    grafica_producto.add_data(datos_producto, titles_from_data=True)
    grafica_producto.set_categories(categorias_producto)
    grafica_producto.height = 10
    grafica_producto.width = 22

    hoja_producto.add_chart(grafica_producto, "G2")

    grafica_categoria = BarChart()
    grafica_categoria.title = "Total vendido por categoría"
    grafica_categoria.y_axis.title = "Total vendido"
    grafica_categoria.x_axis.title = "Categoría"

    datos_categoria = Reference(
        hoja_categoria,
        min_col=3,
        max_col=3,
        min_row=1,
        max_row=hoja_categoria.max_row
    )

    categorias_categoria = Reference(
        hoja_categoria,
        min_col=1,
        min_row=2,
        max_row=hoja_categoria.max_row
    )

    grafica_categoria.add_data(datos_categoria, titles_from_data=True)
    grafica_categoria.set_categories(categorias_categoria)
    grafica_categoria.height = 10
    grafica_categoria.width = 22

    hoja_categoria.add_chart(grafica_categoria, "E2")

    libro.save(ARCHIVO_REPORTE)


def generar_reporte():
    crear_datos_prueba()

    ventas, ventas_por_dia, ventas_por_producto, ventas_por_categoria, resumen = preparar_datos()

    crear_excel(
        ventas,
        ventas_por_dia,
        ventas_por_producto,
        ventas_por_categoria,
        resumen
    )

    aplicar_formato()
    agregar_tablas()
    agregar_graficas()

    print("Reporte profesional generado correctamente.")
    print(f"Archivo creado: {ARCHIVO_REPORTE}")
    print("------------------------------")
    print(f"Total vendido: ${ventas['total'].sum():.2f}")
    print(f"Cantidad total vendida: {ventas['cantidad'].sum()}")
    print(f"Producto más vendido: {ventas.groupby('producto')['cantidad'].sum().idxmax()}")
    print(f"Producto con mayor ingreso: {ventas.groupby('producto')['total'].sum().idxmax()}")


generar_reporte()