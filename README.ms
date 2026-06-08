# Generador de Reportes Profesionales con Python

Este proyecto genera un reporte profesional de ventas en Excel usando Python.

El programa toma datos de ventas desde un archivo CSV, calcula totales, agrupa información por día, producto y categoría, y genera un archivo Excel con tablas, formato y gráficas automáticas.

## Funciones principales

- Lee datos desde un archivo CSV.
- Calcula subtotal, IVA y total.
- Genera resumen general de ventas.
- Agrupa ventas por día.
- Agrupa ventas por producto.
- Agrupa ventas por categoría.
- Crea un archivo Excel profesional.
- Agrega formato de dinero.
- Ajusta columnas automáticamente.
- Crea tablas automáticas de Excel.
- Genera gráficas de ventas.

## Archivos principales

- `reporte.py`: programa principal que genera el reporte.
- `datos_ventas.csv`: archivo de datos de entrada.
- `reporte_profesional.xlsx`: archivo final generado.

## Hojas del reporte

El archivo `reporte_profesional.xlsx` contiene:

- `Resumen`
- `Ventas`
- `Ventas por dia`
- `Ventas por producto`
- `Ventas por categoria`

## Tecnologías usadas

- Python
- Pandas
- OpenPyXL
- Excel
- CSV

## Objetivo del proyecto

Este proyecto fue creado para practicar automatización de reportes con Python, usando datos de ventas y generando un archivo Excel profesional con tablas y gráficas automáticas.