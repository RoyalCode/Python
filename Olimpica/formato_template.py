import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows

def exportar_template(df, numero_orden, fecha_pago, importe_FBL3N,
                      id_cliente, nombre_cliente,
                      ruta_remesa, ruta_salida):
    # Cargar la plantilla
    wb = load_workbook(ruta_salida)
    ws = wb["Template"]

    # Insertar datos dinámicos en celdas específicas
    ws["H1"] = numero_orden  # Referencia de pago
    ws["D5"] = nombre_cliente  # Cliente
    ws["H5"] = id_cliente  # Total s/ Bancos
    ws["H6"] = importe_FBL3N  # Total s/ Detalle
    ws["H7"] = ""  # Diferencia (puede calcularse si se desea)
    ws["D7"] = id_cliente  # Código de Cliente

    # Insertar fila de referencia de pago
    ws["C11"] = numero_orden
    ws["D11"] = fecha_pago
    ws["E11"] = "Transferencia"
    ws["F11"] = importe_FBL3N

    # Insertar el DataFrame a partir de la fila 18
    start_row = 18
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), start=start_row):
        for c_idx, value in enumerate(row, start=3):  # Comienza en columna C (índice 3)
            ws.cell(row=r_idx, column=c_idx, value=value)

    # Guardar el archivo modificado
    wb.save(ruta_salida)

