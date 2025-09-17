import pandas as pd
import numpy as np
from datetime import datetime
from openpyxl import load_workbook
import os
from formato_template import exportar_template  # Asegúrate de tener este archivo en la misma carpeta

def procesar():
    # Ruta base
    root = r"C:\Users\Jose-Ricardo.Morales\OneDrive - Unilever\Cartera\PROYECTOS\Cash App Cross Andina\Python\Olimpica"

    # Rutas completas
    rutas = {
        "remittance": os.path.join(root, "Remittance_olimpica_V2.xlsx"),
        "fbl5n": os.path.join(root, "FBL5N_olimpica.xlsx"),
        "salida": os.path.join(root, "Template_HRC_olimpica.xlsx")
    }

    # Paso 1: Leer Remittance
    remittance = pd.read_excel(
        rutas["remittance"], skiprows=21, nrows=300,
        usecols=["Código de Documento", "No. Doc", "Total a Pagar"],
        engine="openpyxl"
    ).dropna(subset=["Código de Documento"])

    remittance = remittance.rename(columns={
        "Código de Documento": "Tipo de Documento",
        "No. Doc": "Referencia / Factura",
        "Total a Pagar": "Importe de factura"
    })
    remittance["Referencia / Factura"] = remittance["Referencia / Factura"].astype(str).str[1:-3]
    remittance["Tipo de Documento"] = remittance["Tipo de Documento"].replace({
        "380": "Factura",
        "381": "Descuentos no asociados a FC"
    })
    remittance["Importe de factura"] = pd.to_numeric(remittance["Importe de factura"], errors="coerce").round(2)

    for col in ["Descuento", "Motivo del descuento"]:
        if col not in remittance.columns:
            remittance[col] = ""

    conds = [
        (remittance["Referencia / Factura"].str.startswith("PMP", na=False)) & (remittance["Importe de factura"] < 0),
        remittance["Referencia / Factura"].str.startswith("0085489", na=False),
        remittance["Referencia / Factura"].str.startswith("463", na=False),
        remittance["Referencia / Factura"].str.startswith("9801649", na=False),
        remittance["Referencia / Factura"].str.startswith("310", na=False)
    ]
    descuentos = ["RECHAZO", "DESCUENTO", "AVERIA", "FACT PROVEEDOR", "NOTA DEBITO"]
    motivos = ["551", "987", "522", "CSB", "987"]
    remittance["Descuento"] = np.select(conds, descuentos, default=remittance["Descuento"])
    remittance["Motivo del descuento"] = np.select(conds, motivos, default=remittance["Motivo del descuento"])

    # Paso 2: Leer FBL5N
    FBL5N = pd.read_excel(rutas["fbl5n"], usecols=["Document Type", "Reference", "Amount in local currency"], engine="openpyxl")
    FBL5N = FBL5N[FBL5N["Document Type"] == "RV"]
    FBL5N = FBL5N.rename(columns={
        "Reference": "Referencia / Factura",
        "Amount in local currency": "importe_FBL5N"
    }).reset_index(drop=True)

    # Paso 3: Merge
    hrc_template = pd.merge(remittance, FBL5N, on="Referencia / Factura", how="left")
    hrc_template["Diferencia"] = pd.NA
    hrc_template.loc[hrc_template["Tipo de Documento"] == "Factura", "Diferencia"] = (
        hrc_template["importe_FBL5N"] - hrc_template["Importe de factura"]
    )

    diferencias = hrc_template[hrc_template["Diferencia"].notna() & (hrc_template["Diferencia"] != 0)].copy()
    registros_diferencias = pd.DataFrame({
        "Tipo de Documento": "Descuentos no asociados a FC",
        "Referencia / Factura": diferencias["Referencia / Factura"],
        "Importe de factura": diferencias["Diferencia"],
        "Pago Neto": "",
        "Descuento": diferencias["Diferencia"].apply(lambda x: "MENORES VALORES" if -20000 < x < 20000 else "A definir"),
        "Motivo del descuento": diferencias["Diferencia"].apply(lambda x: "WOB" if x < 0 else "384")
    })
    hrc_template = pd.concat([hrc_template, registros_diferencias], ignore_index=True)

    hrc_template["Comentarios"] = np.where(
        hrc_template["Tipo de Documento"] == "Factura", "",
        np.where(
            hrc_template["Descuento"] == "MENORES VALORES",
            hrc_template["Descuento"],
            hrc_template["Descuento"].fillna("") + " " + hrc_template["Referencia / Factura"].fillna("")
        )
    )
    hrc_template["Pago Neto"] = hrc_template["Importe de factura"]

    columnas_finales = ["Tipo de Documento", "Referencia / Factura", "Importe de factura",
                        "Descuento", "Motivo del descuento", "Pago Neto", "Comentarios"]
    hrc_template = hrc_template[columnas_finales]

    # Paso 4: Datos dinámicos (sin FBL3N)
    wb_rem = load_workbook(rutas["remittance"], data_only=True)
    celda = wb_rem.active["C10"].value
    numero_orden = celda.split("Orden de Pago:")[1].strip() if celda and "Orden de Pago:" in celda else ""

    fbl5n_info = pd.read_excel(rutas["fbl5n"], usecols=["Customer", "Name 1"], nrows=1, engine="openpyxl")
    id_cliente = fbl5n_info["Customer"].iloc[0]
    nombre_cliente = fbl5n_info["Name 1"].iloc[0]

    fecha_pago = ""  # No se usa FBL3N
    importe_FBL3N = 0  # No se usa FBL3N

    # Paso 5: Exportar
    exportar_template(hrc_template, numero_orden, fecha_pago, importe_FBL3N,
                      id_cliente, nombre_cliente,
                      rutas["remittance"], rutas["salida"])

    return hrc_template

# Para ejecutar desde consola
if __name__ == "__main__":
    df_resultado = procesar()
    print(df_resultado.head())
