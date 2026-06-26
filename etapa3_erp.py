import os
import pandas as pd
import tkinter as tk
from tkinter.filedialog import askopenfilename
import sys

def seleccionar_archivo_excel():
    root = tk.Tk(); root.withdraw(); root.attributes('-topmost', True)
    ruta = askopenfilename(initialdir=os.path.join(os.path.expanduser("~"), "Desktop"), title="SELECCIONA EL EXCEL DE LA ETAPA 2", filetypes=[("Archivos de Excel", "*.xlsx")])
    root.destroy()
    return ruta

def ejecutar(ruta_excel_maestro=None):
    archivo_entrada = ruta_excel_maestro if ruta_excel_maestro else seleccionar_archivo_excel()
    if not archivo_entrada: return
    
    carpeta_origen = os.path.dirname(archivo_entrada)
    archivo_salida = os.path.join(carpeta_origen, "facturas_erp.xlsx")
    
    print(f"\n--- ETAPA 3: Preparando importación ERP ---")
    df = pd.read_excel(archivo_entrada, dtype=str).fillna("").replace("nan", "")
    
    df_ok = df[
        (df["Control Duplicado"].str.upper() == "OK") & (df["Control Importe"].str.upper() == "OK") &
        (df["Control Campos"].str.upper() == "OK") & (df["Control Fechas"].str.upper() == "OK") &
        (df["Control Moneda"].str.upper() == "OK")
    ].copy()

    if df_ok.empty:
        print("No hay registros aprobados para exportar."); return

    fecha_emision = pd.to_datetime(df_ok["Fecha Emision"], errors="coerce", dayfirst=True)
    df_ok["Fecha Emision Formateada"] = fecha_emision.dt.strftime("%d/%m/%Y")

    erp = pd.DataFrame()
    erp["ID Emisor"] = df_ok["ID Emisor"]
    erp["Tipo Comprobante"] = df_ok["Tipo Comprobante"]
    erp["Punto Venta"] = df_ok["Punto Venta"]
    erp["Factura"] = df_ok["Factura"]
    erp["Fecha Emision"] = df_ok["Fecha Emision Formateada"]
    for col in ["Total", "Neto Gravado", "IVA", "Percepciones"]:
        erp[col] = pd.to_numeric(df_ok[col], errors="coerce").fillna(0.0)
    erp["Descripcion"] = df_ok["Descripcion"]
    erp["Moneda"] = df_ok["Moneda"]

    with pd.ExcelWriter(archivo_salida, engine="openpyxl") as writer:
        erp.to_excel(writer, index=False, sheet_name="ERP")
    print(f"--> Etapa 3 Finalizada. Archivo ERP listo.")

if __name__ == "__main__":
    ejecutar()
