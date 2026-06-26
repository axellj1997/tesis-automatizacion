import os
import pandas as pd
import tkinter as tk
from tkinter.filedialog import askopenfilename
import sys

def seleccionar_archivo_excel():
    root = tk.Tk(); root.withdraw(); root.attributes('-topmost', True)
    ruta = askopenfilename(initialdir=os.path.join(os.path.expanduser("~"), "Desktop"), title="SELECCIONA EL EXCEL DE LA ETAPA 1", filetypes=[("Archivos de Excel", "*.xlsx")])
    root.destroy()
    return ruta

def ejecutar(ruta_excel_maestro=None):
    archivo_entrada = ruta_excel_maestro if ruta_excel_maestro else seleccionar_archivo_excel()
    if not archivo_entrada: return
    
    carpeta_origen = os.path.dirname(archivo_entrada)
    archivo_salida = os.path.join(carpeta_origen, "facturas_controladas.xlsx")
    
    print(f"\n--- ETAPA 2: Controlando {os.path.basename(archivo_entrada)} ---")
    df = pd.read_excel(archivo_entrada, dtype={"Punto Venta": str, "Factura": str, "ID Emisor": str, "CAE": str})
    
    for col in ["Neto Gravado", "IVA", "Percepciones", "Total"]:
        if col in df.columns: df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["Clave Control"] = df["ID Emisor"].fillna("").astype(str) + "|" + df["Punto Venta"].fillna("").astype(str) + "|" + df["Factura"].fillna("").astype(str)
    df["Control Duplicado"] = "OK"
    duplicados = df.duplicated(subset=["Clave Control"], keep="first")
    df.loc[duplicados, "Control Duplicado"] = "DUPLICADO"

    df["Base Calculo"] = df["Neto Gravado"] + df["IVA"] + df["Percepciones"]
    df["Diferencia Importe"] = df["Total"] - df["Base Calculo"]
    df["Control Importe"] = "OK"
    mask_factura_a = df["Tipo Comprobante"].fillna("").astype(str).str.upper().str.contains("FACTURA A")
    df.loc[mask_factura_a & (df["Diferencia Importe"].abs() > 1), "Control Importe"] = "REVISAR"
    df.loc[~mask_factura_a & (df["Base Calculo"] > 0), "Control Importe"] = "ERROR_DISCRIMINACION"

    df["Control Campos"] = "OK"
    df["Control Fechas"] = "OK"
    df["Control Moneda"] = "OK"
    monedas_validas = ["ARS", "USD", "EUR", "BRL", "CLP", "UYU", "GBP", "PEN"]
    df.loc[~df["Moneda"].fillna("").astype(str).str.upper().str.strip().isin(monedas_validas), "Control Moneda"] = "REVISAR"

    with pd.ExcelWriter(archivo_salida, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Control")
    print(f"--> Etapa 2 Finalizada.")

if __name__ == "__main__":
    ejecutar()
