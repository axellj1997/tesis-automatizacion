import os
import json
import time
import io
import sys
import warnings
import pdfplumber
import pypdfium2 as pdfium
import pandas as pd
import tkinter as tk
from tkinter import filedialog
from google import genai
from google.genai import types
from pydantic import BaseModel, Field

# 1. SILENCIAR ADVERTENCIAS DE LA CONSOLA
warnings.filterwarnings("ignore", category=UserWarning)
os.environ["FPDF_DISABLE_V8"] = "1" 

class SilenciarConsola:
    def __enter__(self):
        self._original_stderr = sys.stderr
        self._original_stdout = sys.stdout
        sys.stderr = open(os.devnull, 'w')
    def __exit__(self, exc_type, exc_val, exc_tb):
        sys.stderr.close()
        sys.stderr = self._original_stderr

# SELECCIÓN DE CARPETA VISUAL
def seleccionar_carpeta():
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    print("Abriendo explorador de archivos... Selecciona la carpeta contenedora de los PDFs.")
    ruta = filedialog.askdirectory(
        initialdir=os.path.join(os.path.expanduser("~"), "Desktop"),
        title="SELECCIONA LA CARPETA CON PDFS"
    )
    root.destroy()
    return ruta

# Estructura Pydantic para Gemini
class FacturaEstructura(BaseModel):
    lugar_emision: str = Field(description="Identifica el país donde fue emitida la factura basándote en la dirección del proveedor o emisor. Responde estrictamente con UNA SOLA PALABRA (ej: 'Argentina', 'Peru', 'Uruguay', 'España').")
    razon_social_proveedor: str = Field(description="Razón social o nombre del proveedor")
    descripcion: str = Field(description="Resumen usando estrictamente: Internet, Servicios profesionales, Licencias software, Compra insumos, Electricidad, Telefonía móvil, Alquiler, Seguros, Publicidad, Limpieza, Transporte, Mantenimiento, Otros")
    identificacion_fiscal_emisor: str = Field(description="Número de identificación fiscal (CUIT, RUT, Tax ID, EIN, etc.)")
    fecha_emision: str = Field(description="Fecha de emisión en formato DD/MM/YYYY")
    fecha_vencimiento: str = Field(description="Fecha de vencimiento en formato DD/MM/YYYY")
    tipo_comprobante: str = Field(description="Tipo de comprobante (ej: FACTURA A, FACTURA B, FACTURA C, INVOICE)")
    punto_venta: str = Field(description="Punto de venta conservando ceros a la izquierda")
    numero_factura: str = Field(description="Número de factura sin eliminar ceros a la izquierda")
    cae: str = Field(description="Código CAE si aplica, sino ''")
    fecha_vencimiento_cae: str = Field(description="Fecha de vencimiento de CAE (DD/MM/YYYY) si aplica")
    moneda: str = Field(description="Código ISO de la moneda (USD, ARS, EUR, etc.)")
    neto_gravado: float = Field(description="Importe neto gravado")
    iva: float = Field(description="Importe de IVA")
    percepciones: float = Field(description="Importe de percepciones")
    importe_total: float = Field(description="Importe total informado")


# FUNCIÓN PRINCIPAL DE LA ETAPA 1
def ejecutar(carpeta_manual=None):
    # Si viene del Orquestador usa la carpeta pasada, sino abre el buscador visual
    CARPETA_FACTURAS = carpeta_manual if carpeta_manual else seleccionar_carpeta()

    if not CARPETA_FACTURAS:
        print("\n[PROCESO CANCELADO]: No seleccionaste ninguna carpeta.")
        return None

    ARCHIVO_SALIDA = os.path.join(CARPETA_FACTURAS, "facturas_procesadas.xlsx")
    API_KEY = ""# COLOCAR API KEY
    client = genai.Client(api_key=API_KEY)

    def analizar_factura(contenido_peticion):
        prompt = (
            "Analiza el documento adjunto. Tu tarea principal es determinar con precisión en qué país se emitió la factura "
            "revisando los datos fiscales del emisor o proveedor. Completa el campo 'lugar_emision' con el nombre de dicho país."
        )
        for espera in [10, 20, 40]:
            try:
                respuesta = client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=[prompt, contenido_peticion],
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=FacturaEstructura,
                        temperature=0.0
                    ),
                )
                return json.loads(respuesta.text)
            except Exception as e:
                if "503" in str(e) or "429" in str(e) or "403" in str(e) or "Quota" in str(e):
                    print(f"Límite de Google alcanzado, esperando {espera} segundos...")
                    time.sleep(espera)
                else:
                    raise
        raise Exception("La API de Google estuvo ocupada demasiado tiempo.")

    resultados = []
    archivos_pdf = [f for f in os.listdir(CARPETA_FACTURAS) if f.lower().endswith(".pdf")]
    total_archivos = len(archivos_pdf)

    if total_archivos == 0:
        print(f"\nNo se encontraron archivos PDF en la carpeta: {CARPETA_FACTURAS}")
        return CARPETA_FACTURAS

    print(f"\n--- Carpeta seleccionada: {CARPETA_FACTURAS} ---")
    print(f"--- Iniciando procesamiento de {total_archivos} facturas ---\n")

    for indice, archivo in enumerate(archivos_pdf, 1):
        ruta_pdf = os.path.join(CARPETA_FACTURAS, archivo)
        contenido_para_gemini = None

        print(f"[{indice}/{total_archivos}] Procesando archivo: {archivo} ...", end="\r", flush=True)

        try:
            with SilenciarConsola():
                texto = ""
                with pdfplumber.open(ruta_pdf) as pdf:
                    for pagina in pdf.pages:
                        texto += pagina.extract_text() or ""
            
            if texto.strip():
                contenido_para_gemini = texto
            else:
                with SilenciarConsola():
                    doc = pdfium.PdfDocument(ruta_pdf)
                    page = doc[0]
                    bitmap = page.render(scale=2)
                    pil_img = bitmap.to_pil()
                    img_byte_arr = io.BytesIO()
                    pil_img.save(img_byte_arr, format='JPEG')
                    img_bytes = img_byte_arr.getvalue()
                    contenido_para_gemini = types.Part.from_bytes(data=img_bytes, mime_type="image/jpeg")
                    doc.close()

            datos = analizar_factura(contenido_para_gemini)

            # LÓGICA DE NEGOCIO
            pais_original = datos.get("lugar_emision", "").strip()
            pais_detectado = pais_original.upper().replace("Á", "A").replace("É", "E").replace("Í", "I").replace("Ó", "O").replace("Ú", "U")
            tipo_original = datos.get("tipo_comprobante", "").strip()
            tipo = tipo_original.upper()
            
            if pais_detectado == "ARGENTINA":
                origen = "NACIONAL"
                if not tipo or tipo == "FACTURA" or not any(letra in tipo for letra in [" A", " B", " C"]):
                    tipo = "FACTURA B"
                    tipo_original = "FACTURA B"
            else:
                origen = "EXTERIOR"

            neto = float(datos.get("neto_gravado", 0) or 0)
            iva = float(datos.get("iva", 0) or 0)
            percepciones = float(datos.get("percepciones", 0) or 0)
            
            if origen == "EXTERIOR" or "FACTURA A" not in tipo:
                neto = 0.0
                iva = 0.0
                percepciones = 0.0

            resultados.append({
                "Archivo": archivo, "Origen": origen, "Pais emisor": pais_original, 
                "Proveedor": datos.get("razon_social_proveedor", ""), "Descripcion": datos.get("descripcion", ""),
                "ID Emisor": datos.get("identificacion_fiscal_emisor", ""), "Fecha Emision": datos.get("fecha_emision", ""),
                "Fecha Vencimiento": datos.get("fecha_vencimiento", ""), "Tipo Comprobante": tipo_original, 
                "Punto Venta": datos.get("punto_venta", ""), "Factura": datos.get("numero_factura", ""),
                "CAE": datos.get("cae", ""), "Vencimiento CAE": datos.get("fecha_vencimiento_cae", ""),
                "Moneda": datos.get("moneda", ""), "Neto Gravado": neto, "IVA": iva, 
                "Percepciones": percepciones, "Total": datos.get("importe_total", ""), "Estado": "OK"
            })
            print(f"[{indice}/{total_archivos}] Procesando archivo: {archivo} -> ¡OK!      ")

        except Exception as e:
            print(f"[{indice}/{total_archivos}] Procesando archivo: {archivo} -> ERROR: {e}")
            resultados.append({
                "Archivo": archivo, "Origen": "", "Pais emisor": "", "Proveedor": "", "Descripcion": "",
                "ID Emisor": "", "Fecha Emision": "", "Fecha Vencimiento": "", "Tipo Comprobante": "",
                "Punto Venta": "", "Factura": "", "CAE": "", "Vencimiento CAE": "", "Moneda": "",
                "Neto Gravado": 0, "IVA": 0, "Percepciones": 0, "Total": 0, "Estado": f"ERROR: {str(e)}"
            })
        time.sleep(8)

    if resultados:
        df = pd.DataFrame(resultados)
        for columna in ["Neto Gravado", "IVA", "Percepciones", "Total"]:
            df[columna] = pd.to_numeric(df[columna], errors="coerce").fillna(0)

        df["Punto Venta"] = df["Punto Venta"].astype(str)
        df["Factura"] = df["Factura"].astype(str)

        with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Facturas")
            worksheet = writer.sheets["Facturas"]
            columnas_a_formatear = ["Neto Gravado", "IVA", "Percepciones", "Total"]
            for col_num, col_name in enumerate(df.columns, 1):
                if col_name in columnas_a_formatear:
                    from openpyxl.utils import get_column_letter
                    col_letter = get_column_letter(col_num)
                    for cell in worksheet[col_letter][1:]:
                        cell.number_format = '$ #,##0.00'

        print("\n--- Proceso Finalizado ---")
        print(f"Facturas totales procesadas: {len(df)}")
        print(f"Archivo Excel generado con éxito en: {ARCHIVO_SALIDA}")
        
    return CARPETA_FACTURAS  # <--- Esto permite que el orquestador funcione

if __name__ == "__main__":
    ejecutar()
