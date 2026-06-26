import os
import sys

# Importamos directo. Si un archivo no está o tiene un error adentro, 
# la consola te va a escupir el error real (Traceback) en vez de un cartel genérico.
import etapa1_procesar
import etapa2_controles
import etapa3_erp

if __name__ == "__main__":
    print("====================================================")
    print("             PROCESADOR DE FACTURAS                 ")
    print("====================================================\n")
    
    # 1. Ejecutar Etapa 1
    carpeta_seleccionada = etapa1_procesar.ejecutar()
    
    print(f"\n RUTA DEVUELTA POR ETAPA 1: {carpeta_seleccionada}") # <-- Para auditar en la consola
    
    if carpeta_seleccionada and os.path.exists(carpeta_seleccionada):
        # Armamos los nombres de los archivos que se van generando en la carpeta
        excel_etapa1 = os.path.join(carpeta_seleccionada, "facturas_procesadas.xlsx")
        excel_etapa2 = os.path.join(carpeta_seleccionada, "facturas_controladas.xlsx")
        
        # 2. Ejecutar Etapa 2
        etapa2_controles.ejecutar(ruta_excel_maestro=excel_etapa1)
        
        # 3. Ejecutar Etapa 3
        etapa3_erp.ejecutar(ruta_excel_maestro=excel_etapa2)
        
        print("\n🎉 ¡EL MAESTRO EJECUTÓ LAS 3 ETAPAS EXITOSAMENTE!")
        print(f"Todos tus archivos Excel están guardados en: {carpeta_seleccionada}")
    else:
        print(f"\n[PROCESO INTERRUMPIDO]: La carpeta '{carpeta_seleccionada}' no es válida o no se recibió.")
        
