import pandas as pd
import requests
import time
import openpyxl
import os
from dotenv import load_dotenv

load_dotenv()

# --- CONFIGURACIÓN ---
FILE_NAME = os.getenv("FILE_NAME")
API_URL = os.getenv("API_URL")
LOG_FILE = os.getenv("LOG_FILE")
SHEET_NAME = os.getenv("SHEET_NAME")
LAST_CODE = os.getenv("LAST_CODE")

def get_hyperlink(sheet, row_idx, col_name):
    try:
        # usamos el objeto 'sheet' que recibimos
        # Obtenemos los nombres de las columnas de la primera fila
        header = [cell.value for cell in sheet[1]]
        if col_name not in header:
            return None
            
        col_idx = header.index(col_name) + 1
        cell = sheet.cell(row=row_idx, column=col_idx)
        
        if cell.hyperlink:
            return cell.hyperlink.target
        return cell.value

    except Exception as e:
        print(f"Error al extraer hipervínculo en fila {row_idx}: {e}")
        return None


def migrar_datos():
    try:
        # 1. Leer el archivo Excel
        df = pd.read_excel(FILE_NAME, sheet_name=SHEET_NAME)
        df.columns = df.columns.str.strip() # Eliminar espacios ocultos en los nombres de las columnas
        print(f"Archivo cargado. Se procesarán {len(df)} empresas.")
        
        # --- ********Abrir archivo de log ---
        with open(LOG_FILE, "a", encoding="utf-8") as log:
            log.write(f"\n--- Inicio de migración: {time.ctime()} ---\n")

            # 2. Definir el punto de inicio para el campo 'code'
            ultimo_codigo = int(LAST_CODE)

            # Cargar el libro de Excel una sola vez
            wb = openpyxl.load_workbook(FILE_NAME, data_only=False)
            sheet = wb[SHEET_NAME]

            # 3. Iterar sobre las filas
            for index, row in df.iterrows():
                current_code = str(ultimo_codigo + index)

                # --- ********Obtener hipervínculo real para website ---
                real_link = get_hyperlink(sheet, index + 2, "website")
                website_final = real_link if real_link else (str(row['website']).strip() if pd.notna(row['website']) else "")

                # Construimos el objeto con la estructura que espera la API
                payload = {
                    "code": current_code,
                    "name": str(row['name']).strip() if pd.notna(row['name']) else "",
                    "website": website_final, # Usamos el link extraído
                    "email": str(row['email']).strip().lower() if pd.notna(row['email']) else "",
                    "te": str(row['te']).strip() if pd.notna(row['te']) else "",
                    "link_origin": "IA Gemini - Búsqueda profunda",
                    "country": str(row['country']).strip() if pd.notna(row['country']) else "",
                    "details": str(row['details']).strip() if pd.notna(row['details']) else ""
                }

                # 4. Enviar a la API de Flask
                try:
                    response = requests.post(API_URL, json=payload)
                    
                    if response.status_code in [200, 201]:
                        mensaje = f"✅ [{current_code}] {payload['name']} -> Guardado correctamente."
                    elif response.status_code == 400:
                        error_msg = response.json().get('message', 'Error de duplicado')
                        mensaje = f"❌ [{current_code}] {payload['name']} -> Saltado: {error_msg}"
                    else:
                        mensaje = f"⚠️ [{current_code}] {payload['name']} -> Error {response.status_code}"

                except Exception as e:
                    mensaje = f"💥 Error de red al procesar {payload['name']}: {e}"

                # --- ********Imprimir y escribir en log ---
                print(mensaje)
                log.write(mensaje + "\n")
                log.flush() # Para asegurar que escriba fila por fila

                # Pausa para no saturar Atlas y Vercel
                time.sleep(0.5)

            print("\n--- Migración terminada con éxito ---")
            log.write("--- Fin de migración ---\n")

    except Exception as e:
        print(f"No se pudo completar la migración: {e}")

if __name__ == "__main__":
    migrar_datos()