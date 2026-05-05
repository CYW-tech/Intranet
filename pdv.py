import pandas as pd
import requests
import time
import sys
sys.stdout.reconfigure(encoding='utf-8')


# ==========================================
# CONFIGURACIÓN
# ==========================================
INPUT_FILE = "responsables.xlsx"
OUTPUT_FILE = "responsables_con_foto.xlsx"

API_URL = "https://crepesywaffles.buk.co/api/v1/colombia/employees"
AUTH_TOKEN = "tmMC1o7cUovQvWoKhvbdhYxx"

HEADERS = {
    "Accept": "application/json",
    "auth_token": AUTH_TOKEN
}

# ==========================================
# LEER EXCEL
# ==========================================
df = pd.read_excel(INPUT_FILE, dtype={"documento": str})

# Asegurar columna foto
if "foto" not in df.columns:
    df["foto"] = ""

# ==========================================
# FUNCIÓN CONSULTA API
# ==========================================
def buscar_picture_url(documento):
    try:
        params = {
            "page_size": 1,
            "document_number": documento
        }

        res = requests.get(API_URL, headers=HEADERS, params=params, timeout=15)
        res.raise_for_status()

        data = res.json().get("data", [])

        if data:
            return data[0].get("picture_url")
        return None

    except Exception as e:
        print(f" Error consultando documento {documento}: {e}")
        return None

# ==========================================
# PROCESAR REGISTROS
# ==========================================
for idx, row in df.iterrows():
    documento = row["documento"]

    if pd.isna(documento):
        continue

    print(f" Consultando documento {documento}...")

    foto = buscar_picture_url(documento)

    if foto:
        df.at[idx, "foto"] = foto
        print("    Foto encontrada")
    else:
        df.at[idx, "foto"] = ""
        print("    No encontrada")

    time.sleep(0.3)  # evita bloqueos por rate limit

# ==========================================
# GUARDAR EXCEL
# ==========================================
df.to_excel(OUTPUT_FILE, index=False)

print(f"\n Archivo generado correctamente: {OUTPUT_FILE}")
