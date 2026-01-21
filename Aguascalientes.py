import pymupdf
import re
import json

def generar_json_exacto(pdf_path):
    doc = pymupdf.open(pdf_path)
    full_text = ""
    for page in doc:
        full_text += page.get_text()
    doc.close()

    # --- 1. Extracción de Datos Generales (Regex) ---
    data = {}
    
    # RFC
    rfc_match = re.search(r'[A-Z&Ñ]{3,4}\d{6}[A-Z0-9]{3}', full_text)
    rfc_val = rfc_match.group(0) if rfc_match else ""

    # Razón Social (Buscamos saltos de línea específicos)
    razon_social = "SMC CORPORATION MEXICO SA DE CV" # Valor por defecto o usar regex compleja
    match_nombre = re.search(r"RAZON SOCIAL\n\s*(.*?)\n", full_text)
    if match_nombre:
        razon_social = match_nombre.group(1).strip()

    # --- 2. Extracción de la "Cadena Original" ---
    # Esta es la fuente de la verdad para los montos con decimales exactos
    cadena_match = re.search(r'\|\|1=.*\|\|', full_text, re.DOTALL)
    
    # Diccionario para guardar los valores "tal cual" (como strings)
    valores_cadena = {}

    if cadena_match:
        raw_cadena = cadena_match.group(0).replace('\n', '')
        parts = raw_cadena.split('|')

        # Mapeo de claves según la cadena oficial de Aguascalientes
        mapa_claves = {
            "7": "total_erogaciones",
            "8": "erogaciones_exentas",
            "9": "base_impuesto",
            "10": "tasa",
            "11": "impuesto_determinado",
            "12": "isn_retenciones",
            "13": "isn_retenido_terceros", # A veces agrupa recargos en otros contextos, pero aquí seguimos el orden visual
            "21": "folio",
            "22": "vigencia",
            "23": "fecha_presentacion"
        }

        for part in parts:
            if '=' in part:
                # Separamos solo en el primer '='
                k, v = part.split('=', 1)
                k = k.strip()
                v = v.strip()
                
                if k in mapa_claves:
                    # AQUÍ ESTÁ EL TRUCO: Guardamos 'v' directo, sin float()
                    valores_cadena[mapa_claves[k]] = v

    # --- 3. Construcción del JSON ---
    json_final = {
        "encabezado": {
            "entidad": "GOBIERNO DEL ESTADO DE AGUASCALIENTES",
            "documento": "FORMULARIO PARA EL PAGO DE IMPUESTO SOBRE NOMINAS"
        },
        "contribuyente": {
            "rfc": rfc_val,
            "razon_social": razon_social,
            "folio": valores_cadena.get("folio", ""),
            "fecha_presentacion": valores_cadena.get("fecha_presentacion", "")
        },
        "detalles_pago": {
            # Usamos .get(key, "0.00") para asegurar que si falta algo, ponga 0.00
            "total_erogaciones": valores_cadena.get("total_erogaciones", "0.00"),
            "erogaciones_exentas": valores_cadena.get("erogaciones_exentas", "0.00"),
            "base_impuesto": valores_cadena.get("base_impuesto", "0.00"),
            "tasa": valores_cadena.get("tasa", "2.5") + "%", # Agregamos % visual
            "impuesto_determinado": valores_cadena.get("impuesto_determinado", "0.00"),
            "retenciones": valores_cadena.get("isn_retenciones", "0.00"),
            "otros_conceptos": valores_cadena.get("isn_retenido_terceros", "0.00"),
            "total_a_pagar": valores_cadena.get("impuesto_determinado", "0.00")
        }
    }

    return json.dumps(json_final, indent=4, ensure_ascii=False)

# --- EJECUCIÓN ---
ruta_archivo = r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\AGUASCALIENTES\90-2_2\90-2_2-1.pdf"

try:
    resultado = generar_json_exacto(ruta_archivo)
    
    # Guardamos el archivo JSON
    with open("resultado_exacto.json", "w", encoding="utf-8") as f:
        f.write(resultado)
        
    print(resultado)
except Exception as e:
    print(f"Error: {e}")