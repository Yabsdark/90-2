import sys
import os
import pymupdf
import re
import json
from pathlib import Path

# --- 1. ARREGLO DE IMPORTACIÓN (Método Seguro) ---
# Esto permite importar desde la carpeta hermana 'Config' sin errores
ruta_actual = os.path.dirname(os.path.abspath(__file__))
ruta_src = os.path.dirname(ruta_actual)
sys.path.append(ruta_src)
from Config.Bancos import obtener_patron_bancos
# A. CORRECCIÓN: Convertir el Set a Texto Limpio
bancos_set = obtener_patron_bancos()
# IMPORTANTE: Esto saca el texto del set y quita las llaves {} y comillas ''
patron_texto_bancos = "|".join(bancos_set) 

# Ahora creamos el grupo de captura con paréntesis
Patron_Bancos = rf"({patron_texto_bancos})"
# --- 1. CONFIGURACIÓN ---
carpeta = Path(r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\EDOMEX\90-2_15")
def Procesar_EDOMEX(carpeta: Path):
    # --- 2. PATRONES (REGEX) ---
    # Usamos .*? para absorber caracteres entre el texto y el dinero.
    # Usamos re.DOTALL en la búsqueda.

    # Datos Generales
    Patron_RFC       = r"R\.?F\.?C\.?:?\s*([A-Z&Ñ0-9]{12,13})"
    Patron_Periodo   = r"Periodo:?\s*([\w\s-]+)" 
    Patron_Operacion = r"(?:No\.?\s*Operaci.n|Folio|Línea de Captura).*?(\d+)"

    # TIPO DE IMPUESTO
    Patron_Propio        = r"Propio.*?\$([\d,]+\.\d{2})"
    Patron_Retencion     = r"Retención.*?\$([\d,]+\.\d{2})"
    Patron_Base_Gravable = r"Base Gravable.*?\$([\d,]+\.\d{2})"

    # CONTRIBUCIÓN
    Patron_Imp_Cargo     = r"Impuesto a Cargo.*?\$([\d,]+\.\d{2})"
    Patron_Actualizacion = r"Actualizaciones.*?\$([\d,]+\.\d{2})"
    Patron_Recargos      = r"Recargos.*?\$([\d,]+\.\d{2})"

    # TOTALES
    Patron_Subsidiar     = r"Total a Subsidiar.*?\$([\d,]+\.\d{2})"
    Patron_Favor         = r"Total a Favor.*?\$([\d,]+\.\d{2})"
    Patron_Pagar         = r"Total a Pagar.*?\$([\d,]+\.\d{2})"


    todos_los_resultados = []

    print(f"Iniciando búsqueda en: {carpeta}\n")

    # --- 3. PROCESAMIENTO ---
    for archivo_path in carpeta.glob("*.pdf"):
        try:
            doc = pymupdf.open(archivo_path)
        except Exception as e:
            print(f"Error abriendo {archivo_path.name}: {e}")
            continue

        # A. Unificar texto
        texto_completo = ""
        for page in doc:
            texto_completo += page.get_text() + "\n"
        
        doc.close()

        # B. Diccionario base
        data_final = {
            "archivo": archivo_path.name,
            "RFC": "No encontrado",
            "Periodo": "No encontrado",
            "No_Operacion": "No encontrado",
            "Fecha SAT": "No encontrado",
            "Folio_SAT": "No encontrado",
            "Fecha_operacion": "No encontrado",
            "Folio de Internet": "No encontrado",
            "Folio_Internet": "No encontrado",
            "Fecha banco": "No encontrado",
            "Folio banco": "No encontrado",
            "TIPO DE IMPUESTO": {},
            "CONTRIBUCIÓN": {},
            "TOTALES": {},
            "BANCO":{}
        }

        # C. Búsquedas (Todas juntas)
        flags_busqueda = re.IGNORECASE | re.DOTALL

        # -- Generales --
        m_rfc = re.search(Patron_RFC, texto_completo, flags_busqueda)
        m_per = re.search(Patron_Periodo, texto_completo, flags_busqueda)
        m_op  = re.search(Patron_Operacion, texto_completo, flags_busqueda)

        m_fecha_op = re.search(
            r"FECHA\s+DE\s+OPERACI[ÓO]N\s*:?(?:\s|\n|\r){0,20}(\d{2}/\d{2}/\d{4})",
            texto_completo,
            flags_busqueda,
        )
        m_folio_internet = re.search(
            r"FOLIO\s+DE\s+INTERNET\s*:?(?:\s|\n|\r){0,20}(\d{5,})",
            texto_completo,
            flags_busqueda,
        )

        m_fecha_pago = re.search(
            r"FECHA\s+DE\s+PAGO\s*:?(?:\s|\n|\r){0,20}(\d{2}/\d{2}/\d{4})",
            texto_completo,
            flags_busqueda,
        )

        # -- Tipo de Impuesto --
        m_prop = re.search(Patron_Propio, texto_completo, flags_busqueda)
        m_ret  = re.search(Patron_Retencion, texto_completo, flags_busqueda)
        m_base = re.search(Patron_Base_Gravable, texto_completo, flags_busqueda)

        # -- Contribución --
        m_cargo = re.search(Patron_Imp_Cargo, texto_completo, flags_busqueda)
        m_act   = re.search(Patron_Actualizacion, texto_completo, flags_busqueda)
        m_rec   = re.search(Patron_Recargos, texto_completo, flags_busqueda)

        # -- Totales --
        m_sub = re.search(Patron_Subsidiar, texto_completo, flags_busqueda)
        m_fav = re.search(Patron_Favor, texto_completo, flags_busqueda)
        m_pag = re.search(Patron_Pagar, texto_completo, flags_busqueda)
        m_bancos = re.search(Patron_Bancos, texto_completo, flags_busqueda)
        # D. Llenado del diccionario (Lógica tipo Coahuila)
        
        # Generales
        data_final["RFC"]          = m_rfc.group(1).strip() if m_rfc else "No encontrado"
        data_final["Periodo"]      = m_per.group(1).strip() if m_per else "No encontrado"
        data_final["No_Operacion"] = m_op.group(1).strip() if m_op else "No encontrado"

        if m_fecha_op:
            data_final["Fecha_operacion"] = m_fecha_op.group(1)
            data_final["Fecha banco"] = m_fecha_op.group(1)
        if m_folio_internet:
            data_final["Folio de Internet"] = m_folio_internet.group(1)
            data_final["Folio_Internet"] = m_folio_internet.group(1)
            data_final["Folio banco"] = m_folio_internet.group(1)

        if m_fecha_pago:
            data_final["Fecha SAT"] = m_fecha_pago.group(1)

        m_folio_sat = re.search(
            r"\bFOLIO\s*:?(?:\s|\n|\r){0,20}(\d{5,})",
            texto_completo,
            flags_busqueda,
        )
        if m_folio_sat:
            data_final["Folio_SAT"] = m_folio_sat.group(1)

        # Sub-diccionarios
        data_final["TIPO DE IMPUESTO"] = {
            "Propio":        m_prop.group(1) if m_prop else "No encontrado",
            "Retención":     m_ret.group(1) if m_ret else "No encontrado",
            "Base Gravable": m_base.group(1) if m_base else "No encontrado"
        }

        data_final["CONTRIBUCIÓN"] = {
            "Impuesto a Cargo": m_cargo.group(1) if m_cargo else "No encontrado",
            "Actualizaciones":  m_act.group(1) if m_act else "No encontrado",
            "Recargos":         m_rec.group(1) if m_rec else "No encontrado"
        }

        data_final["TOTALES"] = {
            "Total a Subsidiar": m_sub.group(1) if m_sub else "No encontrado",
            "Total a Favor":     m_fav.group(1) if m_fav else "No encontrado",
            "Total a Pagar":     m_pag.group(1) if m_pag else "No encontrado"
        }
        data_final["BANCO"] ={
            "Tipo_Banco": m_bancos.group(1) if m_bancos else "No encontrados",
        }

        todos_los_resultados.append(data_final)
    print("\nProceso finalizado.")
    return todos_los_resultados
if __name__ == "__main__":
    imprimir = Procesar_EDOMEX(carpeta)
    print(json.dumps(imprimir, indent=4, ensure_ascii=False))