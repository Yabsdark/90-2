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
carpeta = Path(r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\SONORA\90-2_5")
def Procesar_Sonora(carpeta: Path):
    # --- 2. PATRONES (REGEX) ---
    # Flags usadas en búsqueda: re.IGNORECASE | re.DOTALL

    Patron_Folio          =    (
    r"No\.\s*DE(?:\s|\r?\n)+EMPLEADOS(?:\s|\r?\n)+"
    r"BASE\s+GRAVABLE(?:\s|\r?\n)+"
    r"(\d{6,})"
)
    Patron_Impuesto       = r"Folio\s+de\s+Internet\s*:?(?:\s|\n|\r){0,20}(\d{5,})"

    # Conceptos
    # Nota: .*? salta lo que sea hasta encontrar el paréntesis de cierre y el monto
    Patron_Renumeraciones = r"TOTAL DE REMUNERACIONES.*?\)\s*\d+\s*([\d,]+\.\d{2})"
    Patron_Exencion       = r"EXENCION EN BASE AL ARTICULO.*?\s+\d+\s+([\d,]+\.\d{2})"
    Patron_Articulo18     = r"ACTUALIZACION\s+APLICADO\s+CON\s+FUNDAMENTO.*?([\d,]+\.\d{2})"
    Patron_Recargos       = r"RECARGOS POR EXTEMPORANEIDAD.*?([\d,]+\.\d{2})"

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

        # B. Búsquedas (Todas juntas)
        flags_busqueda = re.IGNORECASE | re.DOTALL

        # Identificadores
        m_folio = re.search(Patron_Folio, texto_completo, flags_busqueda)
        m_imp   = re.search(Patron_Impuesto, texto_completo, flags_busqueda)

        # Montos
        m_rem = re.search(Patron_Renumeraciones, texto_completo, flags_busqueda)
        m_exe = re.search(Patron_Exencion, texto_completo, flags_busqueda)
        m_art = re.search(Patron_Articulo18, texto_completo, flags_busqueda)
        m_rec = re.search(Patron_Recargos, texto_completo, flags_busqueda)
        m_bancos = re.search(Patron_Bancos, texto_completo, flags_busqueda)
        # C. Diccionario y Asignación Directa (Lógica Unificada)
        data_final = {
            "archivo": archivo_path.name,
            
            # Generales
            "folio":             m_folio.group(1) if m_folio else "No encontrado",
            "Folio de Internet": m_imp.group(1) if m_imp else "No encontrado",
            "Folio_Internet":    m_imp.group(1) if m_imp else "No encontrado",
            "Fecha SAT":         "No encontrado",
            "Folio_SAT":         "No encontrado",
            "Fecha_operacion":   "No encontrado",
            "Fecha banco":       "No encontrado",
            "Folio banco":       m_imp.group(1) if m_imp else "No encontrado",
            
            # Sub-diccionario de valores
            "valores": {
                "TOTAL DE REMUNERACIONES":      m_rem.group(1) if m_rem else "0.00",
                "EXENCION EN BASE AL ARTICULO": m_exe.group(1) if m_exe else "0.00",
                "ACTUALIZACION ART 18":         m_art.group(1) if m_art else "0.00",
                "RECARGOS POR EXTEMPORANEIDAD": m_rec.group(1) if m_rec else "0.00"
            }
        }
        m_fecha_op = re.search(
            r"FECHA\s+DE\s+OPERACI[ÓO]N\s*:?(?:\s|\n|\r){0,20}(\d{2}/\d{2}/\d{4})",
            texto_completo,
            flags_busqueda,
        )
        if m_fecha_op:
            data_final["Fecha_operacion"] = m_fecha_op.group(1)
            data_final["Fecha banco"] = m_fecha_op.group(1)

        m_fecha_pago = re.search(
            r"\bFecha\s*:\s*(\d{1,2}/\d{1,2}/\d{4})\s*(?=\s*NOMBRE\s*:)",
            texto_completo,
            flags_busqueda,
        )
        if m_fecha_pago:
            data_final["Fecha SAT"] = m_fecha_pago.group(1)

        m_folio_sat = re.search(
            (
    r"No\.\s*DE(?:\s|\r?\n)+EMPLEADOS(?:\s|\r?\n)+"
    r"BASE\s+GRAVABLE(?:\s|\r?\n)+"
    r"(\d{6,})"
),
            texto_completo,
            flags_busqueda,
        )
        if m_folio_sat:
            data_final["Folio_SAT"] = m_folio_sat.group(1)
        data_final["BANCO"] ={
            "Tipo_Banco": m_bancos.group(1) if m_bancos else "No encontrados",
        }
        todos_los_resultados.append(data_final)
    print("\nProceso finalizado.")
    return todos_los_resultados

if __name__ == "__main__":
    imprimir = Procesar_Sonora(carpeta)
    print(json.dumps(imprimir, indent=4, ensure_ascii=False))