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
carpeta = Path(r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\ZACATECAS\90-2_4")
def Procesar_Zacatecas(carpeta: Path):
    # --- 2. PATRONES (REGEX) ---
    # Mantenemos tus patrones originales, solo asegurando que funcionen con los flags.

    # Folio: Busca dígitos antes de "TIPO DECLARACIÓN"
    Patron_Folio    = r"(\d+)\s+TIPO DECLARACIÓN"

    # Numeros: Busca los dos montos ($) que están antes de la palabra "Actualizaciones"
    Patron_numeros  = r"(\$[\d,]+\.\d{2})\s+(\$[\d,]+\.\d{2})\s+Actualizaciones"

    # Impuesto Sobre Nóminas (Base e Impuesto)
    # Ejemplo esperado:
    # Impuesto Sobre Nóminas a Pagar
    # $52,692.00
    # $1,844.00
    Patron_ISN_Base_Impuesto = (
        r"Impuesto\s+Sobre\s+N[óo]minas\s+a\s+Pagar"
        r"[\s\S]{0,80}?\$?\s*(?P<base>[\d,]+\.\d{2})"
        r"[\s\S]{0,40}?\$?\s*(?P<impuesto>[\d,]+\.\d{2})"
    )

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

        m_folio = re.search(Patron_Folio, texto_completo, flags_busqueda)
        m_isn   = re.search(Patron_ISN_Base_Impuesto, texto_completo, flags_busqueda)
        m_nums  = re.search(Patron_numeros, texto_completo, flags_busqueda)
        m_bancos = re.search(Patron_Bancos, texto_completo, flags_busqueda)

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
        # C. Diccionario y Asignación Directa (Lógica Unificada)
        base_isn = m_isn.group("base") if m_isn else "No encontrado"
        impuesto_isn = m_isn.group("impuesto") if m_isn else "0.00"

        data_final = {
            "archivo": archivo_path.name,
            
            # Datos generales
            "folio":            m_folio.group(1) if m_folio else "No encontrado",
            "impuesto_nominas": impuesto_isn,

            "Fecha SAT": m_fecha_pago.group(1) if m_fecha_pago else "No encontrado",
            "Folio_SAT": "No encontrado",

            "Fecha_operacion": m_fecha_op.group(1) if m_fecha_op else "No encontrado",
            "Folio de Internet": m_folio_internet.group(1) if m_folio_internet else "No encontrado",
            "Folio_Internet": m_folio_internet.group(1) if m_folio_internet else "No encontrado",
            "Fecha banco": m_fecha_op.group(1) if m_fecha_op else "No encontrado",
            "Folio banco": m_folio_internet.group(1) if m_folio_internet else "No encontrado",
            
            # Sub-diccionario de valores
            # Nota: m_nums contiene dos grupos. Si m_nums existe, extraemos ambos. Si no, ambos son 0.00.
            "valores": {
                "TOTAL_REMUNERACIONES": base_isn,
                "BASE_IMPUESTO_NOMINA": base_isn,
                "IMPUESTO": impuesto_isn,
                "Actualizaciones": m_nums.group(1) if m_nums else "0.00",
                "Recargos":        m_nums.group(2) if m_nums else "0.00"
            }
        }

        m_folio_sat = re.search(
            r"\bFOLIO\s*:?(?:\s|\n|\r){0,20}(\d{5,})",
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
    imprimir = Procesar_Zacatecas(carpeta)
    print(json.dumps(imprimir, indent=4, ensure_ascii=False))