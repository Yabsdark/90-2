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
carpeta = Path(r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\JALISCO\90-2_3")
def Procesar_Jalisco(carpeta: Path):
    # --- 2. PATRONES (REGEX) ---
    # Usamos re.DOTALL para saltos de línea y re.IGNORECASE.

    # Generales
    Patron_RFC       = r"RFC:?\s*([A-Z0-9ñÑ&]{12,13})" 
    Patron_Periodo   = r"Periodo de Pago:?\s*([\d-]+)"
    Patron_Operacion = r"No\. Operación:?\s*(\d+)"

    # Conceptos
    Patron_isn_base = r"ISN.*?Base gravable\s*:?\s*\$?([\d,]+\.\d{2})"
    Patron_subtotal = r"Sub\s*Total\s*:?\s*\$?([\d,]+\.\d{2})"

    # ISN (Jalisco) - Base gravable e Impuesto
    # Ejemplo esperado:
    # ISN ENERO ART. 13 LIEJ Base gravable: $257,437.00
    # Empleados: 7
    # 7,723.00
    Patron_ISN_Base_Impuesto = (
        r"ISN\s+ENERO[\s\S]{0,300}?ART\.?\s*13[\s\S]{0,300}?LIEJ"
        r"[\s\S]{0,300}?Base\s+gravable\s*:?[\s\S]{0,40}?\$?\s*"
        r"(?P<base>[\d,]+\.\d{2})"
        r"[\s\S]{0,300}?Empleados\s*:?[\s\S]{0,30}?\d+"
        r"[\s\S]{0,80}?(?P<impuesto>[\d,]+\.\d{2})"
    )

    # Importe Total y Cargo Extra
    # Grupo 1: Total principal.
    # Grupo 2: Cargo extra opcional (ej. 7.99) si aparece pegado.
    Patron_importe_total = r"Importe\s*Total\s*:?\s*\$?([\d,]+\.\d{2})(?:\s*\$?([\d,]+\.\d{2}))?"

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
            "valores": {}
        }

        # C. Búsquedas (Todas juntas)
        flags_busqueda = re.IGNORECASE | re.DOTALL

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

        m_isn   = re.search(Patron_isn_base, texto_completo, flags_busqueda)
        m_isn_det = re.search(Patron_ISN_Base_Impuesto, texto_completo, flags_busqueda)
        m_sub   = re.search(Patron_subtotal, texto_completo, flags_busqueda)
        m_total = re.search(Patron_importe_total, texto_completo, flags_busqueda)
        m_bancos = re.search(Patron_Bancos, texto_completo, flags_busqueda)
        # D. Llenado del diccionario (Lógica unificada)
        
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

        # Fecha SAT (Fecha de Pago)
        m_fecha_pago = re.search(
            r"FECHA\s+DE\s+PAGO\s*:?(?:\s|\n|\r){0,20}(\d{2}/\d{2}/\d{4})",
            texto_completo,
            flags_busqueda,
        )
        if m_fecha_pago:
            data_final["Fecha SAT"] = m_fecha_pago.group(1)

        m_folio_sat = re.search(
            r"\bFOLIO\s*:?(?:\s|\n|\r){0,20}(\d{5,})",
            texto_completo,
            flags_busqueda,
        )
        if m_folio_sat:
            data_final["Folio_SAT"] = m_folio_sat.group(1)

        # Conceptos Monetarios / Valores estándar para Excel
        base_isn = (
            m_isn_det.group("base")
            if m_isn_det
            else (m_isn.group(1) if m_isn else "No encontrado")
        )
        impuesto_isn = m_isn_det.group("impuesto") if m_isn_det else "No encontrado"

        data_final["valores"] = {
            "TOTAL_REMUNERACIONES": base_isn,
            "BASE_IMPUESTO_NOMINA": base_isn,
            "IMPUESTO": impuesto_isn,

            # Mantener también llaves anteriores por compatibilidad/depuración
            "ISN_Base_Gravable": m_isn.group(1) if m_isn else "No encontrado",
            "Sub_Total": m_sub.group(1) if m_sub else "No encontrado",
            "Importe_Total": m_total.group(1) if m_total else "No encontrado",
            "Otros_Cargos": m_total.group(2) if m_total and m_total.group(2) else "No encontrado",
        }
        data_final["BANCO"] ={
            "Tipo_Banco": m_bancos.group(1) if m_bancos else "No encontrados",
        }
        todos_los_resultados.append(data_final)
    print("\nProceso finalizado.")
    return todos_los_resultados
if __name__ == "__main__":
    imprimir = Procesar_Jalisco(carpeta)
    print(json.dumps(imprimir, indent=4, ensure_ascii=False))