import sys
import os
import pymupdf
import re
import json
from pathlib import Path


ruta_actual = os.path.dirname(os.path.abspath(__file__))
ruta_src = os.path.dirname(ruta_actual)
sys.path.append(ruta_src)

from Config.Bancos import obtener_patron_bancos


carpeta = Path(r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\AGUASCALIENTES\90-2_2")
def Procesar_aguascalientes(carpeta: Path):
    bancos_set = obtener_patron_bancos()
    patron_texto_bancos = "|".join(bancos_set)
    Patron_Bancos = rf"({patron_texto_bancos})"

    Patron_RFC       = r"RFC:?\s*([A-Z0-9ñÑ&]{12,13})"
    Patron_Periodo   = r"Periodo de Pago:?\s*([\d-]+)"
    Patron_Operacion = r"No\. Operación:?\s*(\d+)"

    Patron_Remuneraciones = r"FECHA DE PRESENTACION[\s\S]*?(?:\$\s*0\s*[\r\n]+){5}\$\s*([\d.,]+)"
    Patron_Rem_Exentas    = r"FECHA DE PRESENTACION[\s\S]*?(?:\$\s*0\s*[\r\n]+){5}\$\s*[\d.,]+\s*[\r\n]+\$\s*([\d.,]+)"
    Patron_Base_Impuesto = (
        r"FECHA DE PRESENTACION"   # encabezado
        r"[\s\S]*?"                       
        r"(?:\$\s*0\s*[\r\n]+){5}"       
        r"\$\s*([\d.,]+)\s*[\r\n]+"         
        r"\$\s*([\d.,]+)\s*[\r\n]+"        
        r"(?:\$\s*0\s*[\r\n]+){3}"        
        r"\s*1\s*[\r\n]+"                
        r"\s*5\s*[\r\n]+"                 
        r"\$\s*([\d.,]+)"                 # 3er grupo
    )

    Patron_Impuesto = (
        r"23\)\s*FECHA DE PRESENTACION"   # 23) FECHA DE PRESENTACION
        r"[\s\S]*?"                       # cualquier cosa (incluye la línea dd/mm/aaaa)
        r"(?:\$\s*0\s*[\r\n]+){5}"        # 5 líneas con $0
        r"\$\s*[\d.,]+\s*[\r\n]+"         # línea con $183,243  (se salta)
        r"\$\s*[\d.,]+\s*[\r\n]+"         # línea con $26,900   (se salta)
        r"(?:\$\s*0\s*[\r\n]+){3}"        # 3 líneas con $0
        r"\s*1\s*[\r\n]+"                 # línea con ' 1 '
        r"\s*5\s*[\r\n]+"                 # línea con ' 5 '
        r"\$\s*[\d.,]+\s*[\r\n]+"         # línea con $156,343  (se salta)
        r"[^\S\r\n]*[A-Z0-9]+\s*[\r\n]+"  # línea con el RFC (SCM891206QV5)
        r"\d{2}/\d{2}/\d{4}\s*[\r\n]+"    # línea con la fecha 12/02/2025
        r"\s*\d+\s*[\r\n]+"               # línea con ' 1 '
        r"\s*\d{4}\s*[\r\n]+"             # línea con ' 2025 '
        r"\$\s*([\d.,]+)"                 # ← aquí capturamos el $3,909                           
    )

    Patron_Recargos = r"Recargos\s*:\s*([\d,]+\.\d{2})"
    Patron_Actualiz = r"Parte Actualizada de Contribuciones\s*:\s*([\d,]+\.\d{2})"
    Patron_Total    = r"Total Pagado\s*:\s*([\d,]+\.\d{2})"



    """
    Recorre los PDFs en la carpeta y regresa una lista de diccionarios con la información extraída.
    """
    todos_los_resultados = []
    print(f"Iniciando búsqueda en: {carpeta}\n")

    flags_busqueda = re.IGNORECASE | re.DOTALL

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
            "ESTADO": "AGUASCALIENTES",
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

        # C. Búsquedas
        m_rfc = re.search(Patron_RFC, texto_completo, flags_busqueda)
        if m_rfc:
            data_final["RFC"] = m_rfc.group(1).strip()

        m_per = re.search(Patron_Periodo, texto_completo, flags_busqueda)
        if m_per:
            data_final["Periodo"] = m_per.group(1).strip()

        m_op = re.search(Patron_Operacion, texto_completo, flags_busqueda)
        if m_op:
            data_final["No_Operacion"] = m_op.group(1).strip()

        # Fecha de operación / Folio de Internet (si existen en el PDF)
        m_fecha_op = re.search(
            r"FECHA\s+DE\s+OPERACI[ÓO]N\s*:?(?:\s|\n|\r){0,20}(\d{2}/\d{2}/\d{4})",
            texto_completo,
            flags_busqueda,
        )
        if m_fecha_op:
            data_final["Fecha_operacion"] = m_fecha_op.group(1)
            data_final["Fecha banco"] = m_fecha_op.group(1)

        m_folio_internet = re.search(
            r"FOLIO\s+DE\s+INTERNET\s*:?(?:\s|\n|\r){0,20}(\d{5,})",
            texto_completo,
            flags_busqueda,
        )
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

        # Folio SAT (algunos estados lo traen como: Folio: 10220966)
        m_folio_sat = re.search(
            r"\bFOLIO\s*:?(?:\s|\n|\r){0,20}(\d{5,})",
            texto_completo,
            flags_busqueda,
        )
        if m_folio_sat:
            data_final["Folio_SAT"] = m_folio_sat.group(1)
        else:
            # Aguascalientes: a veces el folio SAT viene SIN la palabra "Folio",
            # como un número suelto justo antes de una fecha y un porcentaje.
            # Ejemplo:
            #   $37,422
            #   $37,422
            #   10321230
            #   12/05/2025
            #   2.5%
            #   1) REGISTRO FEDERAL...
            m_folio_sat_bloque = re.search(
                r"\$\s*[\d,]+\s*[\r\n]+\$\s*[\d,]+\s*[\r\n]+\s*(\d{6,12})\s*[\r\n]+\s*\d{2}/\d{2}/\d{4}\s*[\r\n]+\s*\d+(?:\.\d+)?%\s*[\r\n]+\s*1\)\s*REGISTRO\s+FEDERAL",
                texto_completo,
                flags_busqueda,
            )
            if m_folio_sat_bloque:
                data_final["Folio_SAT"] = m_folio_sat_bloque.group(1)

        # D. Búsquedas de Valores
        m_rem  = re.search(Patron_Remuneraciones, texto_completo, flags_busqueda)
        m_rem_ex = re.search(Patron_Rem_Exentas, texto_completo, flags_busqueda)
        m_base = re.search(Patron_Base_Impuesto, texto_completo, flags_busqueda)
        m_imp  = re.search(Patron_Impuesto, texto_completo, flags_busqueda)
        m_rec  = re.search(Patron_Recargos, texto_completo, flags_busqueda)
        m_act  = re.search(Patron_Actualiz, texto_completo, flags_busqueda)
        m_tot  = re.search(Patron_Total, texto_completo, flags_busqueda)

        # Aquí buscamos el banco usando la cadena convertida
        m_bancos = re.search(Patron_Bancos, texto_completo, flags_busqueda)

        # E. Llenado
        data_final["valores"] = {
            "TOTAL_RENUMERACIONES":         m_rem.group(1) if m_rem else "No encontrado",
            "EXENTAS": m_rem_ex.group(1) if m_rem_ex else "No encontrado",
            "BASE_IMPUESTO_NOMINA":      m_base.group(3) if m_base else "No encontrado",
            "IMPUESTO":       m_imp.group(1) if m_imp else "No encontrado",
            "RECARGOS":               m_rec.group(1) if m_rec else "No encontrado",
            "ACTUALIZACIONES":        m_act.group(1) if m_act else "No encontrado",
            "TOTAL PAGADO":           m_tot.group(1) if m_tot else "No encontrado",
            "Bancos":                 m_bancos.group(1) if m_bancos else "No encontrados",
        }

        todos_los_resultados.append(data_final)

    print("\nProceso finalizado.")
    return todos_los_resultados

if __name__ == "__main__":
    resultados = Procesar_aguascalientes(carpeta)
    print(json.dumps(resultados, indent=4, ensure_ascii=False))
    # Si quieres el JSON completo en un solo string:
    # print(json.dumps(resultados, indent=4, ensure_ascii=False))
