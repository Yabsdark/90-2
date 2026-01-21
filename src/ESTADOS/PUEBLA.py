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

carpeta = Path(r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\PUEBLA")

def Procesar_Chihuaha(carpeta: Path):
    bancos_set = obtener_patron_bancos()

    patron_texto_bancos = "|".join(bancos_set)
    Patron_Bancos = rf"({patron_texto_bancos})"

    Patron_RFC       = r"RFC:?\s*([A-Z0-9ñÑ&]{12,13})"
    Patron_Periodo   = r"Periodo de Pago:?\s*([\d-]+)"
    Patron_Operacion = r"No\. Operación:?\s*(\d+)"

    Patron_Remuneraciones = r"Remuneraciones\s*:\s*([\d,]+\.\d{2})"
    Patron_Rem_Exentas    = r"Remuneraciones Exentas\s*:\s*([\d,]+\.\d{2})"
    Patron_Base_Impuesto  = r"Base del Impuesto\s*:\s*([\d,]+\.\d{2})"

    Patron_Impuesto = r"Impuesto Causado\s*:\s*([\d,]+\.\d{2})"
    Patron_Recargos = r"Recargos\s*:\s*([\d,]+\.\d{2})"
    Patron_Actualiz = r"Parte Actualizada de Contribuciones\s*:\s*([\d,]+\.\d{2})"
    Patron_Total    = r"Total Pagado\s*:\s*([\d,]+\.\d{2})"

    # Bloque bancario (a veces el impuesto viene como 'Importe: 9,632.99')
    Patron_Importe_Banco = r"\bImporte\s*:?\s*\$?\s*([\d,]+\.\d{2})\b"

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
            "ESTADO": "PUEBLA",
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

        m_folio_sat = re.search(
            r"\bFOLIO\s*:?(?:\s|\n|\r){0,20}(\d{5,})",
            texto_completo,
            flags_busqueda,
        )
        if m_folio_sat:
            data_final["Folio_SAT"] = m_folio_sat.group(1)

        # D. Búsquedas de Valores
        m_rem    = re.search(Patron_Remuneraciones, texto_completo, flags_busqueda)
        m_rem_ex = re.search(Patron_Rem_Exentas, texto_completo, flags_busqueda)
        m_base   = re.search(Patron_Base_Impuesto, texto_completo, flags_busqueda)
        m_imp    = re.search(Patron_Impuesto, texto_completo, flags_busqueda)
        m_rec    = re.search(Patron_Recargos, texto_completo, flags_busqueda)
        m_act    = re.search(Patron_Actualiz, texto_completo, flags_busqueda)
        m_tot    = re.search(Patron_Total, texto_completo, flags_busqueda)
        m_importe_banco = re.search(Patron_Importe_Banco, texto_completo, flags_busqueda)

        # Aquí buscamos el banco usando la cadena convertida
        m_bancos = re.search(Patron_Bancos, texto_completo, flags_busqueda)

        # E. Llenado
        data_final["valores"] = {
            "TOTAL_REMUNERACIONES":         m_rem.group(1) if m_rem else "No encontrado",
            "EXENTAS": m_rem_ex.group(1) if m_rem_ex else "No encontrado",
            "BASE_IMPUESTO_NOMINA":      m_base.group(1) if m_base else "No encontrado",
            # Preferimos Impuesto Causado; si no existe, usamos el 'Importe' del bloque bancario
            "IMPUESTO":       (m_imp.group(1) if m_imp else (m_importe_banco.group(1) if m_importe_banco else "No encontrado")),
            "RECARGOS":               m_rec.group(1) if m_rec else "No encontrado",
            "ACTUALIZACIONES":        m_act.group(1) if m_act else "No encontrado",
            "TOTAL PAGADO":           m_tot.group(1) if m_tot else "No encontrado",
            "Bancos":                 m_bancos.group(1) if m_bancos else "No encontrados",
        }

        # Guardar también en raíz para que la vista lo pueda tomar directo si hace falta
        if m_importe_banco:
            data_final["Importe"] = m_importe_banco.group(1)
            data_final["impuesto_nominas"] = m_importe_banco.group(1)

        # Alias estable para el controlador (sin cambiar el nombre original)


        todos_los_resultados.append(data_final)

    print("\nProceso finalizado.")
    return todos_los_resultados


if __name__ == "__main__":
    print("\nIniciando Proceso")
    imprimir = Procesar_Chihuaha(carpeta)
    print(json.dumps(imprimir, indent=4, ensure_ascii=False))


# Alias: nombre consistente para el controlador
def Procesar_Puebla(carpeta: Path):
    return Procesar_Chihuaha(carpeta)
