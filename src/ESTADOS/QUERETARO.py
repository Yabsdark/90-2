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
carpeta = Path(r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\QUERETARO\90-2_10")
def Procesar_Queretaro(carpeta: Path):
    # --- 2. PATRONES (REGEX) ---
    # Usamos .*? para absorber caracteres extraños entre el título y el monto.
    # Usamos :? para que los dos puntos sean opcionales (por si acaso).

    Patron_RFC     = r"RFC:?\s*([A-Z0-9-]{12,13})"
    Patron_Periodo = r"Período de pago:?\s*(\d{6})"

    # Conceptos Monetarios
    Patron_Total_Rem     = r"Total remuneraciones.*?(\$[\d,]+\.\d{2})"
    Patron_Imp_Causado   = r"Impuesto causado.*?(\$[\d,]+\.\d{2})"
    Patron_Rem_Exentas   = r"Remuneraciones exentas.*?(\$[\d,]+\.\d{2})"
    Patron_Actualizacion = r"Actualización.*?(\$[\d,]+\.\d{2})"
    Patron_Subtotal      = r"Subtotal.*?(\$[\d,]+\.\d{2})"
    Patron_Recargos      = r"Recargos.*?(\$[\d,]+\.\d{2})"
    Patron_Total_Pagar   = r"Total a pagar.*?(\$[\d,]+\.\d{2})"

    # Bloque bancario (a veces el impuesto viene como 'Importe: 14,826.00')
    Patron_Importe_Banco = r"\bImporte\s*:?\s*\$?\s*([\d,]+\.\d{2})\b"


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

        # Generales
        m_rfc     = re.search(Patron_RFC, texto_completo, flags_busqueda)
        m_periodo = re.search(Patron_Periodo, texto_completo, flags_busqueda)

        # Conceptos
        m_rem     = re.search(Patron_Total_Rem, texto_completo, flags_busqueda)
        m_causado = re.search(Patron_Imp_Causado, texto_completo, flags_busqueda)
        m_exentas = re.search(Patron_Rem_Exentas, texto_completo, flags_busqueda)
        m_act     = re.search(Patron_Actualizacion, texto_completo, flags_busqueda)
        m_sub     = re.search(Patron_Subtotal, texto_completo, flags_busqueda)
        m_rec     = re.search(Patron_Recargos, texto_completo, flags_busqueda)
        m_total   = re.search(Patron_Total_Pagar, texto_completo, flags_busqueda)
        m_importe_banco = re.search(Patron_Importe_Banco, texto_completo, flags_busqueda)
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
        data_final = {
            "archivo": archivo_path.name,
            
            # Datos generales
            "RFC":     m_rfc.group(1).strip() if m_rfc else "No encontrado",
            "Periodo": m_periodo.group(1).strip() if m_periodo else "No encontrado",

            "Fecha SAT": m_fecha_pago.group(1) if m_fecha_pago else "No encontrado",
            "Folio_SAT": "No encontrado",

            "Fecha_operacion": m_fecha_op.group(1) if m_fecha_op else "No encontrado",
            "Folio de Internet": m_folio_internet.group(1) if m_folio_internet else "No encontrado",
            "Folio_Internet": m_folio_internet.group(1) if m_folio_internet else "No encontrado",
            "Fecha banco": m_fecha_op.group(1) if m_fecha_op else "No encontrado",
            "Folio banco": m_folio_internet.group(1) if m_folio_internet else "No encontrado",
            
            # Sub-diccionario de conceptos
            "Conceptos": {
                "Total_Remuneraciones":   m_rem.group(1) if m_rem else "0.00",
                "Impuesto_Causado":       m_causado.group(1) if m_causado else "0.00",
                "Remuneraciones_Exentas": m_exentas.group(1) if m_exentas else "0.00",
                "Actualizacion":          m_act.group(1) if m_act else "0.00",
                "Subtotal":               m_sub.group(1) if m_sub else "0.00",
                "Recargos":               m_rec.group(1) if m_rec else "0.00",
                "Total_a_Pagar":          m_total.group(1) if m_total else "0.00"
            }
        }

        # Si existe el bloque bancario, úsalo como impuesto 3% (para Excel)
        if m_importe_banco:
            data_final["Importe"] = m_importe_banco.group(1)
            data_final["impuesto_nominas"] = m_importe_banco.group(1)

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
    imprimir = Procesar_Queretaro(carpeta)
    print(json.dumps(imprimir, indent=4, ensure_ascii=False))