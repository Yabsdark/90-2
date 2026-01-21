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
carpeta = Path(r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\COAHUILA\90-2_12")


def _parse_monto_local(valor):
    if valor is None:
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    txt = str(valor).replace("$", "").replace(",", "").strip()
    if txt == "":
        return 0.0
    try:
        return float(txt)
    except ValueError:
        return 0.0


def Procesar_Cohauila(carpeta: Path):
    # --- 2. PATRONES (REGEX) ---
    # Nota: Ya no es necesario poner (?s) al inicio, lo controlamos con flags en la búsqueda.

    Patron_Folio          = r"REFERENCIA\s+([\d]+)"
    # Folio bancario (Folio de Internet) -> se usa como "No. Op / Folio banco" en el Excel
    # Soporta ":" opcional y saltos de línea.
    Patron_Impuesto       = r"Folio\s+de\s+Internet\s*:?(?:\s|\n|\r){0,20}(\d{5,})"

    # Conceptos
    Patron_Renumeraciones = r"TOTAL DE REMUNERACIONES\s+PAGADAS.*?\$\s+([\d,]+)"
    Patron_Exencion       = r"TOTAL SOBRE LA BASE DE LAS\sREMUNERACIONES PAGADAS.*?\$\s+([\d,]+)"
    Patron_ImportePagar   = r"Importe\s+a\s+pagar\s+por\s+el\s+contribuyente.*?\$\s*([\d\.,]+)"

    # Impuesto 3% sobre nómina (lo que va en la columna "IMPUESTO 3% S/ NOMINA")
    # Ejemplos esperados (con variaciones de espacios/saltos):
    #   "IMPUESTO 3% S/ NOMINA 15800.25"
    #   "IMPUESTO 3% S/NÓMINA $ 15,800.25"
    Patron_ImpuestoNomina = (
        r"IMPUESTO\s*(?:0?3\s*%|3%)\s*(?:S\s*/?\s*N[ÓO]MINA|S\s*/?\s*NOMINA|SOBRE\s+N[ÓO]MINAS?)"
        r"(?:\s|\n|\r){0,40}\$?\s*([\d]{1,3}(?:[\.,][\d]{3})*(?:[\.,][\d]{2})|[\d]+(?:[\.,][\d]{2}))"
    )

    # Ceprofis y otros cargos
    Patron_Ceprofis10     = r"CEPROFIS ART 10.*?\$\s+([\d,]+)"
    Patron_Ceprofi11      = r"CEPROFI ART 11.*?\$\s+([\d,]+)"
    Patron_AsocReligiosas = r"ASOCIACIONES RELIGIOSAS.*?\$\s+([\d,]+)"
    Patron_TotalCeprofis  = r"Total CEPROFIS.*?\$\s+([\d,]+)"
    Patron_TotalCargo     = r"TOTAL A CARGO.*?\$\s+([\d,]+)"


    todos_los_resultados = []

    print(f"Iniciando búsqueda en: {carpeta}\n")

    # --- 3. PROCESAMIENTO ---
    for archivo_path in carpeta.glob("*.pdf"):
        try:
            doc = pymupdf.open(archivo_path)
        except Exception as e:
            print(f"Error abriendo {archivo_path.name}: {e}")
            continue
        texto_completo = ""
        for page in doc:
            texto_completo += page.get_text() + "\n"
        
        doc.close() # Cerramos el archivo de memoria

        # B. Diccionario base
        data_final = {
            "archivo": archivo_path.name,
            "folio": "No encontrado",
            "Folio de Internet": "No encontrado",
            "Folio_Internet": "No encontrado",
            "Fecha SAT": "No encontrado",
            "Folio_SAT": "No encontrado",
            "Fecha_operacion": "No encontrado",
            "Fecha banco": "No encontrado",
            "Folio banco": "No encontrado",
            "valores": {}
        }

        flags_busqueda = re.IGNORECASE | re.DOTALL

        # C. Búsquedas Generales (Folios)
        # Usamos flags=re.IGNORECASE para mayúsculas/minúsculas
        match_folio = re.search(Patron_Folio, texto_completo, re.IGNORECASE)
        if match_folio:
            data_final["folio"] = match_folio.group(1)

        match_imp = re.search(Patron_Impuesto, texto_completo, flags_busqueda)
        if match_imp:
            data_final["Folio de Internet"] = match_imp.group(1)
            data_final["Folio_Internet"] = match_imp.group(1)
            data_final["Folio banco"] = match_imp.group(1)

        m_fecha_op = re.search(
            r"FECHA\s+DE\s+OPERACI[ÓO]N\s*:?(?:\s|\n|\r){0,20}(\d{2}/\d{2}/\d{4})",
            texto_completo,
            flags_busqueda,
        )
        if m_fecha_op:
            data_final["Fecha_operacion"] = m_fecha_op.group(1)
            data_final["Fecha banco"] = m_fecha_op.group(1)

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

        # D. Búsquedas de Valores Monetarios
        # Usamos re.DOTALL para que los puntos (.) salten de línea si es necesario

        m_rem = re.search(Patron_Renumeraciones, texto_completo, flags_busqueda)
        m_exe  = re.search(Patron_Exencion, texto_completo, flags_busqueda)
        m_pagar   = re.search(Patron_ImportePagar, texto_completo, flags_busqueda)

        # Impuesto 3% nómina (preferente para el Excel)
        m_isn = re.search(Patron_ImpuestoNomina, texto_completo, flags_busqueda)

        # En Coahuila, si no se logra leer el texto "IMPUESTO 3% ...",
        # usamos "IMPORTE A PAGAR" como el impuesto 3% (según tu PDF).
        impuesto_nomina_txt = (
            m_isn.group(1) if m_isn else (m_pagar.group(1) if m_pagar else "No encontrado")
        )

        # Base gravable (BASE IMPTO S/ NOMINA) normalmente es:
        #   BASE = TOTAL_REMUNERACIONES - EXENTAS
        # Si no hay EXENTAS, dejamos BASE = TOTAL_REMUNERACIONES.
        base_nomina_txt = "No encontrado"
        if m_rem:
            total_val = _parse_monto_local(m_rem.group(1))
            exentos_val = _parse_monto_local(m_exe.group(1) if m_exe else None)
            base_val = total_val - exentos_val
            if base_val < 0:
                base_val = 0.0
            base_nomina_txt = f"{base_val:.2f}"
        
        m_cep10  = re.search(Patron_Ceprofis10, texto_completo, flags_busqueda)
        m_cep11   = re.search(Patron_Ceprofi11, texto_completo, flags_busqueda)
        m_relig  = re.search(Patron_AsocReligiosas, texto_completo, flags_busqueda)
        m_tot_cep = re.search(Patron_TotalCeprofis, texto_completo, flags_busqueda)
        m_tot_cargo = re.search(Patron_TotalCargo, texto_completo, flags_busqueda)
        m_bancos = re.search(Patron_Bancos, texto_completo, flags_busqueda)
        # E. Llenado del diccionario de valores
        # Usamos una expresión condicional: valor si existe, else "0.00" o "No encontrado"
        data_final["valores"] = {
            
            "IMPORTE A PAGAR": m_pagar.group(1) if m_pagar else "No encontrado",
            "BASE_IMPUESTO_NOMINA": m_rem.group(1) if m_rem else "No encontrado",
            #"BASE IMPTO S/ NOMINA": m_rem.group(1) if m_rem else "No encontrado",
            # Llaves estándar para la vista (Excel)
            "IMPUESTO": impuesto_nomina_txt,
            
            # Agregados extras
            "CEPROFIS ART 10":         m_cep10.group(1) if m_cep10 else "No encontrado",
            "CEPROFI ART 11":          m_cep11.group(1) if m_cep11 else "No encontrado",
            "ASOC RELIGIOSAS":         m_relig.group(1) if m_relig else "No encontrado",
            "TOTAL CEPROFIS":          m_tot_cep.group(1) if m_tot_cep else "No encontrado",
            "TOTAL A CARGO":           m_tot_cargo.group(1) if m_tot_cargo else "No encontrado",
            "Bancos":               m_bancos.group(1) if m_bancos else "No encontrados",
        }

        # También lo dejamos en la raíz como alias estándar (la vista lo consume directo)
        if impuesto_nomina_txt != "No encontrado":
            data_final["impuesto_nominas"] = impuesto_nomina_txt

        # Imprimir resultado en JSON bonito
        
        todos_los_resultados.append(data_final)
    print("\nProceso finalizado.")
    return todos_los_resultados
if __name__ == "__main__":
    print("\nIniciando Proceso")
    imprimir = Procesar_Cohauila(carpeta)
    print(json.dumps(imprimir, indent=4, ensure_ascii=False))