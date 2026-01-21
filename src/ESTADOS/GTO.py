import sys
import os
import re
import json
import difflib
from pathlib import Path

import fitz  # PyMuPDF


ruta_actual = os.path.dirname(os.path.abspath(__file__))
ruta_src = os.path.dirname(ruta_actual)
sys.path.append(ruta_src)

from Config.Bancos import obtener_patron_bancos

# Carpeta de PDFs
carpeta = Path(r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\GTO\90-2_1")

# --- TU DICCIONARIO ACTUALIZADO ---
DICCIONARIO_SAT = [
    "HACIENDA", "SAT", "SERVICIO", "ADMINISTRACION", "TRIBUTARIA",
    "SECRETARIA", "CREDITO", "PUBLICO", "ACUSE", "RECIBO",
    "DECLARACION", "PROVISIONAL", "DEFINITIVA", "IMPUESTOS", "FEDERALES",
    "INFORMACION", "REGISTRADA", "PAGOS", "CONTRIBUCIONES", "NORMAL",
    "RFC", "DENOMINACION", "RAZON", "SOCIAL", "TIPO", "PERIODICIDAD",
    "EJERCICIO", "PERIODO", "MEDIO", "PRESENTACION", "NUMERO", "OPERACION",
    "FECHA", "HORA", "VENCIMIENTO", "OBLIGACION", "HOJA", "MENSUAL",
    "INTERNET", "LINEA", "CAPTURA", "VERSION", "COMPLEMENTARIA",
    "FOLIO", "DE", "PAGO", 
    "CONCEPTO", "ISR", "IVA", "IEPS", "RETENCIONES",
    "SERVICIOS", "PROFESIONALES", "REGIMEN", "SIMPLIFICADO", "CONFIANZA",
    "TERCEROS", "ARRENDAMIENTO", "INMUEBLES", "EXTRANJERO",
    "SALARIOS", "ASIMILADOS", "NOMINA", "TRABAJADORES", "REMUNERACION",
    "IMPUESTO", "CARGO", "PARTE", "ACTUALIZADA", "RECARGOS",
    "CANTIDAD", "PAGAR", "FAVOR", "TOTAL", "IMPORTE",
    "COMPENSACIONES", "SALDO", "APLICAR", "REMANENTE", "HISTORICO",
    "ORIGEN", "MONTO", "EFECTIVO", "SUBSIDIO", "CUENTA", "BASE", "TASA",
    "SUBTOTAL", "AJUSTE", "REDONDEO", "EFECTUADOS",
    "POR", "LOS", "LAS", "UNA", "UNO", "DEL", "AL", "A", "EN",
    "ACTUALIZACION", "NOMINA" # Tus agregados
]

def corregir_palabra_individual(palabra):
    """Limpia y busca la mejor coincidencia en el diccionario para una sola palabra."""
    palabra_upper = palabra.upper()
    # Limpiamos basura (conservamos letras, números, puntos y %)
    palabra_limpia = re.sub(r'[^A-Z0-9.%]', '', palabra_upper)
    
    if not palabra_limpia:
        return ""
    
    # 1. Búsqueda exacta
    if palabra_limpia in DICCIONARIO_SAT:
        return palabra_limpia
    
    # 2. Búsqueda aproximada (Fuzzy Matching)
    # cutoff=0.8 significa que debe parecerse al 80% (corrige PORI -> POR, pero no CASA -> TASA)
    coincidencias = difflib.get_close_matches(palabra_limpia, DICCIONARIO_SAT, n=1, cutoff=0.80)
    
    if coincidencias:
        return coincidencias[0]
    
    return palabra_limpia

def corregir_frase_final(frase):
    """Toma una frase completa, corrige palabra por palabra y la reconstruye."""
    palabras = frase.split()
    frase_corregida = []
    
    for p in palabras:
        p_corr = corregir_palabra_individual(p)
        if p_corr:
            frase_corregida.append(p_corr)
            
    return " ".join(frase_corregida)


def _parse_importe(texto):
    """Convierte importes tipo '$0.00', '1,234.50', '0.00' a número."""
    if texto is None:
        return None
    v_limpio = re.sub(r"[^0-9.\-]", "", str(texto))
    if v_limpio in ("", "-", "."):
        return None
    try:
        valor_float = float(v_limpio)
        return int(valor_float) if valor_float.is_integer() else valor_float
    except ValueError:
        return None


def _separar_concepto_y_importe(texto):
    """Si el texto termina en número, separa (concepto, importe_raw)."""
    if texto is None:
        return None, None
    s = str(texto).strip()
    if not s:
        return None, None
    m = re.search(r"(-?\$?\s*\d[\d,]*\.?\d*)\s*$", s)
    if not m:
        return s, None
    concepto = s[: m.start()].strip()
    importe_raw = m.group(1).strip()
    return concepto, importe_raw


def _parece_importe(importe_raw: str) -> bool:
    """Heurística: distingue importes reales vs números pequeños de texto (p.ej. 'Art. 9')."""
    if importe_raw is None:
        return False
    s = str(importe_raw).strip()
    if not s:
        return False
    # Si trae separadores/moneda/decimales, casi seguro es importe
    if any(ch in s for ch in (",", ".", "$")):
        return True
    # Si tiene >= 3 dígitos (100+), probablemente es importe
    solo_dig = re.sub(r"\D", "", s)
    if len(solo_dig) >= 3:
        return True
    # Como último recurso, si numéricamente es >= 100
    v = _parse_importe(s)
    return (v is not None) and (abs(float(v)) >= 100.0)

def procesar_pdf_final(ruta):
    ruta_str = str(ruta)
    if not os.path.exists(ruta_str):
        print(f"Error: No se encuentra el archivo en: {ruta_str}")
        return None

    print(f"Leyendo PDF: {ruta_str}")
    
    doc = None
    try:
        bancos_set = obtener_patron_bancos()
        patron_texto_bancos = "|".join(bancos_set)
        Patron_Bancos = rf"({patron_texto_bancos})"

        flags_busqueda = re.IGNORECASE | re.DOTALL

        doc = fitz.open(ruta_str)
        texto_completo = ""
        
        # 1. Extracción de Texto Crudo (pero limpio de basura invisible)
        for page in doc:
            texto_pag = page.get_text("text")
            # Unimos todo en un solo bloque de texto grande
            texto_completo += texto_pag + "\n"

        # 2. Extracción de Folio SAT (FOLIO DE PAGO)
        folio_encontrado = None
        # Ejemplo esperado:
        #   FOLIO DE
        #   PAGO:
        #   1120743574
        match_folio = re.search(
            r"FOLIO\s+DE\s+PAGO\s*:?(?:\s|\n|\r){0,40}(\d{10})",
            texto_completo,
            flags_busqueda,
        )
        
        if match_folio:
            folio_encontrado = match_folio.group(1)
        else:
            # Plan B: Busca cualquier número de 10 dígitos que empiece con 11
            match_bk = re.search(r'\b(11\d{8})\b', texto_completo)
            if match_bk: folio_encontrado = match_bk.group(1)

        # 2.1 Extracción de Fecha de operación y Folio de Internet
        # Ejemplo esperado:
        #   Fecha de operación:
        #   10/02/2025
        #   Folio de Internet:
        #   36174005
        fecha_operacion = None
        folio_internet = None

        m_fecha_op = re.search(
            r"FECHA\s+DE\s+OPERACI[ÓO]N\s*:?(?:\s|\n|\r){0,20}(\d{2}/\d{2}/\d{4})",
            texto_completo,
            flags_busqueda,
        )
        if m_fecha_op:
            fecha_operacion = m_fecha_op.group(1)

        m_folio_internet = re.search(
            r"FOLIO\s+DE\s+INTERNET\s*:?(?:\s|\n|\r){0,20}(\d{5,})",
            texto_completo,
            flags_busqueda,
        )
        if m_folio_internet:
            folio_internet = m_folio_internet.group(1)

        # 2.2 Fecha SAT (Fecha de Pago)
        fecha_pago = None
        m_fecha_pago = re.search(
            r"FECHA\s+DE\s+PAGO\s*:?(?:\s|\n|\r){0,20}(\d{2}/\d{2}/\d{4})",
            texto_completo,
            flags_busqueda,
        )
        if m_fecha_pago:
            fecha_pago = m_fecha_pago.group(1)

        # 3. Extracción de Conceptos (Lógica de 3 Pasos)
        print("Analizando conceptos y corrigiendo con diccionario...")
        
        # Separamos por líneas y quitamos espacios vacíos
        lineas = [l.strip() for l in texto_completo.split('\n') if l.strip()]
        lista_conceptos = []
        
        i = 0
        while i < len(lineas):
            linea = lineas[i]
            
            # --- DETECCIÓN DE PATRONES ---
            
            # CASO 1: Línea solitaria (Ej: "A.", "G:", "H.-")
            match_solo_letra = re.match(r"^\s*([A-K])\s*[\.:\)\-]*\s*$", linea)

            # CASO 2: Línea combinada (Ej: "F. IMPUESTO...", "G: ACTUALIZACIÓN")
            match_con_texto = re.match(r"^\s*([A-K])\s*[\.:\)\-]\s*(.+)$", linea)

            letra = None
            concepto_sucio = None # Texto antes de corregir
            valor_raw = None
            salto = 0

            if match_solo_letra:
                letra = match_solo_letra.group(1)
                if i + 1 < len(lineas):
                    # Puede venir como:
                    #   G.
                    #   ACTUALIZACIÓN
                    #   0.00
                    # o como:
                    #   G.
                    #   ACTUALIZACIÓN 0.00
                    c1 = lineas[i + 1]
                    concepto_tmp, importe_tmp = _separar_concepto_y_importe(c1)
                    if importe_tmp is not None and _parece_importe(importe_tmp):
                        concepto_sucio = concepto_tmp
                        valor_raw = importe_tmp
                        salto = 1
                    elif i + 2 < len(lineas):
                        concepto_sucio = c1
                        valor_raw = lineas[i + 2]
                        salto = 2

            elif match_con_texto:
                letra = match_con_texto.group(1)
                resto = match_con_texto.group(2)

                # Puede venir como "G. ACTUALIZACIÓN 0.00" (importe en la misma línea)
                concepto_tmp, importe_tmp = _separar_concepto_y_importe(resto)
                if importe_tmp is not None and _parece_importe(importe_tmp):
                    concepto_sucio = concepto_tmp
                    valor_raw = importe_tmp
                    salto = 0
                else:
                    concepto_sucio = resto
                    if i + 1 < len(lineas):
                        valor_raw = lineas[i + 1]
                        salto = 1

            # --- PROCESAMIENTO Y CORRECCIÓN ---
            if letra and valor_raw is not None and concepto_sucio:
                # 1. CORREGIR LA FRASE USANDO EL DICCIONARIO
                # Aquí es donde "PORI" se convierte en "POR"
                concepto_final = corregir_frase_final(concepto_sucio)

                # 2. LIMPIAR EL VALOR NUMÉRICO
                val_final = _parse_importe(valor_raw)
                if val_final is None:
                    val_final = 0

                lista_conceptos.append({
                    "Letra": letra,
                    "Concepto": concepto_final,
                    "Importe": val_final
                })

                # Saltamos las líneas ya leídas (letra + concepto + valor)
                i += salto + 1
                continue

            i += 1

        # 3.2 Fallback específico para letra C (EXCENTOS):
        # Evita casos donde el parser tomó el "9" de "Art. 9" como importe.
        c_regex = re.search(
            r"\bC\s*[\.:\)\-]*\s*(?:\r?\n\s*)*MONTO\s+DE\s+LOS\s+CONCEPTOS\s+QUE\s+NO\s+FORMAN\s+PARTE\s+DEL\s+IMPUESTO\s*ART\.?\s*9\s*(?:\r?\n\s*)*([\-\$0-9,\.]+)",
            texto_completo,
            flags_busqueda,
        )
        if c_regex:
            v_c = _parse_importe(c_regex.group(1))
            if v_c is not None:
                # Si ya existe C pero es sospechosamente pequeño, lo corregimos; si no existe, lo agregamos.
                c_items = [x for x in lista_conceptos if isinstance(x, dict) and str(x.get("Letra", "")).strip().upper() == "C"]
                if c_items:
                    for it in c_items:
                        imp = it.get("Importe")
                        imp_num = _parse_importe(imp)
                        if (imp_num is None) or (abs(float(imp_num)) < 100.0):
                            it["Importe"] = int(v_c) if float(v_c).is_integer() else v_c
                            it["Concepto"] = "MONTO DE LOS CONCEPTOS QUE NO FORMAN PARTE DEL IMPUESTO ART 9"
                else:
                    lista_conceptos.append({
                        "Letra": "C",
                        "Concepto": "MONTO DE LOS CONCEPTOS QUE NO FORMAN PARTE DEL IMPUESTO ART 9",
                        "Importe": int(v_c) if float(v_c).is_integer() else v_c,
                    })

        # 3.1 Fallback específico para G/H (por si el PDF viene con cortes raros de línea)
        letras_encontradas = {str(x.get("Letra", "")).strip().upper() for x in lista_conceptos if isinstance(x, dict)}

        if "G" not in letras_encontradas:
            m_act = re.search(
                r"\bG\s*[\.:\)\-]*\s*(?:\r?\n\s*)*ACTUALIZACI[ÓO]N\s*(?:\r?\n\s*)*([-\$0-9,\.]+)",
                texto_completo,
                flags_busqueda,
            )
            if m_act:
                v = _parse_importe(m_act.group(1))
                lista_conceptos.append({"Letra": "G", "Concepto": "ACTUALIZACION", "Importe": v if v is not None else 0})

        if "H" not in letras_encontradas:
            m_rec = re.search(
                r"\bH\s*[\.:\)\-]*\s*(?:\r?\n\s*)*RECARGOS\s*(?:\r?\n\s*)*([-\$0-9,\.]+)",
                texto_completo,
                flags_busqueda,
            )
            if m_rec:
                v = _parse_importe(m_rec.group(1))
                lista_conceptos.append({"Letra": "H", "Concepto": "RECARGOS", "Importe": v if v is not None else 0})

        m_bancos = re.search(Patron_Bancos, texto_completo, flags_busqueda)
        # 4. Generar JSON
        json_data = {
            "ESTADO": "GTO",
            "archivo": Path(ruta_str).name,
            "folio_pago": folio_encontrado,
            "folio": folio_encontrado,
            "Folio de Pago": folio_encontrado,
            "Fecha SAT": fecha_pago,
            "Folio_SAT": folio_encontrado,
            "Fecha_operacion": fecha_operacion,
            "Fecha banco": fecha_operacion,
            "Folio de Internet": folio_internet,
            "Folio_Internet": folio_internet,
            "Folio banco": folio_internet,
            "detalles": lista_conceptos,
            "Institución": m_bancos.group(1) if m_bancos else "No encontrados",
        }

        print("\nJSON GENERADO:")
        print(json.dumps(json_data, indent=4, ensure_ascii=False))
        return json_data

    except Exception as e:
        print(f"Error: {e}")
        return None
    finally:
        try:
            if doc is not None:
                doc.close()
        except Exception:
            pass


def Procesar_GTO(carpeta: Path):
    """Procesa todos los PDFs en la carpeta de GTO y regresa una lista de resultados."""
    resultados = []
    print(f"Iniciando búsqueda en: {carpeta}\n")

    for archivo_path in Path(carpeta).glob("*.pdf"):
        data = procesar_pdf_final(archivo_path)
        if data is None:
            continue
        resultados.append(data)

    print("\nProceso finalizado.")
    return resultados

if __name__ == "__main__":
    imprimir = Procesar_GTO(carpeta)
    print(json.dumps(imprimir, indent=4, ensure_ascii=False))