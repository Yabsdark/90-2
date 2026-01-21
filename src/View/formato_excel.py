import os
import sys
import re
from datetime import datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side

TASA_IMPUESTO = 0.03  # 3%

# --- Estilos Globales ---
BORDER_THIN = Border(
    left=Side(style='thin'), 
    right=Side(style='thin'), 
    top=Side(style='thin'), 
    bottom=Side(style='thin')
)

FILL_HEADER_GRAY = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
FILL_TOTALS = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid") # Azul claro para totales
FONT_RED_BOLD = Font(color="FF0000", bold=True)
FONT_BOLD = Font(bold=True)

# Mapeo para simular los nombres de la imagen (puedes editar esto)
MAPA_TITULOS = {
    "1": "HQ",
    "2": "AGUASCALIENTES",
    "3": "GUADALAJARA",
    "4": "MONTERREY"
}
MAPA_TASAS = {
    "1": 0.03, # 3.0%
    "2": 0.025, # 2.5%
    "3": 0.03  # 3.0%
}

def _agrupar_por_tabla_90_2(datos):
    """Agrupa registros por el número X de '90-2_X'.

    Si el nombre del archivo no trae '90-2_X', usa el campo ESTADO (si existe)
    para evitar que todo se vaya a un solo grupo 'VARIOS'.
    """
    grupos = {}
    patron = re.compile(r"90-2_(\d+)")

    for registro in datos:
        if not isinstance(registro, dict):
            continue
        archivo = str(registro.get("archivo", ""))
        m = patron.search(archivo)
        if m:
            tabla = m.group(1)
        else:
            estado = str(registro.get("ESTADO", "")).strip()
            tabla = estado if estado else "VARIOS"
        grupos.setdefault(tabla, []).append(registro)

    def _key(k):
        return (0, int(k)) if str(k).isdigit() else (1, str(k))

    return {k: grupos[k] for k in sorted(grupos.keys(), key=_key)}


def _normalizar_valores(registro):
    """(Misma lógica que tu código original para extraer valores)"""
    valores = {}
    if isinstance(registro.get("valores"), dict):
        valores.update(registro["valores"])
    if isinstance(registro.get("Conceptos"), dict):
        valores.update(registro["Conceptos"])
    if isinstance(registro.get("TIPO DE IMPUESTO"), dict):
        valores.update(registro["TIPO DE IMPUESTO"])
    if isinstance(registro.get("CONTRIBUCIÓN"), dict):
        valores.update(registro["CONTRIBUCIÓN"])
    if isinstance(registro.get("TOTALES"), dict):
        valores.update(registro["TOTALES"])

    detalles = registro.get("detalles")
    if isinstance(detalles, list):
        por_letra = {}
        for item in detalles:
            if not isinstance(item, dict): continue
            letra = str(item.get("Letra", "")).strip().upper()
            importe = item.get("Importe")
            concepto = str(item.get("Concepto", "")).strip().upper()
            
            if letra: por_letra[letra] = importe

            if "MONTO TOTAL" in concepto and "REMUNERACION" in concepto:
                valores.setdefault("TOTAL_REMUNERACIONES", importe)
            elif ("ART" in concepto and "9" in concepto) and ("NO" in concepto and "FORMAN" in concepto):
                valores.setdefault("EXCENTOS", importe)
            elif "BASE DEL IMPUESTO" in concepto:
                valores.setdefault("BASE_IMPUESTO_NOMINA", importe)
            elif "IMPUESTO" in concepto and "NOMINA" in concepto:
                valores.setdefault("IMPUESTO", importe)
            elif "ACTUALIZACION" in concepto:
                valores.setdefault("ACTUALIZACIONES", importe)
            elif "RECARGOS" in concepto:
                valores.setdefault("RECARGOS", importe)

        if "B" in por_letra: valores.setdefault("TOTAL_REMUNERACIONES", por_letra.get("B"))
        if "C" in por_letra: valores.setdefault("EXCENTOS", por_letra.get("C"))
        if "D" in por_letra: valores.setdefault("BASE_IMPUESTO_NOMINA", por_letra.get("D"))
        if "F" in por_letra: valores.setdefault("IMPUESTO", por_letra.get("F"))
        if "G" in por_letra: valores.setdefault("ACTUALIZACIONES", por_letra.get("G"))
        if "H" in por_letra: valores.setdefault("RECARGOS", por_letra.get("H"))

    return valores


def _obtener_institucion(registro, valores):
    inst = (registro.get("Institución") or registro.get("Institucion") or 
            registro.get("Tipo_Banco") or registro.get("tipo_banco"))
    if inst: return inst
    banco = registro.get("BANCO")
    if isinstance(banco, dict): return banco.get("Tipo_Banco", "")
    return valores.get("Bancos", "")


def parse_monto(valor):
    if valor is None: return 0.0
    if isinstance(valor, (int, float)): return float(valor)
    txt = str(valor).replace('$', '').replace(',', '').strip()
    if txt == '' or txt == '-': return 0.0
    try: return float(txt)
    except ValueError: return 0.0


def _estilar_celda(celda, bold=False, align="center", border=True, fill=None, color=None, number_format=None):
    """Helper para aplicar estilos rápidamente."""
    if bold: celda.font = FONT_BOLD
    if color: celda.font = Font(color=color, bold=True)
    if align: celda.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    if border: celda.border = BORDER_THIN
    if fill: celda.fill = fill
    if number_format: celda.number_format = number_format


def _aplicar_rango(ws, start_row, end_row, start_col, end_col, *, fill=None, bold=False, border=True, align="center"):
    """Aplica estilos a un rectángulo de celdas (incluyendo merges)."""
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            if fill:
                cell.fill = fill
            if border:
                cell.border = BORDER_THIN
            if align:
                cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            if bold:
                cell.font = FONT_BOLD


def _inferir_lugar_desde_datos(datos):
    """Intenta inferir el texto de 'SUCURSAL/LUGAR' desde los registros."""
    if not isinstance(datos, list):
        return ""
    claves = (
        "SUCURSAL",
        "Sucursal",
        "sucursal",
        "ESTADO",
        "Estado",
        "estado",
    )
    for registro in datos:
        if not isinstance(registro, dict):
            continue
        for k in claves:
            v = registro.get(k)
            if isinstance(v, str) and v.strip():
                return v.strip()
    return ""


def _llenar_tabla(ws, datos, start_row, start_col, id_tabla):
    """
    Genera la tabla con el formato visual exacto de la imagen.
    """
    titulo_rojo = f"90-2/{id_tabla}"
    nombre_lugar = _inferir_lugar_desde_datos(datos) or MAPA_TITULOS.get(str(id_tabla), "SUCURSAL")
    tasa_local = MAPA_TASAS.get(str(id_tabla), TASA_IMPUESTO)

    # Layout (4 filas de encabezado):
    # r0: título + tasa
    # r1: lugar
    # r2: grupos (Comprobante SAT/Bancario)
    # r3: subheaders (Fecha, Folio, etc.)
    r0 = start_row
    r1 = start_row + 1
    r2 = start_row + 2
    r3 = start_row + 3

    # --- FILA r0/r1: Encabezados superiores ---
    c_titulo = ws.cell(row=r0, column=start_col, value=titulo_rojo)
    _estilar_celda(c_titulo, color="FF0000", fill=FILL_HEADER_GRAY)

    c_tasa = ws.cell(row=r0, column=start_col + 1, value=f"{tasa_local*100:.1f}%")
    _estilar_celda(c_tasa, bold=True, fill=FILL_HEADER_GRAY, align="left")

    c_lugar = ws.cell(row=r1, column=start_col, value=nombre_lugar)
    _estilar_celda(c_lugar, bold=True, fill=FILL_HEADER_GRAY)
    
    # --- FILA r2/r3: Encabezados (columnas + grupos SAT/Banco) ---
    # Columnas monetarias: se ven como un solo bloque de encabezado, así que las mergeamos verticalmente.
    cols_monetarias = [
        "TOTAL\nREMUNERACIONES",
        "EXCENTOS",
        "BASE IMPTO\nS/ NOMINA",
        f"IMPUESTO\n{tasa_local*100:.0f}% S/ NOMINA",
        "ACTUALIZ\nACIONES",
        "RECARGOS",
        "PAGO\nANTERIOR",
        "TOTAL",
    ]

    for i, texto in enumerate(cols_monetarias):
        col = start_col + i
        ws.merge_cells(start_row=r2, start_column=col, end_row=r3, end_column=col)
        c = ws.cell(row=r2, column=col, value=texto)
        _estilar_celda(c, bold=True, fill=FILL_HEADER_GRAY, align="center")

    # SAT group (2 columnas)
    col_sat = start_col + 8
    ws.merge_cells(start_row=r2, start_column=col_sat, end_row=r2, end_column=col_sat + 1)
    c_sat_group = ws.cell(row=r2, column=col_sat, value="Comprobante SAT")
    _estilar_celda(c_sat_group, bold=True, fill=FILL_HEADER_GRAY)
    c_sat_fecha = ws.cell(row=r3, column=col_sat, value="Fecha")
    c_sat_folio = ws.cell(row=r3, column=col_sat + 1, value="No. Op\n/ Folio")
    _estilar_celda(c_sat_fecha, bold=True, fill=FILL_HEADER_GRAY)
    _estilar_celda(c_sat_folio, bold=True, fill=FILL_HEADER_GRAY)

    # Banco group (3 columnas)
    col_banco = start_col + 10
    ws.merge_cells(start_row=r2, start_column=col_banco, end_row=r2, end_column=col_banco + 2)
    c_banco_group = ws.cell(row=r2, column=col_banco, value="Comprobante bancario")
    _estilar_celda(c_banco_group, bold=True, fill=FILL_HEADER_GRAY)
    c_banco_fecha = ws.cell(row=r3, column=col_banco, value="Fecha")
    c_banco_folio = ws.cell(row=r3, column=col_banco + 1, value="No. Op\n/ Folio")
    c_banco_inst = ws.cell(row=r3, column=col_banco + 2, value="Institucion")
    _estilar_celda(c_banco_fecha, bold=True, fill=FILL_HEADER_GRAY)
    _estilar_celda(c_banco_folio, bold=True, fill=FILL_HEADER_GRAY)
    _estilar_celda(c_banco_inst, bold=True, fill=FILL_HEADER_GRAY)

    # INDICE: también lo mergeamos verticalmente, texto rojo
    col_indice = start_col + 13
    ws.merge_cells(start_row=r2, start_column=col_indice, end_row=r3, end_column=col_indice)
    c_indice = ws.cell(row=r2, column=col_indice, value="INDICE")
    _estilar_celda(c_indice, color="FF0000", fill=None, border=True)

    # Aplicar bordes/relleno al bloque completo de encabezados
    _aplicar_rango(ws, r0, r1, start_col, start_col + 13, fill=None, bold=False, border=False)
    _aplicar_rango(ws, r2, r3, start_col, start_col + 13, fill=FILL_HEADER_GRAY, bold=True, border=True)
    # Dejar INDICE con fondo blanco (como en tu versión previa)
    for rr in (r2, r3):
        ws.cell(row=rr, column=col_indice).fill = PatternFill(fill_type=None)

    # Alturas de fila (mejora legibilidad)
    ws.row_dimensions[r0].height = 18
    ws.row_dimensions[r1].height = 20
    ws.row_dimensions[r2].height = 22
    ws.row_dimensions[r3].height = 26

    # --- CUERPO: Datos ---
    fila = r3 + 1
    idx_counter = 1
    
    # Formato contabilidad: (positivo; negativo; cero; texto)
    # Importante: el formato anterior ocultaba los ceros (sección 3 = "_-") y por eso
    # ACTUALIZACIONES/RECARGOS se veían en blanco cuando venían como 0.
    formato_moneda = '_-$ * #,##0_-;_-$ * -#,##0_-;_-$ * 0_-;_-@'
    
    for registro in datos:
        valores = _normalizar_valores(registro)
        
        # Extracción y Cálculos
        total_rem = parse_monto(valores.get("TOTAL_REMUNERACIONES") or valores.get("TOTAL DE REMUNERACIONES"))
        exentos = parse_monto(valores.get("EXCENTOS") or valores.get("EXENCION EN BASE AL ARTICULO"))
        
        # Lógica de cálculo (prioriza dato explicito, si no calcula)
        impuesto_explicito = parse_monto(valores.get("IMPUESTO") or registro.get("Importe"))
        base = parse_monto(valores.get("BASE_IMPUESTO_NOMINA"))

        if base:
            if not total_rem: total_rem = base + exentos
        elif total_rem:
            base = total_rem - exentos
        elif impuesto_explicito:
             # Inferencia inversa si solo hay impuesto
             base = impuesto_explicito / tasa_local
             total_rem = base + exentos
        else:
            base = 0.0

        impuesto_cal = base * tasa_local
        # Usar el mayor entre el calculado y el explicito (por redondeos) o el explicito si existe
        impuesto_final = impuesto_explicito if impuesto_explicito > 0 else impuesto_cal

        act = parse_monto(valores.get("ACTUALIZACIONES") or valores.get("Actualizaciones"))
        rec = parse_monto(valores.get("RECARGOS") or valores.get("Recargos"))
        pago_ant = 0.0
        total_fila = impuesto_final + act + rec - pago_ant

        # Datos SAT/Banco (muchos estados varían los nombres)
        f_sat = (
            registro.get("Fecha SAT")
            or registro.get("Fecha_SAT")
            or registro.get("FechaPago")
            or registro.get("Fecha de Pago")
            or ""
        )
        fol_sat = (
            registro.get("folio_pago")
            or registro.get("Folio_SAT")
            or registro.get("folio")
            or registro.get("No_Operacion")
            or registro.get("Folio de Internet SAT")
            or ""
        )
        f_banco = (
            registro.get("Fecha banco")
            or registro.get("Fecha_Banco")
            or registro.get("Fecha_operacion")
            or registro.get("Fecha_Operacion")
            or ""
        )
        fol_banco = (
            registro.get("Folio banco")
            or registro.get("Folio_Banco")
            or registro.get("Folio de Internet")
            or registro.get("Folio_Internet")
            or ""
        )
        inst = _obtener_institucion(registro, valores)
        
        # Indice formato: 90-2/X-Y (Rojo)
        txt_indice = f"90-2/{id_tabla}-{idx_counter}"

        # Escribir Fila
        datos_fila = [
            total_rem, exentos, base, impuesto_final, act, rec, pago_ant, total_fila,
            f_sat, fol_sat, f_banco, fol_banco, inst, txt_indice
        ]

        for i, valor in enumerate(datos_fila):
            cell = ws.cell(row=fila, column=start_col + i, value=valor)
            cell.border = BORDER_THIN
            
            # Estilos específicos por columna
            if i < 8: # Columnas numéricas
                cell.number_format = formato_moneda
            elif i == 13: # Indice
                cell.font = FONT_RED_BOLD
                cell.alignment = Alignment(horizontal="center")
            else:
                cell.alignment = Alignment(horizontal="center")

        fila += 1
        idx_counter += 1

    # --- TOTALES ---
    fila_totales = fila
    ws.cell(row=fila_totales, column=start_col, value="TOTALES").font = FONT_BOLD # Opcional si quieres texto
    
    for col_idx in range(8): # Solo columnas numéricas
        letra = get_column_letter(start_col + col_idx)
        # Formula SUM
        formula = f"=SUM({letra}{(r3 + 1)}:{letra}{fila-1})"
        c_total = ws.cell(row=fila_totales, column=start_col + col_idx, value=formula)
        c_total.font = FONT_BOLD
        c_total.number_format = formato_moneda
        c_total.fill = FILL_TOTALS
        c_total.border = BORDER_THIN

    # Rellenar bordes para el resto de la fila de totales (vacíos)
    for col_idx in range(8, 14):
        c = ws.cell(row=fila_totales, column=start_col + col_idx)
        c.border = BORDER_THIN
        c.fill = FILL_TOTALS # Opcional: si quieres que la barra azul siga hasta el final

    return fila_totales


def crear_plantilla_90_2_visual(datos, nombre_archivo='plantilla_90_2.xlsx', tasa_por_tabla=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "90-2"
    
    # Quitar cuadrícula para que se vea más limpio (como en reporte final)
    ws.sheet_view.showGridLines = False
    # Congelar encabezados (mantener visible al hacer scroll)
    ws.freeze_panes = ws.cell(row=6, column=1)

    grupos = _agrupar_por_tabla_90_2(datos)
    
    start_row = 2
    start_col = 2 # Dejar margen izquierdo
    ancho_tabla = 14
    espacio_entre_tablas = 2

    for id_tabla, registros in grupos.items():
        # Permite sobrescribir la tasa por tabla/estado desde UI.
        if isinstance(tasa_por_tabla, dict) and str(id_tabla) in tasa_por_tabla:
            MAPA_TASAS[str(id_tabla)] = float(tasa_por_tabla[str(id_tabla)])
        _llenar_tabla(ws, registros, start_row, start_col, id_tabla)
        
        # Ajustar anchos de columna (aproximación)
        for i in range(ancho_tabla):
            col_letter = get_column_letter(start_col + i)
            # Anchos personalizados según el contenido típico
            if i == 0: width = 18 # Total Rem
            elif i == 13: width = 12 # Indice
            elif i >= 8 and i <= 12: width = 15 # Datos texto
            else: width = 14 # Importes
            ws.column_dimensions[col_letter].width = width

        # Separador visual (columna azul delgada entre tablas, opcional, en la imagen es espacio blanco/azul)
        # Aquí solo saltamos columnas
        start_col += ancho_tabla + espacio_entre_tablas

    try:
        wb.save(nombre_archivo)
        print(f"Archivo creado exitosamente: {nombre_archivo}")
        return nombre_archivo
    except PermissionError:
        base, ext = os.path.splitext(str(nombre_archivo))
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        nuevo_nombre = f"{base}_{ts}{ext or '.xlsx'}"
        wb.save(nuevo_nombre)
        print(f"Archivo original ocupado. Guardado como: {nuevo_nombre}")
        return nuevo_nombre

if __name__ == "__main__":
    # Conectar con el controlador para obtener el JSON consolidado
    ruta_actual = os.path.dirname(os.path.abspath(__file__))
    ruta_src = os.path.dirname(ruta_actual)
    sys.path.append(ruta_src)

    from control.controlador import obtener_resultados_estados

    datos = obtener_resultados_estados(imprimir_json=False)
    crear_plantilla_90_2_visual(datos, "plantilla_90_2.xlsx")