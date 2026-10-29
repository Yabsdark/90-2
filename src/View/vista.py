import os
import sys
import re
import json
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font

TASA_IMPUESTO = 0.03  # 3%


def _agrupar_por_tabla_90_2(datos):
    """Agrupa registros por el número X de '90-2_X' dentro de registro['archivo'].

    Si no existe '90-2_X' en el nombre del archivo, usa el campo ESTADO si existe.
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
            tabla = estado if estado else "SIN_TABLA"
        grupos.setdefault(tabla, []).append(registro)

    # Orden: numéricos primero
    def _key(k):
        return (0, int(k)) if str(k).isdigit() else (1, str(k))

    return {k: grupos[k] for k in sorted(grupos.keys(), key=_key)}


def _normalizar_valores(registro):
    """Devuelve un dict de valores monetarios sin importar cómo venga el JSON."""
    valores = {}
    if isinstance(registro.get("valores"), dict):
        valores.update(registro["valores"])

    # Algunos estados usan 'Conceptos'
    if isinstance(registro.get("Conceptos"), dict):
        valores.update(registro["Conceptos"])

    # Algunos estados usan sub-diccionarios (no siempre aplican a la plantilla)
    if isinstance(registro.get("TIPO DE IMPUESTO"), dict):
        valores.update(registro["TIPO DE IMPUESTO"])
    if isinstance(registro.get("CONTRIBUCIÓN"), dict):
        valores.update(registro["CONTRIBUCIÓN"])
    if isinstance(registro.get("TOTALES"), dict):
        valores.update(registro["TOTALES"])

    # GTO: viene como lista en 'detalles' (Letra A-K)
    detalles = registro.get("detalles")
    if isinstance(detalles, list):
        por_letra = {}
        for item in detalles:
            if not isinstance(item, dict):
                continue
            letra = str(item.get("Letra", "")).strip().upper()
            importe = item.get("Importe")
            if letra:
                por_letra[letra] = importe

            # Fallback por texto (algunos PDFs cambian letras o faltan)
            concepto = str(item.get("Concepto", "")).strip().upper()
            if not concepto:
                continue

            if "MONTO TOTAL" in concepto and "REMUNERACION" in concepto:
                valores.setdefault("TOTAL_REMUNERACIONES", importe)
            elif ("ART" in concepto and "9" in concepto) and ("NO" in concepto and "FORMAN" in concepto and "PARTE" in concepto):
                # GTO: "MONTO DE LOS CONCEPTOS QUE NO FORMAN PARTE DEL IMPUESTO Art. 9" => Exentos
                valores.setdefault("EXCENTOS", importe)
                valores.setdefault("EXENTAS", importe)
            elif "BASE DEL IMPUESTO" in concepto:
                valores.setdefault("BASE_IMPUESTO_NOMINA", importe)
            elif "IMPUESTO" in concepto and "NOMINA" in concepto and "A CARGO" in concepto:
                valores.setdefault("IMPUESTO", importe)
            elif "ACTUALIZACION" == concepto or concepto.startswith("ACTUALIZACION"):
                valores.setdefault("Actualizaciones", importe)
                valores.setdefault("ACTUALIZACIONES", importe)
            elif "RECARGOS" == concepto or concepto.startswith("RECARGOS"):
                valores.setdefault("Recargos", importe)
                valores.setdefault("RECARGOS", importe)

        # Mapear letras a llaves que ya entiende la tabla
        # B: monto total remuneraciones
        if "B" in por_letra:
            valores.setdefault("TOTAL_REMUNERACIONES", por_letra.get("B"))

        # C: conceptos que NO forman parte del impuesto Art. 9 (Exentos)
        if "C" in por_letra:
            valores.setdefault("EXCENTOS", por_letra.get("C"))
            valores.setdefault("EXENTAS", por_letra.get("C"))

        # D: base del impuesto
        if "D" in por_letra:
            valores.setdefault("BASE_IMPUESTO_NOMINA", por_letra.get("D"))

        # F: impuesto sobre nómina a cargo
        if "F" in por_letra:
            valores.setdefault("IMPUESTO", por_letra.get("F"))

        # G/H: actualización y recargos
        if "G" in por_letra:
            valores.setdefault("Actualizaciones", por_letra.get("G"))
            valores.setdefault("ACTUALIZACIONES", por_letra.get("G"))
        if "H" in por_letra:
            valores.setdefault("Recargos", por_letra.get("H"))
            valores.setdefault("RECARGOS", por_letra.get("H"))

    return valores


def _obtener_institucion(registro, valores):
    # Algunos estados (p.ej. GTO) la ponen en la raíz del JSON
    inst_directa = (
        registro.get("Institución")
        or registro.get("Institucion")
        or registro.get("Tipo_Banco")
        or registro.get("tipo_banco")
    )
    if isinstance(inst_directa, str) and inst_directa.strip():
        return inst_directa.strip()

    banco = registro.get("BANCO")
    if isinstance(banco, dict):
        inst = banco.get("Tipo_Banco")
        if inst:
            return inst
    # fallback: algunos estados guardan como 'Bancos' o 'Bancos' dentro de valores
    return valores.get("Bancos") or valores.get("BANCOS") or ""

def parse_monto(valor):
    """
    Convierte textos tipo '$4,387,825' o '160,527.00' a float.
    Si viene vacío o None, regresa 0.0
    """
    if valor is None:
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)

    txt = str(valor).replace('$', '').replace(',', '').strip()
    if txt == '':
        return 0.0
    try:
        return float(txt)
    except ValueError:
        return 0.0


def _llenar_tabla(
    ws,
    datos,
    start_row: int,
    start_col: int,
    titulo_tabla='90-2/1',
    tasa=TASA_IMPUESTO,
) -> int:
    """
    datos: lista de diccionarios (tu JSON)
    start_row: fila inicial donde empieza la tabla
    titulo_tabla: título visible de la tabla (ej. '90-2/4')
    tasa: tasa de impuesto (0.03 = 3%)
    """

    # --- Encabezados superiores (por tabla) ---
    ws.cell(row=start_row, column=start_col, value=titulo_tabla).font = Font(bold=True, color="FF0000")
    ws.cell(row=start_row + 1, column=start_col, value="HQ")
    ws.cell(row=start_row + 1, column=start_col + 2, value=f"{tasa*100:.1f}%")

    # --- Encabezados de columnas ---
    header_row = start_row + 3
    headers = [
        "TOTAL REMUNERACIONES",
        "EXCENTOS",
        "BASE IMPTO S/ NOMINA",
        "IMPUESTO 3% S/ NOMINA",
        "ACTUALIZACIONES",
        "RECARGOS",
        "PAGO ANTERIOR",
        "TOTAL",
        "Fecha SAT",
        "No. Op / Folio SAT",
        "Fecha banco",
        "No. Op / Folio banco",
        "Institución",
        "INDICE",
    ]

    for col, texto in enumerate(headers, start=1):
        c = ws.cell(row=header_row, column=start_col + col - 1, value=texto)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # --- Cuerpo de la tabla ---
    fila = header_row + 1

    for registro in datos:
        valores = _normalizar_valores(registro)

        # 1) Total de remuneraciones y exentos
        total_rem = parse_monto(
            valores.get("TOTAL DE REMUNERACIONES") or
            valores.get("TOTAL_REMUNERACIONES") or
            valores.get("TOTAL_RENUMERACIONES")
        )
        exentos = parse_monto(
            valores.get("EXENCION EN BASE AL ARTICULO") or
            valores.get("EXCENTOS") or
            valores.get("EXENTAS")
        )

        # 2) Impuesto de nóminas (si viene directo en el JSON)
        # Algunos estados lo guardan como "Importe" (p.ej. bloque bancario: "Importe: 9,632.99").
        # IMPORTANTe: Si el impuesto proviene de ese bloque bancario y no hay base/total en el PDF,
        # no inferimos BASE=impuesto/tasa (para no inventar TOTAL REMUNERACIONES).
        impuesto_desde_importe = parse_monto(
            registro.get("Importe")
            or registro.get("importe")
            or valores.get("Importe")
            or valores.get("importe")
        )

        impuesto_explicito = parse_monto(
            registro.get("impuesto_nominas")
            or registro.get("IMPUESTO")
            or valores.get("IMPUESTO")
        )

        impuesto_nominas = impuesto_explicito or impuesto_desde_importe

        # 3) Cálculo de base gravable:
        #    - Si tenemos total y exentos: BASE = TOTAL - EXENTOS
        #    - Si no tenemos total pero sí impuesto, inferimos BASE = impuesto / tasa
        base_en_json = parse_monto(
            valores.get("BASE IMPTO S/ NOMINA") or
            valores.get("BASE_IMPUESTO_NOMINA")
        )

        if base_en_json:
            base = base_en_json
            if not total_rem:
                total_rem = base + exentos
        elif total_rem and (total_rem != 0.0):
            base = total_rem - exentos
        elif impuesto_nominas:
            # Si el impuesto viene del bloque bancario (Importe) y no existe base/total en el PDF,
            # dejamos BASE y TOTAL REMUNERACIONES en 0 (no inferimos).
            impuesto_viene_de_importe = (
                impuesto_desde_importe != 0.0
                and impuesto_nominas == impuesto_desde_importe
                and base_en_json == 0.0
                and total_rem == 0.0
            )
            if not impuesto_viene_de_importe:
                base = impuesto_nominas / tasa
                total_rem = base + exentos  # aproximación
            else:
                base = 0.0
        else:
            base = 0.0

        # 4) Impuesto 3%:
        if impuesto_nominas:
            impuesto_3 = impuesto_nominas
        else:
            impuesto_3 = base * tasa

        # 5) Actualizaciones y recargos (distintos nombres en el JSON)
        actualizaciones = parse_monto(
            valores.get("ACTUALIZACION ART 18") or
            valores.get("Actualizaciones") or
            valores.get("ACTUALIZACIONES")
        )
        recargos = parse_monto(
            valores.get("RECARGOS POR EXTEMPORANEIDAD") or
            valores.get("Recargos") or
            valores.get("RECARGOS")
        )

        # 6) Pago anterior (no viene en el JSON, se deja en 0 para que el usuario lo edite)
        pago_anterior = 0.0

        # 7) Total de la fila (similar a columna TOTAL del ejemplo)
        total = impuesto_3 + actualizaciones + recargos - pago_anterior

        # 8) Datos de banco / índice
        institucion = _obtener_institucion(registro, valores)
        indice = (
            registro.get("archivo", "")
            .replace(".pdf", "")
            .replace("_", "/")
        )

        # SAT (No. Op / Folio SAT)
        # OJO: "Folio de Internet" se usa como FOLIO BANCO en esta plantilla.
        folio_sat = (
            registro.get("folio_pago") or
            registro.get("Folio_SAT") or
            registro.get("folio") or
            registro.get("No_Operacion") or
            registro.get("Folio de Internet SAT") or
            registro.get("Folio_SAT")
        )

        fecha_sat = (
            registro.get("Fecha SAT")
            or registro.get("Fecha_SAT")
            or registro.get("FechaPago")
            or registro.get("Fecha de Pago")
        )

        # Banco (fecha/folio). Para varios estados esto viene como "Fecha de operación" y "Folio de Internet".
        fecha_banco = (
            registro.get("Fecha banco")
            or registro.get("Fecha_Banco")
            or registro.get("Fecha_operacion")
            or registro.get("Fecha_Operacion")
        )
        folio_banco = (
            registro.get("Folio banco")
            or registro.get("Folio_Banco")
            or registro.get("Folio de Internet")
            or registro.get("Folio_Internet")
        )

        # --- Escribimos la fila ---
        ws.cell(row=fila, column=start_col + 0, value=total_rem)
        ws.cell(row=fila, column=start_col + 1, value=exentos)
        ws.cell(row=fila, column=start_col + 2, value=base)
        ws.cell(row=fila, column=start_col + 3, value=impuesto_3)
        ws.cell(row=fila, column=start_col + 4, value=actualizaciones)
        ws.cell(row=fila, column=start_col + 5, value=recargos)
        ws.cell(row=fila, column=start_col + 6, value=pago_anterior)
        ws.cell(row=fila, column=start_col + 7, value=total)

        ws.cell(row=fila, column=start_col + 8, value=fecha_sat)     # Fecha SAT
        ws.cell(row=fila, column=start_col + 9, value=folio_sat)     # No. Op / Folio SAT
        ws.cell(row=fila, column=start_col + 10, value=fecha_banco)  # Fecha banco
        ws.cell(row=fila, column=start_col + 11, value=folio_banco)  # No. Op / Folio banco
        ws.cell(row=fila, column=start_col + 12, value=institucion)  # Institución
        ws.cell(row=fila, column=start_col + 13, value=indice)       # Índice

        fila += 1

    # --- Fila de totales (SUMA) ---
    fila_totales = fila + 1
    for col in range(1, 9):  # solo las columnas numéricas
        letra = get_column_letter(start_col + col - 1)
        formula = f"=SUM({letra}{header_row+1}:{letra}{fila-1})"
        ws.cell(row=fila_totales, column=start_col + col - 1, value=formula)

    # Regresamos la última fila usada por esta tabla
    return fila_totales


def crear_plantilla_90_2_en_una_hoja(datos, nombre_archivo_salida='plantilla_90_2.xlsx', titulo_hoja='90-2', tasa=TASA_IMPUESTO):
    """Crea un solo Excel con UNA hoja y coloca varias tablas (90-2_X) una al lado de otra.

    Entre cada tabla deja 2 columnas en blanco.
    """
    grupos = _agrupar_por_tabla_90_2(datos)

    wb = Workbook()
    ws = wb.active
    # Sanitizar título de hoja por reglas de Excel
    titulo_hoja_excel = re.sub(r"[:\\/\?\*\[\]]", "_", str(titulo_hoja))[:31] or "90-2"
    ws.title = titulo_hoja_excel

    start_row = 1
    start_col = 1
    separacion_cols = 2
    ancho_tabla = 14  # número de columnas de la tabla

    for tabla, registros in grupos.items():
        titulo_tabla = f"90-2/{tabla}" if str(tabla).isdigit() else str(tabla)
        _llenar_tabla(ws, registros, start_row=start_row, start_col=start_col, titulo_tabla=titulo_tabla, tasa=tasa)
        start_col += ancho_tabla + separacion_cols

    try:
        wb.save(nombre_archivo_salida)
        print(f"Archivo generado: {nombre_archivo_salida}")
        return nombre_archivo_salida
    except PermissionError:
        # Normalmente pasa si el .xlsx está abierto en Excel
        base, ext = os.path.splitext(nombre_archivo_salida)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        alterno = f"{base}_{ts}{ext or '.xlsx'}"
        wb.save(alterno)
        print(f"Archivo original ocupado. Guardado como: {alterno}")
        return alterno
        print(
            f"No se pudo sobrescribir '{nombre_archivo_salida}' (probablemente está abierto). "
            f"Se guardó como: {alterno}"
        )


if __name__ == "__main__":
    ruta_actual = os.path.dirname(os.path.abspath(__file__))
    ruta_src = os.path.dirname(ruta_actual)
    if ruta_src not in sys.path:
        sys.path.append(ruta_src)

    def _run_cli():
        from control.controlador import obtener_resultados_estados

        datos = obtener_resultados_estados(imprimir_json=False)
        ruta_root = os.path.dirname(ruta_src)
        salida = os.path.join(ruta_root, "plantilla_90_2.xlsx")
        try:
            from View.formato_excel import crear_plantilla_90_2_visual

            crear_plantilla_90_2_visual(datos, salida)
        except Exception:
            crear_plantilla_90_2_en_una_hoja(datos, salida)

    if "--cli" in sys.argv:
        _run_cli()
        raise SystemExit(0)

    from View.formulario import run_formulario

    run_formulario()
