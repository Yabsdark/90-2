from doctr.io import DocumentFile
from doctr.models import ocr_predictor
import cv2
import numpy as np
from pdf2image import convert_from_path
import os
import re
import json
import difflib

# --- CONFIGURACIÓN ---
PATH_ARCHIVO = r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\AGUASCALIENTES\90-2_2\90-2_2-1.pdf"

# Diccionario para corregir palabras mal leídas por el OCR (actualmente no se usa en el flujo principal)
DICCIONARIO_SAT = [
    "HACIENDA", "SAT", "DECLARACION", "DEFINITIVA", "IMPUESTO", "NOMINA",
    "CANTIDAD", "TRABAJADORES", "PAGARA", "MONTO", "TOTAL", "PAGOS",
    "EFECTUADOS", "REMUNERACION", "CONCEPTOS", "FORMAN", "PARTE", "ART",
    "BASE", "TASA", "CARGO", "ACTUALIZACION", "RECARGOS", "SUBTOTAL",
    "AJUSTE", "REDONDEO", "PAGAR","FEDERAL"
]


# =======================================================
# 1. PRE-PROCESAMIENTO DE IMAGEN
# =======================================================
def obtener_imagenes_limpias(ruta_pdf):
    print("1. Convirtiendo PDF a imágenes de alta resolución...")

    try:
        # Poppler ya está en el PATH, no hace falta poppler_path
        images = convert_from_path(ruta_pdf, dpi=300)
    except Exception as e:
        print(f"Error crítico con pdf2image: {e}")
        exit()

    imagenes_procesadas = []
    print("2. Limpiando ruido y sombras de las imágenes...")

    for img in images:
        open_cv_image = np.array(img)

        # Convertimos a escala de grises
        gray = cv2.cvtColor(open_cv_image, cv2.COLOR_RGB2GRAY)

        # Binarización (1 canal)
        _, thresh = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)

        # Doctr necesita 3 canales: convertimos de gris a RGB
        imagen_final_rgb = cv2.cvtColor(thresh, cv2.COLOR_GRAY2RGB)

        imagenes_procesadas.append(imagen_final_rgb)

    return imagenes_procesadas


# =======================================================
# 2. LIMPIEZA DE TEXTO (FUNCIÓN OPCIONAL, YA NO USADA EN EL LOOP)
# =======================================================
def limpiar_palabra(palabra):
    """Limpia caracteres pero MANTIENE puntos y porcentajes necesarios para los montos."""
    palabra_upper = palabra.upper()
    # Permitimos A-Z, 0-9, punto (.), coma (,) y porcentaje (%)
    palabra_limpia = re.sub(r'[^A-Z0-9.,%]', '', palabra_upper)

    if not palabra_limpia:
        return ""

    # Corrección con diccionario (solo si son letras puras)
    if palabra_limpia.isalpha():
        coincidencias = difflib.get_close_matches(palabra_limpia, DICCIONARIO_SAT, n=1, cutoff=0.85)
        if coincidencias:
            return coincidencias[0]

    return palabra_limpia


# =======================================================
# 3. LÓGICA DE EXTRACCIÓN (PATRÓN A-K)
# =======================================================
def generar_json_nominas(texto_completo):
    print("4. Analizando estructura y extrayendo montos...")

    # Separamos por líneas y quitamos vacíos
    lineas = [l.strip() for l in texto_completo.split('\n') if l.strip()]
    datos = []

    # Regex: Busca una letra A-K al inicio, un punto opcional, y texto
    # Ej: "A. CANTIDAD..." o "A CANTIDAD..."
    patron_concepto = re.compile(r"^([A-K])[\.\s]\s*(.+)")

    i = 0
    while i < len(lineas):
        linea = lineas[i]
        match = patron_concepto.match(linea)

        if match:
            letra = match.group(1)
            concepto = match.group(2).strip()

            # Buscamos el valor en la SIGUIENTE línea
            if i + 1 < len(lineas):
                valor_raw = lineas[i + 1]

                # Limpieza del valor numérico (quitar comas y %)
                valor_limpio = valor_raw.replace(',', '').replace('%', '')

                # Intentar convertir a número
                try:
                    # Usamos regex para encontrar el primer número válido en esa línea
                    numeros = re.findall(r"[-+]?\d*\.\d+|\d+", valor_limpio)
                    if numeros:
                        val_str = numeros[0]
                        valor_final = float(val_str)
                        if valor_final.is_integer():
                            valor_final = int(valor_final)
                    else:
                        valor_final = 0
                except ValueError:
                    valor_final = 0

                datos.append({
                    "Letra": letra,
                    "Concepto": concepto,
                    "Importe": valor_final
                })
        i += 1

    return json.dumps(datos, indent=4, ensure_ascii=False)


# =======================================================
#                   EJECUCIÓN PRINCIPAL
# =======================================================
def main():
    if not os.path.exists(PATH_ARCHIVO):
        print(f"Error: No existe el archivo {PATH_ARCHIVO}")
        return

    print("--- INICIANDO PROCESO DE EXTRACCIÓN ---")

    # 1. Cargar Modelo
    print("Cargando modelo IA...")
    model = ocr_predictor(pretrained=True)

    # 2. Obtener imágenes limpias (Pre-procesamiento)
    docs_limpios = obtener_imagenes_limpias(PATH_ARCHIVO)

    # 3. Ejecutar OCR
    print("3. Leyendo texto del documento...")
    result = model(docs_limpios)

    for page_idx, page in enumerate(result.pages):
        print(f"\n--- PÁGINA {page_idx + 1} ---")
        for block in page.blocks:
            for line in block.lines:
                # Unimos las palabras para formar la frase
                texto_linea = " ".join([word.value for word in line.words])
                print(texto_linea)
        # 5. Generar JSON
        

    # Opcional: Guardar en archivo
    # with open('resultado_sat.json', 'w', encoding='utf-8') as f:
    #     f.write(json_resultado)


if __name__ == "__main__":
    main()
