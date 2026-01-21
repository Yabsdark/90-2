from doctr.io import DocumentFile
from doctr.models import ocr_predictor
import difflib
import re
import os

# 1. Configuración y Carga del Modelo
print("Cargando modelo Doctr... (esto puede tardar la primera vez)")
model = ocr_predictor(pretrained=True)

# Ruta del archivo
path_archivo = r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\GTO\90-2_1\90-2_1-1.pdf"

# --- DICCIONARIO DE CORRECCIONES ---
DICCIONARIO_SAT = [
    # Encabezados
    "HACIENDA", "SAT", "SERVICIO", "ADMINISTRACION", "TRIBUTARIA",
    "SECRETARIA", "CREDITO", "PUBLICO", "ACUSE", "RECIBO",
    "DECLARACION", "PROVISIONAL", "DEFINITIVA", "IMPUESTOS", "FEDERALES",
    "INFORMACION", "REGISTRADA", "PAGOS", "CONTRIBUCIONES",
    "RFC", "DENOMINACION", "RAZON", "SOCIAL", "TIPO", "PERIODICIDAD",
    "EJERCICIO", "PERIODO", "MEDIO", "PRESENTACION", "NUMERO", "OPERACION",
    "FECHA", "HORA", "VENCIMIENTO", "OBLIGACION", "HOJA", "NORMAL", "MENSUAL",
    "INTERNET", "LINEA", "CAPTURA", "VERSION", "COMPLEMENTARIA",
    "FECHA Y HORA DE PRESENTACION",
    # Datos Contribuyente
    "UNIVERSIDAD", "AUTONOMA", "SAN", "LUIS", "POTOSI", "UAS230110SU8",
    "SOCIEDAD", "SIN", "DE", "POR", "LA", "EN",
    
    # Conceptos y Financieros
    "CONCEPTO", "PAGO", "ISR", "IVA", "IEPS", "RETENCIONES",
    "SERVICIOS", "PROFESIONALES", "REGIMEN", "SIMPLIFICADO", "CONFIANZA",
    "TERCEROS", "ARRENDAMIENTO", "INMUEBLES", "EXTRANJERO",
    "BEBIDAS", "ALCOHOLICAS", "ALIMENTOS", "BASICOS", "ALTA", "DENSIDAD", "CALORICA",
    "SALARIOS", "ASIMILADOS",
    "IMPUESTO", "CARGO", "PARTE", "ACTUALIZADA", "RECARGOS",
    "CANTIDAD", "PAGAR", "FAVOR", "TOTAL", "IMPORTE",
    "COMPENSACIONES", "SALDO", "APLICAR", "REMANENTE", "HISTORICO",
    "ORIGEN", "MONTO", "EFECTIVO", "SUBSIDIO","CUENTA",
    
    # Bancos y Pies de página
    "BANCO", "SANTANDER", "MEXICO", "BBVA", "BANORTE", "SCOTIABANK",
    "SELLO", "DIGITAL", "CADENA", "ORIGINAL"
        "TRABAJADORES","REMUNERACION","EFECTUADOS","BASE","SOBRE","NOMINA","TASA","LOS","QUE","A",
"NO","EL"
]

def limpiar_y_corregir(palabra):
    """
    1. Convierte a mayúsculas.
    2. Elimina TODO lo que no sea A-Z o 0-9.
    3. Busca corrección en el diccionario.
    """
    # 1. Convertir a mayúsculas
    palabra_upper = palabra.upper()
    
    # 2. LIMPIEZA ESTRICTA con Regex
    # [^A-Z0-9] significa: "Cualquier cosa que NO sea letra mayúscula NI número"
    # Lo reemplazamos por "" (nada).
    palabra_limpia = re.sub(r'[^A-Z0-9]', '', palabra_upper)
    
    # Si al limpiar la palabra queda vacía (ej. era solo un "."), la ignoramos
    if not palabra_limpia:
        return ""

    # 3. Corrección con Diccionario
    if palabra_limpia in DICCIONARIO_SAT:
        return palabra_limpia

    coincidencias = difflib.get_close_matches(palabra_limpia, DICCIONARIO_SAT, n=1, cutoff=0.75)
    
    if coincidencias:
        return coincidencias[0]
    
    return palabra_limpia

def procesar_pdf_doctr(ruta):
    if not os.path.exists(ruta):
        print(f"Error: No se encuentra el archivo en: {ruta}")
        return

    print(f"Analizando documento con Doctr: {ruta}")
    
    try:
        doc = DocumentFile.from_pdf(ruta)
        result = model(doc)
        
        texto_completo = ""
        
        print("\nResultados Limpios y Corregidos:\n" + "="*30)

        for page_idx, page in enumerate(result.pages):
            print(f"\n--- PÁGINA {page_idx + 1} ---")
            
            for block in page.blocks:
                for line in block.lines:
                    palabras_linea = []
                    for word in line.words:
                        texto_original = word.value
                        
                        # APLICAMOS LA NUEVA FUNCIÓN
                        texto_procesado = limpiar_y_corregir(texto_original)
                        
                        # Solo agregamos la palabra si no está vacía
                        if texto_procesado:
                            palabras_linea.append(texto_procesado)
                    
                    if palabras_linea:
                        linea_texto = " ".join(palabras_linea)
                        print(linea_texto)
                        texto_completo += linea_texto + "\n"

        # --- EXTRACCIÓN DE MONTOS ---
        # NOTA: Al eliminar puntos y comas, "1,500.50" se convierte en "150050".
        # Ajustamos la lógica para encontrar números puros.
        print("\n" + "="*30)
        print("Buscando conceptos de pago (Monto sin formato decimal)...")
        
        lineas = texto_completo.split('\n')
        concepto_actual = ""
        
        for linea in lineas:
            linea = linea.strip()
            
            # Buscar conceptos
            if "CONCEPTO" in linea and "PAGO" in linea:
                concepto_actual = linea
            
            # Buscar montos (Ahora buscamos solo secuencias de dígitos)
            if ("CANTIDAD" in linea and "PAGAR" in linea) or ("CANTIDAD" in linea and "CARGO" in linea):
                # Regex simple para números enteros largos
                numeros = re.findall(r'\d+', linea)
                if numeros and concepto_actual:
                    monto = numeros[-1]
                    print(f"\nConcepto: {concepto_actual}")
                    print(f"Monto detectado (RAW): {monto}")
                    concepto_actual = ""

    except Exception as e:
        print(f"Error durante el proceso: {e}")


if __name__ == "__main__":
    procesar_pdf_doctr(path_archivo)