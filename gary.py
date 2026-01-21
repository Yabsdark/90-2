from doctr.io import DocumentFile
from doctr.models import ocr_predictor
import difflib
import re
import os

# --- CONFIGURACIÓN ---
# Ruta de la carpeta donde están todos tus PDFs
CARPETA_PDFS = r"C:\Users\Conalep2\Documents\Python programas\Aud\ISSTE\ISSSTE"

# La frase exacta que estamos buscando
FRASE_OBJETIVO = "111001"

# Nombre del archivo de texto donde se guardarán los resultados
NOMBRE_ARCHIVO_SALIDA = "resultados_busqueda.txt"

# --- DICCIONARIO DE CORRECCIONES ---
DICCIONARIO_SAT = [
    "HACIENDA", "SAT", "SERVICIO", "ADMINISTRACION", "TRIBUTARIA",
    "SECRETARIA", "CREDITO", "PUBLICO", "ACUSE", "RECIBO",
    "DECLARACION", "PROVISIONAL", "DEFINITIVA", "IMPUESTOS", "FEDERALES",
    "INFORMACION", "REGISTRADA", "PAGOS", "CONTRIBUCIONES",
    "RFC", "DENOMINACION", "RAZON", "SOCIAL", "TIPO", "PERIODICIDAD",
    "EJERCICIO", "PERIODO", "MEDIO", "PRESENTACION", "NUMERO", "OPERACION",
    "FECHA", "HORA", "VENCIMIENTO", "OBLIGACION", "HOJA", "NORMAL", "MENSUAL",
    "INTERNET", "LINEA", "CAPTURA", "VERSION", "COMPLEMENTARIA",
    "FECHA Y HORA DE PRESENTACION",
    "UNIVERSIDAD", "AUTONOMA", "SAN", "LUIS", "POTOSI", "UAS230110SU8",
    "SOCIEDAD", "SIN", "DE", "POR", "LA", "EN",
    "CONCEPTO", "PAGO", "ISR", "IVA", "IEPS", "RETENCIONES",
    "SERVICIOS", "PROFESIONALES", "REGIMEN", "SIMPLIFICADO", "CONFIANZA",
    "TERCEROS", "ARRENDAMIENTO", "INMUEBLES", "EXTRANJERO",
    "BEBIDAS", "ALCOHOLICAS", "ALIMENTOS", "BASICOS", "ALTA", "DENSIDAD", "CALORICA",
    "SALARIOS", "ASIMILADOS", "IMPUESTO", "CARGO", "PARTE", "ACTUALIZADA", "RECARGOS",
    "CANTIDAD", "PAGAR", "FAVOR", "TOTAL", "IMPORTE",
    "COMPENSACIONES", "SALDO", "APLICAR", "REMANENTE", "HISTORICO",
    "ORIGEN", "MONTO", "EFECTIVO", "SUBSIDIO","CUENTA",
    "BANCO", "SANTANDER", "MEXICO", "BBVA", "BANORTE", "SCOTIABANK",
    "SELLO", "DIGITAL", "CADENA", "ORIGINAL", "DIRECCION", "RECAUDACION"
]

# 1. Carga del Modelo (Global para no cargarlo en cada archivo)
print("Cargando modelo Doctr... (esto puede tardar un poco)")
model = ocr_predictor(pretrained=True)

def limpiar_y_corregir(palabra):
    """
    Limpia la palabra pero PERMITE espacios y números para no fusionar el texto.
    """
    palabra_upper = palabra.upper()
    
    # MODIFICACIÓN: Agregué \s al regex para NO borrar los espacios.
    # Si borramos espacios, "DIRECCION DE" se convierte en "DIRECCIONDE" y la búsqueda falla.
    palabra_limpia = re.sub(r'[^A-Z0-9\s]', '', palabra_upper)
    
    if not palabra_limpia.strip(): # Si es solo espacios o vacío
        return ""

    # Corrección con Diccionario (solo si es una palabra única sin espacios internos)
    if " " not in palabra_limpia:
        if palabra_limpia in DICCIONARIO_SAT:
            return palabra_limpia

        coincidencias = difflib.get_close_matches(palabra_limpia, DICCIONARIO_SAT, n=1, cutoff=0.75)
        if coincidencias:
            return coincidencias[0]
    
    return palabra_limpia

def analizar_pagina(pagina_obj):
    """
    Convierte un objeto de página de Doctr a un string de texto completo.
    """
    texto_pagina = ""
    for block in pagina_obj.blocks:
        for line in block.lines:
            palabras_linea = []
            for word in line.words:
                txt_procesado = limpiar_y_corregir(word.value)
                if txt_procesado:
                    palabras_linea.append(txt_procesado)
            
            if palabras_linea:
                texto_pagina += " ".join(palabras_linea) + "\n"
    return texto_pagina

def procesar_carpeta(carpeta):
    if not os.path.exists(carpeta):
        print(f"Error: La carpeta no existe: {carpeta}")
        return

    archivos = [f for f in os.listdir(carpeta) if f.lower().endswith('.pdf')]
    total_archivos = len(archivos)
    
    # Ruta del archivo de salida (Bloc de notas)
    ruta_salida = os.path.join(carpeta, NOMBRE_ARCHIVO_SALIDA)

    print(f"Se encontraron {total_archivos} archivos PDF en la carpeta.")
    print(f"Los resultados se guardarán en: {ruta_salida}")
    print("="*50)

    # Abrimos el archivo de texto en modo escritura ('w')
    # Se usa encoding='utf-8' para soportar acentos y caracteres especiales
    with open(ruta_salida, 'w', encoding='utf-8') as f_salida:
        f_salida.write(f"RESULTADOS DE BÚSQUEDA OCR\n")
        f_salida.write(f"Frase buscada: '{FRASE_OBJETIVO}'\n")
        f_salida.write("="*50 + "\n\n")

        for indice, archivo in enumerate(archivos):
            ruta_completa = os.path.join(carpeta, archivo)
            print(f"[{indice + 1}/{total_archivos}] Analizando: {archivo} ...")

            try:
                # Procesar PDF
                doc = DocumentFile.from_pdf(ruta_completa)
                result = model(doc)

                # Iterar por páginas
                for page_idx, page in enumerate(result.pages):
                    
                    # Extraer todo el texto de la página
                    contenido_texto = analizar_pagina(page)
                    
                    # --- LÓGICA DE BÚSQUEDA ---
                    # Quitamos espacios extra para la comparación para asegurar match
                    texto_para_buscar = " ".join(contenido_texto.split())
                    
                    # Verificamos si la frase objetivo está en el texto
                    if FRASE_OBJETIVO in texto_para_buscar:
                        # Construimos el mensaje de hallazgo
                        mensaje_consola = "\n" + "!"*20 + " HALLAZGO ENCONTRADO " + "!"*20
                        info_archivo = f"ARCHIVO: {archivo}"
                        info_pagina = f"PÁGINA:  {page_idx + 1}"
                        separador = "-" * 50
                        
                        # Imprimimos en consola
                        print(mensaje_consola)
                        print(info_archivo)
                        print(info_pagina)
                        print(separador)
                        print("CONTENIDO DE LA PÁGINA:")
                        print(contenido_texto)
                        print(separador + "\n")
                        
                        # ESCRIBIMOS EN EL BLOC DE NOTAS
                        f_salida.write(f"HALLAZGO ENCONTRADO\n")
                        f_salida.write(f"{info_archivo}\n")
                        f_salida.write(f"{info_pagina}\n")
                        f_salida.write(f"{separador}\n")
                        f_salida.write("CONTENIDO:\n")
                        f_salida.write(contenido_texto + "\n")
                        f_salida.write(f"{separador}\n\n")
                        
                        # Forzamos la escritura en disco por seguridad en procesos largos
                        f_salida.flush() 

            except Exception as e:
                error_msg = f"Error al procesar el archivo {archivo}: {e}"
                print(error_msg)
                f_salida.write(f"[ERROR] {error_msg}\n")

    print(f"\nProceso finalizado. Revisa el archivo: {ruta_salida}")

if __name__ == "__main__":
    procesar_carpeta(CARPETA_PDFS)