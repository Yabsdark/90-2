from doctr.io import DocumentFile
from doctr.models import ocr_predictor

# 1. Cargar el modelo
model = ocr_predictor(pretrained=True)

# 2. Cargar el PDF
# --- CORRECCIÓN AQUÍ: Agregué la 'r' antes de las comillas ---
path_archivo = r"C:\Users\Conalep2\Documents\Python programas\Aud\90-2\SMC\JALISCO\90-2_3\90-2_3-1.pdf"

try:
    doc = DocumentFile.from_pdf(path_archivo)
    print(f"Archivo cargado exitosamente: {path_archivo}")
except FileNotFoundError:
    print("Error: No se encuentra el archivo. Verifica que la ruta sea correcta.")
    exit()

# 3. Analizar (Esto puede tardar un poco si el PDF es grande o no tienes GPU)
print("Analizando documento... espera un momento.")
result = model(doc)

# 4. Imprimir los resultados
print("\nResultados encontrados:\n" + "="*30)

for page_idx, page in enumerate(result.pages):
    print(f"\n--- PÁGINA {page_idx + 1} ---")
    for block in page.blocks:
        for line in block.lines:
            # Unimos las palabras para formar la frase
            texto_linea = " ".join([word.value for word in line.words])
            print(texto_linea)