import os
from pdf2docx import Converter  # Word
from pypdf import PdfReader
import pdfplumber               # Excel
import pandas as pd
from pdf2image import convert_from_path  # PowerPoint
from pptx import Presentation
from pptx.util import Inches


# --- Configuración de Carpetas (Rutas Absolutas) ---
PDF_FOLDER = r'C:\Portables\Convertidos\pdf'
DOCX_FOLDER = r'C:\Portables\Convertidos\word'
XLSX_FOLDER = r'C:\Portables\Convertidos\excel'
PPTX_FOLDER = r'C:\Portables\Convertidos\powerpoint'
TEMP_FOLDER = r'C:\Portables\Convertidos\temp'

# --- Asegurar existencia de carpetas ---
for folder in [DOCX_FOLDER, XLSX_FOLDER, PPTX_FOLDER, TEMP_FOLDER]:
    if not os.path.exists(folder):
        os.makedirs(folder)
        print(f"📁 Carpeta creada: {folder}")

# -----------------------------------------------------------
# FUNCIÓN DE VALIDACIÓN PARA WORD
# -----------------------------------------------------------
def validar_origen_word(metadata):
    """Verifica si el PDF fue generado por Microsoft Word."""
    creator = metadata.get('/Creator', '').lower().replace('®', '').strip()
    producer = metadata.get('/Producer', '').lower().replace('®', '').strip()
    return ("microsoft" in creator and "word" in creator) or ("microsoft" in producer and "word" in producer)

# -----------------------------------------------------------
# FUNCIÓN DE VALIDACIÓN PARA EXCEL
# -----------------------------------------------------------
def validar_origen_excel(metadata):
    """Verifica si el PDF fue generado por Microsoft Excel."""
    creator = metadata.get('/Creator', '').lower().replace('®', '').strip()
    producer = metadata.get('/Producer', '').lower().replace('®', '').strip()
    return ("microsoft" in creator and "excel" in creator) or ("microsoft" in producer and "excel" in producer)

# -----------------------------------------------------------
# NUEVA: FUNCIÓN DE VALIDACIÓN PARA POWERPOINT
# -----------------------------------------------------------
def validar_origen_powerpoint(metadata):
    """Verifica si el PDF fue generado por Microsoft PowerPoint."""
    creator = metadata.get('/Creator', '').lower().replace('®', '').strip()
    producer = metadata.get('/Producer', '').lower().replace('®', '').strip()
    return ("microsoft" in creator and "powerpoint" in creator) or ("microsoft" in producer and "powerpoint" in producer)

# -----------------------------------------------------------
# FUNCIÓN DE CONVERSIÓN A EXCEL
# -----------------------------------------------------------
def convertir_a_excel(pdf_path, output_path, filename):
    try:
        all_tables = []
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                for table in tables:
                    df = pd.DataFrame(table[1:], columns=table[0])
                    all_tables.append(df)

        if not all_tables:
            print(f"⚠️ No se encontraron tablas en {filename}.")
            return

        final_df = pd.concat(all_tables, ignore_index=True)
        final_df.to_excel(output_path, index=False)
        print(f"✅ ¡Éxito! Guardado en: {output_path}")

    except Exception as e:
        print(f"❌ Error al convertir {filename} a Excel: {e}")

# -----------------------------------------------------------
# NUEVA: FUNCIÓN DE CONVERSIÓN A POWERPOINT
# -----------------------------------------------------------
def convertir_a_powerpoint(pdf_path, output_path, filename):
    try:
        print("Iniciando Conversión a PPTX (Renderizado de Diapositivas)...")
        slides = convert_from_path(pdf_path, dpi=200)
        prs = Presentation()
        blank_layout = prs.slide_layouts[6]

        for i, image in enumerate(slides, start=1):
            slide = prs.slides.add_slide(blank_layout)
            temp_img = os.path.join(TEMP_FOLDER, f"temp_slide_{i}.png")
            image.save(temp_img, "PNG")
            slide.shapes.add_picture(temp_img, Inches(0), Inches(0),
                                     width=prs.slide_width, height=prs.slide_height)
            os.remove(temp_img)

        prs.save(output_path)
        print(f"✅ ¡Éxito! Guardado en: {output_path}")

    except Exception as e:
        print(f"❌ Error al convertir {filename} a PowerPoint: {e}")

# -----------------------------------------------------------
# PROCESAR ARCHIVOS PDF
# -----------------------------------------------------------
print(f"\n📂 Buscando archivos PDF en la carpeta: {PDF_FOLDER}\n")

if not os.path.exists(PDF_FOLDER):
    print(f"❌ La carpeta de entrada '{PDF_FOLDER}' no existe.")
    exit()

for filename in os.listdir(PDF_FOLDER):
    if not filename.lower().endswith(".pdf"):
        continue

    pdf_path = os.path.join(PDF_FOLDER, filename)
    print(f"\n--- Procesando: {filename} ---")

    try:
        reader = PdfReader(pdf_path)
        metadata = reader.metadata
        creator_display = metadata.get('/Creator', 'No disponible')
        producer_display = metadata.get('/Producer', 'No disponible')

        print(f"📋 Creador: {creator_display}")
        print(f"📋 Productor: {producer_display}")

        tipo = None
        if validar_origen_word(metadata):
            tipo = "word"
            print("📝 Origen: Microsoft Word")
        elif validar_origen_excel(metadata):
            tipo = "excel"
            print("📊 Origen: Microsoft Excel")
        elif validar_origen_powerpoint(metadata):
            tipo = "powerpoint"
            print("📽️ Origen: Microsoft PowerPoint")
        else:
            print("🚫 Origen no identificado (No es Word, Excel ni PowerPoint).")
            continue

    except Exception as e:
        print(f"⚠️ No se pudieron leer los metadatos: {e}")
        continue

    # --- CONVERSIÓN SEGÚN EL ORIGEN ---
    if tipo == "word":
        out_path = os.path.join(DOCX_FOLDER, filename.replace(".pdf", ".docx"))
        try:
            cv = Converter(pdf_path)
            cv.convert(out_path)
            cv.close()
            print(f"✅ Guardado en: {out_path}")
        except Exception as e:
            print(f"❌ Error en conversión Word: {e}")

    elif tipo == "excel":
        out_path = os.path.join(XLSX_FOLDER, filename.replace(".pdf", ".xlsx"))
        convertir_a_excel(pdf_path, out_path, filename)

    elif tipo == "powerpoint":
        out_path = os.path.join(PPTX_FOLDER, filename.replace(".pdf", ".pptx"))
        convertir_a_powerpoint(pdf_path, out_path, filename)

print("\n--- 🎯 Proceso completado. Revisa las carpetas 'word', 'excel' y 'powerpoint'. ---")
