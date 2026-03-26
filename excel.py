import os
from datetime import datetime
import openpyxl
from docx import Document

# ==============================================
# CONFIGURACIÓN
# ==============================================
EXCEL_PATH = "calificaciones_nuevos_10_alumnos.xlsx"   
TEMPLATE_PATH = "carta formal bonilla.docx"            
OUTPUT_FOLDER = "EXCELPYTHON"                          
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# ==============================================
# 1. LEER DATOS DEL EXCEL
# ==============================================
wb = openpyxl.load_workbook(EXCEL_PATH)
sheet = wb.active
headers = [cell.value for cell in sheet[1]]

data = []

for row in sheet.iter_rows(min_row=2, values_only=True):
    alumno = row[0]
    materias = {headers[i]: row[i] for i in range(1, len(headers))}
    data.append((alumno, materias))

wb.close()

# ==============================================
# 2. GENERAR CARTAS INDIVIDUALES
# ==============================================
for alumno, materias in data:
    doc = Document(TEMPLATE_PATH)

    # ---------- FECHA ----------
    fecha_actual = datetime.now().strftime("%d/%m/%Y")
    for para in doc.paragraphs:
        if "FECHA:" in para.text:
            para.text = f"FECHA: {fecha_actual}"
            break

    # ---------- NOMBRE DEL ALUMNO ----------
    for para in doc.paragraphs:
        if "Padre, madre o tutor del alumno(a):" in para.text:
            para.insert_paragraph_before(f"Alumno(a): {alumno}")
            break

    # ---------- TABLA ----------
    tabla = doc.tables[0]
    fila_datos = tabla.rows[1].cells
    fila_datos[0].text = alumno

    materias_orden = ["Español", "Matemáticas", "Ciencias", "Historia", "Inglés"]
    for i, materia in enumerate(materias_orden, start=1):
        fila_datos[i].text = str(materias[materia])

    # Promedio
    promedio = sum(materias.values()) / len(materias_orden)
    doc.add_paragraph(f"Promedio general: {promedio:.2f}")

    # ---------- CHECKBOXES ----------
    if promedio >= 6:
        satisf_checked = "(✔) Desempeño académico satisfactorio"
        proceso_checked = "( ) Desempeño académico en proceso de mejora"
    else:
        satisf_checked = "( ) Desempeño académico satisfactorio"
        proceso_checked = "(✔) Desempeño académico en proceso de mejora"

    for para in doc.paragraphs:
        if "(✔) Desempeño académico satisfactorio" in para.text:
            para.text = para.text.replace("(✔) Desempeño académico satisfactorio", satisf_checked)
        if "( ) Desempeño académico en proceso de mejora" in para.text:
            para.text = para.text.replace("( ) Desempeño académico en proceso de mejora", proceso_checked)

    # ---------- GUARDAR ----------
    nombre_archivo = alumno.replace(" ", "_").replace("ñ", "n") + ".docx"
    ruta_guardado = os.path.join(OUTPUT_FOLDER, nombre_archivo)
    doc.save(ruta_guardado)

print(f"✅ Se generaron {len(data)} cartas en la carpeta '{OUTPUT_FOLDER}/'.")