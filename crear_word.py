from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

# Título
titulo = doc.add_heading('Documento de Ejemplo', level=0)
titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

# Párrafo introductorio
doc.add_paragraph(
    'Este es un documento Word (.docx) generado automáticamente desde el sandbox. '
    'Puedo crear documentos con títulos, párrafos, listas, tablas y más.'
)

# Subtítulo
doc.add_heading('Características disponibles', level=1)

# Lista con viñetas
items = [
    'Títulos y subtítulos con diferentes niveles',
    'Párrafos con formato (negrita, cursiva, subrayado)',
    'Listas con viñetas',
    'Tablas con datos',
    'Imágenes (si se proporcionan)',
    'Estilos y formatos personalizados',
]
for item in items:
    doc.add_paragraph(item, style='List Bullet')

# Texto con formato
doc.add_heading('Ejemplo de texto con formato', level=2)
p = doc.add_paragraph()
p.add_run('Este texto está en negrita. ').bold = True
run_italic = p.add_run('Este texto está en cursiva. ')
run_italic.italic = True
p.add_run('Y este es texto normal.')

# Tabla de ejemplo
doc.add_heading('Tabla de ejemplo', level=2)
table = doc.add_table(rows=4, cols=3, style='Light Shading Accent 1')
# Encabezados
hdr = table.rows[0].cells
hdr[0].text = 'Nombre'
hdr[1].text = 'Rol'
hdr[2].text = 'País'
# Datos
datos = [
    ('Ana García', 'Desarrolladora', 'España'),
    ('Carlos López', 'Diseñador', 'México'),
    ('María Silva', 'PM', 'Argentina'),
]
for i, (nombre, rol, pais) in enumerate(datos, 1):
    row = table.rows[i].cells
    row[0].text = nombre
    row[1].text = rol
    row[2].text = pais

# Pie de página
doc.add_paragraph('')
doc.add_paragraph('— Documento generado automáticamente por Droid 🤖')

doc.save('/vercel/sandbox/ejemplo.docx')
print('✅ Archivo Word creado: /vercel/sandbox/ejemplo.docx')
