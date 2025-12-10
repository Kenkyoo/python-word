from docx import Document
from docx.shared import Inches

records = [
    {
        "nombre": "JavaScript",
        "tipo": "Interpretado",
        "usoPrincipal": "Web (Frontend y Backend)",
        "popularidad": "Muy Alta",
        "paradigma": ["Orientado a Objetos", "Funcional"],
    },
    {
        "nombre": "Python",
        "tipo": "Interpretado",
        "usoPrincipal": "Ciencia de Datos, Backend, Automatización",
        "popularidad": "Muy Alta",
        "paradigma": ["Orientado a Objetos", "Imperativo", "Funcional"],
    },
    {
        "nombre": "Java",
        "tipo": "Compilado a Bytecode",
        "usoPrincipal": "Sistemas Empresariales, Desarrollo Android",
        "popularidad": "Alta",
        "paradigma": ["Orientado a Objetos", "Estructurado"],
    },
    {
        "nombre": "C#",
        "tipo": "Compilado",
        "usoPrincipal": "Desarrollo Windows, Videojuegos, Web",
        "popularidad": "Media-Alta",
        "paradigma": ["Orientado a Objetos", "Estructurado"],
    }
]

document = Document()

document.add_heading('Lenguajes de programación', 0)

p = document.add_paragraph('Estos son algunos de los principales Lenguajes ')
p.add_run('bold').bold = True
p.add_run(' and some ')
p.add_run('italic.').italic = True

document.add_heading('Lista, level 1', level=1)
document.add_paragraph('With anime girl image', style='Intense Quote')


document.add_picture('image.png', width=Inches(1.25))

table = document.add_table(rows=1, cols=5)
hdr_cells = table.rows[0].cells
hdr_cells[0].text = 'Nombre'
hdr_cells[1].text = 'Tipo'
hdr_cells[2].text = 'Popularidad'
hdr_cells[3].text = 'usoPrincipal'
hdr_cells[4].text = 'Paradigma'

for item in records:
    row_cells = table.add_row().cells
    row_cells[0].text = item["nombre"]
    row_cells[1].text = item["tipo"]
    row_cells[2].text = item["popularidad"]
    row_cells[3].text = item["usoPrincipal"]
    row_cells[4].text = ", ".join(item["paradigma"])

document.add_page_break()
document.save('demo.docx')
