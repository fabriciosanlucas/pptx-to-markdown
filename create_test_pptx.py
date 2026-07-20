#!/usr/bin/env python3
"""Create a test PowerPoint presentation for demonstration"""

from pptx import Presentation
from pptx.util import Inches, Pt


def create_test_presentation():
    prs = Presentation()

    # Slide 1: Title slide
    slide1 = prs.slides.add_slide(prs.slide_layouts[0])
    title = slide1.shapes.title
    subtitle = slide1.placeholders[1]
    title.text = "Introducción a Python"
    subtitle.text = "Conceptos Fundamentales"

    # Slide 2: Content with bullets
    slide2 = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide2.shapes.title
    content = slide2.placeholders[1]
    title.text = "¿Qué es Python?"

    tf = content.text_frame
    tf.text = "Lenguaje de programación interpretado"

    p = tf.add_paragraph()
    p.text = "Características principales"
    p.level = 0

    p = tf.add_paragraph()
    p.text = "Sintaxis simple y clara"
    p.level = 1

    p = tf.add_paragraph()
    p.text = "Dinamicamente tipado"
    p.level = 1

    p = tf.add_paragraph()
    p.text = "Gran comunidad y librerías"
    p.level = 1

    # Slide 3: Content with table
    slide3 = prs.slides.add_slide(prs.slide_layouts[5])

    # Add title manually
    title_box = slide3.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Comparativa de Lenguajes"

    # Add table
    rows, cols = 4, 3
    left = Inches(0.5)
    top = Inches(1.5)
    width = Inches(9)
    height = Inches(2)

    table_shape = slide3.shapes.add_table(rows, cols, left, top, width, height)
    table = table_shape.table

    # Header row
    table.cell(0, 0).text = "Lenguaje"
    table.cell(0, 1).text = "Tipo"
    table.cell(0, 2).text = "Velocidad"

    # Data rows
    table.cell(1, 0).text = "Python"
    table.cell(1, 1).text = "Interpretado"
    table.cell(1, 2).text = "Media"

    table.cell(2, 0).text = "C++"
    table.cell(2, 1).text = "Compilado"
    table.cell(2, 2).text = "Rápido"

    table.cell(3, 0).text = "JavaScript"
    table.cell(3, 1).text = "Interpretado"
    table.cell(3, 2).text = "Media"

    # Slide 4: Advantages
    slide4 = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide4.shapes.title
    content = slide4.placeholders[1]
    title.text = "Ventajas de Python"

    tf = content.text_frame
    tf.text = "Fácil de aprender y usar"

    p = tf.add_paragraph()
    p.text = "Ideal para"
    p.level = 0

    p = tf.add_paragraph()
    p.text = "Ciencia de datos"
    p.level = 1

    p = tf.add_paragraph()
    p.text = "Automatización"
    p.level = 1

    p = tf.add_paragraph()
    p.text = "Desarrollo web"
    p.level = 1

    p = tf.add_paragraph()
    p.text = "Machine Learning"
    p.level = 1

    # Save
    prs.save('test_presentation.pptx')
    print("[OK] Archivo de prueba creado: test_presentation.pptx")


if __name__ == '__main__':
    create_test_presentation()
