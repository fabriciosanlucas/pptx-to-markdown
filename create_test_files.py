#!/usr/bin/env python3
"""Create test Excel, Word and PDF files for demonstration"""

from openpyxl import Workbook
from docx import Document


def create_test_excel():
    wb = Workbook()

    ws1 = wb.active
    ws1.title = "Ventas"
    ws1.append(["Mes", "Producto", "Unidades", "Total"])
    ws1.append(["Enero", "Laptop", 15, 18000])
    ws1.append(["Febrero", "Monitor", 30, 7500])
    ws1.append(["Marzo", "Teclado", 50, 2500])

    ws2 = wb.create_sheet("Resumen")
    ws2.append(["Trimestre", "Total"])
    ws2.append(["Q1", 28000])

    wb.save("test_workbook.xlsx")
    print("[OK] Creado: test_workbook.xlsx")


def create_test_word():
    doc = Document()
    doc.add_heading("Informe de Proyecto", level=1)
    doc.add_paragraph("Este es el resumen ejecutivo del proyecto.")

    doc.add_heading("Objetivos", level=2)
    doc.add_paragraph("Automatizar procesos", style="List Bullet")
    doc.add_paragraph("Reducir costos", style="List Bullet")
    doc.add_paragraph("Mejorar calidad de datos", style="List Bullet")

    doc.add_heading("Cronograma", level=2)
    table = doc.add_table(rows=3, cols=2)
    table.cell(0, 0).text = "Fase"
    table.cell(0, 1).text = "Duracion"
    table.cell(1, 0).text = "Analisis"
    table.cell(1, 1).text = "2 semanas"
    table.cell(2, 0).text = "Desarrollo"
    table.cell(2, 1).text = "6 semanas"

    doc.save("test_document.docx")
    print("[OK] Creado: test_document.docx")


def create_test_pdf():
    """Write a minimal one-page PDF with a text layer (no extra deps)"""
    text_lines = [
        "Manual de Usuario",
        "Capitulo 1: Introduccion",
        "Este manual describe el uso del sistema.",
    ]

    content_parts = ["BT /F1 12 Tf 50 750 Td 16 TL"]
    for i, line in enumerate(text_lines):
        if i > 0:
            content_parts.append("T*")
        content_parts.append(f"({line}) Tj")
    content_parts.append("ET")
    stream = "\n".join(content_parts).encode("latin-1")

    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
        b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Length " + str(len(stream)).encode() + b" >>\nstream\n" + stream + b"\nendstream",
    ]

    pdf = bytearray(b"%PDF-1.4\n")
    offsets = []
    for num, obj in enumerate(objects, 1):
        offsets.append(len(pdf))
        pdf += f"{num} 0 obj\n".encode() + obj + b"\nendobj\n"

    xref_pos = len(pdf)
    pdf += f"xref\n0 {len(objects) + 1}\n".encode()
    pdf += b"0000000000 65535 f \n"
    for off in offsets:
        pdf += f"{off:010d} 00000 n \n".encode()
    pdf += (
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\n"
        f"startxref\n{xref_pos}\n%%EOF\n"
    ).encode()

    with open("test_manual.pdf", "wb") as f:
        f.write(bytes(pdf))
    print("[OK] Creado: test_manual.pdf")


if __name__ == '__main__':
    create_test_excel()
    create_test_word()
    create_test_pdf()
