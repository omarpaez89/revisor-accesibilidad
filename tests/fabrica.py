"""Construye documentos .docx de prueba con python-docx."""

from __future__ import annotations

import io
import struct
import zlib

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

TEXTO = (
    "La entidad publica este informe para que la ciudadanía conozca los resultados de la gestión del año. "
    "En el documento se presentan los programas, las metas y el presupuesto ejecutado por cada una de las "
    "dependencias, así como los retos para la siguiente vigencia y las acciones de mejora que se han definido."
)


def png(ancho: int = 4, alto: int = 4) -> bytes:
    fila = b"\x00" + b"\x80\x80\x80" * ancho
    datos = zlib.compress(fila * alto)

    def bloque(tipo: bytes, contenido: bytes) -> bytes:
        return struct.pack(">I", len(contenido)) + tipo + contenido + struct.pack(">I", zlib.crc32(tipo + contenido))

    return (b"\x89PNG\r\n\x1a\n" + bloque(b"IHDR", struct.pack(">IIBBBBB", ancho, alto, 8, 2, 0, 0, 0))
            + bloque(b"IDAT", datos) + bloque(b"IEND", b""))


def idioma(doc, codigo: str) -> None:
    rpr = doc.styles.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
    rpr.find(qn("w:lang")).set(qn("w:val"), codigo)


def encabezado_tabla(tabla) -> None:
    trpr = tabla.rows[0]._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    trpr.append(el)


def a_bytes(doc) -> bytes:
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def documento_accesible() -> bytes:
    doc = Document()
    idioma(doc, "es-CO")
    doc.core_properties.title = "Informe de gestión 2026"
    # El estilo Título 2 de la plantilla de python-docx (azul 4F81BD, 13 pt) no alcanza 4.5:1.
    doc.styles["Heading 2"].font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    doc.add_heading("Informe de gestión 2026", level=1)
    doc.add_paragraph(TEXTO)
    doc.add_heading("Programas", level=2)
    doc.add_paragraph(TEXTO)
    doc.add_paragraph("Primer programa", style="List Bullet")
    doc.add_paragraph("Segundo programa", style="List Bullet")
    forma = doc.add_paragraph().add_run().add_picture(io.BytesIO(png()))
    forma._inline.docPr.set("descr", "Gráfica de barras: el presupuesto ejecutado subió de 60 % a 85 % entre 2024 y 2026.")
    tabla = doc.add_table(rows=3, cols=2)
    for i, (a, b) in enumerate([("Programa", "Meta"), ("Vías", "120 km"), ("Salud", "3 hospitales")]):
        tabla.cell(i, 0).text, tabla.cell(i, 1).text = a, b
    encabezado_tabla(tabla)
    tbl_pr = tabla._tbl.tblPr
    cap = OxmlElement("w:tblCaption")
    cap.set(qn("w:val"), "Metas por programa")
    tbl_pr.append(cap)
    return a_bytes(doc)


def documento_con_problemas() -> bytes:
    doc = Document()  # idioma en-US por defecto y sin título
    p = doc.add_paragraph()
    r = p.add_run("Informe de gestión")
    r.bold = True
    r.font.size = Pt(16)
    doc.add_paragraph(TEXTO * 3)
    for _ in range(4):
        doc.add_paragraph("")
    doc.add_paragraph("- primer punto escrito a mano")
    claro = doc.add_paragraph().add_run("Texto gris claro poco legible para nadie")
    claro.font.color.rgb = RGBColor(0xBB, 0xBB, 0xBB)
    doc.add_paragraph().add_run().add_picture(io.BytesIO(png()))
    otra = doc.add_paragraph().add_run().add_picture(io.BytesIO(png()))
    otra._inline.docPr.set("descr", "imagen1.png")
    tabla = doc.add_table(rows=3, cols=3)
    for i in range(3):
        for j in range(3):
            tabla.cell(i, j).text = f"dato {i}{j}"
    tabla.cell(1, 0).merge(tabla.cell(1, 1))
    _enlace(doc.add_paragraph("Para más información haga "), "https://www.mintic.gov.co", "clic aquí")
    return a_bytes(doc)


def _enlace(parrafo, url: str, texto: str) -> None:
    r_id = parrafo.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    enlace = OxmlElement("w:hyperlink")
    enlace.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = texto
    run.append(t)
    enlace.append(run)
    parrafo._p.append(enlace)
