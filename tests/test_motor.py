import pytest

from fabrica import documento_accesible, documento_con_problemas
from revisor.contraste import razon_contraste
from revisor.motor import DocumentoInvalido, revisar_docx


def reglas(informe):
    return {h.regla for h in informe.hallazgos}


def test_documento_accesible_no_tiene_errores():
    informe = revisar_docx(documento_accesible(), nombre="bueno.docx")
    errores = [h for h in informe.hallazgos if h.severidad.value == "error"]
    assert errores == [], errores
    assert informe.cumple_aa
    assert informe.puntaje >= 90
    assert informe.idioma == "es-CO"
    assert informe.estadisticas.encabezados == 2
    assert informe.estadisticas.imagenes == 1
    assert informe.estadisticas.tablas == 1


def test_documento_con_problemas_detecta_cada_falla():
    informe = revisar_docx(documento_con_problemas(), nombre="malo.docx")
    encontradas = reglas(informe)
    esperadas = {
        "metadatos-sin-titulo",
        "idioma-no-coincide",
        "sin-encabezados",
        "titulo-falso",
        "lista-manual",
        "parrafos-vacios-repetidos",
        "contraste-insuficiente",
        "imagen-sin-alt",
        "imagen-alt-generico",
        "tabla-sin-encabezado",
        "tabla-celdas-combinadas",
        "enlace-generico",
    }
    assert esperadas <= encontradas, esperadas - encontradas
    assert not informe.cumple_aa
    assert informe.puntaje < 50


def test_criterios_y_recomendaciones_presentes():
    from revisor.criterios import CRITERIOS

    informe = revisar_docx(documento_con_problemas())
    for h in informe.hallazgos:
        assert h.criterio in CRITERIOS
        assert h.recomendacion


def test_razon_contraste_conocida():
    assert round(razon_contraste("000000", "FFFFFF"), 1) == 21.0
    assert round(razon_contraste("767676", "FFFFFF"), 2) == 4.54


def test_archivo_invalido():
    with pytest.raises(DocumentoInvalido):
        revisar_docx(b"esto no es un docx")


def test_titulo_azul_de_plantilla_no_alcanza_contraste():
    """El azul 4F81BD a 13 pt de la plantilla clásica de Word da 3.8:1 (necesita 4.5:1)."""
    from docx import Document
    from fabrica import a_bytes

    doc = Document()
    doc.add_heading("Programas", level=2)
    informe = revisar_docx(a_bytes(doc))
    assert "contraste-insuficiente" in reglas(informe)


def test_fragmentos_en_otro_idioma():
    from docx import Document
    from fabrica import TEXTO, a_bytes, idioma
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    doc = Document()
    idioma(doc, "es-CO")
    doc.add_paragraph(TEXTO)
    run = doc.add_paragraph().add_run(TEXTO)
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "en-US")
    run._r.get_or_add_rPr().append(lang)
    informe = revisar_docx(a_bytes(doc))
    assert "idioma-fragmentos-mezclados" in reglas(informe)
    assert "idioma-no-coincide" not in reglas(informe)
