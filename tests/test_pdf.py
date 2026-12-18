import pytest

from fabrica_pdf import pdf_accesible, pdf_escaneado, pdf_etiquetado_con_problemas, pdf_sin_etiquetas
from revisor import revisar
from revisor.criterios import CRITERIOS
from revisor.pdf import DocumentoInvalido, _hex, revisar_pdf


def reglas(informe):
    return {h.regla for h in informe.hallazgos}


def test_pdf_accesible_no_tiene_hallazgos():
    informe = revisar_pdf(pdf_accesible(), nombre="bueno.pdf")
    assert informe.hallazgos == [], informe.hallazgos
    assert informe.cumple_aa
    assert informe.puntaje == 100
    assert informe.formato == "pdf"
    assert informe.titulo == "Informe de gestión 2026"
    assert informe.idioma == "es-CO"
    e = informe.estadisticas
    assert (e.paginas, e.etiquetado, e.encabezados, e.imagenes, e.tablas, e.enlaces) == (1, True, 2, 1, 1, 1)


def test_pdf_etiquetado_con_problemas_detecta_cada_falla():
    informe = revisar_pdf(pdf_etiquetado_con_problemas(), nombre="malo.pdf")
    esperadas = {
        "metadatos-titulo-generico",
        "pdf-titulo-no-visible",
        "idioma-no-definido",
        "pdf-contenido-sin-etiquetar",
        "pdf-orden-tabulacion",
        "encabezado-salta-nivel",
        "titulo-falso",
        "lista-manual",
        "imagen-sin-alt",
        "imagen-alt-generico",
        "pdf-imagen-sin-figure",
        "tabla-sin-encabezado",
        "tabla-sin-descripcion",
        "contraste-insuficiente",
        "enlace-generico",
        "pdf-enlace-sin-etiqueta",
        "formulario-sin-descripcion",
    }
    encontradas = reglas(informe)
    assert esperadas <= encontradas, esperadas - encontradas
    assert not informe.cumple_aa
    assert informe.puntaje < 50


def test_pdf_sin_etiquetas():
    informe = revisar_pdf(pdf_sin_etiquetas())
    encontradas = reglas(informe)
    assert {"pdf-sin-etiquetas", "idioma-no-definido", "contraste-insuficiente", "enlace-generico"} <= encontradas
    assert informe.estadisticas.etiquetado is False
    # Sin etiquetas no se reportan reglas que dependen de la estructura.
    assert "sin-encabezados" not in encontradas and "pdf-contenido-sin-etiquetar" not in encontradas


def test_pdf_escaneado():
    informe = revisar_pdf(pdf_escaneado())
    assert "pdf-escaneado" in reglas(informe)
    assert informe.estadisticas.palabras == 0
    assert informe.estadisticas.imagenes == 2


def test_contraste_reporta_cada_combinacion_una_vez():
    informe = revisar_pdf(pdf_etiquetado_con_problemas())
    contraste = [h for h in informe.hallazgos if h.regla == "contraste-insuficiente"]
    assert len(contraste) == 1
    assert contraste[0].fragmento == "Texto gris claro poco legible"


def test_criterios_y_recomendaciones_presentes():
    for datos in (pdf_etiquetado_con_problemas(), pdf_sin_etiquetas(), pdf_escaneado()):
        for h in revisar_pdf(datos).hallazgos:
            assert h.criterio in CRITERIOS, h.criterio
            assert h.recomendacion


def test_colores():
    assert _hex((0,)) == "000000"
    assert _hex((1, 1, 1)) == "FFFFFF"
    assert _hex((0, 0, 0, 1)) == "000000"
    assert _hex(("patron",)) is None


def test_pdf_invalido():
    with pytest.raises(DocumentoInvalido):
        revisar_pdf(b"%PDF-1.7 esto no es un pdf")
    with pytest.raises(DocumentoInvalido):
        revisar_pdf(b"no es un pdf")


def test_revisar_detecta_formato():
    assert revisar(pdf_accesible(), nombre="sin-extension").formato == "pdf"
    from fabrica import documento_accesible

    assert revisar(documento_accesible(), nombre="x").formato == "docx"
