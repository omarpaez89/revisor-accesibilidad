import io

import pikepdf
import pytest

from fabrica_pdf import pdf_accesible, pdf_escaneado, pdf_etiquetado_con_problemas, pdf_sin_etiquetas
from revisor import corregir
from revisor.corrector import AltRevisado
from revisor.corrector_pdf import aplanar_formularios, corregir_pdf, ocr_disponible, vista_estructura
from revisor.ia import DescripcionIA
from revisor.pdf import Arbol, revisar_pdf
from revisor.sugerencias import Aceptacion
from validar_pdf import problemas_estructura


def tipos(datos: bytes) -> list[str]:
    with pikepdf.open(io.BytesIO(datos)) as pdf:
        return [e.tipo for e in Arbol(pdf).elementos]


def render(datos: bytes):
    import pypdfium2 as pdfium

    doc = pdfium.PdfDocument(datos)
    imagen = doc[0].render(scale=1).to_pil().convert("RGB")
    doc.close()
    return imagen


def test_pdf_sin_etiquetas_queda_etiquetado_y_accesible():
    corregido, r = corregir_pdf(pdf_sin_etiquetas(), "informe.pdf", generador=None)
    assert r.antes.puntaje < 60 and not r.antes.cumple_aa
    assert r.despues.cumple_aa and r.despues.puntaje == 100, r.despues.hallazgos
    assert r.despues.estadisticas.etiquetado
    assert problemas_estructura(corregido) == []
    t = tipos(corregido)
    assert "Document" in t and "P" in t and "Link" in t and "Figure" in t
    assert r.despues.idioma == "es-CO"
    assert r.archivo_corregido == "informe-accesible.pdf"
    # La figura toma su leyenda como texto alternativo provisional.
    assert r.imagenes and r.imagenes[0].alt_propuesto.startswith("Figura 1")
    # El enlace «clic aquí» recibe una descripción deducida de la dirección.
    enlace = next(s for s in r.sugerencias if s.tipo == "enlace")
    assert enlace.aplicada and "mintic" in enlace.valor.lower()


def test_pdf_etiquetado_con_problemas_queda_sin_errores():
    corregido, r = corregir_pdf(pdf_etiquetado_con_problemas(), "malo.pdf", generador=None)
    assert r.despues.hallazgos == [], r.despues.hallazgos
    assert problemas_estructura(corregido) == []
    t = tipos(corregido)
    assert "TH" in t and "L" in t and "LI" in t and t.count("Figure") == 3
    assert r.despues.titulo == "Informe de gestión"
    with pikepdf.open(io.BytesIO(corregido)) as pdf:
        assert all(str(p.obj.get("/Tabs")) == "/S" for p in pdf.pages)
        assert pdf.Root.ViewerPreferences.DisplayDocTitle


def test_pdf_accesible_no_cambia_su_aspecto():
    original = pdf_accesible()
    corregido, r = corregir_pdf(original, "bueno.pdf", generador=None)
    assert r.despues.puntaje == 100
    from PIL import ImageChops

    assert ImageChops.difference(render(original), render(corregido)).getbbox() is None


def test_contraste_cambia_solo_el_color_del_texto():
    corregido, r = corregir_pdf(pdf_sin_etiquetas(), generador=None)
    assert not [h for h in r.despues.hallazgos if h.regla == "contraste-insuficiente"]
    assert any(c.categoria == "Contraste" for c in r.cambios)


def test_sugerencias_ninguna_no_marca_titulos():
    _, r = corregir_pdf(pdf_etiquetado_con_problemas(), generador=None, sugerencias="ninguna")
    assert all(not s.aplicada for s in r.sugerencias)


def test_aceptaciones_de_la_persona():
    datos = pdf_etiquetado_con_problemas()
    _, r = corregir_pdf(datos, generador=None)
    titulo = next(s for s in r.sugerencias if s.tipo == "titulo")
    campo = next(s for s in r.sugerencias if s.tipo == "campo")
    corregido, r2 = corregir_pdf(
        datos, generador=None,
        sugerencias={titulo.id: Aceptacion(nivel=1, fragmento=titulo.fragmento), campo.id: Aceptacion(valor="Nombre completo")},
        alt_revisados={1: AltRevisado("Gráfica de barras del presupuesto"), 2: AltRevisado("", decorativa=True)},
        titulo="Informe anual",
    )
    assert r2.despues.titulo == "Informe anual"
    with pikepdf.open(io.BytesIO(corregido)) as pdf:
        widget = pdf.pages[0].obj.Annots[1] if str(pdf.pages[0].obj.Annots[0].Subtype) == "/Link" else pdf.pages[0].obj.Annots[0]
        assert str(widget.TU) == "Nombre completo"
        figuras = [e for e in Arbol(pdf).elementos if e.tipo == "Figure"]
        assert str(figuras[0].obj.Alt) == "Gráfica de barras del presupuesto"
        assert len(figuras) == 2  # la decorativa dejó de ser figura
    assert problemas_estructura(corregido) == []


class IAFalsa:
    modelo = "falsa"

    def describir(self, imagen, tipo, contexto, idioma):
        assert imagen.startswith(b"\x89PNG")
        return DescripcionIA(texto="Gráfica del presupuesto 2024 a 2026", decorativa=False, modelo="falsa")

    def estructurar(self, parrafos, idioma):
        return [(parrafos[0][0], 1)]


def test_con_ia():
    _, r = corregir_pdf(pdf_sin_etiquetas(), generador=IAFalsa())
    assert r.ia_disponible
    assert r.imagenes[0].origen == "ia" and r.imagenes[0].alt_propuesto.startswith("Gráfica")
    titulos = [s for s in r.sugerencias if s.tipo == "titulo"]
    assert titulos and titulos[0].origen == "ia" and titulos[0].aplicada


def test_escaneado_sin_ocr_explica_como_instalarlo(monkeypatch):
    import revisor.corrector_pdf as cp

    monkeypatch.setattr(cp, "ocr_disponible", lambda: False)
    _, r = corregir_pdf(pdf_escaneado(), generador=None)
    pendiente = next(h for h in r.despues.hallazgos if h.regla == "pdf-escaneado")
    assert "brew install ocrmypdf" in pendiente.recomendacion


@pytest.mark.skipif(not ocr_disponible(), reason="Tesseract/ocrmypdf no instalados")
def test_escaneado_con_ocr():
    import pypdfium2 as pdfium
    from fabrica_pdf import pdf_accesible as base

    doc = pdfium.PdfDocument(base())
    imagen = doc[0].render(scale=200 / 72).to_pil().convert("RGB")
    doc.close()
    buf = io.BytesIO()
    imagen.save(buf, format="PDF", resolution=200)
    corregido, r = corregir_pdf(buf.getvalue(), generador=None)
    assert "pdf-escaneado" in {h.regla for h in r.antes.hallazgos}
    assert r.despues.estadisticas.palabras > 30
    assert "pdf-escaneado" not in {h.regla for h in r.despues.hallazgos}
    assert problemas_estructura(corregido) == []


def test_aplanar_formularios_conserva_el_aspecto():
    # Un PDF con el texto dentro de un XObject de formulario (como el OCR de ocrmypdf).
    pdf = pikepdf.new()
    fuente = pikepdf.Dictionary(Type=pikepdf.Name.Font, Subtype=pikepdf.Name.Type1, BaseFont=pikepdf.Name.Helvetica)
    forma = pikepdf.Stream(pdf, b"BT /F1 14 Tf 10 10 Td (Texto dentro de un formulario) Tj ET", Type=pikepdf.Name.XObject,
                           Subtype=pikepdf.Name.Form, BBox=[0, 0, 400, 50], Resources=pikepdf.Dictionary(Font=pikepdf.Dictionary(F1=fuente)))
    pagina = pikepdf.Dictionary(Type=pikepdf.Name.Page, MediaBox=[0, 0, 612, 792],
                                Resources=pikepdf.Dictionary(XObject=pikepdf.Dictionary(Fm1=pdf.make_indirect(forma)),
                                                             Font=pikepdf.Dictionary(F1=fuente)),
                                Contents=pdf.make_stream(b"q 1 0 0 1 72 700 cm /Fm1 Do Q"))
    pdf.pages.append(pikepdf.Page(pagina))
    antes = io.BytesIO()
    pdf.save(antes)
    assert aplanar_formularios(pdf) == 1
    despues = io.BytesIO()
    pdf.save(despues)
    from PIL import ImageChops

    assert ImageChops.difference(render(antes.getvalue()), render(despues.getvalue())).getbbox() is None
    corregido, r = corregir_pdf(antes.getvalue(), generador=None)
    assert "Texto dentro de un formulario" in vista_estructura(corregido)[0]


def test_vista_estructura():
    corregido, _ = corregir_pdf(pdf_etiquetado_con_problemas(), generador=None)
    html, esquema = vista_estructura(corregido)
    assert esquema[0] == (1, "Informe de gestión")
    assert "<table>" in html and "<th>" in html and "Imagen:" in html


def test_corregir_detecta_formato():
    _, r = corregir(pdf_sin_etiquetas(), "x.pdf", generador=None)
    assert r.antes.formato == "pdf"


def test_todo_hallazgo_pdf_se_corrige_o_tiene_sugerencia():
    for datos in (pdf_sin_etiquetas(), pdf_etiquetado_con_problemas()):
        _, r = corregir_pdf(datos, generador=None)
        reglas_sugeridas = {s.regla for s in r.sugerencias}
        pendientes = [h for h in r.despues.hallazgos if h.regla not in reglas_sugeridas]
        assert pendientes == [], pendientes
        assert revisar_pdf  # el informe de después se calcula con el mismo revisor
