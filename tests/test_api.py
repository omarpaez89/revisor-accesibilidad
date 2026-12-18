from fastapi.testclient import TestClient

from fabrica import documento_con_problemas
from fabrica_pdf import pdf_etiquetado_con_problemas
from revisor.api import app

cliente = TestClient(app)
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def test_revisar_json():
    r = cliente.post("/revisar", files={"archivo": ("malo.docx", documento_con_problemas(), DOCX)})
    assert r.status_code == 200
    datos = r.json()
    assert datos["archivo"] == "malo.docx"
    assert datos["hallazgos"]


def test_revisar_html():
    r = cliente.post("/revisar/informe", files={"archivo": ("malo.docx", documento_con_problemas(), DOCX)})
    assert r.status_code == 200
    assert '<html lang="es-CO">' in r.text
    assert "Arreglar" in r.text and "Cómo hacerlo a mano en Word" in r.text


def test_revisar_pdf():
    r = cliente.post("/revisar", files={"archivo": ("malo.pdf", pdf_etiquetado_con_problemas(), "application/pdf")})
    assert r.status_code == 200
    datos = r.json()
    assert datos["formato"] == "pdf"
    assert datos["estadisticas"]["paginas"] == 1
    r = cliente.post("/revisar/informe", files={"archivo": ("malo.pdf", pdf_etiquetado_con_problemas(), "application/pdf")})
    assert r.status_code == 200
    assert "PDF etiquetado" in r.text


def test_rechaza_otros_formatos():
    r = cliente.post("/revisar", files={"archivo": ("hoja.xlsx", b"PK", "application/octet-stream")})
    assert r.status_code == 415


def test_pdf_corrupto():
    r = cliente.post("/revisar", files={"archivo": ("roto.pdf", b"%PDF-1.4 roto", "application/pdf")})
    assert r.status_code == 422


def test_docx_corrupto():
    r = cliente.post("/revisar", files={"archivo": ("roto.docx", b"no es zip", DOCX)})
    assert r.status_code == 422


def test_inicio():
    assert cliente.get("/").status_code == 200


def test_corregir_devuelve_docx(monkeypatch):
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    r = cliente.post("/corregir", files={"archivo": ("malo.docx", documento_con_problemas(), DOCX)})
    assert r.status_code == 200
    assert r.headers["content-type"] == DOCX
    assert "malo-accesible.docx" in r.headers["content-disposition"]
    assert int(r.headers["x-puntaje-despues"]) > int(r.headers["x-puntaje-antes"])
    assert r.content[:2] == b"PK"


def test_corregir_json():
    r = cliente.post("/corregir/json", data={"usar_ia": "false"}, files={"archivo": ("malo.docx", documento_con_problemas(), DOCX)})
    assert r.status_code == 200
    datos = r.json()
    assert datos["cambios"] and datos["documento_base64"]
    assert datos["despues"]["puntaje"] > datos["antes"]["puntaje"]


def test_revision_y_descarga(monkeypatch):
    import base64
    import io
    import re

    from docx import Document

    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    original = documento_con_problemas()
    r = cliente.post("/corregir/revision", files={"archivo": ("malo.docx", original, DOCX)})
    assert r.status_code == 200
    assert 'action="/corregir/descargar"' in r.text
    assert 'name="alt_1"' in r.text and "Vista previa de la imagen 1" in r.text
    assert re.search(r'name="original" value="([^"]+)"', r.text).group(1) == base64.b64encode(original).decode()

    r = cliente.post(
        "/corregir/descargar",
        data={"original": base64.b64encode(original).decode(), "nombre": "malo.docx", "alt_1": "Logo de la entidad",
              "alt_2": "", "alt_tipo_2": "decorativa", "titulo": "Informe de gestión 2026"},
    )
    assert r.status_code == 200
    doc = Document(io.BytesIO(r.content))
    assert doc.core_properties.title == "Informe de gestión 2026"
    assert doc.element.body.xpath(".//wp:docPr")[0].get("descr") == "Logo de la entidad"
    assert r.headers["x-cumple-aa"] == "si"


def test_descargar_sin_original():
    r = cliente.post("/corregir/descargar", data={"original": "%%%"})
    assert r.status_code == 400


def test_descarga_con_sugerencias_desmarcadas(monkeypatch):
    import base64
    import io

    from docx import Document
    from test_corrector import documento_sin_formato, niveles

    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    original = documento_sin_formato()
    r = cliente.post("/corregir/revision", files={"archivo": ("plan.docx", original, DOCX)})
    assert 'name="opcion_titulo-0"' in r.text and "Aceptar sugerencias y ver el Word corregido" in r.text
    r = cliente.post(
        "/corregir/descargar",
        data={"original": base64.b64encode(original).decode(), "nombre": "plan.docx",
              "opcion_titulo-0": "1", "opcion_titulo-2": "no", "fragmento_titulo-0": "Plan de acción 2027"},
    )
    assert r.status_code == 200
    assert niveles(r.content) == [(1, "Plan de acción 2027")]
    Document(io.BytesIO(r.content))


def test_aceptar_sin_cambiar_nada_entrega_lo_prometido(monkeypatch):
    """Enviar el formulario tal como llega (un solo clic) produce el puntaje que la pantalla promete."""
    import re

    import lxml.html
    from test_corrector import documento_sin_formato

    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    original = documento_sin_formato()
    r = cliente.post("/corregir/revision", files={"archivo": ("plan.docx", original, DOCX)})
    prometido = re.search(r"Puntaje \(de 100\)</th><td>\d+</td><td><strong>(\d+)</strong>", r.text).group(1)
    formulario = lxml.html.fromstring(r.text).forms[0]
    campos = dict(formulario.form_values())
    assert formulario.action == "/corregir/descargar"
    r = cliente.post("/corregir/descargar", data=campos)
    assert r.status_code == 200
    assert r.headers["x-puntaje-despues"] == prometido


def test_informe_trae_botones_para_arreglar(monkeypatch):
    import lxml.html
    from test_corrector import documento_sin_formato

    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    r = cliente.post("/revisar/informe", files={"archivo": ("plan.docx", documento_sin_formato(), DOCX)})
    assert "Corregir todo" in r.text and "aplicar estilos de título estándar" in r.text
    formulario = lxml.html.fromstring(r.text).get_element_by_id("corregir")
    r = cliente.post(formulario.action, data=dict(formulario.form_values()))
    assert r.status_code == 200
    assert "Aceptar sugerencias y ver el Word corregido" in r.text
    assert 'name="opcion_titulo-0"' in r.text


def test_vista_previa_antes_de_descargar(monkeypatch):
    import lxml.html
    from test_corrector import documento_sin_formato

    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    original = documento_sin_formato()
    r = cliente.post("/corregir/revision", files={"archivo": ("plan.docx", original, DOCX)})
    formulario = lxml.html.fromstring(r.text).forms[0]
    campos = dict(formulario.form_values())
    r = cliente.post("/corregir/vista-previa", data=campos)
    assert r.status_code == 200
    pagina = lxml.html.fromstring(r.text)
    # Los títulos del documento aparecen marcados y bajados de nivel para no romper la página.
    assert [h.text_content() for h in pagina.xpath("//div[@class='hoja']//h3")][0] == "Título 1 Plan de acción 2027"
    assert "Título 1: Plan de acción 2027" in r.text
    # Descargar desde la vista previa entrega lo mismo que se vio.
    descarga = pagina.forms[0]
    assert descarga.action == "/corregir/descargar"
    r2 = cliente.post(descarga.action, data=dict(descarga.form_values()))
    assert r2.status_code == 200 and r2.content[:2] == b"PK"


def test_vista_previa_limpia_enlaces_peligrosos():
    from docx import Document
    from fabrica import _enlace, a_bytes
    from revisor.informe import vista_previa_documento

    doc = Document()
    _enlace(doc.add_paragraph("Ver "), "javascript:alert(1)", "esto")
    html, _ = vista_previa_documento(a_bytes(doc))
    assert "javascript:" not in html


def _campos_formulario(html_texto: str, accion: str = "/corregir/descargar") -> dict:
    from lxml import html as lh

    form = lh.fromstring(html_texto).xpath(f"//form[@action='{accion}']")[0]
    campos = {}
    for el in form.xpath(".//input|.//select|.//textarea"):
        n = el.get("name")
        if not n:
            continue
        if el.tag == "input" and el.get("type") == "radio":
            if el.get("checked") is not None:
                campos[n] = el.get("value")
        elif el.tag == "select":
            sel = el.xpath("./option[@selected]") or el.xpath("./option")
            campos[n] = sel[0].get("value")
        elif el.tag == "textarea":
            campos[n] = el.text or ""
        else:
            campos[n] = el.get("value") or ""
    return campos


def test_flujo_pdf_revision_vista_previa_y_descarga():
    from fabrica_pdf import pdf_sin_etiquetas

    r = cliente.post("/corregir/revision", files={"archivo": ("informe.pdf", pdf_sin_etiquetas(), "application/pdf")})
    assert r.status_code == 200
    assert "Aceptar sugerencias y ver el PDF corregido" in r.text
    campos = _campos_formulario(r.text)
    assert any(k.startswith("alt_") for k in campos)
    vista = cliente.post("/corregir/vista-previa", data=campos)
    assert vista.status_code == 200
    assert "Descargar PDF (informe-accesible.pdf)" in vista.text
    assert 'class="pagina"' in vista.text and "Así lo lee un lector de pantalla" in vista.text
    descarga = cliente.post("/corregir/descargar", data=campos)
    assert descarga.status_code == 200
    assert descarga.headers["content-type"] == "application/pdf"
    assert descarga.headers["x-cumple-aa"] == "si"
    assert descarga.content.startswith(b"%PDF")


def test_corregir_pdf_directo():
    from fabrica_pdf import pdf_etiquetado_con_problemas

    r = cliente.post("/corregir", files={"archivo": ("malo.pdf", pdf_etiquetado_con_problemas(), "application/pdf")},
                     data={"usar_ia": "false"})
    assert r.status_code == 200
    assert r.headers["content-type"] == "application/pdf"
    assert int(r.headers["x-puntaje-despues"]) > int(r.headers["x-puntaje-antes"])


def test_limite_de_100_mb():
    from revisor.api import TAMANO_MAXIMO

    assert TAMANO_MAXIMO == 100 * 1024 * 1024
    r = cliente.post("/revisar", files={"archivo": ("grande.pdf", b"%PDF-1.7\n" + b"0" * TAMANO_MAXIMO, "application/pdf")})
    assert r.status_code == 413
    assert "100 MB" in r.json()["detail"]
