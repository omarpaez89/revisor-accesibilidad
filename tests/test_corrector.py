import io
import json
from types import SimpleNamespace

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from fabrica import TEXTO, a_bytes, documento_accesible, documento_con_problemas, idioma, png
from revisor.corrector import AltRevisado, corregir_docx
from revisor.ia import DescripcionIA, GeneradorClaude
from revisor.motor import Estilos, _parrafos_fuera_de_tablas, _texto, nivel_encabezado


class IAFalsa:
    modelo = "ia-falsa"

    def __init__(self, texto="Gráfica de barras con el presupuesto ejecutado por año.", decorativa=False):
        self.texto, self.decorativa, self.llamadas = texto, decorativa, []

    def describir(self, imagen, tipo_mime, contexto, idioma):
        self.llamadas.append((tipo_mime, contexto, idioma))
        return DescripcionIA(self.texto, self.decorativa, self.modelo)


def reglas(informe):
    return {h.regla for h in informe.hallazgos}


def niveles(datos):
    doc = Document(io.BytesIO(datos))
    estilos = Estilos(doc)
    return [
        (nivel_encabezado(p, estilos), _texto(p).strip())
        for p in _parrafos_fuera_de_tablas(doc.element.body)
        if nivel_encabezado(p, estilos) is not None
    ]


def test_documento_con_problemas_queda_sin_errores():
    ia = IAFalsa()
    datos, r = corregir_docx(documento_con_problemas(), "malo.docx", generador=ia)
    assert not r.antes.cumple_aa
    assert r.despues.cumple_aa, [h.regla for h in r.despues.hallazgos if h.severidad.value == "error"]
    assert r.despues.puntaje > r.antes.puntaje + 50
    corregidas = {"metadatos-sin-titulo", "idioma-no-coincide", "sin-encabezados", "titulo-falso", "lista-manual",
                  "contraste-insuficiente", "imagen-sin-alt", "imagen-alt-generico", "tabla-sin-encabezado"}
    assert not corregidas & reglas(r.despues)
    assert r.archivo_corregido == "malo-accesible.docx"
    assert len(ia.llamadas) == 2 and ia.llamadas[0][0] == "image/png" and ia.llamadas[0][2] == "es-CO"
    assert all(p.origen == "ia" for p in r.imagenes)

    doc = Document(io.BytesIO(datos))
    assert doc.core_properties.title == "Informe de gestión"
    textos = [p.text for p in doc.paragraphs]
    assert "primer punto escrito a mano" in textos  # sin el guion escrito a mano
    assert niveles(datos) == [(1, "Informe de gestión")]


def test_sin_ia_las_imagenes_quedan_pendientes():
    _, r = corregir_docx(documento_con_problemas(), generador=None)
    assert "imagen-sin-alt" in reglas(r.despues)
    assert {p.origen for p in r.imagenes} == {"pendiente"}
    assert not r.ia_disponible


def test_textos_revisados_por_persona_tienen_prioridad():
    ia = IAFalsa()
    datos, r = corregir_docx(
        documento_con_problemas(),
        generador=ia,
        alt_revisados={1: AltRevisado("Logo de la entidad"), 2: AltRevisado("", decorativa=True)},
    )
    assert ia.llamadas == []
    doc = Document(io.BytesIO(datos))
    doc_prs = doc.element.body.xpath(".//wp:docPr")
    assert doc_prs[0].get("descr") == "Logo de la entidad"
    assert doc_prs[1].get("descr") == ""
    assert "decorative" in doc_prs[1].xml
    assert "imagen-sin-alt" not in reglas(r.despues)


def test_documento_accesible_no_cambia():
    _, r = corregir_docx(documento_accesible(), generador=IAFalsa())
    assert r.cambios == []
    assert r.despues.puntaje == r.antes.puntaje


def test_corregir_dos_veces_no_cambia_nada_mas():
    datos, _ = corregir_docx(documento_con_problemas(), generador=IAFalsa())
    _, r2 = corregir_docx(datos, generador=IAFalsa())
    assert r2.cambios == []


def test_jerarquia_de_titulos():
    doc = Document()
    idioma(doc, "es-CO")
    doc.core_properties.title = "Prueba"
    doc.add_heading("Capítulo", level=2)  # no empieza en 1
    doc.add_paragraph(TEXTO)
    doc.add_heading("Sección", level=4)  # salta niveles
    doc.add_paragraph(TEXTO)
    doc.add_heading("Otra sección", level=4)
    doc.add_heading("", level=1)  # vacío
    datos, r = corregir_docx(a_bytes(doc), generador=None)
    assert niveles(datos) == [(1, "Capítulo"), (2, "Sección"), (2, "Otra sección")]
    assert not {"encabezado-no-inicia-en-1", "encabezado-salta-nivel", "encabezado-vacio"} & reglas(r.despues)


def test_titulos_falsos_por_tamano():
    doc = Document()
    idioma(doc, "es-CO")
    for texto, tam in [("Informe anual", 20), ("Resultados", 14), ("Metas cumplidas", 14)]:
        run = doc.add_paragraph().add_run(texto)
        run.bold = True
        run.font.size = Pt(tam)
        doc.add_paragraph(TEXTO)
    datos, r = corregir_docx(a_bytes(doc), generador=None)
    assert niveles(datos) == [(1, "Informe anual"), (2, "Resultados"), (2, "Metas cumplidas")]
    assert sum(c.revisar for c in r.cambios if c.categoria == "Estructura") == 3


def test_lista_numerada_manual():
    doc = Document()
    idioma(doc, "es-CO")
    doc.add_paragraph(TEXTO)
    for t in ["1. Revisar el presupuesto", "2. Publicar el informe", "3. Rendir cuentas"]:
        doc.add_paragraph(t)
    doc.add_paragraph(TEXTO)
    datos, r = corregir_docx(a_bytes(doc), generador=None)
    doc2 = Document(io.BytesIO(datos))
    items = [p for p in doc2.paragraphs if p._p.pPr is not None and p._p.pPr.numPr is not None]
    assert [p.text for p in items] == ["Revisar el presupuesto", "Publicar el informe", "Rendir cuentas"]
    assert len({p._p.pPr.numPr.numId.val for p in items}) == 1
    assert "lista-manual" not in reglas(r.despues)


def test_lista_en_documento_sin_numeracion():
    doc = Document()
    idioma(doc, "es-CO")
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    for rid, rel in list(doc.part.rels.items()):
        if rel.reltype == RT.NUMBERING:
            doc.part.drop_rel(rid)
    doc.add_paragraph("• uno")
    doc.add_paragraph("• dos")
    datos, r = corregir_docx(a_bytes(doc), generador=None)
    assert "lista-manual" not in reglas(r.despues)
    Document(io.BytesIO(datos))  # se puede volver a abrir


def test_contraste_en_estilo_de_plantilla():
    doc = Document()
    idioma(doc, "es-CO")
    doc.add_heading("Programas", level=1)
    doc.add_heading("Detalle", level=2)  # azul 4F81BD de la plantilla: 3.8:1
    resaltado = doc.add_paragraph().add_run("Texto blanco sobre amarillo")
    resaltado.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    resaltado.font.highlight_color = 7  # amarillo
    datos, r = corregir_docx(a_bytes(doc), generador=None)
    assert "contraste-insuficiente" not in reglas(r.despues)
    assert any("estilo" in c.descripcion for c in r.cambios if c.categoria == "Contraste")


def test_fragmentos_en_otro_idioma():
    doc = Document()
    idioma(doc, "es-CO")
    doc.add_paragraph(TEXTO)
    run = doc.add_paragraph().add_run(TEXTO)
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "en-US")
    run._r.get_or_add_rPr().append(lang)
    _, r = corregir_docx(a_bytes(doc), generador=None)
    assert "idioma-fragmentos-mezclados" not in reglas(r.despues)


def test_leyenda_de_tabla():
    doc = Document()
    idioma(doc, "es-CO")
    doc.add_paragraph("Tabla 1. Metas por programa")
    tabla = doc.add_table(rows=2, cols=2)
    tabla.cell(0, 0).text, tabla.cell(0, 1).text = "Programa", "Meta"
    datos, r = corregir_docx(a_bytes(doc), generador=None)
    assert not {"tabla-sin-encabezado", "tabla-sin-descripcion"} & reglas(r.despues)


def test_generador_claude_arma_la_peticion():
    peticiones = []

    class Mensajes:
        def create(self, **kw):
            peticiones.append(kw)
            texto = json.dumps({"decorativa": False, "texto_alternativo": "Logo del Ministerio con su nombre."})
            return SimpleNamespace(stop_reason="end_turn", model=kw["model"], content=[SimpleNamespace(type="text", text=texto)])

    cliente = SimpleNamespace(beta=SimpleNamespace(messages=Mensajes()))
    g = GeneradorClaude(modelo="claude-opus-5-5", cliente=cliente)
    d = g.describir(png(), "image/png", "Ministerio de prueba", "es-CO")
    assert d.texto == "Logo del Ministerio con su nombre." and not d.decorativa
    kw = peticiones[0]
    assert kw["model"] == "claude-opus-5-5"
    assert kw["messages"][0]["content"][0]["source"]["media_type"] == "image/png"
    assert kw["output_config"]["format"]["type"] == "json_schema"
    assert "español" in kw["system"]


def test_generador_claude_tolera_rechazo():
    class Mensajes:
        def create(self, **kw):
            return SimpleNamespace(stop_reason="refusal", model="x", content=[])

    g = GeneradorClaude(cliente=SimpleNamespace(beta=SimpleNamespace(messages=Mensajes())))
    assert g.describir(png(), "image/png", "", "es") is None
