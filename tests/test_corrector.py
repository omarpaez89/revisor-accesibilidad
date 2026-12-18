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


def test_sin_ia_texto_provisional_segun_la_seccion():
    _, r = corregir_docx(documento_con_problemas(), generador=None)
    assert "imagen-sin-alt" not in reglas(r.despues)
    assert {p.origen for p in r.imagenes} == {"contexto"}
    assert r.imagenes[0].alt_propuesto == "Imagen ilustrativa de «Informe de gestión»"
    assert not r.ia_disponible


def test_sin_ia_ni_seccion_la_imagen_queda_pendiente():
    doc = Document()
    idioma(doc, "es-CO")
    doc.add_paragraph().add_run().add_picture(io.BytesIO(png()))
    doc.add_paragraph(TEXTO)
    _, r = corregir_docx(a_bytes(doc), generador=None, sugerencias="ninguna")
    assert [p.origen for p in r.imagenes] == ["pendiente"]
    assert "imagen-sin-alt" in reglas(r.despues)


def test_leyenda_como_texto_alternativo():
    doc = Document()
    idioma(doc, "es-CO")
    doc.add_paragraph().add_run().add_picture(io.BytesIO(png()))
    doc.add_paragraph("Figura 1. Mapa de las sedes de la entidad en Bogotá")
    _, r = corregir_docx(a_bytes(doc), generador=None)
    assert r.imagenes[0].origen == "leyenda"
    assert r.imagenes[0].alt_propuesto == "Mapa de las sedes de la entidad en Bogotá"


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


# ---------------------------------------------------------------------------
# Sugerencias para aceptar
# ---------------------------------------------------------------------------


def documento_sin_formato() -> bytes:
    """Documento sin estilos ni negritas: los títulos son solo líneas cortas."""
    doc = Document()
    idioma(doc, "es-CO")
    doc.core_properties.title = "Plan"
    for t in ["Plan de acción 2027", TEXTO, "1. Introducción", TEXTO, "Objetivos", TEXTO, "", "", "", "", "Atentamente,", "Ana Pérez"]:
        doc.add_paragraph(t)
    return a_bytes(doc)


def test_sugiere_titulos_si_no_hay_ninguno():
    datos, r = corregir_docx(documento_sin_formato(), generador=None)
    titulos = [s for s in r.sugerencias if s.tipo == "titulo"]
    assert [(s.fragmento, s.nivel) for s in titulos] == [
        ("Plan de acción 2027", 1), ("1. Introducción", 1), ("Objetivos", 2)
    ]
    assert all(s.aplicada for s in titulos)
    assert niveles(datos) == [(1, "Plan de acción 2027"), (1, "1. Introducción"), (2, "Objetivos")]
    assert "sin-encabezados" not in reglas(r.despues)
    assert "lista-manual" not in reglas(r.despues)  # «1. Introducción» no se volvió lista
    vacios = next(s for s in r.sugerencias if s.tipo == "parrafos-vacios")
    assert not vacios.recomendada and not vacios.aplicada


def test_solo_se_aplica_lo_aceptado():
    from revisor.sugerencias import Aceptacion

    datos, r = corregir_docx(
        documento_sin_formato(),
        generador=None,
        sugerencias={
            "titulo-0": Aceptacion(nivel=1, fragmento="Plan de acción 2027"),
            "titulo-4": Aceptacion(nivel=3, fragmento="Objetivos"),  # nivel editado: se normaliza la jerarquía
            "parrafos-vacios": Aceptacion(),
        },
    )
    assert niveles(datos) == [(1, "Plan de acción 2027"), (2, "Objetivos")]
    assert "parrafos-vacios-repetidos" not in reglas(r.despues)


def test_aceptacion_no_se_aplica_si_el_parrafo_cambio():
    from revisor.sugerencias import Aceptacion

    datos, _ = corregir_docx(
        documento_sin_formato(), generador=None, sugerencias={"titulo-1": Aceptacion(nivel=1, fragmento="Otro texto")}
    )
    assert niveles(datos) == []


def test_sugerencias_con_ia():
    class IAEstructura(IAFalsa):
        def estructurar(self, parrafos, idioma):
            self.recibidos = parrafos
            return [(0, 1), (4, 2)]

        def textos_enlace(self, enlaces, idioma):
            return {i: "sitio web del MinTIC" for i, *_ in enlaces}

    ia = IAEstructura()
    datos, r = corregir_docx(documento_sin_formato(), generador=ia)
    assert [s.fragmento for s in r.sugerencias if s.tipo == "titulo"] == ["Plan de acción 2027", "Objetivos"]
    assert {s.origen for s in r.sugerencias if s.tipo == "titulo"} == {"ia"}
    assert ia.recibidos[0] == (0, "Plan de acción 2027")

    _, r2 = corregir_docx(documento_con_problemas(), generador=ia)
    enlace = next(s for s in r2.sugerencias if s.tipo == "enlace")
    assert enlace.valor == "sitio web del MinTIC" and enlace.aplicada
    assert "enlace-generico" not in reglas(r2.despues)


def test_titulo_de_tabla_sugerido():
    doc = Document()
    idioma(doc, "es-CO")
    doc.add_heading("Metas", level=1)
    tabla = doc.add_table(rows=2, cols=2)
    tabla.cell(0, 0).text, tabla.cell(0, 1).text = "Programa", "Meta"
    _, r = corregir_docx(a_bytes(doc), generador=None)
    s = next(s for s in r.sugerencias if s.tipo == "tabla-titulo")
    assert s.valor == "Tabla 1: Programa, Meta" and s.aplicada
    assert "tabla-sin-descripcion" not in reglas(r.despues)


def test_sin_sugerencias():
    _, r = corregir_docx(documento_sin_formato(), generador=None, sugerencias="ninguna")
    assert "sin-encabezados" in reglas(r.despues)
    assert not any(s.aplicada for s in r.sugerencias)


def test_titulos_numerados_con_lista_de_word():
    """Como el documento real de Omar: cada sección es un elemento de lista numerada seguido de un párrafo."""
    doc = Document()
    idioma(doc, "es-CO")
    for t in ["Reportes gemológicos", "Investigación e Innovación"]:
        doc.add_paragraph(t, style="List Number")
        doc.add_paragraph(TEXTO)
    datos, r = corregir_docx(a_bytes(doc), generador=None)
    assert niveles(datos) == [(1, "Reportes gemológicos"), (1, "Investigación e Innovación")]
    assert "sin-encabezados" not in reglas(r.despues)


def test_plan_b_insertar_titulo():
    doc = Document()
    idioma(doc, "es-CO")
    doc.core_properties.title = "Servicios del laboratorio"
    doc.add_paragraph(TEXTO)
    datos, r = corregir_docx(a_bytes(doc), generador=None)
    s = next(s for s in r.sugerencias if s.regla == "sin-encabezados")
    assert s.tipo == "insertar-titulo" and s.aplicada
    assert niveles(datos) == [(1, "Servicios del laboratorio")]


def test_todo_hallazgo_tiene_correccion_o_sugerencia():
    """Documento con todos los problemas que detecta el revisor: nada queda sin propuesta."""
    from docx.enum.text import WD_BREAK  # noqa: F401

    doc = Document(io.BytesIO(documento_con_problemas()))
    # título muy largo
    doc.add_heading("Este título es demasiado largo. " + "Sigue con texto que en realidad es un párrafo normal " * 3, level=2)
    # tabla de diseño, encabezado vacío y anidada
    doc.add_table(rows=1, cols=2).cell(0, 0).text = "solo una fila"
    t = doc.add_table(rows=2, cols=2)
    t.cell(0, 1).text = "Valor"
    t.cell(1, 0).add_table(rows=2, cols=2)
    # enlace con URL larga
    from fabrica import _enlace
    url = "https://www.mintic.gov.co/portal/715/articles-162625_recurso_1.pdf"
    _enlace(doc.add_paragraph("Consulte "), url, url)
    # imagen con texto alternativo muy largo
    forma = doc.add_paragraph().add_run().add_picture(io.BytesIO(png()))
    forma._inline.docPr.set("descr", "Una gráfica de barras con datos. " + "Más detalle de la gráfica " * 12)
    datos = a_bytes(doc)

    _, r = corregir_docx(datos, generador=IAFalsa(), sugerencias="ninguna")
    cubiertas = {s.regla for s in r.sugerencias}
    sin_propuesta = {h.regla for h in r.despues.hallazgos} - cubiertas
    assert sin_propuesta == set(), sin_propuesta

    # Aceptando todas, incluso las no recomendadas, solo queda lo que no se puede deducir.
    from revisor.sugerencias import Aceptacion
    todas = {s.id: Aceptacion(valor=s.valor, nivel=s.nivel, fragmento=s.fragmento) for s in r.sugerencias}
    datos2, r2 = corregir_docx(datos, generador=IAFalsa(), sugerencias=todas)
    assert r2.despues.cumple_aa
    assert {h.regla for h in r2.despues.hallazgos} <= {"tabla-sin-descripcion"}, [h.regla for h in r2.despues.hallazgos]
    Document(io.BytesIO(datos2))
