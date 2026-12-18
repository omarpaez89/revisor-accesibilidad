"""Corrección automática de accesibilidad para documentos Word (.docx).

Aplica las correcciones que se pueden hacer sin juicio humano, propone con IA
el texto alternativo de las imágenes y devuelve el documento corregido junto con
el informe de antes y después. Cada cambio queda registrado; los que dependen de
una heurística (por ejemplo, convertir un párrafo en negrita en título) se marcan
para que una persona los confirme.
"""

from __future__ import annotations

import colorsys
import io
import re
from collections import defaultdict
from dataclasses import dataclass
from pathlib import PurePath
from typing import BinaryIO

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from .contraste import RESALTADOS, color_automatico, luminancia, minimo_requerido, normalizar_hex, razon_contraste
from .ia import GeneradorAlt, generador_por_defecto
from . import sugerencias as sug
from .modelos import Cambio, PropuestaAlt, ResultadoCorreccion
from .sugerencias import Aceptacion
from .motor import (
    NS,
    W,
    _RE_ALT_ARCHIVO,
    _RE_ALT_AUTOMATICO,
    _RE_ALT_GENERICO,
    _RE_LISTA_MANUAL,
    _RE_NIVEL,
    _TITULOS_GENERICOS,
    DocumentoInvalido,
    Estilos,
    _activo,
    _contexto_cercano,
    _fondo,
    _idioma_probable,
    _parece_titulo,
    _parrafos_cuerpo,
    _parrafos_fuera_de_tablas,
    _pstyle,
    _recortar,
    _runs_con_texto,
    _tamano_pt,
    _texto,
    _xp,
    Contexto,
    nivel_encabezado,
    revisar_docx,
)

IDIOMA_POR_DEFECTO = "es-CO"
_CODIGOS = {"es": "es-CO", "en": "en-US"}
_URI_DECORATIVA = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"
_NS_DECORATIVA = "http://schemas.microsoft.com/office/drawing/2017/decorative"

_POR_DEFECTO = object()


@dataclass
class AltRevisado:
    """Texto alternativo confirmado por una persona en la pantalla de revisión."""

    texto: str
    decorativa: bool = False


class _Registro:
    def __init__(self):
        self.cambios: list[Cambio] = []

    def __call__(self, categoria: str, criterio: str, descripcion: str, detalle: str | None = None, revisar: bool = False):
        self.cambios.append(
            Cambio(categoria=categoria, criterio=criterio, descripcion=descripcion, detalle=detalle, revisar=revisar)
        )


# ---------------------------------------------------------------------------
# Idioma
# ---------------------------------------------------------------------------


def _rpr_por_defecto(documento):
    raiz = documento.styles.element
    defaults = raiz.find(qn("w:docDefaults"))
    if defaults is None:
        defaults = OxmlElement("w:docDefaults")
        raiz.insert(0, defaults)
    rpr_default = defaults.find(qn("w:rPrDefault"))
    if rpr_default is None:
        rpr_default = OxmlElement("w:rPrDefault")
        defaults.insert(0, rpr_default)
    rpr = rpr_default.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        rpr_default.append(rpr)
    return rpr


# Elementos de w:rPr que van después de w:lang según el esquema.
_DESPUES_DE_LANG = ("eastAsianLayout", "specVanish", "oMath")


def _insertar_en_rpr(rpr, nuevo) -> None:
    for etiqueta in _DESPUES_DE_LANG:
        siguiente = rpr.find(W + etiqueta)
        if siguiente is not None:
            siguiente.addprevious(nuevo)
            return
    rpr.append(nuevo)


def corregir_idioma(documento, cuerpo, registro: _Registro, idioma: str | None) -> str:
    estilos = Estilos(documento)
    parrafo_vacio = etree.fromstring(f'<w:p xmlns:w="{NS["w"]}"/>')
    lang_el = estilos.prop_texto(None, parrafo_vacio, "lang")
    declarado = lang_el.get(W + "val") if lang_el is not None else None
    texto = " ".join(_texto(p) for p in _parrafos_cuerpo(cuerpo))
    probable = _idioma_probable(texto)

    if idioma:
        objetivo = idioma
    elif probable:
        objetivo = declarado if (declarado and declarado.lower().startswith(probable)) else _CODIGOS[probable]
    else:
        objetivo = declarado or IDIOMA_POR_DEFECTO
    principal = objetivo[:2].lower()

    if not declarado or declarado != objetivo:
        rpr = _rpr_por_defecto(documento)
        lang = rpr.find(W + "lang")
        if lang is None:
            lang = OxmlElement("w:lang")
            _insertar_en_rpr(rpr, lang)
        lang.set(W + "val", objetivo)
        # Los estilos también pueden declarar idioma (p. ej. «Normal» en inglés): se alinean.
        for el in _xp(documento.styles.element, ".//w:style//w:lang[@w:val]"):
            if not el.get(W + "val").lower().startswith(principal):
                el.set(W + "val", objetivo)
        registro(
            "Idioma",
            "3.1.1",
            f"Se estableció «{objetivo}» como idioma del documento.",
            f"Antes: {declarado or 'sin definir'}.",
        )

    # Fragmentos marcados en otro idioma (típico al copiar y pegar). Solo se corrigen si son
    # muchos: unas pocas frases en otro idioma pueden estar bien marcadas a propósito.
    if probable and probable == principal:
        marcados = []
        total = 0
        for parrafo in _parrafos_cuerpo(cuerpo):
            for run, t in _runs_con_texto(parrafo):
                total += len(t.split())
                el = next(iter(_xp(run, "w:rPr/w:lang[@w:val]")), None)
                if el is not None and not el.get(W + "val").lower().startswith(principal):
                    marcados.append((el, len(t.split())))
        otras = sum(n for _, n in marcados)
        if total and otras / total > 0.10:
            for el, _ in marcados:
                el.set(W + "val", objetivo)
            registro(
                "Idioma",
                "3.1.1",
                f"Se cambió a «{objetivo}» el idioma de {len(marcados)} fragmento(s) marcados en otro idioma.",
                f"Eran el {round(100 * otras / total)} % del texto. Si alguna frase sí estaba en otro idioma, vuelve a marcarla.",
                revisar=True,
            )
    return objetivo


# ---------------------------------------------------------------------------
# Títulos
# ---------------------------------------------------------------------------

_TAMANOS_TITULO = {1: 32, 2: 26, 3: 24}  # medios puntos


def _estilo_titulo(documento, nivel: int) -> str:
    """styleId del estilo de título del nivel pedido; lo crea si el documento no lo tiene."""
    raiz = documento.styles.element
    candidatos = []
    for s in _xp(raiz, "w:style[@w:type='paragraph']"):
        nombre = (next(iter(_xp(s, "w:name/@w:val")), "") or "").strip()
        m = _RE_NIVEL.match(nombre)
        if m and int(m.group(2)) == nivel:
            prioridad = 0 if nombre.lower() == f"heading {nivel}" else 1
            candidatos.append((prioridad, s.get(W + "styleId")))
    if candidatos:
        return sorted(candidatos)[0][1]

    ids = {s.get(W + "styleId") for s in _xp(raiz, "w:style")}
    style_id = f"Heading{nivel}"
    while style_id in ids:
        style_id += "x"
    normal = next(iter(_xp(raiz, "w:style[@w:type='paragraph'][@w:default='1' or @w:default='true']/@w:styleId")), None)
    base = f'<w:basedOn w:val="{normal}"/><w:next w:val="{normal}"/>' if normal else ""
    tam = _TAMANOS_TITULO.get(nivel, 22)
    estilo = etree.fromstring(
        f'<w:style xmlns:w="{NS["w"]}" w:type="paragraph" w:styleId="{style_id}">'
        f'<w:name w:val="heading {nivel}"/>{base}<w:uiPriority w:val="9"/><w:qFormat/>'
        f'<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="80"/>'
        f'<w:outlineLvl w:val="{nivel - 1}"/></w:pPr>'
        f'<w:rPr><w:b/><w:bCs/><w:sz w:val="{tam}"/><w:szCs w:val="{tam}"/></w:rPr>'
        "</w:style>"
    )
    raiz.append(estilo)
    return style_id


def _poner_estilo(parrafo, style_id: str | None) -> None:
    ppr = parrafo.get_or_add_pPr()
    ppr.style = style_id
    for el in ppr.findall(W + "outlineLvl"):
        ppr.remove(el)


# Elementos de w:pPr que van después de w:outlineLvl según el esquema.
_DESPUES_DE_OUTLINE = ("divId", "cnfStyle", "rPr", "sectPr", "pPrChange")


def _poner_nivel_esquema(parrafo, valor: int) -> None:
    ppr = parrafo.get_or_add_pPr()
    for el in ppr.findall(W + "outlineLvl"):
        ppr.remove(el)
    lvl = OxmlElement("w:outlineLvl")
    lvl.set(qn("w:val"), str(valor))
    for etiqueta in _DESPUES_DE_OUTLINE:
        siguiente = ppr.find(W + etiqueta)
        if siguiente is not None:
            siguiente.addprevious(lvl)
            return
    ppr.append(lvl)


def corregir_titulos(documento, cuerpo, registro: _Registro) -> set:
    """Encabezados vacíos, títulos falsos y saltos de nivel. Devuelve los párrafos convertidos en título."""
    estilos = Estilos(documento)
    convertidos = set()

    # 1. Encabezados vacíos: pasan a texto normal.
    vacios = 0
    for parrafo in _parrafos_fuera_de_tablas(cuerpo):
        if nivel_encabezado(parrafo, estilos) is not None and not _texto(parrafo).strip():
            if not _xp(parrafo, ".//w:drawing | .//w:pict | .//w:br[@w:type='page'] | .//w:sectPr"):
                _poner_estilo(parrafo, None)
                if nivel_encabezado(parrafo, estilos) is not None:  # el estilo por defecto tiene nivel de esquema
                    _poner_nivel_esquema(parrafo, 9)  # 9 = texto independiente
                vacios += 1
    if vacios:
        registro("Estructura", "2.4.6", f"{vacios} encabezado(s) vacío(s) pasaron a estilo de texto normal.")

    # 2. Títulos falsos (párrafos cortos en negrita o letra grande sin estilo de título).
    falsos = []
    for parrafo in _parrafos_fuera_de_tablas(cuerpo):
        limpio = _texto(parrafo).strip()
        if not limpio or nivel_encabezado(parrafo, estilos) is not None:
            continue
        if _RE_LISTA_MANUAL.match(_texto(parrafo)):
            continue
        if _parece_titulo(parrafo, limpio, estilos):
            runs = [r for r, _ in _runs_con_texto(parrafo)]
            tamano = max(_tamano_pt(estilos, r, parrafo) for r in runs)
            falsos.append((parrafo, limpio, tamano))
    if falsos:
        # El tamaño de letra más grande es nivel 1, el siguiente nivel 2... (máximo nivel 3).
        tamanos = sorted({t for _, _, t in falsos}, reverse=True)
        hay_titulos = any(nivel_encabezado(p, estilos) is not None for p in _parrafos_fuera_de_tablas(cuerpo))
        desplazamiento = 1 if hay_titulos else 0
        for parrafo, limpio, tamano in falsos:
            nivel = min(3, tamanos.index(tamano) + 1 + desplazamiento)
            _poner_estilo(parrafo, _estilo_titulo(documento, nivel))
            convertidos.add(parrafo)
            registro(
                "Estructura",
                "1.3.1",
                f"Se aplicó el estilo «Título {nivel}» a un párrafo que parecía título.",
                f"«{_recortar(limpio)}»",
                revisar=True,
            )
        estilos = Estilos(documento)

    corregir_jerarquia(documento, cuerpo, registro)
    return convertidos


def corregir_jerarquia(documento, cuerpo, registro: _Registro) -> None:
    """El primer título es nivel 1 y no se saltan niveles."""
    estilos = Estilos(documento)
    pila: list[tuple[int, int]] = []  # (nivel original, nivel nuevo)
    for parrafo in _parrafos_fuera_de_tablas(cuerpo):
        nivel = nivel_encabezado(parrafo, estilos)
        if nivel is None or not _texto(parrafo).strip():
            continue
        while pila and pila[-1][0] >= nivel:
            pila.pop()
        nuevo = pila[-1][1] + 1 if pila else 1
        nuevo = min(nuevo, nivel)
        pila.append((nivel, nuevo))
        if nuevo != nivel:
            nombre = estilos.nombre(_pstyle(parrafo)).strip()
            if _RE_NIVEL.match(nombre):
                _poner_estilo(parrafo, _estilo_titulo(documento, nuevo))
                estilos = Estilos(documento)
            else:  # el nivel viene de un estilo propio con nivel de esquema: se corrige solo el nivel
                _poner_nivel_esquema(parrafo, nuevo - 1)
            registro(
                "Estructura",
                "1.3.1",
                f"Un título pasó del nivel {nivel} al nivel {nuevo} para no saltar niveles.",
                f"«{_recortar(_texto(parrafo).strip())}»",
            )


# ---------------------------------------------------------------------------
# Listas escritas a mano
# ---------------------------------------------------------------------------


def _formato_lista(marca: str) -> tuple[str, str, int]:
    """(numFmt, lvlText, inicio) a partir de la marca escrita a mano."""
    marca = marca.strip()
    m = re.match(r"^(\d{1,2})([\.\)])$", marca)
    if m:
        return "decimal", "%1" + m.group(2), int(m.group(1))
    m = re.match(r"^([a-z])\)$", marca)
    if m:
        return "lowerLetter", "%1)", ord(m.group(1)) - ord("a") + 1
    return "bullet", "•", 1


def _numeracion(documento):
    """Elemento w:numbering del documento; crea numbering.xml si no existe (python-docx no lo hace)."""
    from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
    from docx.opc.packuri import PackURI
    from docx.oxml import parse_xml
    from docx.parts.numbering import NumberingPart

    parte = documento.part
    try:
        return parte.part_related_by(RT.NUMBERING).element
    except KeyError:
        elemento = parse_xml(f'<w:numbering xmlns:w="{NS["w"]}"/>')
        nueva = NumberingPart(PackURI("/word/numbering.xml"), CT.WML_NUMBERING, elemento, parte.package)
        parte.relate_to(nueva, RT.NUMBERING)
        return elemento


def _nueva_numeracion(documento, formato: str, texto_nivel: str, inicio: int) -> int:
    numbering = _numeracion(documento)
    ids_abs = [int(x) for x in _xp(numbering, "w:abstractNum/@w:abstractNumId")]
    abs_id = max(ids_abs, default=-1) + 1
    fuente = '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr>' if formato == "bullet" else ""
    abstracto = etree.fromstring(
        f'<w:abstractNum xmlns:w="{NS["w"]}" w:abstractNumId="{abs_id}">'
        '<w:multiLevelType w:val="singleLevel"/>'
        f'<w:lvl w:ilvl="0"><w:start w:val="{inicio}"/><w:numFmt w:val="{formato}"/>'
        f'<w:lvlText w:val="{texto_nivel}"/><w:lvlJc w:val="left"/>'
        f'<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>{fuente}</w:lvl>'
        "</w:abstractNum>"
    )
    primera_num = numbering.find(W + "num")
    if primera_num is not None:
        primera_num.addprevious(abstracto)
    else:
        numbering.append(abstracto)
    ids_num = [int(x) for x in _xp(numbering, "w:num/@w:numId")]
    num_id = max(ids_num, default=0) + 1
    num = etree.SubElement(numbering, W + "num")
    num.set(W + "numId", str(num_id))
    ref = etree.SubElement(num, W + "abstractNumId")
    ref.set(W + "val", str(abs_id))
    return num_id


def _quitar_prefijo(parrafo, n: int) -> None:
    """Borra los primeros n caracteres del texto del párrafo, aunque estén repartidos en varios fragmentos."""
    for t in _xp(parrafo, ".//w:t[not(ancestor::mc:Fallback)]"):
        if n <= 0:
            break
        texto = t.text or ""
        quitar = min(n, len(texto))
        t.text = texto[quitar:]
        n -= quitar
    primero = next(iter(_xp(parrafo, ".//w:t[not(ancestor::mc:Fallback)][normalize-space(.)!='']")), None)
    if primero is not None:
        primero.text = primero.text.lstrip()


def corregir_listas(documento, cuerpo, registro: _Registro, excluir: set) -> None:
    estilos = Estilos(documento)
    parrafos = _parrafos_fuera_de_tablas(cuerpo)
    bloques: list[list] = []
    anterior = None
    for parrafo in parrafos:
        texto = _texto(parrafo)
        es_item = (
            parrafo not in excluir
            and nivel_encabezado(parrafo, estilos) is None
            and _RE_LISTA_MANUAL.match(texto)
            and estilos.prop_parrafo(parrafo, "numPr") is None
        )
        if es_item:
            m = _RE_LISTA_MANUAL.match(texto)
            tipo = _formato_lista(m.group(1))[0]
            if anterior is not None and parrafo.getprevious() is anterior and bloques and bloques[-1][0][1] == tipo:
                bloques[-1].append((parrafo, tipo, m))
            else:
                bloques.append([(parrafo, tipo, m)])
            anterior = parrafo
        else:
            anterior = None

    for bloque in bloques:
        _, _, m0 = bloque[0]
        formato, texto_nivel, inicio = _formato_lista(m0.group(1))
        if len(bloque) == 1 and formato == "decimal":
            # «1. Introducción» seguido de un párrafo largo es un título numerado, no una lista:
            # se ofrece como sugerencia de título en lugar de convertirlo.
            p0 = bloque[0][0]
            siguiente = p0.getnext()
            texto_siguiente = _texto(siguiente).strip() if siguiente is not None and siguiente.tag == W + "p" else ""
            if sug._parece_titulo_suelto(_texto(p0).strip(), texto_siguiente):
                continue
        num_id = _nueva_numeracion(documento, formato, texto_nivel, inicio)
        for parrafo, _, m in bloque:
            _quitar_prefijo(parrafo, len(m.group(0)))
            num_pr = parrafo.get_or_add_pPr().get_or_add_numPr()
            num_pr.get_or_add_ilvl().val = 0
            num_pr.get_or_add_numId().val = num_id
        tipo = "con viñetas" if formato == "bullet" else "numerada"
        registro(
            "Estructura",
            "1.3.1",
            f"{len(bloque)} párrafo(s) escritos como lista a mano pasaron a una lista {tipo} de Word.",
            f"Primer elemento: «{_recortar(_texto(bloque[0][0]).strip())}»",
        )


# ---------------------------------------------------------------------------
# Tablas
# ---------------------------------------------------------------------------

# Elementos de w:trPr que van después de w:tblHeader según el esquema.
_DESPUES_DE_TBLHEADER = ("tblCellSpacing", "jc", "hidden", "ins", "del", "trPrChange")
_DESPUES_DE_CAPTION = ("tblDescription", "tblPrChange")


def _insertar_antes(padre, nuevo, etiquetas) -> None:
    for etiqueta in etiquetas:
        siguiente = padre.find(W + etiqueta)
        if siguiente is not None:
            siguiente.addprevious(nuevo)
            return
    padre.append(nuevo)


def corregir_tablas(cuerpo, registro: _Registro) -> None:
    tablas = _xp(cuerpo, ".//w:tbl[not(ancestor::mc:Fallback)]")
    for i, tabla in enumerate(tablas, start=1):
        filas = _xp(tabla, "w:tr")
        columnas = max((len(_xp(f, "w:tc")) for f in filas), default=0)
        if len(filas) <= 1 or columnas <= 1:
            continue
        primera = filas[0]
        encabezado = _xp(primera, "w:trPr/w:tblHeader")
        if not encabezado or not _activo(encabezado[0]):
            trpr = primera.get_or_add_trPr()
            for el in encabezado:
                trpr.remove(el)
            _insertar_antes(trpr, OxmlElement("w:tblHeader"), _DESPUES_DE_TBLHEADER)
            registro(
                "Tablas",
                "1.3.1",
                f"Tabla {i}: la primera fila quedó marcada como fila de encabezado.",
                f"Encabezados: «{_recortar(' | '.join(_texto(c).strip() for c in _xp(primera, 'w:tc')), 70)}»",
                revisar=True,
            )

        tiene_desc = _xp(tabla, "w:tblPr/w:tblCaption[@w:val!=''] | w:tblPr/w:tblDescription[@w:val!='']")
        if not tiene_desc:
            previo = tabla.getprevious()
            texto_previo = _texto(previo).strip() if previo is not None and previo.tag == W + "p" else ""
            if re.match(r"^tabla\s*\d+", texto_previo, re.IGNORECASE) and len(texto_previo) <= 200:
                tbl_pr = tabla.find(W + "tblPr")
                if tbl_pr is None:
                    tbl_pr = OxmlElement("w:tblPr")
                    tabla.insert(0, tbl_pr)
                cap = OxmlElement("w:tblCaption")
                cap.set(qn("w:val"), texto_previo)
                _insertar_antes(tbl_pr, cap, _DESPUES_DE_CAPTION)
                registro("Tablas", "1.3.1", f"Tabla {i}: se usó su leyenda como título de la tabla.", f"«{_recortar(texto_previo)}»")


# ---------------------------------------------------------------------------
# Imágenes
# ---------------------------------------------------------------------------


@dataclass
class _Imagen:
    numero: int
    lugar: str
    elemento: object  # wp:docPr o v:shape
    vml: bool
    alt: str
    decorativa: bool
    parte: object
    contexto: str


def _partes(documento):
    partes = [("cuerpo del documento", documento.part)]
    for parte in documento.part.package.iter_parts():
        m = re.match(r"^/word/(header|footer)\d*\.xml$", str(parte.partname))
        if m and hasattr(parte, "element"):
            partes.append(("encabezado de página" if m.group(1) == "header" else "pie de página", parte))
    return partes


def _imagenes(documento) -> list[_Imagen]:
    """Mismo recorrido y numeración que el revisor, para que «Imagen N» coincida en ambos informes."""
    lista = []
    for lugar, parte in _partes(documento):
        raiz = parte.element
        for doc_pr in _xp(raiz, ".//wp:docPr[not(ancestor::mc:Fallback)]"):
            contenedor = doc_pr.getparent()
            if _xp(contenedor, ".//wps:txbx"):
                continue
            decorativa = any(
                etree.QName(e).localname == "decorative" and e.get("val") in ("1", "true") for e in doc_pr.iter()
            )
            lista.append(
                _Imagen(len(lista) + 1, lugar, doc_pr, False, doc_pr.get("descr", ""), decorativa, parte, _contexto_cercano(doc_pr))
            )
        for forma in _xp(raiz, ".//v:shape[v:imagedata][not(ancestor::mc:Choice)]"):
            lista.append(_Imagen(len(lista) + 1, lugar, forma, True, forma.get("alt", ""), False, parte, _contexto_cercano(forma)))
    return lista


def _datos_imagen(img: _Imagen) -> tuple[bytes, str] | None:
    if img.vml:
        rid = next(iter(_xp(img.elemento, "v:imagedata/@r:id")), None)
    else:
        rid = next(iter(_xp(img.elemento.getparent(), ".//a:blip/@r:embed")), None)
    if not rid:
        return None
    try:
        destino = img.parte.related_parts[rid]
    except KeyError:
        return None
    return destino.blob, destino.content_type


def _motivo_alt(img: _Imagen) -> str | None:
    alt = (img.alt or "").strip()
    if img.decorativa:
        return None
    if not alt:
        return "La imagen no tenía texto alternativo."
    if _RE_ALT_AUTOMATICO.search(alt):
        return "El texto alternativo era el generado automáticamente por Word."
    if _RE_ALT_GENERICO.match(alt) or _RE_ALT_ARCHIVO.search(alt):
        return "El texto alternativo era genérico o un nombre de archivo."
    return None


_RE_LEYENDA = re.compile(
    r"^(figura|fig\.|gr[áa]fic[oa]|imagen|ilustraci[óo]n|mapa|foto(graf[íi]a)?|diagrama|esquema|logo)\s*\d*[\.:\-–]?\s*",
    re.IGNORECASE,
)


def _leyenda(elemento) -> str | None:
    """Texto de la leyenda («Figura 1. ...») que sigue o precede a la imagen, sin el rótulo."""
    parrafo = next(iter(_xp(elemento, "ancestor::w:p[1]")), None)
    if parrafo is None:
        return None
    for vecino in (parrafo.getnext(), parrafo.getprevious()):
        if vecino is None or vecino.tag != W + "p":
            continue
        texto = _texto(vecino).strip()
        m = _RE_LEYENDA.match(texto)
        if m and len(texto) <= 250:
            resto = texto[m.end():].strip()
            if len(resto) >= 5:
                return resto[:1].upper() + resto[1:]
    return None


def _seccion(elemento, estilos: Estilos) -> str | None:
    """Título (real o probable) de la sección donde está la imagen, para un texto provisional sin IA."""
    parrafo = next(iter(_xp(elemento, "ancestor::w:p[1]")), None)
    previos = _xp(parrafo, "preceding-sibling::w:p") if parrafo is not None else []
    for p in reversed(previos):
        texto = _texto(p).strip()
        if texto and nivel_encabezado(p, estilos) is not None:
            return _recortar(texto, 90)
    return None


def _marcar_decorativa(doc_pr) -> None:
    ext_lst = doc_pr.find(qn("a:extLst"))
    if ext_lst is None:
        ext_lst = OxmlElement("a:extLst")
        doc_pr.append(ext_lst)
    if any(e.get("uri") == _URI_DECORATIVA for e in ext_lst):
        return
    ext = OxmlElement("a:ext")
    ext.set("uri", _URI_DECORATIVA)
    dec = etree.SubElement(ext, f"{{{_NS_DECORATIVA}}}decorative", nsmap={"adec": _NS_DECORATIVA})
    dec.set("val", "1")
    ext_lst.append(ext)


def _escribir_alt(img: _Imagen, texto: str, decorativa: bool) -> None:
    if img.vml:
        img.elemento.set("alt", "" if decorativa else texto)
        return
    img.elemento.set("descr", "" if decorativa else texto)
    if decorativa:
        _marcar_decorativa(img.elemento)


def corregir_imagenes(
    documento,
    registro: _Registro,
    generador: GeneradorAlt | None,
    idioma: str,
    revisados: dict[int, AltRevisado] | None,
) -> list[PropuestaAlt]:
    propuestas = []
    revisados = revisados or {}
    estilos = Estilos(documento)
    for img in _imagenes(documento):
        motivo = _motivo_alt(img)
        if img.numero in revisados:
            r = revisados[img.numero]
            texto = " ".join((r.texto or "").split())
            if texto or r.decorativa:
                _escribir_alt(img, texto, r.decorativa)
                registro(
                    "Imágenes",
                    "1.1.1",
                    f"Imagen {img.numero}: " + ("se marcó como decorativa." if r.decorativa else "texto alternativo revisado por una persona."),
                    None if r.decorativa else f"«{_recortar(texto, 120)}»",
                )
            propuestas.append(
                PropuestaAlt(
                    numero=img.numero, ubicacion=f"Imagen {img.numero}, {img.lugar}",
                    motivo=motivo or "Revisado por una persona.", alt_original=img.alt, alt_propuesto=texto,
                    decorativa=r.decorativa, origen="persona", contexto=_recortar(img.contexto, 200) or None,
                )
            )
            continue
        if motivo is None:
            continue
        propuesta = PropuestaAlt(
            numero=img.numero,
            ubicacion=f"Imagen {img.numero}, {img.lugar}",
            motivo=motivo,
            alt_original=img.alt,
            origen="pendiente",
            contexto=_recortar(img.contexto, 200) or None,
        )
        datos = _datos_imagen(img)
        descripcion = None
        if generador is not None and datos is not None:
            descripcion = generador.describir(datos[0], datos[1], img.contexto, idioma)
        if descripcion is None:
            leyenda = _leyenda(img.elemento)
            if leyenda:
                _escribir_alt(img, leyenda, False)
                propuesta.alt_propuesto = leyenda
                propuesta.origen = "leyenda"
                registro("Imágenes", "1.1.1", f"Imagen {img.numero}: se usó su leyenda como texto alternativo.", f"«{_recortar(leyenda, 120)}»", revisar=True)
            else:
                seccion = _seccion(img.elemento, estilos)
                if seccion:
                    texto = f"Imagen ilustrativa de «{seccion}»"
                    _escribir_alt(img, texto, False)
                    propuesta.alt_propuesto = texto
                    propuesta.origen = "contexto"
                    registro(
                        "Imágenes", "1.1.1",
                        f"Imagen {img.numero}: texto alternativo provisional según su sección (sin IA).",
                        f"«{texto}». Si la imagen muestra datos o texto, descríbelos.", revisar=True,
                    )
        if descripcion is not None:
            _escribir_alt(img, descripcion.texto, descripcion.decorativa)
            propuesta.alt_propuesto = descripcion.texto
            propuesta.decorativa = descripcion.decorativa
            propuesta.origen = "ia"
            registro(
                "Imágenes",
                "1.1.1",
                f"Imagen {img.numero}: " + ("la IA la marcó como decorativa." if descripcion.decorativa else "texto alternativo propuesto con IA."),
                None if descripcion.decorativa else f"«{_recortar(descripcion.texto, 120)}»",
                revisar=True,
            )
        propuestas.append(propuesta)
    return propuestas


# ---------------------------------------------------------------------------
# Contraste
# ---------------------------------------------------------------------------


def _color_suficiente(frente: str, fondos: list[tuple[str, float]], oscurecer: bool) -> str:
    """El color más parecido a `frente` (mismo tono) que cumple el contraste contra todos los fondos."""
    r, g, b = (int(frente[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    for paso in range(1, 101):
        nl = l * (1 - paso / 100) if oscurecer else l + (1 - l) * paso / 100
        nr, ng, nb = colorsys.hls_to_rgb(h, nl, s)
        candidato = "".join(f"{round(c * 255):02X}" for c in (nr, ng, nb))
        if all(razon_contraste(candidato, f) >= minimo + 0.05 for f, minimo in fondos):
            return candidato
    return "000000" if oscurecer else "FFFFFF"


def _poner_color(el, color: str) -> None:
    el.set(W + "val", color)
    for atributo in ("themeColor", "themeShade", "themeTint"):
        el.attrib.pop(W + atributo, None)


def corregir_contraste(documento, cuerpo, registro: _Registro) -> None:
    estilos = Estilos(documento)
    ctx = Contexto(documento=documento, estilos=estilos, cuerpo=cuerpo)
    fondo_pagina = normalizar_hex(next(iter(_xp(documento.element, "w:background/@w:color")), None)) or "FFFFFF"

    por_elemento: dict[int, dict] = {}
    sueltos = []  # fragmentos con color automático que no alcanza (p. ej. sobre resaltado gris)
    for parrafo in _parrafos_cuerpo(cuerpo):
        for run, texto in _runs_con_texto(parrafo):
            if _activo(estilos.prop_texto(run, parrafo, "vanish")):
                continue
            fondo = _fondo(ctx, run, parrafo, fondo_pagina)
            color_el = estilos.prop_texto(run, parrafo, "color")
            explicito = normalizar_hex(color_el.get(W + "val")) if color_el is not None else None
            frente = explicito or color_automatico(fondo)
            minimo = minimo_requerido(_tamano_pt(estilos, run, parrafo), _activo(estilos.prop_texto(run, parrafo, "b")))
            if razon_contraste(frente, fondo) >= minimo:
                continue
            if explicito is None:
                sueltos.append((run, frente, fondo, minimo, texto))
                continue
            grupo = por_elemento.setdefault(id(color_el), {"el": color_el, "frente": frente, "casos": [], "texto": texto})
            grupo["casos"].append((run, fondo, minimo))

    for grupo in por_elemento.values():
        el, frente, casos = grupo["el"], grupo["frente"], grupo["casos"]
        direcciones = {luminancia(f) > 0.18 for _, f, _ in casos}
        en_estilo = bool(_xp(el, "ancestor::w:style | ancestor::w:docDefaults"))
        if len(direcciones) == 1:
            oscurecer = direcciones.pop()
            nuevo = _color_suficiente(frente, [(f, m) for _, f, m in casos], oscurecer)
            if en_estilo:
                nombre = estilos.nombre(next(iter(_xp(el, "ancestor::w:style/@w:styleId")), None)) or "por defecto"
                donde = f"en el estilo «{nombre}»"
            else:
                donde = f"en {len(casos)} fragmento(s)"
            _poner_color(el, nuevo)
            registro(
                "Contraste",
                "1.4.3",
                f"Color de texto #{frente} cambiado a #{nuevo} {donde} para alcanzar el contraste mínimo.",
                f"Ejemplo: «{_recortar(grupo['texto'], 60)}»",
            )
        else:  # el mismo color está sobre fondos claros y oscuros: se corrige fragmento a fragmento
            for run, fondo, minimo in casos:
                nuevo = _color_suficiente(frente, [(fondo, minimo)], luminancia(fondo) > 0.18)
                _poner_color(run.get_or_add_rPr().get_or_add_color(), nuevo)
            registro("Contraste", "1.4.3", f"Color de texto #{frente} ajustado en {len(casos)} fragmento(s) según su fondo.")

    if sueltos:
        for run, frente, fondo, minimo, _ in sueltos:
            negro_o_blanco = "000000" if razon_contraste("000000", fondo) >= razon_contraste("FFFFFF", fondo) else "FFFFFF"
            _poner_color(run.get_or_add_rPr().get_or_add_color(), negro_o_blanco)
        registro("Contraste", "1.4.3", f"{len(sueltos)} fragmento(s) con color automático pasaron a negro o blanco según su fondo.")


# ---------------------------------------------------------------------------
# Título del documento
# ---------------------------------------------------------------------------


def corregir_titulo_documento(documento, cuerpo, registro: _Registro, nombre: str | None, titulo: str | None) -> None:
    actual = (documento.core_properties.title or "").strip()
    generico = not actual or _TITULOS_GENERICOS.match(actual) or re.search(r"\.(docx?|pdf)$", actual, re.IGNORECASE)
    if titulo:
        nuevo = titulo.strip()
    elif generico:
        estilos = Estilos(documento)
        nuevo = ""
        primeros = [p for p in _parrafos_fuera_de_tablas(cuerpo) if nivel_encabezado(p, estilos) == 1 and _texto(p).strip()]
        base = PurePath(nombre).stem.replace("_", " ").replace("-", " ").strip() if nombre else ""
        if len(primeros) > 1 and base and not _TITULOS_GENERICOS.match(base):
            nuevo = base  # varios «Título 1» son secciones: el nombre del archivo describe mejor el conjunto
        elif primeros:
            nuevo = _texto(primeros[0]).strip()
        else:
            for p in _parrafos_fuera_de_tablas(cuerpo):
                t = _texto(p).strip()
                if t:
                    nuevo = t if len(t) <= 120 else ""
                    break
        if not nuevo and nombre:
            base = PurePath(nombre).stem.replace("_", " ").replace("-", " ").strip()
            if base and not _TITULOS_GENERICOS.match(base):
                nuevo = base
    else:
        return
    nuevo = " ".join(nuevo.split())[:200]
    if not nuevo or nuevo == actual:
        return
    documento.core_properties.title = nuevo
    registro(
        "Metadatos",
        "2.4.2",
        f"Título del documento: «{nuevo}».",
        f"Antes: {('«' + actual + '»') if actual else 'sin título'}.",
        revisar=not titulo,
    )


# ---------------------------------------------------------------------------
# Punto de entrada
# ---------------------------------------------------------------------------


def nombre_corregido(nombre: str | None) -> str:
    base = PurePath(nombre or "documento.docx").stem or "documento"
    return f"{base}-accesible.docx"


def corregir_docx(
    archivo: str | bytes | BinaryIO,
    nombre: str | None = None,
    *,
    generador: GeneradorAlt | None | object = _POR_DEFECTO,
    titulo: str | None = None,
    idioma: str | None = None,
    alt_revisados: dict[int, AltRevisado] | None = None,
    sugerencias: str | dict[str, Aceptacion] = "recomendadas",
) -> tuple[bytes, ResultadoCorreccion]:
    """Corrige un .docx y devuelve (documento corregido, resultado con informe de antes y después).

    generador: quien propone texto alternativo (por defecto Claude si hay ANTHROPIC_API_KEY; None para no usar IA).
    alt_revisados: textos alternativos confirmados por una persona, por número de imagen; tienen prioridad sobre la IA.
    sugerencias: "recomendadas" aplica las sugerencias recomendadas, "ninguna" no aplica ninguna, y un
        diccionario {id: Aceptacion} aplica exactamente las que la persona aceptó en la pantalla de revisión.
    """
    if isinstance(archivo, bytes):
        datos = archivo
    elif isinstance(archivo, str):
        with open(archivo, "rb") as f:
            datos = f.read()
        nombre = nombre or PurePath(archivo).name
    else:
        datos = archivo.read()
    nombre = nombre or "documento.docx"

    antes = revisar_docx(datos, nombre=nombre)
    try:
        documento = Document(io.BytesIO(datos))
    except (PackageNotFoundError, KeyError, ValueError, etree.XMLSyntaxError) as exc:
        raise DocumentoInvalido("El archivo no es un documento Word (.docx) válido.") from exc
    except Exception as exc:  # pragma: no cover - revisar_docx ya habría fallado
        raise DocumentoInvalido("No se pudo abrir el archivo como documento Word (.docx).") from exc

    if generador is _POR_DEFECTO:
        generador = generador_por_defecto()

    cuerpo = documento.element.body
    registro = _Registro()
    codigo_idioma = corregir_idioma(documento, cuerpo, registro, idioma)
    convertidos = corregir_titulos(documento, cuerpo, registro)
    corregir_listas(documento, cuerpo, registro, excluir=convertidos)
    corregir_tablas(cuerpo, registro)
    propuestas = sug.calcular(documento, cuerpo, generador, codigo_idioma, nombre)
    if sugerencias == "recomendadas":
        aceptadas = {s.id: Aceptacion(valor=s.valor, nivel=s.nivel, fragmento=s.fragmento) for s in propuestas if s.recomendada}
    elif isinstance(sugerencias, dict):
        aceptadas = sugerencias
    else:
        aceptadas = {}
    aplicadas = set(sug.aplicar(documento, cuerpo, aceptadas, registro))
    if any(a.startswith(("titulo-", "insertar-titulo")) for a in aplicadas):
        corregir_jerarquia(documento, cuerpo, registro)
    imagenes = corregir_imagenes(documento, registro, generador, codigo_idioma, alt_revisados)
    for s in propuestas:
        s.aplicada = s.id in aplicadas
        a = aceptadas.get(s.id)
        if a is not None and s.aplicada:  # muestra el valor que de verdad se aplicó
            s.valor, s.nivel = a.valor if a.valor is not None else s.valor, a.nivel or s.nivel
    corregir_contraste(documento, cuerpo, registro)
    corregir_titulo_documento(documento, cuerpo, registro, nombre, titulo)

    salida = io.BytesIO()
    documento.save(salida)
    corregido = salida.getvalue()
    archivo_corregido = nombre_corregido(nombre)
    despues = revisar_docx(corregido, nombre=archivo_corregido)

    return corregido, ResultadoCorreccion(
        archivo=nombre,
        archivo_corregido=archivo_corregido,
        antes=antes,
        despues=despues,
        cambios=registro.cambios,
        imagenes=imagenes,
        sugerencias=propuestas,
        ia_disponible=generador is not None,
        modelo_ia=getattr(generador, "modelo", None),
    )


def miniaturas(datos: bytes, numeros: set[int], max_bytes: int = 1_500_000) -> dict[int, str]:
    """Vistas previas (data URL) de las imágenes pedidas, para la pantalla de revisión."""
    import base64

    from .ia import preparar_imagen

    try:
        documento = Document(io.BytesIO(datos))
    except Exception:
        return {}
    resultado = {}
    for img in _imagenes(documento):
        if img.numero not in numeros:
            continue
        crudo = _datos_imagen(img)
        if crudo is None:
            continue
        blob, tipo = crudo
        if len(blob) > max_bytes or tipo not in ("image/png", "image/jpeg", "image/gif", "image/webp"):
            convertida = preparar_imagen(blob, "image/x-convertir")
            if convertida is None or len(convertida[0]) > max_bytes:
                continue
            blob, tipo = convertida
        resultado[img.numero] = f"data:{tipo};base64,{base64.b64encode(blob).decode('ascii')}"
    return resultado
