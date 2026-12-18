"""Sugerencias que la persona acepta con un clic.

Todo hallazgo que la corrección automática no resuelve sola llega aquí como una
propuesta concreta: las que casi nunca fallan van marcadas, y las que pueden
cambiar el diseño de la página van sin marcar y con una nota. En la pantalla de
revisión basta con descargar; quien quiera, desmarca o edita el valor.

Los identificadores se basan en la posición del elemento en el documento ya
corregido automáticamente, que es la misma en cada ejecución, para poder volver
a aplicarlas cuando llega el formulario. Antes de cambiar nada se resuelven todos
los identificadores a elementos, así que el orden en que se aplican no importa.
"""

from __future__ import annotations

import copy
import re
from collections import Counter
from dataclasses import dataclass
from pathlib import PurePosixPath
from urllib.parse import unquote, urlparse

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from .modelos import Sugerencia
from .motor import (
    _ENLACES_GENERICOS,
    _RE_LISTA_MANUAL,
    W,
    Estilos,
    _activo,
    _parrafos_fuera_de_tablas,
    _recortar,
    _runs_con_texto,
    _tamano_pt,
    _texto,
    _xp,
    nivel_encabezado,
)

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


@dataclass
class Aceptacion:
    """Lo que la persona aceptó en el formulario, con el valor que haya editado."""

    valor: str | None = None
    nivel: int | None = None
    fragmento: str | None = None  # texto que se vio en pantalla, para no aplicar sobre otro párrafo


def _sug(**datos) -> Sugerencia:
    return Sugerencia(**datos)


# ---------------------------------------------------------------------------
# Títulos
# ---------------------------------------------------------------------------

_RE_NUMERO_SECCION = re.compile(r"^(\d{1,2}(?:\.\d{1,2}){0,3})[\.\)]?\s+\S")
_RE_NO_TITULO = re.compile(
    r"^(atentamente|cordialmente|se[ñn]or(a|es)?|asunto|referencia|ref\.|bogot[áa]|anexo|firma|tel[ée]fono|correo|"
    r"elabor[óo]|revis[óo]|aprob[óo]|proyect[óo]|p[áa]gina|fecha)\b",
    re.IGNORECASE,
)


def _parece_titulo_suelto(texto: str, siguiente: str) -> bool:
    if not (3 <= len(texto) <= 90) or len(texto.split()) > 12:
        return False
    if texto.endswith((".", ",", ";")) or _RE_NO_TITULO.match(texto):
        return False
    if not (texto[0].isupper() or texto[0].isdigit()):
        return False
    if re.search(r"\d{1,2} de [a-z]+ de \d{4}|https?://|@", texto, re.IGNORECASE):
        return False
    return len(siguiente) >= max(80, 2 * len(texto))  # introduce un bloque de texto más largo


def _nivel_por_forma(texto: str, primero: bool) -> int:
    m = _RE_NUMERO_SECCION.match(texto)
    if m:
        return min(3, m.group(1).count(".") + 1)
    if primero:
        return 1
    letras = [c for c in texto if c.isalpha()]
    if letras and all(c.isupper() for c in letras):
        return 1
    return 2


def _marcas(parrafo, estilos: Estilos, tam_base: float) -> str:
    runs = [r for r, _ in _runs_con_texto(parrafo)]
    if not runs:
        return ""
    marcas = ["elemento de lista"] if estilos.prop_parrafo(parrafo, "numPr") is not None else []
    if all(_activo(estilos.prop_texto(r, parrafo, "b")) for r in runs):
        marcas.append("negrita")
    tam = max(_tamano_pt(estilos, r, parrafo) for r in runs)
    if tam > tam_base:
        marcas.append(f"{tam:g} pt")
    return f"[{', '.join(marcas)}] " if marcas else ""


def _sug_titulo(i: int, texto: str, nivel: int, origen: str, nota: str | None = None) -> Sugerencia:
    return _sug(
        id=f"titulo-{i}", tipo="titulo", regla="sin-encabezados", categoria="Estructura", criterio="1.3.1",
        descripcion=f"Convertir en «Título {nivel}»", fragmento=_recortar(texto, 100), nivel=nivel,
        origen=origen, recomendada=True, nota=nota,
    )


def _nivel_lista(parrafo, estilos: Estilos) -> int | None:
    """ilvl + 1 si el párrafo es elemento de una lista de Word; None si no."""
    num_pr = estilos.prop_parrafo(parrafo, "numPr")
    if num_pr is None:
        return None
    num_id = next(iter(_xp(num_pr, "w:numId/@w:val")), "0")
    if num_id == "0":
        return None
    ilvl = next(iter(_xp(num_pr, "w:ilvl/@w:val")), "0")
    return int(ilvl) + 1 if ilvl.isdigit() else 1


def sugerir_titulos(documento, cuerpo, estilos: Estilos, generador, idioma: str, nombre: str | None) -> list[Sugerencia]:
    parrafos = _parrafos_fuera_de_tablas(cuerpo)
    textos = [_texto(p).strip() for p in parrafos]
    no_vacios = [(i, t) for i, t in enumerate(textos) if t]
    siguiente_de = {i: (no_vacios[k + 1][0] if k + 1 < len(no_vacios) else None) for k, (i, _) in enumerate(no_vacios)}
    anterior_de = {i: (no_vacios[k - 1][0] if k > 0 else None) for k, (i, _) in enumerate(no_vacios)}
    en_lista = {i: _nivel_lista(parrafos[i], estilos) for i, _ in no_vacios}

    def texto_siguiente(i):
        j = siguiente_de[i]
        return textos[j] if j is not None else ""

    def candidato(i, t) -> bool:
        if not _parece_titulo_suelto(t, texto_siguiente(i)):
            return False
        if en_lista[i] is None:
            return True
        # Un elemento de lista de Word que va solo, entre párrafos largos, es un título numerado
        # («1. Reportes», texto, «2. Investigación», texto...). En una lista normal no.
        j, k = siguiente_de[i], anterior_de[i]
        return (j is None or en_lista[j] is None) and (k is None or en_lista[k] is None)

    if any(nivel_encabezado(p, estilos) is not None and textos[i] for i, p in enumerate(parrafos)):
        # Ya tiene estructura. Solo quedan los «1. Introducción» que no se convirtieron en lista.
        return [
            _sug_titulo(i, t, _nivel_por_forma(t, False), "heuristica").model_copy(update={"regla": "lista-manual"})
            for i, t in no_vacios
            if nivel_encabezado(parrafos[i], estilos) is None
            and en_lista[i] is None
            and _RE_LISTA_MANUAL.match(t)
            and _RE_NUMERO_SECCION.match(t)
            and candidato(i, t)
        ]

    propuestas: list[tuple[int, int]] | None = None
    origen = "heuristica"
    estructurar = getattr(generador, "estructurar", None)
    if estructurar is not None and no_vacios:
        tamanos = Counter(
            _tamano_pt(estilos, r, parrafos[i]) for i, _ in no_vacios for r, _ in _runs_con_texto(parrafos[i])
        )
        tam_base = tamanos.most_common(1)[0][0] if tamanos else 11.0
        propuestas = estructurar([(i, _marcas(parrafos[i], estilos, tam_base) + t) for i, t in no_vacios], idioma)
        if propuestas:
            origen = "ia"
    if not propuestas:
        propuestas = []
        for i, t in no_vacios:
            if candidato(i, t):
                nivel = en_lista[i] if en_lista[i] is not None else _nivel_por_forma(t, primero=not propuestas)
                propuestas.append((i, nivel))

    if propuestas:
        sugerencias, anterior = [], 0
        for i, nivel in sorted(propuestas):
            nivel = max(1, min(nivel, anterior + 1))  # empieza en 1 y no salta niveles
            anterior = nivel
            sugerencias.append(_sug_titulo(i, textos[i], nivel, origen))
        return sugerencias

    # Plan B: el documento no tiene nada que parezca título.
    if no_vacios:
        i, t = no_vacios[0]
        if len(t) <= 150 and not t.endswith((".", ",", ";")):
            return [_sug_titulo(i, t, 1, "heuristica", "Es el primer párrafo del documento.")]
    titulo = (documento.core_properties.title or "").strip()
    if not titulo and nombre:
        titulo = PurePosixPath(nombre).stem.replace("_", " ").replace("-", " ").strip()
    return [
        _sug(
            id="insertar-titulo", tipo="insertar-titulo", regla="sin-encabezados", categoria="Estructura",
            criterio="1.3.1", descripcion="Agregar al inicio un «Título 1» con el nombre del documento",
            valor=titulo or "Título del documento", origen="heuristica", recomendada=True,
            nota="El documento no tiene ninguna línea que funcione como título. Escribe el que corresponda.",
        )
    ]


def sugerir_titulos_largos(cuerpo, estilos: Estilos) -> list[Sugerencia]:
    sugerencias = []
    for i, p in enumerate(_parrafos_fuera_de_tablas(cuerpo)):
        texto = _texto(p).strip()
        if nivel_encabezado(p, estilos) is None or len(texto) <= 150:
            continue
        m = re.match(r"^(.{3,150}?[\.:])\s+\S", texto)
        if m:
            sugerencias.append(_sug(
                id=f"titulo-largo-{i}", tipo="titulo-largo", regla="encabezado-muy-largo", categoria="Estructura",
                criterio="2.4.6", descripcion="Dejar como título solo la primera frase y pasar el resto a texto normal",
                fragmento=_recortar(texto, 100), valor=m.group(1).rstrip(".:").strip(), origen="heuristica", recomendada=True,
            ))
        else:
            sugerencias.append(_sug(
                id=f"titulo-largo-{i}", tipo="titulo-a-normal", regla="encabezado-muy-largo", categoria="Estructura",
                criterio="2.4.6", descripcion="Pasar este «título» de más de 150 caracteres a texto normal",
                fragmento=_recortar(texto, 100), origen="heuristica", recomendada=False,
                nota="Seguramente es un párrafo al que se le aplicó estilo de título por error.",
            ))
    return sugerencias


# ---------------------------------------------------------------------------
# Tablas
# ---------------------------------------------------------------------------


def _tablas(cuerpo) -> list:
    return _xp(cuerpo, ".//w:tbl[not(ancestor::mc:Fallback)]")


def _escribir_parrafo(p, texto: str) -> None:
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = texto
    t.set(XML_SPACE, "preserve")
    r.append(t)
    p.append(r)


def _escribir_celda(tc, texto: str) -> None:
    p = next(iter(_xp(tc, "w:p")), None)
    if p is None:
        p = OxmlElement("w:p")
        tc.append(p)
    _escribir_parrafo(p, texto)


def sugerir_tablas(cuerpo) -> list[Sugerencia]:
    sugerencias = []
    for i, tabla in enumerate(_tablas(cuerpo), start=1):
        filas = _xp(tabla, "w:tr")
        columnas = max((len(_xp(f, "w:tc")) for f in filas), default=0)
        primera = _xp(filas[0], "w:tc") if filas else []
        encabezados = [_texto(c).strip() for c in primera]

        if len(filas) <= 1 or columnas <= 1:
            sugerencias.append(_sug(
                id=f"tabla-diseno-{i}", tipo="tabla-diseno", regla="tabla-de-diseno", categoria="Tablas", criterio="1.3.1",
                descripcion=f"Quitar la tabla {i} (una sola fila o columna) y dejar su contenido como párrafos",
                fragmento=_recortar(" | ".join(e for e in encabezados if e), 80) or None, origen="heuristica",
                recomendada=False, nota="Úsalo si la tabla solo sirve para acomodar texto o imágenes.",
            ))
            continue

        if any(not e for e in encabezados):
            propuestos = [e or ("Concepto" if k == 0 else f"Columna {k + 1}") for k, e in enumerate(encabezados)]
            sugerencias.append(_sug(
                id=f"tabla-encabezados-{i}", tipo="tabla-encabezados", regla="tabla-encabezado-vacio", categoria="Tablas",
                criterio="1.3.1", descripcion=f"Poner nombre a las columnas sin encabezado de la tabla {i}",
                fragmento=_recortar(" | ".join(encabezados), 80), valor=" | ".join(propuestos), origen="heuristica",
                recomendada=True, nota="Separa los nombres con «|». Solo se llenan las celdas vacías.",
            ))

        if not _xp(tabla, "w:tblPr/w:tblCaption[@w:val!=''] | w:tblPr/w:tblDescription[@w:val!='']"):
            nombres = [e for e in encabezados if e]
            sugerencias.append(_sug(
                id=f"tabla-{i}", tipo="tabla-titulo", regla="tabla-sin-descripcion", categoria="Tablas", criterio="1.3.1",
                descripcion=f"Poner título a la tabla {i} (lo anuncia el lector de pantalla)",
                fragmento=_recortar(" | ".join(nombres), 80) or None,
                valor=_recortar(f"Tabla {i}: " + ", ".join(nombres), 120) if nombres else f"Tabla {i}",
                origen="heuristica", recomendada=True, nota="Puedes reemplazarlo por un título que diga qué muestra la tabla.",
            ))

        if _xp(tabla, "w:tr/w:tc/w:tcPr[w:vMerge or w:gridSpan[@w:val > 1] or w:hMerge]"):
            sugerencias.append(_sug(
                id=f"combinadas-{i}", tipo="combinadas", regla="tabla-celdas-combinadas", categoria="Tablas",
                criterio="1.3.1", descripcion=f"Separar las celdas combinadas de la tabla {i} repitiendo su texto en cada celda",
                fragmento=_recortar(" | ".join(encabezados), 80), origen="heuristica", recomendada=False,
                nota="Cambia el aspecto de la tabla; revísala después.",
            ))

        if _xp(tabla, "w:tr/w:tc//w:tbl"):
            sugerencias.append(_sug(
                id=f"anidada-{i}", tipo="anidada", regla="tabla-anidada", categoria="Tablas", criterio="1.3.1",
                descripcion=f"Sacar las tablas que están dentro de la tabla {i} y ponerlas debajo de ella",
                fragmento=_recortar(" | ".join(encabezados), 80), origen="heuristica", recomendada=False,
                nota="Cambia el aspecto del documento; revísalo después.",
            ))
    return sugerencias


def _insertar_caption(tabla, texto: str) -> None:
    from .corrector import _DESPUES_DE_CAPTION, _insertar_antes

    tbl_pr = tabla.find(W + "tblPr")
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        tabla.insert(0, tbl_pr)
    for el in tbl_pr.findall(W + "tblCaption"):
        tbl_pr.remove(el)
    cap = OxmlElement("w:tblCaption")
    cap.set(qn("w:val"), texto)
    _insertar_antes(tbl_pr, cap, _DESPUES_DE_CAPTION)


def _separar_combinadas(tabla) -> None:
    # 1. Combinaciones horizontales: una celda que abarca n columnas pasa a n celdas iguales.
    for tc in _xp(tabla, "w:tr/w:tc[w:tcPr/w:gridSpan[@w:val > 1]]"):
        tc_pr = tc.find(W + "tcPr")
        span = tc_pr.find(W + "gridSpan")
        n = int(span.get(W + "val"))
        tc_pr.remove(span)
        ancho = tc_pr.find(W + "tcW")
        if ancho is not None and ancho.get(W + "type") in (None, "dxa") and (ancho.get(W + "w") or "").isdigit():
            ancho.set(W + "w", str(int(ancho.get(W + "w")) // n))
        for _ in range(n - 1):
            tc.addnext(copy.deepcopy(tc))
    for el in _xp(tabla, "w:tr/w:tc/w:tcPr/w:hMerge"):
        el.getparent().remove(el)
    # 2. Combinaciones verticales: las celdas de continuación reciben el texto de la celda inicial.
    origen: dict[int, object] = {}
    for fila in _xp(tabla, "w:tr"):
        for k, tc in enumerate(_xp(fila, "w:tc")):
            vm = next(iter(_xp(tc, "w:tcPr/w:vMerge")), None)
            if vm is None:
                origen.pop(k, None)
                continue
            if vm.get(W + "val") == "restart":
                origen[k] = tc
            elif k in origen:
                for hijo in _xp(tc, "w:p | w:tbl"):
                    tc.remove(hijo)
                for hijo in _xp(origen[k], "w:p | w:tbl"):
                    tc.append(copy.deepcopy(hijo))
            vm.getparent().remove(vm)


def _sacar_anidadas(tabla) -> None:
    destino = tabla
    for interna in _xp(tabla, "w:tr/w:tc/w:tbl"):
        celda = interna.getparent()
        destino.addnext(interna)
        destino = interna
        if not _xp(celda, "w:p") or celda[-1].tag != W + "p":
            celda.append(OxmlElement("w:p"))


def _tabla_a_parrafos(tabla) -> None:
    ancla = tabla
    for p in _xp(tabla, "w:tr/w:tc/w:p | w:tr/w:tc/w:tbl"):
        ancla.addnext(p)
        ancla = p
    tabla.getparent().remove(tabla)


# ---------------------------------------------------------------------------
# Enlaces
# ---------------------------------------------------------------------------

_EXTENSIONES = {"pdf", "doc", "docx", "xls", "xlsx", "ppt", "pptx", "csv", "zip", "odt", "ods"}


def texto_desde_url(url: str) -> str | None:
    """Texto descriptivo deducido de la dirección, para cuando no hay IA."""
    if not url:
        return None
    if url.lower().startswith("mailto:"):
        return f"Escribir a {url[7:].split('?')[0]}"
    u = urlparse(url if "://" in url else "http://" + url)
    sitio = u.netloc.lower().removeprefix("www.")
    if not sitio:
        return None
    ultimo = unquote(u.path.rstrip("/").rsplit("/", 1)[-1])
    base, _, ext = ultimo.rpartition(".")
    if base and ext.lower() in _EXTENSIONES:
        nombre = re.sub(r"[-_+]+", " ", base).strip()
        return f"{nombre[:1].upper()}{nombre[1:]} ({ext.upper()})" if nombre else f"Documento {ext.upper()} en {sitio}"
    nombre = re.sub(r"\.(html?|aspx?|php|jsp)$", "", ultimo, flags=re.IGNORECASE)
    nombre = re.sub(r"[-_+]+", " ", nombre).strip()
    if nombre and not nombre.isdigit() and len(nombre) <= 60 and not re.fullmatch(r"[0-9a-f\-]{16,}", nombre):
        return f"{nombre[:1].upper()}{nombre[1:]} en {sitio}"
    return f"Sitio web {sitio}"


def _enlaces(cuerpo) -> list:
    return _xp(cuerpo, ".//w:hyperlink[not(ancestor::mc:Fallback)]")


def _es_mejorable(texto: str) -> str | None:
    normal = texto.lower().strip(" .:»«\"'")
    if normal in _ENLACES_GENERICOS:
        return "enlace-generico"
    if re.match(r"^(https?://|www\.)", normal) and len(texto) > 40:
        return "enlace-url-larga"
    return None


def sugerir_enlaces(documento, cuerpo, generador, idioma: str) -> list[Sugerencia]:
    candidatos = []
    for i, enlace in enumerate(_enlaces(cuerpo)):
        texto = _texto(enlace).strip()
        regla = _es_mejorable(texto) if texto else None
        if regla is None:
            continue
        rid = enlace.get(qn("r:id"))
        url = documento.part.rels[rid].target_ref if rid and rid in documento.part.rels else ""
        parrafo = next(iter(_xp(enlace, "ancestor::w:p[1]")), None)
        candidatos.append((i, texto, url, _texto(parrafo).strip() if parrafo is not None else "", regla))
    if not candidatos:
        return []
    textos_enlace = getattr(generador, "textos_enlace", None)
    propuestos = (textos_enlace([c[:4] for c in candidatos], idioma) if textos_enlace is not None else None) or {}
    sugerencias = []
    for i, texto, url, parrafo, regla in candidatos:
        valor = propuestos.get(i)
        origen = "ia"
        if not valor:
            valor, origen = texto_desde_url(url), "heuristica"
        if not valor:
            continue
        sugerencias.append(_sug(
            id=f"enlace-{i}", tipo="enlace", regla=regla, categoria="Enlaces", criterio="2.4.4",
            descripcion=f"Cambiar el texto del enlace «{_recortar(texto, 50)}»", fragmento=_recortar(parrafo, 120),
            valor=valor, origen=origen, recomendada=True, nota=f"Lleva a {url}" if url else None,
        ))
    return sugerencias


# ---------------------------------------------------------------------------
# Párrafos vacíos y cuadros de texto
# ---------------------------------------------------------------------------


def _vacio(parrafo, estilos: Estilos) -> bool:
    if _texto(parrafo).strip() or nivel_encabezado(parrafo, estilos) is not None:
        return False
    return not _xp(
        parrafo, ".//w:drawing | .//w:pict | .//w:br[@w:type='page'] | .//w:sectPr | .//w:fldChar | .//w:instrText | .//w:object"
    )


def _rachas_vacias(cuerpo, estilos: Estilos) -> list[list]:
    """Mismo criterio que el revisor: tres o más párrafos vacíos seguidos fuera de tablas."""
    rachas, actual = [], []
    for p in _parrafos_fuera_de_tablas(cuerpo):
        if _vacio(p, estilos):
            actual.append(p)
            continue
        if len(actual) >= 3:
            rachas.append(actual)
        actual = []
    if len(actual) >= 3:
        rachas.append(actual)
    return rachas


def sugerir_parrafos_vacios(cuerpo, estilos: Estilos) -> list[Sugerencia]:
    rachas = _rachas_vacias(cuerpo, estilos)
    if not rachas:
        return []
    sobran = sum(len(r) - 1 for r in rachas)
    return [_sug(
        id="parrafos-vacios", tipo="parrafos-vacios", regla="parrafos-vacios-repetidos", categoria="Estructura",
        criterio="1.3.1", descripcion=f"Quitar {sobran} párrafo(s) vacío(s) que se usan como espacio (se deja uno en cada lugar)",
        origen="heuristica", recomendada=False, nota="Puede mover contenido de una página a otra; revisa portadas y firmas.",
    )]


def _cuadros(cuerpo) -> list:
    return _xp(cuerpo, ".//w:txbxContent[not(ancestor::mc:Fallback)]")


def sugerir_cuadros(cuerpo) -> list[Sugerencia]:
    return [
        _sug(
            id=f"cuadro-{i}", tipo="cuadro", regla="cuadros-de-texto", categoria="Estructura", criterio="1.3.2",
            descripcion="Pasar el texto de este cuadro de texto al cuerpo del documento, en el mismo lugar",
            fragmento=_recortar(_texto(c).strip(), 100) or None, origen="heuristica", recomendada=True,
            nota="El cuadro desaparece y su texto queda como párrafos normales, que el lector de pantalla lee en orden.",
        )
        for i, c in enumerate(_cuadros(cuerpo))
    ]


def _sacar_cuadro(contenido) -> bool:
    ancla = next(iter(_xp(contenido, "ancestor::w:r[not(ancestor::w:txbxContent)][1]")), None)
    if ancla is None:
        return False
    parrafo = next(iter(_xp(ancla, "ancestor::w:p[1]")), None)
    if parrafo is None:
        return False
    destino = parrafo
    for hijo in _xp(contenido, "w:p | w:tbl"):
        nuevo = copy.deepcopy(hijo)
        destino.addnext(nuevo)
        destino = nuevo
    ancla.getparent().remove(ancla)
    return True


# ---------------------------------------------------------------------------
# Imágenes
# ---------------------------------------------------------------------------


def sugerir_imagenes(documento) -> list[Sugerencia]:
    from .corrector import _imagenes

    sugerencias = []
    for img in _imagenes(documento):
        if not img.vml and etree.QName(img.elemento.getparent()).localname == "anchor":
            sugerencias.append(_sug(
                id=f"flotante-{img.numero}", tipo="flotante", regla="imagen-flotante", categoria="Imágenes",
                criterio="1.3.2", descripcion=f"Poner la imagen {img.numero} «en línea con el texto»",
                fragmento=_recortar(img.contexto, 80) or None, origen="heuristica", recomendada=False,
                nota="El orden de lectura queda claro, pero la imagen deja de flotar al lado del texto.",
            ))
        alt = (img.alt or "").strip()
        if len(alt) > 250 and not img.decorativa:
            corto = re.match(r"^(.{20,250}?[\.;])(\s|$)", alt)
            sugerencias.append(_sug(
                id=f"alt-largo-{img.numero}", tipo="alt-largo", regla="imagen-alt-largo", categoria="Imágenes",
                criterio="1.1.1", descripcion=f"Acortar el texto alternativo de la imagen {img.numero}",
                fragmento=_recortar(alt, 100), valor=(corto.group(1) if corto else _recortar(alt, 250)),
                origen="heuristica", recomendada=True, nota="Si el detalle importa, ponlo en el cuerpo del documento.",
            ))
    return sugerencias


def _anclada_a_linea(doc_pr) -> bool:
    anchor = doc_pr.getparent()
    inline = OxmlElement("wp:inline")
    for lado in ("distT", "distB", "distL", "distR"):
        inline.set(lado, "0")
    partes = [anchor.find(qn(e)) for e in ("wp:extent", "wp:effectExtent", "wp:docPr", "wp:cNvGraphicFramePr", "a:graphic")]
    if partes[0] is None or partes[4] is None:
        return False
    for el in partes:
        if el is not None:
            inline.append(el)
    anchor.addprevious(inline)
    anchor.getparent().remove(anchor)
    return True


# ---------------------------------------------------------------------------
# Cálculo y aplicación
# ---------------------------------------------------------------------------


def calcular(documento, cuerpo, generador, idioma: str, nombre: str | None = None) -> list[Sugerencia]:
    estilos = Estilos(documento)
    return (
        sugerir_titulos(documento, cuerpo, estilos, generador, idioma, nombre)
        + sugerir_titulos_largos(cuerpo, estilos)
        + sugerir_cuadros(cuerpo)
        + sugerir_tablas(cuerpo)
        + sugerir_imagenes(documento)
        + sugerir_enlaces(documento, cuerpo, generador, idioma)
        + sugerir_parrafos_vacios(cuerpo, estilos)
    )


def _coincide(fragmento: str | None, texto: str) -> bool:
    return not fragmento or fragmento in (_recortar(texto, 80), _recortar(texto, 100), _recortar(texto, 120))


_PREFIJOS = (
    "titulo-largo-", "titulo-", "tabla-encabezados-", "tabla-diseno-", "tabla-", "combinadas-",
    "anidada-", "enlace-", "cuadro-", "flotante-", "alt-largo-",
)


def aplicar(documento, cuerpo, aceptadas: dict[str, Aceptacion], registro) -> list[str]:
    """Aplica las sugerencias aceptadas y devuelve los id aplicados."""
    from .corrector import _escribir_alt, _estilo_titulo, _imagenes, _poner_estilo, _quitar_prefijo

    estilos = Estilos(documento)
    parrafos = _parrafos_fuera_de_tablas(cuerpo)
    tablas = _tablas(cuerpo)
    enlaces = _enlaces(cuerpo)
    cuadros = _cuadros(cuerpo)
    imagenes = {img.numero: img for img in _imagenes(documento)}
    rachas = _rachas_vacias(cuerpo, estilos) if "parrafos-vacios" in aceptadas else []

    # Primero se resuelve cada id a su elemento; después se cambia el documento.
    resueltas = []
    for sid, a in aceptadas.items():
        if sid in ("insertar-titulo", "parrafos-vacios"):
            resueltas.append((sid, None, sid, a))
            continue
        prefijo = next((p for p in _PREFIJOS if sid.startswith(p) and sid[len(p):].isdigit()), None)
        if prefijo is None:
            continue
        n = int(sid[len(prefijo):])
        el = None
        if prefijo in ("titulo-", "titulo-largo-") and n < len(parrafos):
            texto = _texto(parrafos[n]).strip()
            if texto and _coincide(a.fragmento, texto):
                el = parrafos[n]
        elif prefijo.startswith(("tabla", "combinadas", "anidada")) and 1 <= n <= len(tablas):
            el = tablas[n - 1]
        elif prefijo == "enlace-" and n < len(enlaces):
            el = enlaces[n]
        elif prefijo == "cuadro-" and n < len(cuadros):
            el = cuadros[n]
        elif prefijo in ("flotante-", "alt-largo-"):
            el = imagenes.get(n)
        if el is not None:
            resueltas.append((prefijo, el, sid, a))

    aplicadas = []
    for prefijo, el, sid, a in resueltas:
        valor = (a.valor or "").strip()
        hecho = True
        if prefijo == "titulo-":
            # Si era un elemento de lista numerada se conserva su número («1. Reportes...»).
            nivel = max(1, min(6, a.nivel or 2))
            _poner_estilo(el, _estilo_titulo(documento, nivel))
            registro("Estructura", "1.3.1", f"Aceptado: «Título {nivel}».", f"«{_recortar(_texto(el).strip())}»")
        elif prefijo == "titulo-largo-":
            texto = _texto(el).strip()
            if valor and texto.startswith(valor):
                resto = copy.deepcopy(el)
                el.addnext(resto)
                sangria = len(_texto(el)) - len(_texto(el).lstrip())
                _quitar_prefijo(resto, sangria + len(valor))
                _quitar_prefijo(resto, re.match(r"^[\s\.:;\-–]*", _texto(resto)).end())
                _poner_estilo(resto, None)
                _recortar_parrafo(el, sangria + len(valor))
                registro("Estructura", "2.4.6", "Aceptado: título acortado; el resto quedó como párrafo normal.", f"«{_recortar(valor)}»")
            else:
                _poner_estilo(el, None)
                registro("Estructura", "2.4.6", "Aceptado: un «título» muy largo pasó a texto normal.", f"«{_recortar(texto)}»")
        elif prefijo == "insertar-titulo":
            if not valor:
                continue
            nuevo = OxmlElement("w:p")
            _escribir_parrafo(nuevo, valor[:200])
            cuerpo.insert(0, nuevo)
            _poner_estilo(nuevo, _estilo_titulo(documento, 1))
            registro("Estructura", "1.3.1", "Aceptado: se agregó un «Título 1» al inicio.", f"«{valor[:200]}»")
        elif prefijo == "tabla-":
            if not valor:
                continue
            _insertar_caption(el, valor[:200])
            registro("Tablas", "1.3.1", "Aceptado: título de la tabla.", f"«{_recortar(valor)}»")
        elif prefijo == "tabla-encabezados-":
            nombres = [x.strip() for x in valor.split("|")]
            llenas = 0
            for k, tc in enumerate(_xp(el, "w:tr[1]/w:tc")):
                if not _texto(tc).strip() and k < len(nombres) and nombres[k]:
                    _escribir_celda(tc, nombres[k])
                    llenas += 1
            hecho = llenas > 0
            if hecho:
                registro("Tablas", "1.3.1", f"Aceptado: se nombraron {llenas} columna(s) sin encabezado.")
        elif prefijo == "tabla-diseno-":
            _tabla_a_parrafos(el)
            registro("Tablas", "1.3.1", "Aceptado: una tabla de diseño pasó a párrafos.")
        elif prefijo == "combinadas-":
            _separar_combinadas(el)
            registro("Tablas", "1.3.1", "Aceptado: se separaron las celdas combinadas de una tabla.", revisar=True)
        elif prefijo == "anidada-":
            _sacar_anidadas(el)
            registro("Tablas", "1.3.1", "Aceptado: las tablas internas quedaron debajo de la tabla principal.", revisar=True)
        elif prefijo == "enlace-":
            antes = _texto(el).strip()
            if not valor or _es_mejorable(antes) is None:
                continue
            ts = _xp(el, ".//w:t")
            ts[0].text = valor[:120]
            ts[0].set(XML_SPACE, "preserve")
            for t in ts[1:]:
                t.text = ""
            registro("Enlaces", "2.4.4", "Aceptado: texto del enlace más descriptivo.", f"«{_recortar(antes, 60)}» → «{valor}»")
        elif prefijo == "cuadro-":
            texto = _texto(el).strip()
            hecho = _sacar_cuadro(el)
            if hecho:
                registro("Estructura", "1.3.2", "Aceptado: el texto de un cuadro de texto pasó al cuerpo del documento.", f"«{_recortar(texto)}»")
        elif prefijo == "flotante-":
            hecho = _anclada_a_linea(el.elemento)
            if hecho:
                registro("Imágenes", "1.3.2", f"Aceptado: la imagen {el.numero} quedó en línea con el texto.")
        elif prefijo == "alt-largo-":
            if not valor:
                continue
            _escribir_alt(el, valor[:250], False)
            registro("Imágenes", "1.1.1", f"Aceptado: texto alternativo de la imagen {el.numero} acortado.", f"«{_recortar(valor, 120)}»")
        elif prefijo == "parrafos-vacios":
            quitados = 0
            for racha in rachas:
                for p in racha[1:]:
                    if p.getparent() is not None:
                        p.getparent().remove(p)
                        quitados += 1
            hecho = quitados > 0
            if hecho:
                registro("Estructura", "1.3.1", f"Aceptado: se quitaron {quitados} párrafo(s) vacío(s) usados como espacio.")
        if hecho:
            aplicadas.append(sid)
    return aplicadas


def _recortar_parrafo(parrafo, n: int) -> None:
    """Deja solo los primeros n caracteres del texto del párrafo."""
    for t in _xp(parrafo, ".//w:t[not(ancestor::mc:Fallback)]"):
        texto = t.text or ""
        if n >= len(texto):
            n -= len(texto)
            continue
        t.text = texto[:n].rstrip(" .:;") if n else ""
        n = 0
