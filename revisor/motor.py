"""Motor de revisión de accesibilidad para documentos Word (.docx).

Cada verificación recorre el XML del documento (WordprocessingML) y produce
hallazgos asociados a un criterio WCAG 2.1. Las propiedades de formato se
resuelven como lo hace Word: primero el texto, luego su estilo de carácter,
luego el estilo de párrafo (con su herencia) y al final los valores por defecto.
"""

from __future__ import annotations

import io
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from typing import BinaryIO, Iterable

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from lxml import etree

from . import __version__ as VERSION_MOTOR
from .contraste import (
    RESALTADOS,
    color_automatico,
    es_texto_grande,
    minimo_requerido,
    normalizar_hex,
    razon_contraste,
)
from .modelos import (
    EstadisticasDocumento,
    Hallazgo,
    Informe,
    ResumenCategoria,
    Severidad,
)

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "v": "urn:schemas-microsoft-com:vml",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
W = "{%s}" % NS["w"]

# Máximo de hallazgos individuales por regla, para que el informe sea legible.
MAX_POR_REGLA = 15

CATEGORIAS = ["Metadatos", "Idioma", "Estructura", "Imágenes", "Tablas", "Contraste", "Enlaces"]


class DocumentoInvalido(ValueError):
    """El archivo no es un .docx que se pueda abrir."""


def _xp(el, expr: str) -> list:
    """XPath con los espacios de nombres de Word, ignorando el contenido de respaldo (mc:Fallback)."""
    return etree._Element.xpath(el, expr, namespaces=NS)


def _texto(el) -> str:
    return "".join(_xp(el, ".//w:t[not(ancestor::mc:Fallback)]/text()"))


def _recortar(texto: str, n: int = 80) -> str:
    texto = " ".join(texto.split())
    return texto if len(texto) <= n else texto[: n - 1] + "…"


def _activo(el) -> bool:
    """Propiedades booleanas de Word (w:b, w:vanish...): presentes y sin val='0/false/off'."""
    if el is None:
        return False
    return el.get(W + "val", "true").lower() not in ("0", "false", "off")


# ---------------------------------------------------------------------------
# Resolución de estilos
# ---------------------------------------------------------------------------


class Estilos:
    def __init__(self, documento):
        raiz = documento.styles.element
        self.por_id = {s.get(W + "styleId"): s for s in _xp(raiz, "w:style")}
        self.rpr_defecto = next(iter(_xp(raiz, "w:docDefaults/w:rPrDefault/w:rPr")), None)
        self.parrafo_defecto = next(
            iter(_xp(raiz, "w:style[@w:type='paragraph'][@w:default='1' or @w:default='true']")), None
        )

    def cadena(self, style_id: str | None, tipo_defecto: bool = False) -> list:
        """Estilo y sus estilos base (w:basedOn), del más específico al más general."""
        resultado, vistos = [], set()
        estilo = self.por_id.get(style_id) if style_id else (self.parrafo_defecto if tipo_defecto else None)
        while estilo is not None and id(estilo) not in vistos:
            vistos.add(id(estilo))
            resultado.append(estilo)
            base = next(iter(_xp(estilo, "w:basedOn/@w:val")), None)
            estilo = self.por_id.get(base) if base else None
        return resultado

    def nombre(self, style_id: str | None) -> str:
        estilo = self.por_id.get(style_id) if style_id else self.parrafo_defecto
        if estilo is None:
            return ""
        return next(iter(_xp(estilo, "w:name/@w:val")), "") or ""

    def prop_texto(self, run, parrafo, etiqueta: str):
        """Primer elemento w:<etiqueta> aplicable a un fragmento de texto (w:r)."""
        fuentes = []
        if run is not None:
            fuentes += _xp(run, "w:rPr")
            fuentes += [s.find(W + "rPr") for s in self.cadena(next(iter(_xp(run, "w:rPr/w:rStyle/@w:val")), None))]
        fuentes += [s.find(W + "rPr") for s in self.cadena(_pstyle(parrafo), tipo_defecto=True)]
        fuentes.append(self.rpr_defecto)
        for rpr in fuentes:
            if rpr is not None:
                el = rpr.find(W + etiqueta)
                if el is not None:
                    return el
        return None

    def prop_parrafo(self, parrafo, etiqueta: str):
        fuentes = list(_xp(parrafo, "w:pPr"))
        fuentes += [s.find(W + "pPr") for s in self.cadena(_pstyle(parrafo), tipo_defecto=True)]
        for ppr in fuentes:
            if ppr is not None:
                el = ppr.find(W + etiqueta)
                if el is not None:
                    return el
        return None


def _pstyle(parrafo) -> str | None:
    return next(iter(_xp(parrafo, "w:pPr/w:pStyle/@w:val")), None)


_RE_NIVEL = re.compile(r"^(heading|t[íi]tulo|encabezado)\s*(\d)$", re.IGNORECASE)


def nivel_encabezado(parrafo, estilos: Estilos) -> int | None:
    """Nivel 1-9 si el párrafo es un encabezado navegable; None si es texto normal."""
    m = _RE_NIVEL.match(estilos.nombre(_pstyle(parrafo)).strip())
    if m:
        return int(m.group(2))
    nivel = estilos.prop_parrafo(parrafo, "outlineLvl")
    if nivel is not None:
        try:
            valor = int(nivel.get(W + "val"))
        except (TypeError, ValueError):
            return None
        if 0 <= valor <= 8:
            return valor + 1
    return None


# ---------------------------------------------------------------------------
# Contexto de revisión
# ---------------------------------------------------------------------------


@dataclass
class Contexto:
    documento: object
    estilos: Estilos
    cuerpo: object
    hallazgos: list[Hallazgo] = field(default_factory=list)
    _conteo: Counter = field(default_factory=Counter)
    _omitidos: Counter = field(default_factory=Counter)

    def agregar(self, **datos) -> None:
        regla = datos["regla"]
        self._conteo[regla] += 1
        if self._conteo[regla] > MAX_POR_REGLA:
            self._omitidos[regla] += 1
            return
        self.hallazgos.append(Hallazgo(**datos))

    def cerrar(self) -> None:
        """Agrega una nota por cada regla que tuvo más casos de los que se listan."""
        for regla, n in self._omitidos.items():
            base = next(h for h in self.hallazgos if h.regla == regla)
            self.hallazgos.append(
                base.model_copy(
                    update={
                        "mensaje": f"Hay {n} casos más de este mismo problema que no se listan uno a uno.",
                        "ubicacion": None,
                        "fragmento": None,
                    }
                )
            )


def _parrafos_cuerpo(cuerpo) -> list:
    return _xp(cuerpo, ".//w:p[not(ancestor::mc:Fallback)]")


def _parrafos_fuera_de_tablas(cuerpo) -> list:
    return _xp(cuerpo, ".//w:p[not(ancestor::mc:Fallback)][not(ancestor::w:tbl)][not(ancestor::w:txbxContent)]")


def _runs_con_texto(parrafo) -> Iterable:
    for run in _xp(parrafo, "w:r | w:hyperlink/w:r | w:ins/w:r | w:smartTag/w:r | w:fldSimple/w:r"):
        texto = "".join(_xp(run, "w:t/text()"))
        if texto.strip():
            yield run, texto


# ---------------------------------------------------------------------------
# Verificaciones
# ---------------------------------------------------------------------------

_TITULOS_GENERICOS = re.compile(
    r"^(documento\s*\d*|document\s*\d*|sin t[íi]tulo|untitled|microsoft word.*|(microsoft\s+)?word\s+document|"
    r"documento\s+(de\s+)?(microsoft\s+)?word|plantilla.*|t[íi]tulo|title)$",
    re.IGNORECASE,
)


def revisar_metadatos(ctx: Contexto) -> None:
    titulo = (ctx.documento.core_properties.title or "").strip()
    if not titulo:
        ctx.agregar(
            regla="metadatos-sin-titulo",
            categoria="Metadatos",
            severidad=Severidad.ERROR,
            criterio="2.4.2",
            mensaje="El documento no tiene título en sus propiedades.",
            recomendacion=(
                "En Word: Archivo > Información > Propiedades > Título. Escribe un título que describa "
                "el contenido (no el nombre del archivo). Es lo primero que anuncia un lector de pantalla "
                "y lo que se muestra al convertirlo a PDF."
            ),
        )
    elif _TITULOS_GENERICOS.match(titulo) or re.search(r"\.(docx?|pdf)$", titulo, re.IGNORECASE):
        ctx.agregar(
            regla="metadatos-titulo-generico",
            categoria="Metadatos",
            severidad=Severidad.ADVERTENCIA,
            criterio="2.4.2",
            mensaje=f"El título del documento parece genérico: «{titulo}».",
            recomendacion="Cambia el título en Archivo > Información > Propiedades por uno que describa el contenido.",
        )


_PALABRAS_ES = set(
    "de la que el en y a los se del las un por con no una su para es al lo como más pero sus le ya o "
    "este sí porque esta entre cuando muy sin sobre también me hasta hay donde quien desde todo nos "
    "durante todos uno les ni contra otros ese eso ante ellos e esto mí antes algunos qué unos yo otro "
    "otras otra él tanto esa estos mucho quienes nada muchos cual poco ella estar estas algunas algo".split()
)
_PALABRAS_EN = set(
    "the of and to in is you that it he was for on are as with his they at be this have from or one "
    "had by word but not what all were we when your can said there use an each which she do how their "
    "if will up other about out many then them these so some her would make like him into time has".split()
)


def _idioma_probable(texto: str) -> str | None:
    palabras = re.findall(r"[a-záéíóúñü]+", texto.lower())
    if len(palabras) < 20:
        return None
    es = sum(p in _PALABRAS_ES for p in palabras)
    en = sum(p in _PALABRAS_EN for p in palabras)
    if es > en * 2 and es >= 5:
        return "es"
    if en > es * 2 and en >= 5:
        return "en"
    return None


def revisar_idioma(ctx: Contexto) -> str | None:
    """Revisa el idioma por defecto y devuelve el código declarado (p. ej. 'es-CO')."""
    lang_el = ctx.estilos.prop_texto(None, _parrafo_vacio(), "lang")
    declarado = lang_el.get(W + "val") if lang_el is not None else None
    texto = " ".join(_texto(p) for p in _parrafos_cuerpo(ctx.cuerpo))
    probable = _idioma_probable(texto)

    if not declarado:
        ctx.agregar(
            regla="idioma-no-definido",
            categoria="Idioma",
            severidad=Severidad.ERROR,
            criterio="3.1.1",
            mensaje="El documento no declara un idioma por defecto.",
            recomendacion=(
                "Selecciona todo el texto (Ctrl+E) y ve a Revisar > Idioma > Establecer idioma de corrección, "
                "elige «Español (Colombia)» y pulsa «Establecer como predeterminado». Así el lector de "
                "pantalla usa la voz y pronunciación correctas."
            ),
        )
    elif probable and not declarado.lower().startswith(probable):
        ctx.agregar(
            regla="idioma-no-coincide",
            categoria="Idioma",
            severidad=Severidad.ERROR,
            criterio="3.1.1",
            mensaje=f"El idioma declarado es «{declarado}», pero el texto parece estar en «{probable}».",
            recomendacion=(
                "Selecciona todo el texto y establece el idioma correcto en Revisar > Idioma > "
                "Establecer idioma de corrección, marcando «Establecer como predeterminado»."
            ),
        )

    # Fragmentos marcados con otro idioma (frecuente al copiar y pegar desde otras fuentes).
    # Solo tiene sentido si el idioma por defecto es correcto; si no, ya se reportó arriba.
    principal = probable if (probable and declarado and declarado.lower().startswith(probable)) else None
    if principal:
        palabras_por_idioma: Counter = Counter()
        total = 0
        for parrafo in _parrafos_cuerpo(ctx.cuerpo):
            for run, t in _runs_con_texto(parrafo):
                n = len(t.split())
                total += n
                el = ctx.estilos.prop_texto(run, parrafo, "lang")
                val = (el.get(W + "val") if el is not None else declarado) or ""
                if val and not val.lower().startswith(principal):
                    palabras_por_idioma[val] += n
        otras = sum(palabras_por_idioma.values())
        if total and otras / total > 0.10:
            idiomas = ", ".join(f"«{k}»" for k, _ in palabras_por_idioma.most_common(3))
            ctx.agregar(
                regla="idioma-fragmentos-mezclados",
                categoria="Idioma",
                severidad=Severidad.ADVERTENCIA,
                criterio="3.1.1",
                mensaje=(
                    f"El {round(100 * otras / total)} % del texto está marcado en otro idioma ({idiomas}) "
                    f"aunque parece escrito en «{probable}»."
                ),
                recomendacion=(
                    "Suele pasar al pegar texto de otras fuentes. Selecciona todo y vuelve a establecer el "
                    "idioma; deja otro idioma solo en las frases que realmente lo estén."
                ),
            )
    return declarado


def _parrafo_vacio():
    return etree.fromstring(f'<w:p xmlns:w="{NS["w"]}"/>')


_RE_LISTA_MANUAL = re.compile(r"^\s*([•\-\*–·▪►✓]|\d{1,2}[\.\)]|[a-z][\)])\s+")


def revisar_estructura(ctx: Contexto, palabras: int) -> list[int]:
    niveles: list[int] = []
    anterior = 0
    vacios_seguidos = 0
    rachas_vacias = 0
    listas_manuales = []
    falsos = []

    for parrafo in _parrafos_fuera_de_tablas(ctx.cuerpo):
        texto = _texto(parrafo)
        limpio = texto.strip()
        nivel = nivel_encabezado(parrafo, ctx.estilos)

        tiene_objeto = bool(_xp(parrafo, ".//w:drawing | .//w:pict | .//w:br[@w:type='page'] | .//w:sectPr"))
        if not limpio and not tiene_objeto and nivel is None:
            vacios_seguidos += 1
            if vacios_seguidos == 3:
                rachas_vacias += 1
            continue
        vacios_seguidos = 0

        if nivel is not None:
            if not limpio:
                if not tiene_objeto:
                    ctx.agregar(
                        regla="encabezado-vacio",
                        categoria="Estructura",
                        severidad=Severidad.ADVERTENCIA,
                        criterio="2.4.6",
                        mensaje=f"Hay un encabezado de nivel {nivel} vacío.",
                        recomendacion="Elimina el párrafo vacío o cámbialo a estilo Normal: el lector de pantalla lo anuncia como un título sin nombre.",
                    )
                continue
            niveles.append(nivel)
            if anterior == 0 and nivel > 1:
                ctx.agregar(
                    regla="encabezado-no-inicia-en-1",
                    categoria="Estructura",
                    severidad=Severidad.ADVERTENCIA,
                    criterio="1.3.1",
                    mensaje=f"El primer encabezado es de nivel {nivel}; lo esperado es empezar en nivel 1.",
                    recomendacion="Aplica el estilo «Título 1» al título principal del documento.",
                    fragmento=_recortar(limpio),
                )
            elif anterior and nivel > anterior + 1:
                ctx.agregar(
                    regla="encabezado-salta-nivel",
                    categoria="Estructura",
                    severidad=Severidad.ADVERTENCIA,
                    criterio="1.3.1",
                    mensaje=f"La jerarquía salta del nivel {anterior} al nivel {nivel}.",
                    recomendacion=f"Usa «Título {anterior + 1}» o revisa la jerarquía: los niveles no deben saltarse.",
                    fragmento=_recortar(limpio),
                )
            if len(limpio) > 150:
                ctx.agregar(
                    regla="encabezado-muy-largo",
                    categoria="Estructura",
                    severidad=Severidad.SUGERENCIA,
                    criterio="2.4.6",
                    mensaje="Un encabezado tiene más de 150 caracteres.",
                    recomendacion="Acorta el título; probablemente parte de ese texto es un párrafo normal.",
                    fragmento=_recortar(limpio),
                )
            anterior = nivel
            continue

        if _RE_LISTA_MANUAL.match(texto) and ctx.estilos.prop_parrafo(parrafo, "numPr") is None:
            listas_manuales.append(limpio)

        if _parece_titulo(parrafo, limpio, ctx.estilos):
            falsos.append(limpio)

    for texto in falsos:
        ctx.agregar(
            regla="titulo-falso",
            categoria="Estructura",
            severidad=Severidad.ADVERTENCIA,
            criterio="1.3.1",
            mensaje="Este párrafo parece un título (corto y en negrita o letra grande) pero no usa un estilo de título.",
            recomendacion="Aplica el estilo «Título 1», «Título 2»… desde Inicio > Estilos, en lugar de solo poner negrita o agrandar la letra.",
            fragmento=_recortar(texto),
        )

    if not niveles:
        ctx.agregar(
            regla="sin-encabezados",
            categoria="Estructura",
            severidad=Severidad.ERROR if palabras >= 300 else Severidad.ADVERTENCIA,
            criterio="1.3.1",
            mensaje="El documento no usa estilos de título, así que no tiene estructura navegable.",
            recomendacion=(
                "Marca los títulos y subtítulos con los estilos «Título 1», «Título 2»… Las personas que usan "
                "lector de pantalla saltan entre títulos para orientarse, y Word los usa para la tabla de contenido."
            ),
        )

    if listas_manuales:
        ctx.agregar(
            regla="lista-manual",
            categoria="Estructura",
            severidad=Severidad.ADVERTENCIA,
            criterio="1.3.1",
            mensaje=f"{len(listas_manuales)} párrafo(s) simulan una lista con guiones, viñetas o números escritos a mano.",
            recomendacion="Usa los botones Viñetas o Numeración de Word para que el lector de pantalla anuncie la lista y su número de elementos.",
            fragmento=_recortar(listas_manuales[0]),
        )

    if rachas_vacias:
        ctx.agregar(
            regla="parrafos-vacios-repetidos",
            categoria="Estructura",
            severidad=Severidad.SUGERENCIA,
            criterio="1.3.1",
            mensaje=f"Hay {rachas_vacias} lugar(es) con tres o más párrafos vacíos seguidos usados para dar espacio.",
            recomendacion="Usa el espaciado de párrafo (Formato > Párrafo > Espaciado) o saltos de página; el lector de pantalla anuncia cada línea vacía.",
        )

    cuadros = _xp(ctx.cuerpo, ".//w:txbxContent[not(ancestor::mc:Fallback)]")
    if cuadros:
        ctx.agregar(
            regla="cuadros-de-texto",
            categoria="Estructura",
            severidad=Severidad.ADVERTENCIA,
            criterio="1.3.2",
            mensaje=f"El documento tiene {len(cuadros)} cuadro(s) de texto; su contenido puede leerse fuera de orden o no leerse.",
            recomendacion="Pasa ese texto al cuerpo del documento, o comprueba que su posición en el orden de lectura tiene sentido.",
            fragmento=_recortar(_texto(cuadros[0])) or None,
        )
    return niveles


def _parece_titulo(parrafo, limpio: str, estilos: Estilos) -> bool:
    if not (3 <= len(limpio) <= 100) or limpio.endswith((".", ",", ";")):
        return False
    if len(limpio.split()) > 15:
        return False
    runs = list(_runs_con_texto(parrafo))
    if not runs:
        return False
    todos_negrita = all(_activo(estilos.prop_texto(r, parrafo, "b")) for r, _ in runs)
    tamanos = [_tamano_pt(estilos, r, parrafo) for r, _ in runs]
    grande = min(tamanos) >= 14
    # Un párrafo en negrita que también es elemento de lista suele ser una lista, no un título.
    if estilos.prop_parrafo(parrafo, "numPr") is not None:
        return False
    return todos_negrita or grande


def _tamano_pt(estilos: Estilos, run, parrafo) -> float:
    sz = estilos.prop_texto(run, parrafo, "sz")
    try:
        return int(sz.get(W + "val")) / 2 if sz is not None else 10.0
    except (TypeError, ValueError):
        return 10.0


_RE_ALT_GENERICO = re.compile(
    r"^(imagen|image|picture|img|foto|figura|gr[áa]fico|chart|logo|dibujo|captura)\s*[\d_-]*$", re.IGNORECASE
)
_RE_ALT_ARCHIVO = re.compile(r"\.(png|jpe?g|gif|bmp|tiff?|emf|wmf|svg|webp)$", re.IGNORECASE)
_RE_ALT_AUTOMATICO = re.compile(r"descripci[óo]n generada autom[áa]ticamente|description automatically generated", re.IGNORECASE)


def _partes_con_contenido(documento) -> list[tuple[str, object]]:
    partes = [("cuerpo del documento", documento.part.element)]
    for parte in documento.part.package.iter_parts():
        nombre = str(parte.partname)
        m = re.match(r"^/word/(header|footer)\d*\.xml$", nombre)
        if m and hasattr(parte, "element"):
            etiqueta = "encabezado de página" if m.group(1) == "header" else "pie de página"
            partes.append((etiqueta, parte.element))
    return partes


def _contexto_cercano(el) -> str:
    parrafo = next(iter(_xp(el, "ancestor::w:p[1]")), None)
    if parrafo is None:
        return ""
    texto = _texto(parrafo).strip()
    if texto:
        return texto
    previo = next(iter(_xp(parrafo, "preceding-sibling::w:p[normalize-space(.)!=''][1]")), None)
    return _texto(previo).strip() if previo is not None else ""


def revisar_imagenes(ctx: Contexto) -> int:
    total = 0
    flotantes = 0
    for lugar, raiz in _partes_con_contenido(ctx.documento):
        # Imágenes, gráficos y SmartArt modernos (DrawingML). Los cuadros de texto se revisan aparte.
        for doc_pr in _xp(raiz, ".//wp:docPr[not(ancestor::mc:Fallback)]"):
            contenedor = doc_pr.getparent()
            if _xp(contenedor, ".//wps:txbx"):
                continue
            total += 1
            if etree.QName(contenedor).localname == "anchor":
                flotantes += 1
            decorativa = any(
                etree.QName(e).localname == "decorative" and e.get("val") in ("1", "true")
                for e in doc_pr.iter()
            )
            _evaluar_alt(ctx, total, lugar, doc_pr.get("descr", ""), decorativa, _contexto_cercano(doc_pr))
        # Imágenes antiguas (VML), comunes en documentos de Word 2007 o convertidos.
        for forma in _xp(raiz, ".//v:shape[v:imagedata][not(ancestor::mc:Choice)]"):
            total += 1
            _evaluar_alt(ctx, total, lugar, forma.get("alt", ""), False, _contexto_cercano(forma))

    if flotantes:
        ctx.agregar(
            regla="imagen-flotante",
            categoria="Imágenes",
            severidad=Severidad.SUGERENCIA,
            criterio="1.3.2",
            mensaje=f"{flotantes} imagen(es) u objeto(s) están flotando sobre el texto en lugar de estar en línea con él.",
            recomendacion="Clic derecho > Ajustar texto > «En línea con el texto», para que el orden de lectura sea predecible.",
        )
    return total


def _evaluar_alt(ctx: Contexto, numero: int, lugar: str, alt: str, decorativa: bool, cerca: str) -> None:
    alt = (alt or "").strip()
    ubicacion = f"Imagen {numero}, {lugar}"
    fragmento = f"Cerca de: «{_recortar(cerca, 60)}»" if cerca else None
    if decorativa:
        return
    if not alt:
        ctx.agregar(
            regla="imagen-sin-alt",
            categoria="Imágenes",
            severidad=Severidad.ERROR,
            criterio="1.1.1",
            mensaje="La imagen no tiene texto alternativo.",
            recomendacion=(
                "Clic derecho en la imagen > Ver texto alternativo, y describe en una o dos frases la información "
                "que aporta. Si es solo decorativa, marca «Decorativa»."
            ),
            ubicacion=ubicacion,
            fragmento=fragmento,
        )
    elif _RE_ALT_AUTOMATICO.search(alt):
        ctx.agregar(
            regla="imagen-alt-automatico",
            categoria="Imágenes",
            severidad=Severidad.ADVERTENCIA,
            criterio="1.1.1",
            mensaje="El texto alternativo fue generado automáticamente por Word y no ha sido revisado.",
            recomendacion="Revisa y reescribe la descripción, y borra la frase «Descripción generada automáticamente».",
            ubicacion=ubicacion,
            fragmento=f"Texto alternativo: «{_recortar(alt)}»",
        )
    elif _RE_ALT_GENERICO.match(alt) or _RE_ALT_ARCHIVO.search(alt):
        ctx.agregar(
            regla="imagen-alt-generico",
            categoria="Imágenes",
            severidad=Severidad.ERROR,
            criterio="1.1.1",
            mensaje="El texto alternativo no describe la imagen (es un nombre de archivo o una palabra genérica).",
            recomendacion="Reemplázalo por una descripción de lo que muestra o comunica la imagen.",
            ubicacion=ubicacion,
            fragmento=f"Texto alternativo: «{_recortar(alt)}»",
        )
    elif len(alt) > 250:
        ctx.agregar(
            regla="imagen-alt-largo",
            categoria="Imágenes",
            severidad=Severidad.SUGERENCIA,
            criterio="1.1.1",
            mensaje=f"El texto alternativo es muy largo ({len(alt)} caracteres).",
            recomendacion="Deja en el texto alternativo una descripción breve y pon el detalle (por ejemplo, los datos de una gráfica) en el cuerpo del documento.",
            ubicacion=ubicacion,
        )


def revisar_tablas(ctx: Contexto) -> int:
    tablas = _xp(ctx.cuerpo, ".//w:tbl[not(ancestor::mc:Fallback)]")
    for i, tabla in enumerate(tablas, start=1):
        filas = _xp(tabla, "w:tr")
        primera_celda = _recortar(_texto(filas[0]), 50) if filas else ""
        ubicacion = f"Tabla {i}"
        fragmento = f"Primera fila: «{primera_celda}»" if primera_celda else None
        columnas = max((len(_xp(f, "w:tc")) for f in filas), default=0)

        if len(filas) <= 1 or columnas <= 1:
            ctx.agregar(
                regla="tabla-de-diseno",
                categoria="Tablas",
                severidad=Severidad.SUGERENCIA,
                criterio="1.3.1",
                mensaje="La tabla tiene una sola fila o columna; puede que se use para maquetar y no para datos.",
                recomendacion="Si no contiene datos tabulares, reemplázala por párrafos, columnas o tabulaciones.",
                ubicacion=ubicacion,
                fragmento=fragmento,
            )
            continue

        encabezado = _xp(filas[0], "w:trPr/w:tblHeader")
        if not encabezado or not _activo(encabezado[0]):
            ctx.agregar(
                regla="tabla-sin-encabezado",
                categoria="Tablas",
                severidad=Severidad.ERROR,
                criterio="1.3.1",
                mensaje="La tabla no tiene una fila de encabezado definida.",
                recomendacion=(
                    "Selecciona la primera fila > Propiedades de tabla > Fila > marca «Repetir como fila de "
                    "encabezado en cada página». Así el lector de pantalla anuncia a qué columna pertenece cada dato."
                ),
                ubicacion=ubicacion,
                fragmento=fragmento,
            )
        elif any(not _texto(c).strip() for c in _xp(filas[0], "w:tc")):
            ctx.agregar(
                regla="tabla-encabezado-vacio",
                categoria="Tablas",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.3.1",
                mensaje="La fila de encabezado tiene celdas vacías.",
                recomendacion="Escribe un nombre para cada columna del encabezado.",
                ubicacion=ubicacion,
                fragmento=fragmento,
            )

        combinadas = _xp(tabla, "w:tr/w:tc/w:tcPr[w:vMerge or w:gridSpan[@w:val > 1] or w:hMerge]")
        if combinadas:
            ctx.agregar(
                regla="tabla-celdas-combinadas",
                categoria="Tablas",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.3.1",
                mensaje=f"La tabla tiene {len(combinadas)} celda(s) combinadas o divididas.",
                recomendacion="Las celdas combinadas confunden a los lectores de pantalla. Si es posible, simplifica la tabla o divídela en varias tablas sencillas.",
                ubicacion=ubicacion,
                fragmento=fragmento,
            )

        if _xp(tabla, "w:tr/w:tc//w:tbl"):
            ctx.agregar(
                regla="tabla-anidada",
                categoria="Tablas",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.3.1",
                mensaje="La tabla contiene otra tabla dentro.",
                recomendacion="Evita tablas anidadas; sepáralas en tablas independientes.",
                ubicacion=ubicacion,
                fragmento=fragmento,
            )

        if not _xp(tabla, "w:tblPr/w:tblCaption[@w:val!=''] | w:tblPr/w:tblDescription[@w:val!='']"):
            ctx.agregar(
                regla="tabla-sin-descripcion",
                categoria="Tablas",
                severidad=Severidad.SUGERENCIA,
                criterio="1.3.1",
                mensaje="La tabla no tiene título ni descripción en su texto alternativo.",
                recomendacion="Propiedades de tabla > Texto alternativo: agrega un título corto que diga qué muestra la tabla.",
                ubicacion=ubicacion,
                fragmento=fragmento,
            )
    return len(tablas)


def _fondo(ctx: Contexto, run, parrafo, fondo_pagina: str) -> str:
    resaltado = ctx.estilos.prop_texto(run, parrafo, "highlight")
    if resaltado is not None and resaltado.get(W + "val") in RESALTADOS:
        return RESALTADOS[resaltado.get(W + "val")]
    sombreado = ctx.estilos.prop_texto(run, parrafo, "shd")
    if sombreado is not None and normalizar_hex(sombreado.get(W + "fill")):
        return normalizar_hex(sombreado.get(W + "fill"))
    sombreado_p = ctx.estilos.prop_parrafo(parrafo, "shd")
    if sombreado_p is not None and normalizar_hex(sombreado_p.get(W + "fill")):
        return normalizar_hex(sombreado_p.get(W + "fill"))
    celda = next(iter(_xp(parrafo, "ancestor::w:tc[1]/w:tcPr/w:shd/@w:fill")), None)
    if normalizar_hex(celda):
        return normalizar_hex(celda)
    return fondo_pagina


def revisar_contraste(ctx: Contexto) -> None:
    fondo_pagina = normalizar_hex(next(iter(_xp(ctx.documento.element, "w:background/@w:color")), None)) or "FFFFFF"
    grupos: dict[tuple, dict] = defaultdict(lambda: {"n": 0, "fragmento": ""})

    for parrafo in _parrafos_cuerpo(ctx.cuerpo):
        for run, texto in _runs_con_texto(parrafo):
            if _activo(ctx.estilos.prop_texto(run, parrafo, "vanish")):
                continue
            fondo = _fondo(ctx, run, parrafo, fondo_pagina)
            color_el = ctx.estilos.prop_texto(run, parrafo, "color")
            frente = normalizar_hex(color_el.get(W + "val")) if color_el is not None else None
            frente = frente or color_automatico(fondo)
            tamano = _tamano_pt(ctx.estilos, run, parrafo)
            negrita = _activo(ctx.estilos.prop_texto(run, parrafo, "b"))
            minimo = minimo_requerido(tamano, negrita)
            razon = razon_contraste(frente, fondo)
            if razon < minimo:
                clave = (frente, fondo, minimo, round(razon, 2))
                grupos[clave]["n"] += 1
                if not grupos[clave]["fragmento"]:
                    grupos[clave]["fragmento"] = texto

    for (frente, fondo, minimo, razon), datos in sorted(grupos.items(), key=lambda kv: kv[0][3]):
        tipo = "grande" if minimo == 3.0 else "normal"
        ctx.agregar(
            regla="contraste-insuficiente",
            categoria="Contraste",
            severidad=Severidad.ERROR,
            criterio="1.4.3",
            mensaje=(
                f"Texto {tipo} con color #{frente} sobre fondo #{fondo}: contraste {razon}:1, "
                f"el mínimo es {minimo:g}:1 ({datos['n']} fragmento(s))."
            ),
            recomendacion="Oscurece el color del texto o aclara el fondo. Puedes probar combinaciones con el Colour Contrast Analyser o webaim.org/resources/contrastchecker.",
            fragmento=_recortar(datos["fragmento"]),
        )


_ENLACES_GENERICOS = {
    "aquí", "aqui", "clic aquí", "clic aqui", "click aquí", "click aqui", "haga clic aquí", "haz clic aquí",
    "dé clic aquí", "de clic aquí", "pinche aquí", "presione aquí", "enlace", "link", "este enlace",
    "ver", "ver más", "más", "leer más", "más información", "descargar", "acá", "click", "clic",
}


def revisar_enlaces(ctx: Contexto) -> int:
    enlaces = _xp(ctx.cuerpo, ".//w:hyperlink[not(ancestor::mc:Fallback)]")
    for enlace in enlaces:
        texto = _texto(enlace).strip()
        normal = texto.lower().strip(" .:»«\"'")
        if not texto:
            continue
        if normal in _ENLACES_GENERICOS:
            ctx.agregar(
                regla="enlace-generico",
                categoria="Enlaces",
                severidad=Severidad.ADVERTENCIA,
                criterio="2.4.4",
                mensaje="El texto del enlace no dice a dónde lleva.",
                recomendacion="Usa como enlace un texto que describa el destino, por ejemplo «Resolución 1519 de 2020 (PDF)» en lugar de «clic aquí».",
                fragmento=f"«{texto}»",
            )
        elif re.match(r"^(https?://|www\.)", normal) and len(texto) > 40:
            ctx.agregar(
                regla="enlace-url-larga",
                categoria="Enlaces",
                severidad=Severidad.SUGERENCIA,
                criterio="2.4.4",
                mensaje="El enlace muestra una dirección web larga, que el lector de pantalla lee carácter por carácter.",
                recomendacion="Reemplaza la dirección visible por un texto descriptivo (Insertar > Vínculo > Texto que se mostrará).",
                fragmento=_recortar(texto, 60),
            )
    return len(enlaces)


# ---------------------------------------------------------------------------
# Puntaje e informe
# ---------------------------------------------------------------------------

_PENALIZACION = {
    # (primer caso, cada caso adicional, tope por regla)
    Severidad.ERROR: (12, 2, 25),
    Severidad.ADVERTENCIA: (5, 1, 10),
    Severidad.SUGERENCIA: (1, 0, 2),
}


def calcular_puntaje(hallazgos: list[Hallazgo]) -> int:
    por_regla: dict[str, list[Hallazgo]] = defaultdict(list)
    for h in hallazgos:
        por_regla[h.regla].append(h)
    descuento = 0
    for lista in por_regla.values():
        primero, adicional, tope = _PENALIZACION[lista[0].severidad]
        descuento += min(tope, primero + adicional * (len(lista) - 1))
    return max(0, 100 - descuento)


def interpretar_puntaje(puntaje: int, errores: int) -> str:
    if errores == 0 and puntaje >= 90:
        return "Accesible: revisa las advertencias con criterio humano"
    if puntaje >= 75:
        return "Casi accesible: faltan correcciones puntuales"
    if puntaje >= 50:
        return "Con barreras importantes"
    return "No accesible: requiere corrección completa"


def revisar_docx(archivo: str | bytes | BinaryIO, nombre: str | None = None) -> Informe:
    """Revisa un .docx y devuelve el informe de accesibilidad."""
    if isinstance(archivo, bytes):
        fuente: object = io.BytesIO(archivo)
    else:
        fuente = archivo
    try:
        documento = Document(fuente)
    except (PackageNotFoundError, KeyError, ValueError, etree.XMLSyntaxError) as exc:
        raise DocumentoInvalido("El archivo no es un documento Word (.docx) válido.") from exc
    except Exception as exc:  # zip corrupto u otros formatos (.doc, .pdf renombrado)
        raise DocumentoInvalido("No se pudo abrir el archivo como documento Word (.docx).") from exc

    cuerpo = documento.element.body
    ctx = Contexto(documento=documento, estilos=Estilos(documento), cuerpo=cuerpo)

    texto_total = " ".join(_texto(p) for p in _parrafos_cuerpo(cuerpo))
    palabras = len(re.findall(r"\w+", texto_total))

    revisar_metadatos(ctx)
    idioma = revisar_idioma(ctx)
    niveles = revisar_estructura(ctx, palabras)
    n_imagenes = revisar_imagenes(ctx)
    n_tablas = revisar_tablas(ctx)
    revisar_contraste(ctx)
    n_enlaces = revisar_enlaces(ctx)
    ctx.cerrar()

    orden = {Severidad.ERROR: 0, Severidad.ADVERTENCIA: 1, Severidad.SUGERENCIA: 2}
    hallazgos = sorted(ctx.hallazgos, key=lambda h: (orden[h.severidad], CATEGORIAS.index(h.categoria)))

    resumen = []
    for categoria in CATEGORIAS:
        de_cat = [h for h in hallazgos if h.categoria == categoria]
        resumen.append(
            ResumenCategoria(
                categoria=categoria,
                errores=sum(h.severidad == Severidad.ERROR for h in de_cat),
                advertencias=sum(h.severidad == Severidad.ADVERTENCIA for h in de_cat),
                sugerencias=sum(h.severidad == Severidad.SUGERENCIA for h in de_cat),
            )
        )

    errores = sum(r.errores for r in resumen)
    puntaje = calcular_puntaje(hallazgos)
    return Informe(
        archivo=nombre or getattr(archivo, "name", None) or "documento.docx",
        puntaje=puntaje,
        nivel=interpretar_puntaje(puntaje, errores),
        cumple_aa=errores == 0,
        titulo=(documento.core_properties.title or None),
        idioma=idioma,
        estadisticas=EstadisticasDocumento(
            parrafos=len(_parrafos_cuerpo(cuerpo)),
            encabezados=len(niveles),
            imagenes=n_imagenes,
            tablas=n_tablas,
            enlaces=n_enlaces,
            palabras=palabras,
        ),
        resumen=resumen,
        hallazgos=hallazgos,
        version_motor=VERSION_MOTOR,
    )
