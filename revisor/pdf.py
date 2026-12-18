"""Motor de revisión de accesibilidad para documentos PDF.

Combina dos lecturas del mismo archivo:

* pikepdf para la estructura interna: catálogo (título, idioma, etiquetas), árbol de
  estructura (etiquetas H1, P, Figure, Table…), anotaciones (enlaces y campos de
  formulario) y los flujos de contenido, para saber qué se dibujó fuera de las etiquetas.
* pdfplumber (pdfminer) para el texto visible: cada carácter trae su posición, tamaño,
  fuente, color y el identificador de contenido marcado (MCID) que lo une a su etiqueta.

Las reglas siguen WCAG 2.1 AA / NTC 5854 con las técnicas PDF del W3C y los requisitos
de PDF/UA (ISO 14289-1) que se pueden comprobar automáticamente.
"""

from __future__ import annotations

import io
import re
import statistics
import warnings
from collections import defaultdict
from dataclasses import dataclass, field
from typing import BinaryIO

import pdfplumber
import pikepdf

from .comun import DocumentoInvalido, Recolector, construir_informe
from .contraste import minimo_requerido, razon_contraste
from .modelos import EstadisticasDocumento, Informe, Severidad
from .motor import (
    _ENLACES_GENERICOS,
    _RE_ALT_ARCHIVO,
    _RE_ALT_AUTOMATICO,
    _RE_ALT_GENERICO,
    _RE_LISTA_MANUAL,
    _TITULOS_GENERICOS,
    _idioma_probable,
    _recortar,
)

CATEGORIAS_PDF = [
    "Metadatos", "Idioma", "Etiquetado", "Estructura", "Imágenes", "Tablas", "Contraste", "Enlaces", "Formularios",
]

# Tipos de estructura estándar de PDF 1.7 y PDF 2.0. Las etiquetas propias se traducen con /RoleMap.
TIPOS_ESTANDAR = set(
    "Document DocumentFragment Part Art Sect Div Aside BlockQuote Caption TOC TOCI Index NonStruct Private "
    "Title P H H1 H2 H3 H4 H5 H6 L LI Lbl LBody Table TR TH TD THead TBody TFoot Span Quote Note FENote "
    "Reference BibEntry Code Link Annot Ruby RB RT RP Warichu WT WP Figure Formula Form Em Strong Sub Artifact".split()
)
_RE_HN = re.compile(r"^H([1-6])$")
_RE_NEGRITA = re.compile(r"bold|black|heavy|semibold|demi", re.IGNORECASE)

MAX_ELEMENTOS = 100_000  # protección ante árboles de estructura enormes o circulares
MAX_CARACTERES_CONTRASTE = 200_000


# ---------------------------------------------------------------------------
# Lectura del árbol de estructura
# ---------------------------------------------------------------------------


@dataclass(eq=False)
class Elemento:
    tipo: str              # tipo estándar, ya traducido con /RoleMap
    original: str          # nombre de la etiqueta tal como está en el PDF
    obj: pikepdf.Dictionary
    padre: "Elemento | None"
    pagina: int | None     # índice de página (0..n-1) heredado de /Pg
    hijos: list["Elemento"] = field(default_factory=list)
    mcids: list[tuple[int, int]] = field(default_factory=list)  # (página, MCID) en orden de lectura
    objrs: list[tuple[int, int]] = field(default_factory=list)  # objgen de anotaciones referenciadas

    def ancestros(self):
        e = self.padre
        while e is not None:
            yield e
            e = e.padre

    def descendientes(self):
        pila = list(reversed(self.hijos))
        while pila:
            e = pila.pop()
            yield e
            pila.extend(reversed(e.hijos))

    def todos_los_mcids(self) -> list[tuple[int, int]]:
        res = list(self.mcids)
        for d in self.descendientes():
            res.extend(d.mcids)
        return res

    def atributo(self, owner: str, nombre: str):
        """Busca un atributo (p. ej. /Table /Scope) en /A, que puede ser diccionario o arreglo."""
        a = self.obj.get("/A")
        if a is None:
            return None
        lista = list(a) if isinstance(a, pikepdf.Array) else [a]
        for d in lista:
            if isinstance(d, pikepdf.Dictionary) and str(d.get("/O", "")) == "/" + owner and ("/" + nombre) in d:
                return d.get("/" + nombre)
        return None


def _nombre(obj) -> str:
    return str(obj)[1:] if isinstance(obj, pikepdf.Name) else str(obj or "")


def _texto_pdf(obj) -> str:
    if obj is None:
        return ""
    try:
        return str(obj).strip()
    except Exception:  # cadenas con codificación rota
        return ""


def _objgen(obj) -> tuple[int, int]:
    try:
        return tuple(obj.objgen)
    except Exception:
        return (0, 0)


class Arbol:
    def __init__(self, pdf: pikepdf.Pdf):
        self.raiz_obj = pdf.Root.get("/StructTreeRoot")
        self.paginas = {_objgen(p.obj): i for i, p in enumerate(pdf.pages)}
        self.elementos: list[Elemento] = []
        self.rolemap: dict[str, str] = {}
        if self.raiz_obj is None:
            return
        rm = self.raiz_obj.get("/RoleMap")
        if isinstance(rm, pikepdf.Dictionary):
            self.rolemap = {k[1:]: _nombre(v) for k, v in rm.items()}
        self._recorrer()

    def rol(self, etiqueta: str) -> str:
        vistos = set()
        while etiqueta not in TIPOS_ESTANDAR and etiqueta in self.rolemap and etiqueta not in vistos:
            vistos.add(etiqueta)
            etiqueta = self.rolemap[etiqueta]
        return etiqueta

    def _pagina(self, d, heredada):
        pg = d.get("/Pg") if isinstance(d, pikepdf.Dictionary) else None
        return self.paginas.get(_objgen(pg), heredada) if pg is not None else heredada

    def _recorrer(self) -> None:
        vistos: set = set()
        # pila de (objeto, padre, página heredada)
        pila = [(k, None, None) for k in reversed(_como_lista(self.raiz_obj.get("/K")))]
        while pila and len(self.elementos) < MAX_ELEMENTOS:
            obj, padre, pagina = pila.pop()
            if isinstance(obj, int) and not isinstance(obj, bool):
                if padre is not None and pagina is not None:
                    padre.mcids.append((pagina, int(obj)))
                continue
            if not isinstance(obj, pikepdf.Dictionary):
                continue
            tipo_obj = _nombre(obj.get("/Type"))
            if tipo_obj == "MCR":
                pg = self._pagina(obj, pagina)
                if padre is not None and pg is not None and "/MCID" in obj:
                    padre.mcids.append((pg, int(obj.MCID)))
                continue
            if tipo_obj == "OBJR":
                if padre is not None and "/Obj" in obj:
                    padre.objrs.append(_objgen(obj.Obj))
                continue
            if "/S" not in obj:
                continue
            clave = _objgen(obj)
            if clave != (0, 0):
                if clave in vistos:
                    continue
                vistos.add(clave)
            original = _nombre(obj.S)
            pg = self._pagina(obj, pagina)
            el = Elemento(tipo=self.rol(original), original=original, obj=obj, padre=padre, pagina=pg)
            self.elementos.append(el)
            if padre is not None:
                padre.hijos.append(el)
            for k in reversed(_como_lista(obj.get("/K"))):
                pila.append((k, el, pg))

    def de_tipo(self, *tipos: str) -> list[Elemento]:
        return [e for e in self.elementos if e.tipo in tipos]


def _como_lista(obj) -> list:
    if obj is None:
        return []
    if isinstance(obj, pikepdf.Array):
        return list(obj)
    return [obj]


# ---------------------------------------------------------------------------
# Flujos de contenido: qué se dibuja dentro y fuera de las etiquetas
# ---------------------------------------------------------------------------


@dataclass
class ContenidoPagina:
    textos_sin_etiqueta: int = 0
    imagenes: list = field(default_factory=list)  # "artefacto" | "suelta" | (página, mcid)


_OPS_TEXTO = {"Tj", "TJ", "'", '"'}


def _analizar_contenido(pdf: pikepdf.Pdf) -> list[ContenidoPagina]:
    resultado = []
    for indice, pagina in enumerate(pdf.pages):
        info = ContenidoPagina()
        try:
            _recorrer_flujo(pagina.obj, pagina.obj.get("/Resources"), indice, [], info, 0, set())
        except Exception:  # flujos dañados: no se reportan como contenido sin etiquetar
            pass
        resultado.append(info)
    return resultado


def _recorrer_flujo(flujo, recursos, pagina: int, pila: list, info: ContenidoPagina, nivel: int, vistos: set) -> None:
    propiedades = recursos.get("/Properties") if isinstance(recursos, pikepdf.Dictionary) else None
    xobjetos = recursos.get("/XObject") if isinstance(recursos, pikepdf.Dictionary) else None
    for instr in pikepdf.parse_content_stream(flujo):
        op = str(instr.operator)
        if op == "BMC":
            pila.append((_nombre(instr.operands[0]), None))
        elif op == "BDC":
            etiqueta = _nombre(instr.operands[0])
            props = instr.operands[1] if len(instr.operands) > 1 else None
            if isinstance(props, pikepdf.Name) and isinstance(propiedades, pikepdf.Dictionary):
                props = propiedades.get(str(props))
            mcid = int(props.MCID) if isinstance(props, pikepdf.Dictionary) and "/MCID" in props else None
            pila.append((etiqueta, mcid))
        elif op == "EMC":
            if pila:
                pila.pop()
        elif op in _OPS_TEXTO:
            if not pila:
                info.textos_sin_etiqueta += 1
        elif op == "INLINE IMAGE":
            info.imagenes.append(_estado_marcado(pila, pagina))
        elif op == "Do" and isinstance(xobjetos, pikepdf.Dictionary):
            xo = xobjetos.get(str(instr.operands[0]))
            if not isinstance(xo, pikepdf.Stream):
                continue
            subtipo = _nombre(xo.get("/Subtype"))
            if subtipo == "Image":
                info.imagenes.append(_estado_marcado(pila, pagina))
            elif subtipo == "Form" and nivel < 4 and _objgen(xo) not in vistos:
                vistos.add(_objgen(xo))
                if any(e == "Artifact" for e, _ in pila):
                    continue
                _recorrer_flujo(xo, xo.get("/Resources", recursos), pagina, list(pila), info, nivel + 1, vistos)


def _estado_marcado(pila: list, pagina: int):
    if not pila:
        return "suelta"
    if any(etiqueta == "Artifact" for etiqueta, _ in pila):
        return "artefacto"
    for _, mcid in reversed(pila):
        if mcid is not None:
            return (pagina, mcid)
    return "suelta"


# ---------------------------------------------------------------------------
# Texto visible (pdfplumber)
# ---------------------------------------------------------------------------


@dataclass
class Texto:
    paginas: list            # objetos de página de pdfplumber
    caracteres: list[list[dict]]
    por_mcid: dict[tuple[int, int], list[dict]]

    def de_mcids(self, mcids) -> str:
        partes = ("".join(c["text"] for c in self.por_mcid.get(m, [])) for m in mcids)
        return " ".join(" ".join(partes).split())

    def caracteres_de(self, mcids) -> list[dict]:
        return [c for m in mcids for c in self.por_mcid.get(m, [])]


def _leer_texto(plumber) -> Texto:
    paginas, caracteres, por_mcid = [], [], defaultdict(list)
    for i, pagina in enumerate(plumber.pages):
        try:
            chars = pagina.chars
        except Exception:
            chars = []
        paginas.append(pagina)
        caracteres.append(chars)
        for c in chars:
            if c.get("mcid") is not None:
                por_mcid[(i, c["mcid"])].append(c)
    return Texto(paginas, caracteres, por_mcid)


def descripcion_util(texto: str) -> bool:
    """Una descripción de enlace que sirve: no vacía, no genérica y no una dirección web."""
    t = (texto or "").strip()
    normal = t.lower().strip(" .:»«\"'")
    return bool(t) and normal not in _ENLACES_GENERICOS and not normal.startswith(("http", "www.", "mailto:"))


def _ilegible(c: dict) -> bool:
    t = c["text"]
    return t.startswith("(cid:") or t == "\ufffd" or any(0xE000 <= ord(x) <= 0xF8FF for x in t)


def _negrita(c: dict) -> bool:
    return bool(_RE_NEGRITA.search(c.get("fontname") or ""))


# ---------------------------------------------------------------------------
# Contexto
# ---------------------------------------------------------------------------


class ContextoPdf(Recolector):
    def __init__(self, pdf: pikepdf.Pdf, texto: Texto, arbol: Arbol, contenido: list[ContenidoPagina]):
        super().__init__()
        self.pdf = pdf
        self.texto = texto
        self.arbol = arbol
        self.contenido = contenido
        self.etiquetado = arbol.raiz_obj is not None and bool(arbol.elementos)
        todos = [c for pag in texto.caracteres for c in pag]
        self.texto_total = "".join(c["text"] for c in todos)
        self.palabras = len(re.findall(r"\w+", self.texto_total))
        tamanos = [round(c["size"], 1) for c in todos if c["text"].strip()]
        self.tamano_cuerpo = statistics.median(tamanos) if tamanos else 10.0

    @property
    def n_paginas(self) -> int:
        return len(self.pdf.pages)


def _pag(indice: int | None) -> str | None:
    return f"Página {indice + 1}" if indice is not None else None


def _ubicacion(el: Elemento) -> str | None:
    if el.pagina is not None:
        return _pag(el.pagina)
    for pagina, _ in el.todos_los_mcids()[:1]:
        return _pag(pagina)
    return None


# ---------------------------------------------------------------------------
# Verificaciones
# ---------------------------------------------------------------------------


def _titulo(pdf: pikepdf.Pdf) -> str:
    titulo = ""
    try:
        titulo = _texto_pdf(pdf.docinfo.get("/Title"))
    except Exception:
        pass
    if not titulo:
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                with pdf.open_metadata(set_pikepdf_as_editor=False, update_docinfo=False) as meta:
                    titulo = (meta.get("dc:title") or "").strip()
        except Exception:
            pass
    return titulo


def revisar_metadatos(ctx: ContextoPdf) -> str:
    titulo = _titulo(ctx.pdf)
    if not titulo:
        ctx.agregar(
            regla="metadatos-sin-titulo",
            categoria="Metadatos",
            severidad=Severidad.ERROR,
            criterio="2.4.2",
            mensaje="El PDF no tiene título en sus propiedades.",
            recomendacion=(
                "Si lo exportas desde Word, pon el título en Archivo > Información > Propiedades > Título antes de "
                "guardar como PDF. En Acrobat: Archivo > Propiedades > Descripción > Título."
            ),
        )
    elif _TITULOS_GENERICOS.match(titulo) or re.search(r"\.(docx?|pdf|pptx?|xlsx?)$", titulo, re.IGNORECASE):
        ctx.agregar(
            regla="metadatos-titulo-generico",
            categoria="Metadatos",
            severidad=Severidad.ADVERTENCIA,
            criterio="2.4.2",
            mensaje=f"El título del PDF parece genérico: «{titulo}».",
            recomendacion="Cambia el título por uno que describa el contenido (Acrobat: Archivo > Propiedades > Descripción).",
        )

    preferencias = ctx.pdf.Root.get("/ViewerPreferences")
    muestra_titulo = isinstance(preferencias, pikepdf.Dictionary) and bool(preferencias.get("/DisplayDocTitle", False))
    if titulo and not muestra_titulo:
        ctx.agregar(
            regla="pdf-titulo-no-visible",
            categoria="Metadatos",
            severidad=Severidad.ADVERTENCIA,
            criterio="2.4.2",
            mensaje="Al abrir el PDF, la ventana muestra el nombre del archivo en lugar del título del documento.",
            recomendacion="En Acrobat: Archivo > Propiedades > Vista inicial > Mostrar: «Título del documento».",
        )

    if ctx.pdf.is_encrypted and not ctx.pdf.allow.accessibility:
        ctx.agregar(
            regla="pdf-bloquea-tecnologias-apoyo",
            categoria="Metadatos",
            severidad=Severidad.ERROR,
            criterio="4.1.2",
            mensaje="La seguridad del PDF impide que los lectores de pantalla extraigan el texto.",
            recomendacion=(
                "Quita la restricción o, si el documento debe estar protegido, permite «Habilitar el acceso a texto "
                "para dispositivos de lectura de pantalla» (Acrobat: Proteger > Seguridad avanzada)."
            ),
        )
    return titulo


def revisar_idioma(ctx: ContextoPdf) -> str | None:
    declarado = _texto_pdf(ctx.pdf.Root.get("/Lang")) or None
    probable = _idioma_probable(ctx.texto_total)
    if not declarado:
        ctx.agregar(
            regla="idioma-no-definido",
            categoria="Idioma",
            severidad=Severidad.ERROR,
            criterio="3.1.1",
            mensaje="El PDF no declara su idioma principal.",
            recomendacion=(
                "En Word, define el idioma del documento antes de exportar (Revisar > Idioma). En Acrobat: "
                "Archivo > Propiedades > Avanzadas > Opciones de lectura > Idioma: «Español»."
            ),
        )
    elif probable and not declarado.lower().startswith(probable):
        ctx.agregar(
            regla="idioma-no-coincide",
            categoria="Idioma",
            severidad=Severidad.ERROR,
            criterio="3.1.1",
            mensaje=f"El idioma declarado es «{declarado}», pero el texto parece estar en «{probable}».",
            recomendacion="Corrige el idioma en Acrobat (Archivo > Propiedades > Avanzadas > Idioma) o en el documento original antes de exportar.",
        )
    return declarado


def revisar_etiquetado(ctx: ContextoPdf) -> None:
    pdf = ctx.pdf
    mark_info = pdf.Root.get("/MarkInfo")
    marcado = isinstance(mark_info, pikepdf.Dictionary) and bool(mark_info.get("/Marked", False))

    if not ctx.etiquetado:
        ctx.agregar(
            regla="pdf-sin-etiquetas",
            categoria="Etiquetado",
            severidad=Severidad.ERROR,
            criterio="1.3.1",
            mensaje="El PDF no está etiquetado: los lectores de pantalla no reciben su estructura (títulos, listas, tablas ni texto alternativo).",
            recomendacion=(
                "Vuelve a generarlo desde el original. En Word: Archivo > Guardar como > PDF > Opciones > marca "
                "«Etiquetas de la estructura del documento para accesibilidad». Si no tienes el original, usa "
                "Acrobat Pro > Accesibilidad > Etiquetar automáticamente y revisa el resultado."
            ),
        )
    elif not marcado:
        ctx.agregar(
            regla="pdf-markinfo",
            categoria="Etiquetado",
            severidad=Severidad.ADVERTENCIA,
            criterio="1.3.1",
            mensaje="El PDF tiene etiquetas pero no se declara como etiquetado (falta /MarkInfo /Marked), y algunos lectores las ignoran.",
            recomendacion="Guárdalo de nuevo con Acrobat Pro o regénéralo desde el original con la opción de etiquetas activada.",
        )

    # PDF escaneado: páginas con imágenes y sin texto seleccionable.
    sin_texto = [
        i for i, (chars, cont) in enumerate(zip(ctx.texto.caracteres, ctx.contenido))
        if cont.imagenes and not any(c["text"].strip() for c in chars)
    ]
    hay_texto = any(c["text"].strip() for pag in ctx.texto.caracteres for c in pag)
    if sin_texto and not hay_texto:
        ctx.agregar(
            regla="pdf-escaneado",
            categoria="Etiquetado",
            severidad=Severidad.ERROR,
            criterio="1.1.1",
            mensaje="El PDF parece escaneado: sus páginas son imágenes y no tienen texto que un lector de pantalla pueda leer.",
            recomendacion=(
                "Lo mejor es generar el PDF desde el documento original. Si solo existe el escaneo, aplica "
                "reconocimiento de texto (Acrobat: Escanear y OCR > Reconocer texto), corrige los errores y etiquétalo."
            ),
        )
    else:
        for i in sin_texto:
            ctx.agregar(
                regla="pdf-pagina-sin-texto",
                categoria="Etiquetado",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.4.5",
                mensaje="La página no tiene texto seleccionable, solo imágenes. Si contiene texto escaneado, no se puede leer.",
                recomendacion="Si la página es un escaneo, aplica reconocimiento de texto (OCR) o reemplázala por la versión digital.",
                ubicacion=_pag(i),
            )

    # Fuentes sin correspondencia Unicode: el texto se extrae como símbolos sin sentido.
    total = sum(1 for pag in ctx.texto.caracteres for c in pag if c["text"].strip())
    ilegibles = sum(1 for pag in ctx.texto.caracteres for c in pag if _ilegible(c))
    if total and ilegibles / total > 0.02:
        ctx.agregar(
            regla="pdf-texto-ilegible",
            categoria="Etiquetado",
            severidad=Severidad.ERROR,
            criterio="1.3.1",
            mensaje=f"El {round(100 * ilegibles / total)} % del texto no se puede convertir a caracteres legibles; el lector de pantalla leerá símbolos sin sentido.",
            recomendacion=(
                "Las fuentes del PDF no traen su tabla de correspondencia Unicode. Vuelve a generarlo desde el "
                "original con fuentes incrustadas estándar (no imprimas a PDF como imagen)."
            ),
        )

    if ctx.etiquetado:
        for i, cont in enumerate(ctx.contenido):
            sueltas = sum(1 for e in cont.imagenes if e == "suelta")
            if cont.textos_sin_etiqueta or sueltas:
                partes = []
                if cont.textos_sin_etiqueta:
                    partes.append(f"{cont.textos_sin_etiqueta} bloque(s) de texto")
                if sueltas:
                    partes.append(f"{sueltas} imagen(es)")
                ctx.agregar(
                    regla="pdf-contenido-sin-etiquetar",
                    categoria="Etiquetado",
                    severidad=Severidad.ADVERTENCIA,
                    criterio="1.3.1",
                    mensaje=f"Hay contenido fuera de las etiquetas ({' y '.join(partes)}): el lector de pantalla puede omitirlo o leerlo en desorden.",
                    recomendacion=(
                        "En Acrobat Pro abre el panel Etiquetas o Orden de lectura y etiqueta ese contenido, o márcalo "
                        "como artefacto si es decorativo (encabezados y pies repetidos, líneas, fondos)."
                    ),
                    ubicacion=_pag(i),
                )

    # Orden de tabulación en páginas con enlaces o campos (técnica PDF3).
    paginas_tabs = []
    for i, pagina in enumerate(pdf.pages):
        anotaciones = [a for a in _como_lista(pagina.obj.get("/Annots")) if isinstance(a, pikepdf.Dictionary)]
        interactivas = [a for a in anotaciones if _nombre(a.get("/Subtype")) in ("Link", "Widget")]
        if interactivas and _nombre(pagina.obj.get("/Tabs")) != "S":
            paginas_tabs.append(i + 1)
    if paginas_tabs and ctx.etiquetado:
        ctx.agregar(
            regla="pdf-orden-tabulacion",
            categoria="Etiquetado",
            severidad=Severidad.ADVERTENCIA,
            criterio="2.4.3",
            mensaje=f"{len(paginas_tabs)} página(s) con enlaces o campos no siguen la estructura del documento al navegar con el tabulador.",
            recomendacion="En Acrobat: panel Miniaturas de página > Propiedades de página > Orden de tabulación: «Usar estructura del documento».",
            ubicacion="Páginas " + ", ".join(map(str, paginas_tabs[:20])) + ("…" if len(paginas_tabs) > 20 else ""),
        )


def _nivel(el: Elemento) -> int | None:
    m = _RE_HN.match(el.tipo)
    return int(m.group(1)) if m else None


def revisar_estructura(ctx: ContextoPdf) -> int:
    """Devuelve el número de encabezados."""
    if not ctx.etiquetado:
        return 0
    encabezados = ctx.arbol.de_tipo("H", "H1", "H2", "H3", "H4", "H5", "H6")
    anterior = 0
    for h in encabezados:
        texto = ctx.texto.de_mcids(h.todos_los_mcids()).strip() or _texto_pdf(h.obj.get("/ActualText"))
        if not texto:
            ctx.agregar(
                regla="encabezado-vacio",
                categoria="Estructura",
                severidad=Severidad.ADVERTENCIA,
                criterio="2.4.6",
                mensaje=f"Hay una etiqueta de encabezado «{h.original}» sin texto.",
                recomendacion="Elimina la etiqueta vacía en el panel Etiquetas de Acrobat o corrige el título en el original.",
                ubicacion=_ubicacion(h),
            )
            continue
        nivel = _nivel(h)
        if nivel is None:
            continue
        if anterior == 0 and nivel > 1:
            ctx.agregar(
                regla="encabezado-no-inicia-en-1",
                categoria="Estructura",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.3.1",
                mensaje=f"El primer encabezado es de nivel {nivel}; lo esperado es empezar en nivel 1.",
                recomendacion="Etiqueta el título principal como H1 (en Word, aplica el estilo «Título 1» antes de exportar).",
                ubicacion=_ubicacion(h),
                fragmento=_recortar(texto),
            )
        elif anterior and nivel > anterior + 1:
            ctx.agregar(
                regla="encabezado-salta-nivel",
                categoria="Estructura",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.3.1",
                mensaje=f"La jerarquía salta del nivel {anterior} al nivel {nivel}.",
                recomendacion=f"Usa H{anterior + 1} o revisa la jerarquía: los niveles no deben saltarse.",
                ubicacion=_ubicacion(h),
                fragmento=_recortar(texto),
            )
        anterior = nivel

    if not encabezados and (ctx.palabras >= 150 or ctx.n_paginas > 1):
        ctx.agregar(
            regla="sin-encabezados",
            categoria="Estructura",
            severidad=Severidad.ERROR if ctx.palabras >= 300 else Severidad.ADVERTENCIA,
            criterio="1.3.1",
            mensaje="El PDF no tiene etiquetas de encabezado (H1, H2…), así que no tiene estructura navegable.",
            recomendacion=(
                "En el original, marca los títulos con los estilos «Título 1», «Título 2»… y vuelve a exportar. "
                "En Acrobat Pro puedes cambiar la etiqueta P de cada título por H1, H2… en el panel Etiquetas."
            ),
        )

    # Párrafos que parecen títulos o listas escritas a mano.
    falsos, manuales = [], []
    for p in ctx.arbol.de_tipo("P"):
        if any(a.tipo in ("Table", "L", "TOC", "Figure") for a in p.ancestros()):
            continue
        chars = [c for c in ctx.texto.caracteres_de(p.todos_los_mcids()) if c["text"].strip()]
        texto = " ".join(ctx.texto.de_mcids(p.todos_los_mcids()).split())
        if not chars or not texto:
            continue
        if _RE_LISTA_MANUAL.match(texto):
            manuales.append((p, texto))
            continue
        tamano = statistics.median(c["size"] for c in chars)
        negrita = all(_negrita(c) for c in chars)
        corto = len(texto) <= 100 and not texto.endswith((".", ":", ";", ","))
        if corto and len(texto) >= 3 and (tamano >= max(14, ctx.tamano_cuerpo * 1.3) or (negrita and tamano >= ctx.tamano_cuerpo + 1)):
            falsos.append((p, texto))
    for p, texto in falsos:
        ctx.agregar(
            regla="titulo-falso",
            categoria="Estructura",
            severidad=Severidad.ADVERTENCIA,
            criterio="1.3.1",
            mensaje="Este texto parece un título (corto y en negrita o letra grande) pero está etiquetado como párrafo (P).",
            recomendacion="En el original aplica un estilo de título y vuelve a exportar, o cambia la etiqueta a H1, H2… en Acrobat Pro.",
            ubicacion=_ubicacion(p),
            fragmento=_recortar(texto),
        )
    if manuales:
        ctx.agregar(
            regla="lista-manual",
            categoria="Estructura",
            severidad=Severidad.ADVERTENCIA,
            criterio="1.3.1",
            mensaje=f"{len(manuales)} párrafo(s) simulan una lista con guiones, viñetas o números escritos a mano.",
            recomendacion="Usa las listas automáticas del editor antes de exportar, para que queden etiquetadas como L > LI.",
            ubicacion=_ubicacion(manuales[0][0]),
            fragmento=_recortar(manuales[0][1]),
        )

    for lista in ctx.arbol.de_tipo("L"):
        if not any(h.tipo == "LI" for h in lista.hijos):
            ctx.agregar(
                regla="pdf-lista-mal-etiquetada",
                categoria="Estructura",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.3.1",
                mensaje="Una lista (L) no tiene elementos de lista (LI), así que no se anuncia como lista.",
                recomendacion="En el panel Etiquetas de Acrobat Pro, cada elemento debe ser LI, con Lbl (viñeta) y LBody (texto).",
                ubicacion=_ubicacion(lista),
            )

    # Marcadores en documentos largos (técnica PDF2).
    marcadores = ctx.pdf.Root.get("/Outlines")
    tiene_marcadores = isinstance(marcadores, pikepdf.Dictionary) and "/First" in marcadores
    if ctx.n_paginas >= 4 and not tiene_marcadores:
        ctx.agregar(
            regla="pdf-sin-marcadores",
            categoria="Estructura",
            severidad=Severidad.ADVERTENCIA,
            criterio="2.4.5",
            mensaje=f"El PDF tiene {ctx.n_paginas} páginas y no tiene marcadores para navegar por secciones.",
            recomendacion="En Word: Guardar como > PDF > Opciones > «Crear marcadores usando: Títulos». En Acrobat Pro se generan desde la estructura.",
        )

    revisar_orden_lectura(ctx)
    return len(encabezados)


def revisar_orden_lectura(ctx: ContextoPdf) -> None:
    """Heurística: en el orden de las etiquetas, un bloque que vuelve hacia arriba dentro de la misma columna."""
    por_pagina: dict[int, list[tuple[int, int]]] = defaultdict(list)
    for el in ctx.arbol.elementos:
        for m in el.mcids:
            por_pagina[m[0]].append(m)
    for pagina, mcids in sorted(por_pagina.items()):
        cajas = []
        for m in mcids:
            chars = [c for c in ctx.texto.por_mcid.get(m, []) if c["text"].strip()]
            if chars:
                cajas.append((min(c["top"] for c in chars), max(c["bottom"] for c in chars),
                              min(c["x0"] for c in chars), max(c["x1"] for c in chars)))
        pares = inversiones = 0
        for a, b in zip(cajas, cajas[1:]):
            if min(a[3], b[3]) - max(a[2], b[2]) <= 0:
                continue  # sin solape horizontal: puede ser otra columna
            pares += 1
            alto = max(a[1] - a[0], 6)
            if b[0] < a[0] - 2 * alto:
                inversiones += 1
        if inversiones >= 3 and inversiones / max(pares, 1) > 0.3:
            ctx.agregar(
                regla="pdf-orden-lectura",
                categoria="Estructura",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.3.2",
                mensaje=f"El orden de las etiquetas vuelve hacia arriba {inversiones} veces en la misma columna; el orden de lectura probablemente no coincide con el visual.",
                recomendacion="Revisa la página con la herramienta Orden de lectura de Acrobat Pro y reordena las etiquetas en el panel Etiquetas.",
                ubicacion=_pag(pagina),
            )


def revisar_imagenes(ctx: ContextoPdf) -> int:
    n_imagenes = sum(len(c.imagenes) for c in ctx.contenido)
    if not ctx.etiquetado:
        return n_imagenes

    figuras = ctx.arbol.de_tipo("Figure")
    for numero, fig in enumerate(figuras, start=1):
        alt = _texto_pdf(fig.obj.get("/Alt")) or _texto_pdf(fig.obj.get("/ActualText"))
        ubicacion = f"Figura {numero}" + (f", {_ubicacion(fig).lower()}" if _ubicacion(fig) else "")
        if not alt:
            ctx.agregar(
                regla="imagen-sin-alt",
                categoria="Imágenes",
                severidad=Severidad.ERROR,
                criterio="1.1.1",
                mensaje="La figura no tiene texto alternativo.",
                recomendacion=(
                    "Agrega el texto alternativo en el original antes de exportar, o en Acrobat Pro: Accesibilidad > "
                    "Configurar texto alternativo. Si la imagen es decorativa, márcala como artefacto."
                ),
                ubicacion=ubicacion,
            )
        elif _RE_ALT_AUTOMATICO.search(alt):
            ctx.agregar(
                regla="imagen-alt-automatico",
                categoria="Imágenes",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.1.1",
                mensaje="El texto alternativo fue generado automáticamente y no ha sido revisado.",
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
                recomendacion="Deja una descripción breve y pon el detalle (por ejemplo, los datos de una gráfica) en el cuerpo del documento.",
                ubicacion=ubicacion,
            )

    # Imágenes dentro de etiquetas que no son Figure (p. ej. dentro de un P): no se anuncian como imagen.
    por_mcid = {m: el for el in ctx.arbol.elementos for m in el.mcids}
    for cont in ctx.contenido:
        for estado in cont.imagenes:
            if not isinstance(estado, tuple):
                continue
            el = por_mcid.get(estado)
            if el is None:
                continue
            if el.tipo in ("Figure", "Formula", "Form") or any(a.tipo in ("Figure", "Formula", "Form") for a in el.ancestros()):
                continue
            ctx.agregar(
                regla="pdf-imagen-sin-figure",
                categoria="Imágenes",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.1.1",
                mensaje=f"Hay una imagen dentro de una etiqueta «{el.original}» y no de «Figure», así que no tiene texto alternativo propio.",
                recomendacion="En Acrobat Pro, cambia la etiqueta a Figure y agrega su texto alternativo, o márcala como artefacto si es decorativa.",
                ubicacion=_pag(estado[0]),
            )
    return n_imagenes


def revisar_tablas(ctx: ContextoPdf) -> int:
    if not ctx.etiquetado:
        return 0
    tablas = ctx.arbol.de_tipo("Table")
    for i, tabla in enumerate(tablas, start=1):
        ubicacion = f"Tabla {i}" + (f", {_ubicacion(tabla).lower()}" if _ubicacion(tabla) else "")
        filas = [d for d in tabla.descendientes() if d.tipo == "TR" and _tabla_de(d) is tabla]
        celdas = [d for d in tabla.descendientes() if d.tipo in ("TH", "TD") and _tabla_de(d) is tabla]
        primera = ctx.texto.de_mcids(filas[0].todos_los_mcids()) if filas else ""
        fragmento = f"Primera fila: «{_recortar(primera, 50)}»" if primera.strip() else None
        if not filas or not celdas:
            ctx.agregar(
                regla="pdf-tabla-mal-etiquetada",
                categoria="Tablas",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.3.1",
                mensaje="La tabla no tiene filas (TR) o celdas (TH/TD) etiquetadas.",
                recomendacion="En Acrobat Pro usa el Editor de tablas (herramienta Orden de lectura) para etiquetar filas y celdas.",
                ubicacion=ubicacion,
            )
            continue
        encabezados = [c for c in celdas if c.tipo == "TH"]
        if not encabezados:
            ctx.agregar(
                regla="tabla-sin-encabezado",
                categoria="Tablas",
                severidad=Severidad.ERROR,
                criterio="1.3.1",
                mensaje="La tabla no tiene celdas de encabezado (TH).",
                recomendacion=(
                    "En Word, marca la primera fila como «Repetir como fila de encabezado» antes de exportar. En "
                    "Acrobat Pro, cambia las celdas de encabezado de TD a TH con el Editor de tablas."
                ),
                ubicacion=ubicacion,
                fragmento=fragmento,
            )
        else:
            sin_texto = [c for c in encabezados if not ctx.texto.de_mcids(c.todos_los_mcids()).strip()]
            if sin_texto:
                ctx.agregar(
                    regla="tabla-encabezado-vacio",
                    categoria="Tablas",
                    severidad=Severidad.ADVERTENCIA,
                    criterio="1.3.1",
                    mensaje=f"La tabla tiene {len(sin_texto)} celda(s) de encabezado vacías.",
                    recomendacion="Escribe un nombre para cada encabezado de columna o fila.",
                    ubicacion=ubicacion,
                    fragmento=fragmento,
                )
            if any(c.atributo("Table", "Scope") is None for c in encabezados):
                ctx.agregar(
                    regla="pdf-th-sin-scope",
                    categoria="Tablas",
                    severidad=Severidad.SUGERENCIA,
                    criterio="1.3.1",
                    mensaje="Hay encabezados (TH) sin alcance definido (fila o columna).",
                    recomendacion="En el Editor de tablas de Acrobat Pro, en Propiedades de la celda de encabezado, define el ámbito: Columna o Fila.",
                    ubicacion=ubicacion,
                )

        anchos = []
        for f in filas:
            ancho = 0
            for c in f.hijos:
                if c.tipo in ("TH", "TD"):
                    span = c.atributo("Table", "ColSpan")
                    ancho += int(span) if span is not None else 1
            anchos.append(ancho)
        # Las celdas combinadas con ColSpan/RowSpan están bien etiquetadas en PDF; solo se avisa si las filas no cuadran.
        if len(set(anchos)) > 1 and not any(c.atributo("Table", "RowSpan") is not None for c in celdas):
            ctx.agregar(
                regla="pdf-tabla-filas-irregulares",
                categoria="Tablas",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.3.1",
                mensaje="Las filas de la tabla tienen distinto número de celdas; el lector de pantalla puede asociar mal los datos.",
                recomendacion="Revisa la tabla con el Editor de tablas de Acrobat Pro: cada fila debe tener las mismas columnas (usa ColSpan/RowSpan para las combinadas).",
                ubicacion=ubicacion,
                fragmento=fragmento,
            )
        if any(d.tipo == "Table" for d in tabla.descendientes()):
            ctx.agregar(
                regla="tabla-anidada",
                categoria="Tablas",
                severidad=Severidad.ADVERTENCIA,
                criterio="1.3.1",
                mensaje="La tabla contiene otra tabla dentro.",
                recomendacion="Evita tablas anidadas; sepáralas en tablas independientes.",
                ubicacion=ubicacion,
            )
        tiene_titulo = any(h.tipo == "Caption" for h in tabla.hijos) or tabla.atributo("Table", "Summary") is not None \
            or bool(_texto_pdf(tabla.obj.get("/Alt")))
        if not tiene_titulo:
            ctx.agregar(
                regla="tabla-sin-descripcion",
                categoria="Tablas",
                severidad=Severidad.SUGERENCIA,
                criterio="1.3.1",
                mensaje="La tabla no tiene título (Caption) ni resumen.",
                recomendacion="Agrega un título visible a la tabla (en Word: Referencias > Insertar título) para que se etiquete como Caption.",
                ubicacion=ubicacion,
            )
    return len(tablas)


def _tabla_de(el: Elemento) -> Elemento | None:
    return next((a for a in el.ancestros() if a.tipo == "Table"), None)


# --- Contraste --------------------------------------------------------------


def _hex(color) -> str | None:
    """Convierte un color de pdfplumber (gris, RGB o CMYK de 0 a 1) a RRGGBB."""
    if color is None:
        return None
    if not isinstance(color, (tuple, list)):
        color = (color,)
    try:
        valores = [float(v) for v in color]
    except (TypeError, ValueError):
        return None  # patrones y espacios de color con nombre
    if len(valores) == 1:
        r = g = b = valores[0]
    elif len(valores) == 3:
        r, g, b = valores
    elif len(valores) == 4:
        c, m, y, k = valores
        r, g, b = (1 - c) * (1 - k), (1 - m) * (1 - k), (1 - y) * (1 - k)
    else:
        return None
    return "".join(f"{round(max(0.0, min(1.0, v)) * 255):02X}" for v in (r, g, b))


def _contiene(caja: dict, x: float, y: float) -> bool:
    return caja["x0"] <= x <= caja["x1"] and caja["top"] <= y <= caja["bottom"]


def analizar_contraste(texto: Texto) -> dict[tuple, dict]:
    """Combinaciones (color, fondo, tamaño, negrita) que no alcanzan el contraste, con páginas y un fragmento."""
    fallas: dict[tuple, dict] = {}
    revisados = 0

    def evaluar(grupo: list[dict], clave, pagina: int) -> None:
        if not grupo or clave is None:
            return
        if clave in fallas:
            fallas[clave]["paginas"].add(pagina)
            return
        texto, fondo, tamano, negrita = clave
        razon = razon_contraste(texto, fondo)
        minimo = minimo_requerido(tamano, negrita)
        if razon + 1e-9 < minimo:
            fallas[clave] = {
                "razon": razon, "minimo": minimo, "paginas": {pagina},
                "fragmento": "".join(c["text"] for c in grupo),
            }

    for i, (pagina, chars) in enumerate(zip(texto.paginas, texto.caracteres)):
        if revisados > MAX_CARACTERES_CONTRASTE:
            break
        try:
            rellenos = [r for r in pagina.rects if r.get("fill")]
            imagenes = pagina.images
        except Exception:
            rellenos, imagenes = [], []
        grupo: list[dict] = []
        clave_grupo = None
        for c in chars:
            if not c["text"].strip():
                if grupo:
                    grupo.append(c)
                continue
            revisados += 1
            color = _hex(c.get("non_stroking_color"))
            cx, cy = (c["x0"] + c["x1"]) / 2, (c["top"] + c["bottom"]) / 2
            if color is None or any(_contiene(img, cx, cy) for img in imagenes):
                clave = None  # patrón de color o texto sobre una imagen: no se puede calcular
            else:
                fondo = "FFFFFF"
                for r in rellenos:  # el último relleno que cubre el carácter es el que queda debajo
                    if _contiene(r, cx, cy):
                        fondo = _hex(r.get("non_stroking_color")) or fondo
                clave = (color, fondo, round(c["size"], 1), _negrita(c))
            if clave != clave_grupo or (grupo and abs(grupo[-1]["top"] - c["top"]) > 2):
                evaluar(grupo, clave_grupo, i)
                grupo, clave_grupo = [], clave
            grupo.append(c)
        evaluar(grupo, clave_grupo, i)
    return fallas


def revisar_contraste(ctx: ContextoPdf) -> None:
    """Cada combinación de color, fondo y tamaño que falla se reporta una sola vez."""
    for (texto, fondo, _, _), f in analizar_contraste(ctx.texto).items():
        paginas = sorted(f["paginas"])
        ubicacion = _pag(paginas[0]) + (f" y {len(paginas) - 1} página(s) más" if len(paginas) > 1 else "")
        ctx.agregar(
            regla="contraste-insuficiente",
            categoria="Contraste",
            severidad=Severidad.ERROR,
            criterio="1.4.3",
            mensaje=f"Contraste de {f['razon']:.2f}:1 (texto #{texto} sobre #{fondo}); se necesita al menos {f['minimo']}:1.",
            recomendacion="Oscurece el color del texto o aclara el fondo en el original. Puedes comprobarlo con el Analizador de contraste de color (CCA).",
            ubicacion=ubicacion,
            fragmento=_recortar(f["fragmento"]),
        )


# --- Enlaces y formularios ---------------------------------------------------


def _anotaciones(pdf: pikepdf.Pdf, subtipo: str):
    for i, pagina in enumerate(pdf.pages):
        for a in _como_lista(pagina.obj.get("/Annots")):
            if isinstance(a, pikepdf.Dictionary) and _nombre(a.get("/Subtype")) == subtipo:
                yield i, a


def _texto_en(ctx: ContextoPdf, pagina: int, rect) -> str:
    try:
        x0, y0, x1, y1 = (float(v) for v in rect)
    except Exception:
        return ""
    x0, x1 = sorted((x0, x1))
    y0, y1 = sorted((y0, y1))
    dentro = [
        c for c in ctx.texto.caracteres[pagina]
        if x0 - 1 <= (c["x0"] + c["x1"]) / 2 <= x1 + 1 and y0 - 1 <= (c["y0"] + c["y1"]) / 2 <= y1 + 1
    ]
    return "".join(c["text"] for c in dentro).strip()


def revisar_enlaces(ctx: ContextoPdf) -> int:
    link_de = {o: el for el in ctx.arbol.de_tipo("Link") for o in el.objrs}
    etiquetados = set(link_de)
    n = 0
    sin_etiqueta = []
    for pagina, a in _anotaciones(ctx.pdf, "Link"):
        n += 1
        texto = _texto_en(ctx, pagina, a.get("/Rect", []))
        normal = texto.lower().strip(" .:»«\"'")
        if ctx.etiquetado and _objgen(a) != (0, 0) and _objgen(a) not in etiquetados:
            sin_etiqueta.append(pagina)
        # Una descripción en /Contents de la anotación o en /Alt de la etiqueta Link da el propósito del enlace.
        el = link_de.get(_objgen(a))
        descripcion = _texto_pdf(a.get("/Contents"))
        if not descripcion_util(descripcion) and el is not None:
            descripcion = _texto_pdf(el.obj.get("/Alt"))
        if descripcion_util(descripcion):
            continue
        if normal in _ENLACES_GENERICOS:
            ctx.agregar(
                regla="enlace-generico",
                categoria="Enlaces",
                severidad=Severidad.ADVERTENCIA,
                criterio="2.4.4",
                mensaje="El texto del enlace no dice a dónde lleva.",
                recomendacion="Usa como enlace un texto que describa el destino, por ejemplo «Resolución 1519 de 2020 (PDF)» en lugar de «clic aquí».",
                ubicacion=_pag(pagina),
                fragmento=f"«{texto}»",
            )
        elif re.match(r"^(https?://|www\.)", normal) and len(texto) > 40:
            ctx.agregar(
                regla="enlace-url-larga",
                categoria="Enlaces",
                severidad=Severidad.SUGERENCIA,
                criterio="2.4.4",
                mensaje="El enlace muestra una dirección web larga, que el lector de pantalla lee carácter por carácter.",
                recomendacion="Reemplaza la dirección visible por un texto descriptivo en el original.",
                ubicacion=_pag(pagina),
                fragmento=_recortar(texto, 60),
            )
    if sin_etiqueta:
        ctx.agregar(
            regla="pdf-enlace-sin-etiqueta",
            categoria="Enlaces",
            severidad=Severidad.ADVERTENCIA,
            criterio="4.1.2",
            mensaje=f"{len(sin_etiqueta)} enlace(s) no están dentro de una etiqueta «Link», y el lector de pantalla puede no anunciarlos como enlaces.",
            recomendacion="Genera los enlaces desde el original (Insertar > Vínculo) con las etiquetas activadas, o en Acrobat Pro usa Accesibilidad > Etiquetar automáticamente.",
            ubicacion="Páginas " + ", ".join(str(p + 1) for p in sorted(set(sin_etiqueta))[:20]),
        )
    return n


def _heredado(campo, clave: str):
    vistos = set()
    while isinstance(campo, pikepdf.Dictionary) and _objgen(campo) not in vistos:
        if clave in campo:
            return campo.get(clave)
        vistos.add(_objgen(campo))
        campo = campo.get("/Parent")
    return None


def revisar_formularios(ctx: ContextoPdf) -> None:
    for pagina, w in _anotaciones(ctx.pdf, "Widget"):
        try:
            bandera = int(w.get("/F", 0))
        except (TypeError, ValueError):
            bandera = 0
        if bandera & 2:  # oculto
            continue
        descripcion = _texto_pdf(_heredado(w, "/TU"))
        if not descripcion:
            nombre = _texto_pdf(_heredado(w, "/T"))
            ctx.agregar(
                regla="formulario-sin-descripcion",
                categoria="Formularios",
                severidad=Severidad.ERROR,
                criterio="4.1.2",
                mensaje="Un campo de formulario no tiene descripción (información sobre herramientas), así que el lector de pantalla no dice qué pedir.",
                recomendacion="En Acrobat: Preparar formulario > Propiedades del campo > General > «Información sobre herramientas»: escribe la etiqueta visible del campo.",
                ubicacion=_pag(pagina),
                fragmento=f"Campo «{nombre}»" if nombre else None,
            )


# ---------------------------------------------------------------------------
# Revisión completa
# ---------------------------------------------------------------------------


def revisar_pdf(archivo: str | bytes | BinaryIO, nombre: str | None = None) -> Informe:
    """Revisa un PDF y devuelve el informe de accesibilidad."""
    if isinstance(archivo, (bytes, bytearray)):
        datos = bytes(archivo)
    elif isinstance(archivo, str):
        with open(archivo, "rb") as f:
            datos = f.read()
        nombre = nombre or archivo
    else:
        datos = archivo.read()
        nombre = nombre or getattr(archivo, "name", None)

    if b"%PDF" not in datos[:1024]:
        raise DocumentoInvalido("El archivo no es un PDF válido.")
    try:
        pdf = pikepdf.open(io.BytesIO(datos))
    except pikepdf.PasswordError as exc:
        raise DocumentoInvalido("El PDF está protegido con contraseña de apertura; quítala para poder revisarlo.") from exc
    except Exception as exc:
        raise DocumentoInvalido("No se pudo abrir el archivo como PDF.") from exc

    with pdf:
        try:
            plumber = pdfplumber.open(io.BytesIO(datos))
        except Exception as exc:
            raise DocumentoInvalido("No se pudo leer el texto del PDF.") from exc
        with plumber:
            texto = _leer_texto(plumber)
            ctx = ContextoPdf(pdf, texto, Arbol(pdf), _analizar_contenido(pdf))
            titulo = revisar_metadatos(ctx)
            idioma = revisar_idioma(ctx)
            revisar_etiquetado(ctx)
            n_encabezados = revisar_estructura(ctx)
            n_imagenes = revisar_imagenes(ctx)
            n_tablas = revisar_tablas(ctx)
            revisar_contraste(ctx)
            n_enlaces = revisar_enlaces(ctx)
            revisar_formularios(ctx)

            return construir_informe(
                recolector=ctx,
                categorias=CATEGORIAS_PDF,
                archivo=nombre or "documento.pdf",
                formato="pdf",
                titulo=titulo or None,
                idioma=idioma,
                estadisticas=EstadisticasDocumento(
                    parrafos=len(ctx.arbol.de_tipo("P")),
                    encabezados=n_encabezados,
                    imagenes=n_imagenes,
                    tablas=n_tablas,
                    enlaces=n_enlaces,
                    palabras=ctx.palabras,
                    paginas=ctx.n_paginas,
                    etiquetado=ctx.etiquetado,
                ),
            )
