"""Corrección automática de documentos PDF.

Entrega el PDF corregido con el mismo flujo que el de Word: lo seguro se corrige solo, lo que
conviene confirmar llega como sugerencia ya marcada, y las imágenes reciben texto alternativo
(con IA si está disponible) para que una persona lo revise.

Dos caminos, según el PDF:

* **PDF sin etiquetas (o escaneado, después del OCR):** se etiqueta desde cero. Cada texto e
  imagen de los flujos de contenido se envuelve en contenido marcado con su MCID, el resto
  (líneas, fondos, encabezados y pies repetidos, números de página) se marca como artefacto, y
  se construye el árbol de estructura: párrafos, títulos (por tamaño de letra o con IA), listas,
  figuras con texto alternativo, enlaces y campos de formulario, con su ParentTree.
* **PDF ya etiquetado:** se corrige sobre sus etiquetas: jerarquía de títulos, párrafos que son
  títulos, listas, encabezados de tabla, figuras, enlaces sin etiqueta, marcadores, etc.

En ambos casos se corrigen título, idioma, orden de tabulación, marcadores, descripciones de
campos y contraste (cambiando el color del texto en el flujo de contenido).
"""

from __future__ import annotations

import io
import logging
import re
import statistics
import warnings
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import PurePath
from typing import BinaryIO

import pdfplumber
import pikepdf
from pikepdf import Array, Dictionary, Name, String

from .comun import DocumentoInvalido
from .contraste import luminancia
from .corrector import AltRevisado, _POR_DEFECTO, _color_suficiente, _Registro
from .ia import GeneradorAlt, generador_por_defecto
from .modelos import PropuestaAlt, ResultadoCorreccion, Sugerencia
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
from .pdf import (
    Arbol,
    Elemento,
    Texto,
    _como_lista,
    _hex,
    _leer_texto,
    _negrita,
    _nombre,
    _objgen,
    _texto_pdf,
    analizar_contraste,
    descripcion_util,
    revisar_pdf,
)
from .sugerencias import Aceptacion, texto_desde_url

log = logging.getLogger(__name__)

IDIOMA_POR_DEFECTO = "es-CO"
_CODIGOS = {"es": "es-CO", "en": "en-US"}

_TRAZO = {"m", "l", "c", "v", "y", "h", "re"}
_PINTAR = {"S", "s", "f", "F", "f*", "B", "B*", "b", "b*", "n"}
_MOSTRAR_TEXTO = {"Tj", "TJ", "'", '"'}
_COLOR_RELLENO = {"g", "rg", "k", "sc", "scn", "cs"}


# ---------------------------------------------------------------------------
# Reescritura de flujos de contenido
# ---------------------------------------------------------------------------


@dataclass
class Unidad:
    """Algo que se dibuja y puede llevar etiqueta: un texto, una imagen o un XObject de formulario."""

    pagina: int
    indice: int
    tipo: str  # texto | imagen | forma
    caja: tuple | None = None  # x0, top, x1, bottom (coordenadas de pdfplumber, origen arriba a la izquierda)
    xobjeto: object = None
    nombre_xo: str | None = None
    chars: list = field(default_factory=list)
    marcada: bool = False  # ya estaba dentro de contenido marcado de estructura

    @property
    def texto(self) -> str:
        return "".join(c["text"] for c in self.chars)


def _mult(a, b):
    """Producto de matrices PDF [a b c d e f] (a·b)."""
    return [
        a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
        a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
        a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5],
    ]


def _caja_imagen(ctm, alto_pagina: float) -> tuple:
    puntos = [(ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5]) for x, y in ((0, 0), (1, 0), (0, 1), (1, 1))]
    xs, ys = [p[0] for p in puntos], [p[1] for p in puntos]
    return (min(xs), alto_pagina - max(ys), max(xs), alto_pagina - min(ys))


def _ins(operandos, operador: str):
    return pikepdf.ContentStreamInstruction(operandos, pikepdf.Operator(operador))


def _color_hex(op: str, operandos) -> str | None:
    if op == "cs":
        return None
    try:
        valores = tuple(float(v) for v in operandos)
    except (TypeError, ValueError):
        return None
    return _hex(valores)


def _color_rg(hexa: str):
    return _ins([round(int(hexa[i:i + 2], 16) / 255, 4) for i in (0, 2, 4)], "rg")


def reescribir_pagina(pdf, indice: int, decidir=None, colores: dict[str, str] | None = None, limpiar: bool = False,
                      solo_sueltos: bool = False) -> list[Unidad]:
    """Recorre el contenido de una página y lo reescribe.

    decidir(unidad) devuelve ("mcid", etiqueta, mcid), ("artefacto",) o None (sin envolver).
    Los trazos (líneas, rellenos) y sombreados se marcan como artefacto cuando hay `decidir`.
    colores: {color original: color nuevo} para el texto que no alcanza el contraste.
    limpiar: quita el contenido marcado de estructura que ya tenía la página (se conservan
    artefactos y contenido opcional /OC).
    solo_sueltos: en un PDF etiquetado, solo se decide sobre lo que está fuera de toda etiqueta.
    """
    pagina = pdf.pages[indice]
    alto = float(pagina.mediabox[3]) - float(pagina.mediabox[1])
    recursos = pagina.obj.get("/Resources")
    xobjetos = recursos.get("/XObject") if isinstance(recursos, pikepdf.Dictionary) else None
    instrucciones = pikepdf.parse_content_stream(pagina)

    salida, unidades = [], []
    ctm, pila_ctm = [1, 0, 0, 1, 0, 0], []
    color, pila_color = [], []  # instrucciones que fijan el color de relleno actual
    en_texto = sustituido = False
    artefacto = 0
    pila_mc: list[tuple[str, bool]] = []  # (etiqueta, se conserva)
    trazo: list | None = None

    def envolver(u: Unidad, cuerpo: list) -> None:
        u.marcada = any(conservar and etiqueta not in ("OC", "Artifact") for etiqueta, conservar in pila_mc)
        unidades.append(u)
        d = decidir(u) if decidir and not (solo_sueltos and u.marcada) else None
        if d is None:
            salida.extend(cuerpo)
        elif d[0] == "artefacto":
            salida.append(_ins([Name.Artifact], "BMC"))
            salida.extend(cuerpo)
            salida.append(_ins([], "EMC"))
        else:
            _, etiqueta, mcid = d
            salida.append(_ins([Name("/" + etiqueta), Dictionary(MCID=mcid)], "BDC"))
            salida.extend(cuerpo)
            salida.append(_ins([], "EMC"))

    for ins in instrucciones:
        op = str(ins.operator)
        if trazo is not None:
            trazo.append(ins)
            if op in _PINTAR:
                if decidir and not artefacto and not (solo_sueltos and pila_mc):
                    salida.append(_ins([Name.Artifact], "BMC"))
                    salida.extend(trazo)
                    salida.append(_ins([], "EMC"))
                else:
                    salida.extend(trazo)
                trazo = None
            continue
        if op in _TRAZO and not en_texto:
            trazo = [ins]
            continue

        if op == "q":
            pila_ctm.append(ctm[:])
            pila_color.append(color[:])
        elif op == "Q":
            ctm = pila_ctm.pop() if pila_ctm else ctm
            color = pila_color.pop() if pila_color else color
        elif op == "cm":
            try:
                ctm = _mult([float(v) for v in ins.operands], ctm)
            except (TypeError, ValueError):
                pass
        elif op in _COLOR_RELLENO:
            color = [ins] if op != "cs" else [ins]
            if op in ("sc", "scn") and salida and str(getattr(salida[-1], "operator", "")) == "cs":
                color = [salida[-1], ins]
            if en_texto and colores:
                sustituido = False
        elif op in ("BMC", "BDC"):
            etiqueta = _nombre(ins.operands[0]) if ins.operands else ""
            conservar = not limpiar or etiqueta in ("Artifact", "OC")
            pila_mc.append((etiqueta, conservar))
            if etiqueta == "Artifact":
                artefacto += 1
            if conservar:
                salida.append(ins)
            continue
        elif op == "EMC":
            etiqueta, conservar = pila_mc.pop() if pila_mc else ("", True)
            if etiqueta == "Artifact":
                artefacto = max(0, artefacto - 1)
            if conservar:
                salida.append(ins)
            continue
        elif op == "BT":
            en_texto, sustituido = True, False
        elif op == "ET":
            salida.append(ins)
            if sustituido:
                salida.extend(color)  # vuelve al color original para lo que se dibuje después
            en_texto = sustituido = False
            continue

        if op in _MOSTRAR_TEXTO and not artefacto:
            cuerpo = [ins]
            if colores and color and not sustituido:
                actual = _color_hex(str(color[-1].operator), color[-1].operands)
                if actual in colores:
                    cuerpo.insert(0, _color_rg(colores[actual]))
                    sustituido = True
            envolver(Unidad(indice, len(unidades), "texto"), cuerpo)
            continue
        if op in _MOSTRAR_TEXTO and colores and color and not sustituido:
            actual = _color_hex(str(color[-1].operator), color[-1].operands)
            if actual in colores:
                salida.append(_color_rg(colores[actual]))
                sustituido = True
        if op == "INLINE IMAGE" and not artefacto:
            envolver(Unidad(indice, len(unidades), "imagen", caja=_caja_imagen(ctm, alto)), [ins])
            continue
        if op == "Do" and not artefacto and isinstance(xobjetos, pikepdf.Dictionary):
            xo = xobjetos.get(str(ins.operands[0]))
            if isinstance(xo, pikepdf.Stream):
                tipo = "imagen" if _nombre(xo.get("/Subtype")) == "Image" else "forma"
                envolver(Unidad(indice, len(unidades), tipo, caja=_caja_imagen(ctm, alto), xobjeto=xo,
                                nombre_xo=str(ins.operands[0])), [ins])
                continue
        if op == "sh" and decidir and not artefacto and not (solo_sueltos and pila_mc):
            salida.extend([_ins([Name.Artifact], "BMC"), ins, _ins([], "EMC")])
            continue
        salida.append(ins)

    if trazo:
        salida.extend(trazo)
    while limpiar and pila_mc:  # contenido marcado sin cerrar en el original
        etiqueta, conservar = pila_mc.pop()
        if conservar:
            salida.append(_ins([], "EMC"))
    pagina.obj.Contents = pdf.make_stream(pikepdf.unparse_content_stream(salida))
    return unidades


# ---------------------------------------------------------------------------
# XObjects de formulario con texto: se incorporan a la página para etiquetar cada texto
# (el OCR de ocrmypdf, por ejemplo, pone todo el texto reconocido dentro de uno)
# ---------------------------------------------------------------------------

_CATEGORIAS = ("/Font", "/XObject", "/ExtGState", "/ColorSpace", "/Pattern", "/Shading", "/Properties")
_NOMBRES_POR_OP = {"Tf": ("/Font", 0), "Do": ("/XObject", 0), "gs": ("/ExtGState", 0), "cs": ("/ColorSpace", 0),
                   "CS": ("/ColorSpace", 0), "sh": ("/Shading", 0), "BDC": ("/Properties", 1), "DP": ("/Properties", 1)}


def _tiene_texto(xo) -> bool:
    try:
        return any(str(i.operator) in _MOSTRAR_TEXTO for i in pikepdf.parse_content_stream(xo))
    except Exception:
        return False


def aplanar_formularios(pdf: pikepdf.Pdf, profundidad: int = 3) -> int:
    """Reemplaza cada `Do` de un XObject de formulario con texto por su contenido (con su matriz y recorte)."""
    total = 0
    for _ in range(profundidad):
        cambios = 0
        for n_pag, pagina in enumerate(pdf.pages):
            recursos = pagina.obj.get("/Resources")
            if not isinstance(recursos, pikepdf.Dictionary):
                continue
            xobjetos = recursos.get("/XObject")
            if not isinstance(xobjetos, pikepdf.Dictionary):
                continue
            salida, cambio = [], False
            for ins in pikepdf.parse_content_stream(pagina):
                if str(ins.operator) == "Do":
                    xo = xobjetos.get(str(ins.operands[0]))
                    if isinstance(xo, pikepdf.Stream) and _nombre(xo.get("/Subtype")) == "Form" and _tiene_texto(xo):
                        salida.extend(_contenido_formulario(pdf, recursos, xo, f"f{n_pag}_{total + cambios}"))
                        cambios += 1
                        cambio = True
                        continue
                salida.append(ins)
            if cambio:
                pagina.obj.Contents = pdf.make_stream(pikepdf.unparse_content_stream(salida))
        total += cambios
        if not cambios:
            break
    return total


def _contenido_formulario(pdf, recursos, xo, sufijo: str) -> list:
    propios = xo.get("/Resources")
    renombres: dict[str, dict[str, str]] = {}
    if isinstance(propios, pikepdf.Dictionary):
        for cat in _CATEGORIAS:
            origen = propios.get(cat)
            if not isinstance(origen, pikepdf.Dictionary):
                continue
            if cat not in recursos or not isinstance(recursos.get(cat), pikepdf.Dictionary):
                recursos[cat] = Dictionary()
            destino = recursos[cat]
            renombres[cat] = {}
            for nombre, valor in origen.items():
                nuevo = f"{nombre}_{sufijo}"
                destino[nuevo] = valor
                renombres[cat][nombre] = nuevo
    salida = [_ins([], "q")]
    matriz = xo.get("/Matrix")
    if isinstance(matriz, pikepdf.Array) and len(matriz) == 6:
        salida.append(_ins(list(matriz), "cm"))
    caja = xo.get("/BBox")
    if isinstance(caja, pikepdf.Array) and len(caja) == 4:
        x0, y0, x1, y1 = (float(v) for v in caja)
        salida += [_ins([x0, y0, x1 - x0, y1 - y0], "re"), _ins([], "W"), _ins([], "n")]
    for ins in pikepdf.parse_content_stream(xo):
        op = str(ins.operator)
        if op in _NOMBRES_POR_OP and not isinstance(ins, pikepdf.ContentStreamInlineImage):
            cat, pos = _NOMBRES_POR_OP[op]
            operandos = list(ins.operands)
            if pos < len(operandos) and isinstance(operandos[pos], pikepdf.Name) and str(operandos[pos]) in renombres.get(cat, {}):
                operandos[pos] = Name(renombres[cat][str(operandos[pos])])
                ins = _ins(operandos, op)
        elif op in ("scn", "SCN") and ins.operands and isinstance(ins.operands[-1], pikepdf.Name):
            nombre = str(ins.operands[-1])
            if nombre in renombres.get("/Pattern", {}):
                ins = _ins(list(ins.operands[:-1]) + [Name(renombres["/Pattern"][nombre])], op)
        salida.append(ins)
    salida.append(_ins([], "Q"))
    return salida


# ---------------------------------------------------------------------------
# Etiquetado desde cero
# ---------------------------------------------------------------------------


@dataclass
class Bloque:
    """Párrafo reconstruido a partir de las unidades de texto de una página."""

    pagina: int
    unidades: list[Unidad]
    tamano: float
    negrita: bool
    caja: tuple
    rol: str = "P"  # P | H1..H6 | LI | Artifact
    id: str = ""

    @property
    def texto(self) -> str:
        return " ".join("".join(u.texto for u in self.unidades).split())

    @property
    def lineas(self) -> int:
        tops = sorted({round(u.caja[1]) for u in self.unidades if u.caja})
        n, ultimo = 0, None
        for t in tops:
            if ultimo is None or t - ultimo > 2:
                n += 1
            ultimo = t
        return max(n, 1)


def _caja_chars(chars) -> tuple:
    return (min(c["x0"] for c in chars), min(c["top"] for c in chars), max(c["x1"] for c in chars), max(c["bottom"] for c in chars))


def _unir(a: tuple, b: tuple) -> tuple:
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def _agrupar_bloques(unidades: list[Unidad]) -> list[Bloque]:
    """Une unidades de texto consecutivas en párrafos: misma línea, o líneas seguidas con letra parecida."""
    bloques: list[Bloque] = []
    for u in unidades:
        chars = [c for c in u.chars if c["text"].strip()]
        if not chars:
            continue
        u.caja = _caja_chars(chars)
        tamano = statistics.median(c["size"] for c in chars)
        negrita = sum(_negrita(c) for c in chars) > len(chars) / 2
        if bloques:
            b = bloques[-1]
            ult = b.unidades[-1].caja
            alto = max(ult[3] - ult[1], 1)
            misma_linea = abs(u.caja[1] - ult[1]) < alto * 0.6 and u.caja[0] >= ult[0] - 2
            parecida = abs(tamano - b.tamano) < max(0.6, b.tamano * 0.15) and negrita == b.negrita
            siguiente_linea = 0 <= u.caja[1] - ult[3] < alto * 1.1 and abs(u.caja[0] - b.caja[0]) < tamano * 3
            if misma_linea or (parecida and siguiente_linea and not _RE_LISTA_MANUAL.match("".join(x["text"] for x in chars))):
                b.unidades.append(u)
                b.caja = _unir(b.caja, u.caja)
                if misma_linea and not parecida:  # la letra del bloque es la de la mayor parte del texto
                    todos = [c for x in b.unidades for c in x.chars if c["text"].strip()]
                    b.tamano = statistics.median(c["size"] for c in todos)
                    b.negrita = sum(_negrita(c) for c in todos) > len(todos) / 2
                continue
        bloques.append(Bloque(u.pagina, [u], tamano, negrita, u.caja))
    return bloques


def _clave_repetida(texto: str) -> str:
    return re.sub(r"\d+", "#", texto.lower()).strip()


def _marcar_artefactos(bloques: list[Bloque], alturas: list[float], n_paginas: int) -> None:
    """Encabezados y pies de página repetidos y números de página sueltos pasan a ser artefactos."""
    margen = {}
    for b in bloques:
        alto = alturas[b.pagina]
        if b.caja[3] < alto * 0.08 or b.caja[1] > alto * 0.92:
            margen.setdefault(_clave_repetida(b.texto), set()).add(b.pagina)
    for b in bloques:
        alto = alturas[b.pagina]
        en_margen = b.caja[3] < alto * 0.08 or b.caja[1] > alto * 0.92
        if not en_margen:
            continue
        clave = _clave_repetida(b.texto)
        repetido = n_paginas >= 2 and len(margen.get(clave, ())) >= max(2, n_paginas // 2)
        numero = re.fullmatch(r"(p[áa]gina|page|p\.)?\s*#(\s*(de|of|/)\s*#)?", clave) is not None
        if repetido or numero:
            b.rol = "Artifact"


def _candidatos_titulo(bloques: list[Bloque], cuerpo: float) -> list[tuple[Bloque, int]]:
    """Bloques que parecen títulos, con su nivel según el tamaño de letra (el más grande es nivel 1)."""
    candidatos = []
    for i, b in enumerate(bloques):
        if b.rol != "P":
            continue
        texto = b.texto
        if not (2 <= len(texto) <= 150) or b.lineas > 3 or texto.endswith((".", ",", ";")) or _RE_LISTA_MANUAL.match(texto):
            continue
        grande = b.tamano >= max(cuerpo * 1.2, cuerpo + 2)
        negrita = b.negrita and b.tamano >= cuerpo - 0.5 and len(texto) <= 100 and b.lineas <= 2
        if negrita and not grande:
            siguiente = next((x for x in bloques[i + 1:] if x.rol != "Artifact"), None)
            if siguiente is None or (siguiente.negrita and abs(siguiente.tamano - b.tamano) < 0.6):
                continue  # varias líneas en negrita seguidas: más probable un párrafo destacado que un título
        if grande or negrita:
            candidatos.append(b)
    tamanos = sorted({round(b.tamano) for b in candidatos}, reverse=True)
    nivel_por_tamano = {t: min(i + 1, 3) for i, t in enumerate(tamanos)}
    return [(b, nivel_por_tamano[round(b.tamano)]) for b in candidatos]


def _marcas(b: Bloque, cuerpo: float) -> str:
    marcas = []
    if b.negrita:
        marcas.append("[negrita]")
    if abs(b.tamano - cuerpo) >= 1:
        marcas.append(f"[{round(b.tamano)} pt]")
    return " ".join(marcas + [b.texto])


@dataclass
class Nodo:
    tipo: str
    hijos: list = field(default_factory=list)  # Nodo | (pagina, mcid) | ("objr", anotacion, pagina)
    atributos: dict = field(default_factory=dict)
    pagina: int | None = None


class Constructor:
    """Escribe un árbol de estructura nuevo (con su ParentTree) en el PDF."""

    def __init__(self, pdf: pikepdf.Pdf):
        self.pdf = pdf
        self.paginas = [p.obj for p in pdf.pages]
        self.por_mcid: dict[int, dict[int, object]] = defaultdict(dict)
        self.objrs: list[tuple[object, object]] = []  # (anotación, elemento)

    def escribir(self, raiz: Nodo) -> None:
        arbol = self.pdf.make_indirect(Dictionary(Type=Name.StructTreeRoot))
        doc = self._elemento(raiz, arbol)
        arbol.K = Array([doc])
        nums = []
        for i, pagina in enumerate(self.paginas):
            pagina.StructParents = i
            mapa = self.por_mcid.get(i, {})
            n = max(mapa) + 1 if mapa else 0
            nums.extend([i, self.pdf.make_indirect(Array([mapa.get(k, pikepdf.Object.parse(b"null")) for k in range(n)]))])
        clave = len(self.paginas)
        for anot, el in self.objrs:
            anot.StructParent = clave
            nums.extend([clave, el])
            clave += 1
        arbol.ParentTree = self.pdf.make_indirect(Dictionary(Nums=Array(nums)))
        arbol.ParentTreeNextKey = clave
        self.pdf.Root.StructTreeRoot = arbol
        self.pdf.Root.MarkInfo = Dictionary(Marked=True)

    def _elemento(self, nodo: Nodo, padre):
        el = self.pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name("/" + nodo.tipo), P=padre))
        for k, v in nodo.atributos.items():
            el[k] = v
        paginas = {h[0] for h in nodo.hijos if isinstance(h, tuple) and h[0] != "objr"}
        if nodo.pagina is not None:
            paginas.add(nodo.pagina)
        if len(paginas) == 1:
            el.Pg = self.paginas[next(iter(paginas))]
        hijos = []
        for h in nodo.hijos:
            if isinstance(h, Nodo):
                hijos.append(self._elemento(h, el))
            elif h[0] == "objr":
                _, anot, pagina = h
                hijos.append(Dictionary(Type=Name.OBJR, Obj=anot, Pg=self.paginas[pagina]))
                self.objrs.append((anot, el))
            else:
                pagina, mcid = h
                self.por_mcid[pagina][mcid] = el
                hijos.append(mcid if len(paginas) == 1 else Dictionary(Type=Name.MCR, Pg=self.paginas[pagina], MCID=mcid))
        el.K = Array(hijos)
        return el


def _anotaciones_pagina(pdf, indice: int, subtipo: str) -> list:
    return [
        a for a in _como_lista(pdf.pages[indice].obj.get("/Annots"))
        if isinstance(a, pikepdf.Dictionary) and _nombre(a.get("/Subtype")) == subtipo
    ]


def _rect_plumber(anot, alto: float) -> tuple | None:
    try:
        x0, y0, x1, y1 = (float(v) for v in anot.Rect)
    except Exception:
        return None
    x0, x1 = sorted((x0, x1))
    y0, y1 = sorted((y0, y1))
    return (x0, alto - y1, x1, alto - y0)


def _dentro(caja, rect) -> bool:
    cx, cy = (caja[0] + caja[2]) / 2, (caja[1] + caja[3]) / 2
    return rect[0] - 1 <= cx <= rect[2] + 1 and rect[1] - 1 <= cy <= rect[3] + 1


@dataclass
class FiguraNueva:
    numero: int
    unidad: Unidad
    contexto: str
    siguiente: str = ""
    alt: str = ""
    decorativa: bool = False


def etiquetar(pdf: pikepdf.Pdf, generador, idioma: str, aceptadas, registro: _Registro, colores: dict[str, str],
              limpiar: bool) -> tuple[list[Sugerencia], list[FiguraNueva], "PlanEtiquetado"]:
    """Primera pasada, sobre una copia: marca cada unidad con un MCID provisional para leer su texto con pdfplumber."""
    n = len(pdf.pages)
    aplanar_formularios(pdf)
    buf = io.BytesIO()
    pdf.save(buf)
    copia = pikepdf.open(io.BytesIO(buf.getvalue()))
    unidades_por_pagina = [
        reescribir_pagina(copia, i, decidir=lambda u: ("mcid", "Span", u.indice), limpiar=limpiar) for i in range(n)
    ]
    alturas = [float(p.mediabox[3]) - float(p.mediabox[1]) for p in copia.pages]
    if "/StructTreeRoot" in copia.Root:
        del copia.Root["/StructTreeRoot"]
    buf = io.BytesIO()
    copia.save(buf)
    copia.close()
    with pdfplumber.open(io.BytesIO(buf.getvalue())) as plumber:
        texto = _leer_texto(plumber)
    for i, unidades in enumerate(unidades_por_pagina):
        recursos = pdf.pages[i].obj.get("/Resources")
        xobjetos = recursos.get("/XObject") if isinstance(recursos, pikepdf.Dictionary) else None
        for u in unidades:
            u.chars = texto.por_mcid.get((i, u.indice), [])
            # la copia se cierra: el XObject se toma del PDF que se va a guardar
            u.xobjeto = xobjetos.get(u.nombre_xo) if isinstance(xobjetos, pikepdf.Dictionary) and u.nombre_xo else None
            if u.tipo == "forma" and u.chars:
                u.caja = _caja_chars([c for c in u.chars if c["text"].strip()] or u.chars)
    return _planear(pdf, unidades_por_pagina, alturas, generador, idioma, aceptadas, registro)


@dataclass
class PlanEtiquetado:
    decision: dict = field(default_factory=dict)  # (pagina, indice) -> ("mcid", etiqueta, mcid) | ("artefacto",)
    raiz: Nodo | None = None
    titulos: list = field(default_factory=list)  # (nivel, texto, pagina, top)
    n_titulos: int = 0
    n_listas: int = 0
    n_artefactos: int = 0


def _planear(pdf, unidades_por_pagina, alturas, generador, idioma, aceptadas, registro):
    n = len(unidades_por_pagina)
    todas = [u for us in unidades_por_pagina for u in us]
    textos = [u for u in todas if u.tipo in ("texto", "forma") and any(c["text"].strip() for c in u.chars)]
    tamanos = [c["size"] for u in textos for c in u.chars if c["text"].strip()]
    cuerpo = statistics.median(tamanos) if tamanos else 11.0

    bloques: list[Bloque] = []
    for us in unidades_por_pagina:
        bloques.extend(_agrupar_bloques([u for u in us if u in textos]))
    for i, b in enumerate(bloques):
        b.id = f"p{i}"
    _marcar_artefactos(bloques, alturas, n)

    # Títulos: IA si está disponible; si no, por tamaño de letra y negrita.
    candidatos = _candidatos_titulo(bloques, cuerpo)
    origen = "heuristica"
    if generador is not None and hasattr(generador, "estructurar") and isinstance(aceptadas, str):
        visibles = [(i, _marcas(b, cuerpo)) for i, b in enumerate(bloques) if b.rol == "P"]
        try:
            propuesta = generador.estructurar(visibles, idioma)
        except Exception as exc:  # la IA nunca debe romper la corrección
            log.warning("La IA no pudo proponer títulos: %s", exc)
            propuesta = None
        if propuesta:
            candidatos = [(bloques[i], nivel) for i, nivel in propuesta if bloques[i].rol == "P"]
            origen = "ia"
    sugerencias = []
    for b, nivel in candidatos:
        sugerencias.append(Sugerencia(
            id=f"titulo-{b.id}", tipo="titulo", regla="sin-encabezados", categoria="Estructura", criterio="1.3.1",
            descripcion="Marcarlo como título", fragmento=_recortar(b.texto, 120), nivel=nivel, origen=origen,
            recomendada=True,
        ))
    if isinstance(aceptadas, str):
        elegidos = {s.id: s.nivel for s in sugerencias if aceptadas == "recomendadas" and s.recomendada}
    else:
        elegidos = {k: (a.nivel or 1) for k, a in aceptadas.items() if k.startswith("titulo-p")}
    por_id = {b.id: b for b in bloques}
    for sid, nivel in elegidos.items():
        b = por_id.get(sid[len("titulo-"):])
        if b is not None and b.rol == "P":
            b.rol = f"H{max(1, min(6, int(nivel)))}"
    for s in sugerencias:
        s.aplicada = s.id in elegidos
        if s.aplicada:
            s.nivel = elegidos[s.id]
    _sin_saltos(bloques)

    for b in bloques:
        if b.rol == "P" and _RE_LISTA_MANUAL.match(b.texto):
            b.rol = "LI"

    plan = PlanEtiquetado()
    figuras: list[FiguraNueva] = []
    mcid = defaultdict(int)

    def marcar(u: Unidad, etiqueta: str) -> tuple:
        m = mcid[u.pagina]
        mcid[u.pagina] += 1
        plan.decision[(u.pagina, u.indice)] = ("mcid", etiqueta, m)
        return (u.pagina, m)

    # Elementos de la página en orden de contenido: bloques de texto e imágenes.
    raiz = Nodo("Document")
    en_bloque = {id(u): b for b in bloques for u in b.unidades}
    ultimo_texto = ""
    lista_abierta: Nodo | None = None
    for pagina, us in enumerate(unidades_por_pagina):
        alto = alturas[pagina]
        enlaces = [(a, _rect_plumber(a, alto)) for a in _anotaciones_pagina(pdf, pagina, "Link")]
        enlaces = [(a, r) for a, r in enlaces if r]
        usados: set = set()
        hechos: set = set()
        area_pagina = (float(pdf.pages[pagina].mediabox[2]) - float(pdf.pages[pagina].mediabox[0])) * alto
        hay_texto = any(u in textos for u in us)
        for u in us:
            b = en_bloque.get(id(u))
            if b is not None:
                if id(b) in hechos:
                    continue
                hechos.add(id(b))
                if b.rol == "Artifact":
                    for x in b.unidades:
                        plan.decision[(x.pagina, x.indice)] = ("artefacto",)
                    plan.n_artefactos += 1
                    continue
                etiqueta = "P" if b.rol == "LI" else b.rol
                nodo = Nodo(etiqueta, pagina=pagina)
                link_actual: tuple | None = None
                for x in b.unidades:
                    rect = next(((a, r) for a, r in enlaces if _dentro(x.caja, r)), None)
                    if rect is not None:
                        if link_actual is None or link_actual[0] is not rect[0]:
                            link_actual = (rect[0], Nodo("Link", pagina=pagina))
                            nodo.hijos.append(link_actual[1])
                            usados.add(_objgen(rect[0]))
                            link_actual[1].hijos.append(("objr", rect[0], pagina))
                        link_actual[1].hijos.insert(-1, marcar(x, "Link"))
                    else:
                        link_actual = None
                        nodo.hijos.append(marcar(x, etiqueta if etiqueta != "Link" else "Span"))
                if b.rol.startswith("H"):
                    plan.n_titulos += 1
                    plan.titulos.append((int(b.rol[1]), b.texto, pagina, b.caja[1]))
                if b.rol == "LI":
                    if lista_abierta is None:
                        lista_abierta = Nodo("L")
                        raiz.hijos.append(lista_abierta)
                        plan.n_listas += 1
                    nodo.tipo = "LBody"
                    lista_abierta.hijos.append(Nodo("LI", [nodo]))
                else:
                    lista_abierta = None
                    raiz.hijos.append(nodo)
                ultimo_texto = b.texto
                for f in figuras:
                    if not f.siguiente:
                        f.siguiente = b.texto
                continue
            if u.tipo in ("texto", "forma") and u not in textos:
                plan.decision[(u.pagina, u.indice)] = ("artefacto",)
                continue
            if u.tipo in ("imagen", "forma"):
                caja = u.caja or (0, 0, 0, 0)
                ancho, altura = caja[2] - caja[0], caja[3] - caja[1]
                fondo = hay_texto and ancho * altura > area_pagina * 0.7  # página escaneada con OCR, o fondo
                if ancho < 12 or altura < 12 or fondo:
                    plan.decision[(u.pagina, u.indice)] = ("artefacto",)
                    continue
                lista_abierta = None
                fig = FiguraNueva(len(figuras) + 1, u, contexto=ultimo_texto)
                figuras.append(fig)
                nodo = Nodo("Figure", [marcar(u, "Figure")], pagina=pagina)
                nodo.atributos["/A"] = Dictionary(O=Name.Layout, BBox=Array([round(caja[0], 2), round(alto - caja[3], 2), round(caja[2], 2), round(alto - caja[1], 2)]))
                fig.nodo = nodo
                raiz.hijos.append(nodo)
        for a, _ in enlaces:  # enlaces sin texto debajo (botones, imágenes): se etiquetan igual
            if _objgen(a) not in usados:
                raiz.hijos.append(Nodo("Link", [("objr", a, pagina)], pagina=pagina))
        for w in _anotaciones_pagina(pdf, pagina, "Widget"):
            raiz.hijos.append(Nodo("Form", [("objr", w, pagina)], pagina=pagina))
    # Contexto posterior para cada figura (el párrafo siguiente ayuda a la IA y a las leyendas).
    plan.raiz = raiz
    if plan.n_titulos:
        registro("Estructura", "1.3.1", f"Se etiquetaron {plan.n_titulos} título(s) (H1, H2…).", revisar=origen == "heuristica")
    if plan.n_listas:
        registro("Estructura", "1.3.1", f"Se etiquetaron {plan.n_listas} lista(s) escrita(s) con viñetas o números.")
    if plan.n_artefactos:
        registro("Etiquetado", "1.3.1", f"{plan.n_artefactos} encabezado(s), pie(s) o número(s) de página marcados como artefacto (el lector de pantalla no los repite).")
    return sugerencias, figuras, plan


def _sin_saltos(bloques: list[Bloque]) -> None:
    """La jerarquía empieza en H1 y no salta niveles."""
    anterior = 0
    for b in bloques:
        if not b.rol.startswith("H"):
            continue
        nivel = int(b.rol[1])
        nuevo = 1 if anterior == 0 else min(nivel, anterior + 1)
        b.rol, anterior = f"H{nuevo}", nuevo


def aplicar_plan(pdf: pikepdf.Pdf, plan: PlanEtiquetado, colores: dict[str, str], limpiar: bool) -> None:
    for i in range(len(pdf.pages)):
        reescribir_pagina(
            pdf, i,
            decidir=lambda u: plan.decision.get((u.pagina, u.indice), ("artefacto",)),
            colores=colores, limpiar=limpiar,
        )
    Constructor(pdf).escribir(plan.raiz)


# ---------------------------------------------------------------------------
# Imágenes y texto alternativo
# ---------------------------------------------------------------------------


def _imagen_png(xobjeto) -> bytes | None:
    try:
        imagen = pikepdf.PdfImage(xobjeto).as_pil_image()
        if max(imagen.size) > 1568:
            imagen.thumbnail((1568, 1568))
        salida = io.BytesIO()
        imagen.convert("RGB").save(salida, format="PNG")
        return salida.getvalue()
    except Exception:
        return None


def _motivo(alt: str) -> str | None:
    alt = (alt or "").strip()
    if not alt:
        return "Sin texto alternativo"
    if _RE_ALT_AUTOMATICO.search(alt):
        return "Texto alternativo generado automáticamente, sin revisar"
    if _RE_ALT_GENERICO.match(alt) or _RE_ALT_ARCHIVO.search(alt):
        return "Texto alternativo genérico o nombre de archivo"
    if len(alt) > 250:
        return "Texto alternativo demasiado largo"
    return None


_RE_LEYENDA = re.compile(r"^(figura|fig\.|gr[áa]fic[oa]|imagen|ilustraci[óo]n|mapa|foto)\s*\d+", re.IGNORECASE)


def _texto_alternativo(numero, alt_original, imagen_png, contexto, siguiente, generador, idioma, revisados, registro, ubicacion):
    motivo = _motivo(alt_original)
    propuesta = PropuestaAlt(numero=numero, ubicacion=ubicacion, motivo=motivo or "", alt_original=alt_original or "",
                             origen="pendiente", contexto=_recortar(contexto or "", 200) or None)
    revisado = (revisados or {}).get(numero)
    if revisado is not None:
        propuesta.alt_propuesto, propuesta.decorativa, propuesta.origen = revisado.texto.strip(), revisado.decorativa, "persona"
        return propuesta
    if len(alt_original or "") > 250:
        propuesta.alt_propuesto = re.split(r"(?<=[.!?])\s", alt_original.strip())[0][:250]
        propuesta.origen = "leyenda"
        return propuesta
    if generador is not None and imagen_png:
        try:
            descripcion = generador.describir(imagen_png, "image/png", " ".join(x for x in (contexto, siguiente) if x), idioma)
        except Exception as exc:
            log.warning("La IA no pudo describir la imagen %s: %s", numero, exc)
            descripcion = None
        if descripcion is not None:
            propuesta.alt_propuesto, propuesta.decorativa, propuesta.origen = descripcion.texto, descripcion.decorativa, "ia"
            registro("Imágenes", "1.1.1", f"Imagen {numero}: " + ("la IA la marcó como decorativa." if descripcion.decorativa else "texto alternativo propuesto con IA."),
                     None if descripcion.decorativa else f"«{_recortar(descripcion.texto, 120)}»", revisar=True)
            return propuesta
    for candidato in (siguiente, contexto):
        if candidato and _RE_LEYENDA.match(candidato.strip()):
            propuesta.alt_propuesto, propuesta.origen = _recortar(candidato.strip(), 250), "leyenda"
            return propuesta
    seccion = _recortar(contexto or "", 100)
    propuesta.alt_propuesto = f"Imagen relacionada con «{seccion}»" if seccion else f"Imagen {numero} del documento"
    return propuesta


def _escribir_alt(obj, propuesta: PropuestaAlt) -> None:
    if propuesta.decorativa:
        obj.S = Name.Artifact  # una figura decorativa deja de anunciarse
        if "/Alt" in obj:
            del obj["/Alt"]
    else:
        obj.Alt = String(propuesta.alt_propuesto[:1000])


# ---------------------------------------------------------------------------
# Correcciones sobre un PDF ya etiquetado
# ---------------------------------------------------------------------------


class ArbolPdf:
    """Lectura del árbol existente con acceso al ParentTree, para poder modificarlo."""

    def __init__(self, pdf: pikepdf.Pdf, texto: Texto):
        self.pdf = pdf
        self.texto = texto
        self.arbol = Arbol(pdf)

    def texto_de(self, el: Elemento) -> str:
        return self.texto.de_mcids(el.todos_los_mcids())

    def caja(self, el: Elemento):
        chars = [c for c in self.texto.caracteres_de(el.todos_los_mcids()) if c["text"].strip()]
        if not chars:
            return None, None
        pagina = el.todos_los_mcids()[0][0]
        return pagina, _caja_chars(chars)

    def poner_tipo(self, el: Elemento, tipo: str) -> None:
        el.obj.S = Name("/" + tipo)
        el.tipo = tipo
        el.original = tipo


def _parent_tree(pdf) -> dict[int, object]:
    raiz = pdf.Root.StructTreeRoot.get("/ParentTree")
    resultado: dict[int, object] = {}
    pila = [raiz] if raiz is not None else []
    while pila:
        nodo = pila.pop()
        if not isinstance(nodo, pikepdf.Dictionary):
            continue
        nums = nodo.get("/Nums")
        if isinstance(nums, pikepdf.Array):
            for i in range(0, len(nums) - 1, 2):
                resultado[int(nums[i])] = nums[i + 1]
        pila.extend(_como_lista(nodo.get("/Kids")))
    return resultado


def _guardar_parent_tree(pdf, entradas: dict[int, object]) -> None:
    nums = []
    for k in sorted(entradas):
        nums.extend([k, entradas[k]])
    raiz = pdf.Root.StructTreeRoot
    raiz.ParentTree = pdf.make_indirect(Dictionary(Nums=Array(nums)))
    raiz.ParentTreeNextKey = (max(entradas) + 1) if entradas else 0


def corregir_etiquetado(pdf, texto: Texto, generador, idioma, aceptadas, registro, revisados) -> tuple[list[Sugerencia], list[PropuestaAlt], list]:
    a = ArbolPdf(pdf, texto)
    arbol = a.arbol
    sugerencias: list[Sugerencia] = []
    paginas = {_objgen(p.obj): i for i, p in enumerate(pdf.pages)}

    # Encabezados vacíos -> párrafo; jerarquía sin saltos.
    for h in arbol.de_tipo("H", "H1", "H2", "H3", "H4", "H5", "H6"):
        if not a.texto_de(h).strip() and not _texto_pdf(h.obj.get("/ActualText")):
            a.poner_tipo(h, "P")
            registro("Estructura", "2.4.6", "Un encabezado vacío pasó a ser párrafo.")

    # Párrafos que parecen títulos -> sugerencia (nivel editable).
    todos = [c for pag in texto.caracteres for c in pag if c["text"].strip()]
    cuerpo = statistics.median(c["size"] for c in todos) if todos else 11.0
    hay_titulos = bool(arbol.de_tipo("H", "H1", "H2", "H3", "H4", "H5", "H6"))
    parrafos = [p for p in arbol.de_tipo("P") if not any(x.tipo in ("Table", "L", "TOC", "Figure") for x in p.ancestros())]
    candidatos = []
    for i, p in enumerate(parrafos):
        chars = [c for c in texto.caracteres_de(p.todos_los_mcids()) if c["text"].strip()]
        t = a.texto_de(p)
        if not chars or not (2 <= len(t) <= 150) or t.endswith((".", ",", ";", ":")) or _RE_LISTA_MANUAL.match(t):
            continue
        tamano = statistics.median(c["size"] for c in chars)
        negrita = all(_negrita(c) for c in chars)
        if tamano >= max(14, cuerpo * 1.3) or (negrita and tamano >= cuerpo + 1) or (not hay_titulos and negrita and len(t) <= 80):
            candidatos.append((i, p, t, tamano))
    tamanos = sorted({round(x[3]) for x in candidatos}, reverse=True)
    por_nivel: dict[int, list[float]] = defaultdict(list)
    for h in arbol.elementos:
        if re.fullmatch(r"H[1-6]", h.tipo):
            chars = [c for c in texto.caracteres_de(h.todos_los_mcids()) if c["text"].strip()]
            if chars:
                por_nivel[int(h.tipo[1])].append(statistics.median(c["size"] for c in chars))
    referencia = {n: statistics.median(v) for n, v in por_nivel.items()}
    for i, p, t, tamano in candidatos:
        if referencia:  # el nivel del título existente con letra más parecida
            nivel = min(referencia, key=lambda n: (abs(referencia[n] - tamano), n))
        else:
            nivel = min(tamanos.index(round(tamano)) + 1, 3)
        sugerencias.append(Sugerencia(
            id=f"titulo-e{i}", tipo="titulo", regla="titulo-falso" if hay_titulos else "sin-encabezados",
            categoria="Estructura", criterio="1.3.1", descripcion="Marcarlo como título", fragmento=_recortar(t, 120),
            nivel=nivel, origen="heuristica", recomendada=True,
        ))
    elegidos = _elegidos(sugerencias, aceptadas, "titulo-e")
    for s in sugerencias:
        if s.id in elegidos:
            i = int(s.id[len("titulo-e"):])
            if i < len(parrafos):
                a.poner_tipo(parrafos[i], f"H{elegidos[s.id]}")
                s.aplicada, s.nivel = True, elegidos[s.id]
    _jerarquia_existente(a, registro)

    # Listas escritas a mano y listas mal etiquetadas.
    manuales = [p for p in parrafos if p.tipo == "P" and _RE_LISTA_MANUAL.match(a.texto_de(p))]
    convertidas = set()
    for p in manuales:
        _envolver_en_lista(pdf, p)
        convertidas.add(id(p))
    if manuales:
        registro("Estructura", "1.3.1", f"{len(manuales)} párrafo(s) escritos con viñetas o números se etiquetaron como lista (L > LI > LBody).")
    arregladas = 0
    for lista in arbol.de_tipo("L"):
        if id(lista) not in convertidas and not any(h.tipo == "LI" for h in lista.hijos):
            _completar_lista(pdf, lista)
            arregladas += 1
    if arregladas:
        registro("Estructura", "1.3.1", f"{arregladas} lista(s) sin elementos LI quedaron bien etiquetadas.")

    # Tablas: encabezados y alcance; título como sugerencia.
    for n, tabla in enumerate(arbol.de_tipo("Table"), start=1):
        filas = [d for d in tabla.descendientes() if d.tipo == "TR" and next((x for x in d.ancestros() if x.tipo == "Table"), None) is tabla]
        if not filas:
            continue
        celdas = [d for f in filas for d in f.hijos if d.tipo in ("TH", "TD")]
        if not any(c.tipo == "TH" for c in celdas):
            for c in filas[0].hijos:
                if c.tipo == "TD":
                    a.poner_tipo(c, "TH")
            registro("Tablas", "1.3.1", f"Tabla {n}: la primera fila quedó como encabezado (TH).", revisar=True)
        sin_scope = 0
        for f_i, fila in enumerate(filas):
            for c in fila.hijos:
                if c.tipo == "TH" and c.atributo("Table", "Scope") is None:
                    _poner_atributo(c, "Table", "Scope", Name.Column if f_i == 0 else Name.Row)
                    sin_scope += 1
        if sin_scope:
            registro("Tablas", "1.3.1", f"Tabla {n}: {sin_scope} encabezado(s) con alcance de columna o fila definido.")
        tiene_titulo = any(h.tipo == "Caption" for h in tabla.hijos) or tabla.atributo("Table", "Summary") is not None or _texto_pdf(tabla.obj.get("/Alt"))
        if not tiene_titulo:
            encabezados = ", ".join(t for t in (a.texto_de(c) for c in filas[0].hijos) if t)[:120]
            sugerencias.append(Sugerencia(
                id=f"tabla-titulo-{n}", tipo="tabla-titulo", regla="tabla-sin-descripcion", categoria="Tablas", criterio="1.3.1",
                descripcion=f"Describir la tabla {n} con este resumen", fragmento=None,
                valor=f"Tabla {n}: {encabezados}" if encabezados else f"Tabla {n}", origen="heuristica", recomendada=True,
            ))
    for s in sugerencias:
        if s.tipo == "tabla-titulo" and _aceptada(s, aceptadas):
            n = int(s.id.rsplit("-", 1)[1])
            tabla = arbol.de_tipo("Table")[n - 1]
            valor = _valor(s, aceptadas)
            _poner_atributo(tabla, "Table", "Summary", String(valor))
            s.aplicada, s.valor = True, valor

    # Imágenes dentro de etiquetas que no son Figure: se les da su propia etiqueta Figure.
    entradas = _parent_tree(pdf)
    imagenes_por_mcid = _imagenes_marcadas(pdf)
    nuevas = 0
    por_mcid = {m: el for el in arbol.elementos for m in el.mcids}
    for (pagina, mcid), xo in imagenes_por_mcid.items():
        el = por_mcid.get((pagina, mcid))
        if el is None or el.tipo in ("Figure", "Formula", "Form") or any(x.tipo in ("Figure", "Formula", "Form") for x in el.ancestros()):
            continue
        figura = _separar_figura(pdf, el, pagina, mcid, entradas)
        if figura is not None:
            nuevas += 1
            hijo = Elemento(tipo="Figure", original="Figure", obj=figura, padre=el, pagina=pagina, mcids=[(pagina, mcid)])
            el.hijos.append(hijo)
            arbol.elementos.append(hijo)
    if nuevas:
        _guardar_parent_tree(pdf, entradas)
        registro("Imágenes", "1.1.1", f"{nuevas} imagen(es) que estaban dentro de un párrafo quedaron etiquetadas como figura.")

    # Contenido fuera de las etiquetas: el texto pasa a párrafos y las imágenes a figuras al final de su página.
    n_sueltos = _etiquetar_sueltos(pdf, arbol, entradas)
    if n_sueltos:
        _guardar_parent_tree(pdf, entradas)
        arbol = Arbol(pdf)
        a.arbol = arbol
        registro("Etiquetado", "1.3.1", f"{n_sueltos} bloque(s) de contenido que estaban fuera de las etiquetas quedaron etiquetados.", revisar=True)

    # Texto alternativo de las figuras.
    propuestas = []
    parrafos_texto = [(el, a.texto_de(el)) for el in arbol.elementos if el.tipo in ("P", "H1", "H2", "H3", "H4", "H5", "H6", "H", "Caption")]
    orden = {id(el): i for i, el in enumerate(arbol.elementos)}
    for numero, fig in enumerate([e for e in arbol.elementos if e.tipo == "Figure"], start=1):
        alt = _texto_pdf(fig.obj.get("/Alt")) or _texto_pdf(fig.obj.get("/ActualText"))
        if _motivo(alt) is None and numero not in (revisados or {}):
            continue
        anterior = next((t for el, t in reversed(parrafos_texto) if orden[id(el)] < orden[id(fig)] and t), "")
        siguiente = next((t for el, t in parrafos_texto if orden[id(el)] > orden[id(fig)] and t), "")
        xo = next((imagenes_por_mcid.get(m) for m in fig.todos_los_mcids() if m in imagenes_por_mcid), None)
        png = _imagen_png(xo) if xo is not None else None
        pagina = fig.pagina if fig.pagina is not None else next((m[0] for m in fig.todos_los_mcids()), None)
        ubicacion = f"Figura {numero}" + (f", página {pagina + 1}" if pagina is not None else "")
        p = _texto_alternativo(numero, alt, png, anterior, siguiente, generador, idioma, revisados, registro, ubicacion)
        _escribir_alt(fig.obj, p)
        propuestas.append(p)

    # Enlaces sin etiqueta Link.
    link_objrs = {o for el in arbol.de_tipo("Link") for o in el.objrs}
    sueltos = []
    for i, pagina in enumerate(pdf.pages):
        for anot in _anotaciones_pagina(pdf, i, "Link"):
            if _objgen(anot) != (0, 0) and _objgen(anot) not in link_objrs:
                sueltos.append((i, anot))
    if sueltos:
        _etiquetar_enlaces(pdf, a, sueltos, entradas)
        _guardar_parent_tree(pdf, entradas)
        registro("Enlaces", "4.1.2", f"{len(sueltos)} enlace(s) quedaron dentro de una etiqueta «Link».")

    return sugerencias, propuestas, [paginas]


def _etiquetar_sueltos(pdf, arbol: Arbol, entradas: dict) -> int:
    raiz = pdf.Root.StructTreeRoot
    documento = next((k for k in _como_lista(raiz.get("/K")) if isinstance(k, pikepdf.Dictionary) and "/S" in k), None)
    if documento is None:
        return 0
    total = 0
    for i, pagina in enumerate(pdf.pages):
        pagina_obj = pagina.obj
        clave = pagina_obj.get("/StructParents")
        arr = entradas.get(int(clave)) if clave is not None else None
        siguiente = [len(arr) if isinstance(arr, pikepdf.Array) else 0]
        grupos: list[tuple[str, list[int]]] = []

        def decidir(u: Unidad):
            m = siguiente[0]
            siguiente[0] += 1
            etiqueta = "Figure" if u.tipo == "imagen" else "P"
            if grupos and grupos[-1][0] == etiqueta == "P" and grupos[-1][1][-1] == m - 1:
                grupos[-1][1].append(m)
            else:
                grupos.append((etiqueta, [m]))
            return ("mcid", etiqueta, m)

        reescribir_pagina(pdf, i, decidir=decidir, solo_sueltos=True)
        if not grupos:
            continue
        if clave is None:
            clave = max(entradas) + 1 if entradas else len(pdf.pages)
            pagina_obj.StructParents = clave
        if not isinstance(arr, pikepdf.Array):
            arr = pdf.make_indirect(Array())
            entradas[int(clave)] = arr
        while len(arr) < siguiente[0]:
            arr.append(pikepdf.Object.parse(b"null"))
        k = documento.get("/K")
        hijos = list(k) if isinstance(k, pikepdf.Array) else ([k] if k is not None else [])
        for etiqueta, mcids in grupos:
            el = pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name("/" + etiqueta), P=documento, Pg=pagina_obj, K=Array(mcids)))
            for m in mcids:
                arr[m] = el
            hijos.append(el)
            total += 1
        documento.K = Array(hijos)
    return total


def _elegidos(sugerencias, aceptadas, prefijo: str) -> dict[str, int]:
    if isinstance(aceptadas, str):
        return {s.id: s.nivel for s in sugerencias if aceptadas == "recomendadas" and s.recomendada and s.id.startswith(prefijo)}
    return {k: (v.nivel or 2) for k, v in aceptadas.items() if k.startswith(prefijo)}


def _aceptada(s: Sugerencia, aceptadas) -> bool:
    if isinstance(aceptadas, str):
        return aceptadas == "recomendadas" and s.recomendada
    return s.id in aceptadas


def _valor(s: Sugerencia, aceptadas) -> str:
    if isinstance(aceptadas, dict) and s.id in aceptadas and aceptadas[s.id].valor:
        return aceptadas[s.id].valor.strip()[:300]
    return s.valor or ""


def _jerarquia_existente(a: ArbolPdf, registro) -> None:
    anterior, cambios = 0, 0
    for h in a.arbol.elementos:
        if not re.fullmatch(r"H[1-6]", h.tipo):
            continue
        nivel = int(h.tipo[1])
        nuevo = 1 if anterior == 0 else min(nivel, anterior + 1)
        if nuevo != nivel:
            a.poner_tipo(h, f"H{nuevo}")
            cambios += 1
        anterior = nuevo
    if cambios:
        registro("Estructura", "1.3.1", f"Se ajustó el nivel de {cambios} título(s) para que la jerarquía empiece en H1 y no salte niveles.")


def _poner_atributo(el: Elemento, owner: str, nombre: str, valor) -> None:
    a = el.obj.get("/A")
    lista = list(a) if isinstance(a, pikepdf.Array) else ([a] if a is not None else [])
    for d in lista:
        if isinstance(d, pikepdf.Dictionary) and _nombre(d.get("/O")) == owner:
            d["/" + nombre] = valor
            return
    nuevo = Dictionary(O=Name("/" + owner))
    nuevo["/" + nombre] = valor
    if isinstance(a, pikepdf.Array):
        a.append(nuevo)
    elif a is not None:
        el.obj.A = Array([a, nuevo])
    else:
        el.obj.A = nuevo


def _envolver_en_lista(pdf, p: Elemento) -> None:
    """P -> L > LI > LBody, conservando su contenido."""
    obj = p.obj
    lbody = pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.LBody, K=obj.get("/K", Array()), Pg=obj.get("/Pg")))
    li = pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.LI, K=Array([lbody])))
    lbody.P = li
    for k in _como_lista(lbody.K):
        if isinstance(k, pikepdf.Dictionary) and "/S" in k:
            k.P = lbody
    obj.S = Name.L
    obj.K = Array([li])
    li.P = obj
    if "/Pg" in obj:
        li.Pg = obj.Pg
    _redirigir_parent_tree(pdf, obj, lbody)
    p.tipo = "L"


def _completar_lista(pdf, lista: Elemento) -> None:
    hijos = []
    for k in _como_lista(lista.obj.get("/K")):
        if isinstance(k, pikepdf.Dictionary) and _nombre(k.get("/S")) == "LI":
            hijos.append(k)
            continue
        lbody = pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.LBody, K=Array([k])))
        if "/Pg" in lista.obj:
            lbody.Pg = lista.obj.Pg
        li = pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.LI, K=Array([lbody]), P=lista.obj))
        lbody.P = li
        if isinstance(k, pikepdf.Dictionary) and "/S" in k:
            k.P = lbody
        elif not isinstance(k, pikepdf.Dictionary) or _nombre(k.get("/Type")) == "MCR":
            _redirigir_parent_tree(pdf, lista.obj, lbody, solo=k)
        hijos.append(li)
    lista.obj.K = Array(hijos)


def _redirigir_parent_tree(pdf, viejo, nuevo, solo=None) -> None:
    """Las entradas del ParentTree que apuntaban a `viejo` pasan a `nuevo` (los MCID cambiaron de elemento)."""
    entradas = _parent_tree(pdf)
    cambio = False
    for clave, valor in entradas.items():
        if isinstance(valor, pikepdf.Array):
            for i, el in enumerate(valor):
                if isinstance(el, pikepdf.Dictionary) and _objgen(el) == _objgen(viejo):
                    if solo is None or (isinstance(solo, int) and i == solo) or (isinstance(solo, pikepdf.Dictionary) and int(solo.get("/MCID", -1)) == i):
                        valor[i] = nuevo
                        cambio = True
    if cambio:
        _guardar_parent_tree(pdf, entradas)


def _imagenes_marcadas(pdf) -> dict[tuple[int, int], object]:
    """(página, MCID) -> XObject de imagen dibujado dentro de ese contenido marcado."""
    resultado = {}
    for i, pagina in enumerate(pdf.pages):
        recursos = pagina.obj.get("/Resources")
        xobjetos = recursos.get("/XObject") if isinstance(recursos, pikepdf.Dictionary) else None
        propiedades = recursos.get("/Properties") if isinstance(recursos, pikepdf.Dictionary) else None
        pila = []
        try:
            instrucciones = pikepdf.parse_content_stream(pagina)
        except Exception:
            continue
        for ins in instrucciones:
            op = str(ins.operator)
            if op == "BMC":
                pila.append(None)
            elif op == "BDC":
                props = ins.operands[1] if len(ins.operands) > 1 else None
                if isinstance(props, pikepdf.Name) and isinstance(propiedades, pikepdf.Dictionary):
                    props = propiedades.get(str(props))
                pila.append(int(props.MCID) if isinstance(props, pikepdf.Dictionary) and "/MCID" in props else None)
            elif op == "EMC":
                if pila:
                    pila.pop()
            elif op == "Do" and isinstance(xobjetos, pikepdf.Dictionary):
                xo = xobjetos.get(str(ins.operands[0]))
                if isinstance(xo, pikepdf.Stream) and _nombre(xo.get("/Subtype")) == "Image":
                    mcid = next((m for m in reversed(pila) if m is not None), None)
                    if mcid is not None:
                        resultado.setdefault((i, mcid), xo)
    return resultado


def _separar_figura(pdf, el: Elemento, pagina: int, mcid: int, entradas: dict) -> object | None:
    pagina_obj = pdf.pages[pagina].obj
    kids = _como_lista(el.obj.get("/K"))
    nuevos, encontrado = [], None
    for k in kids:
        es = (isinstance(k, int) and k == mcid and (el.pagina == pagina)) or (
            isinstance(k, pikepdf.Dictionary) and _nombre(k.get("/Type")) == "MCR" and int(k.get("/MCID", -1)) == mcid
        )
        if es and encontrado is None:
            encontrado = pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.Figure, P=el.obj, Pg=pagina_obj, K=Array([mcid])))
            nuevos.append(encontrado)
        else:
            nuevos.append(k)
    if encontrado is None:
        return None
    el.obj.K = Array(nuevos)
    clave = pagina_obj.get("/StructParents")
    if clave is not None and int(clave) in entradas and isinstance(entradas[int(clave)], pikepdf.Array):
        arr = entradas[int(clave)]
        if mcid < len(arr):
            arr[mcid] = encontrado
    return encontrado


def _etiquetar_enlaces(pdf, a: ArbolPdf, sueltos, entradas: dict) -> None:
    raiz = pdf.Root.StructTreeRoot
    documento = next((k for k in _como_lista(raiz.get("/K")) if isinstance(k, pikepdf.Dictionary)), None) or raiz
    clave = max(entradas) + 1 if entradas else len(pdf.pages)
    for pagina, anot in sueltos:
        pagina_obj = pdf.pages[pagina].obj
        alto = float(pdf.pages[pagina].mediabox[3]) - float(pdf.pages[pagina].mediabox[1])
        rect = _rect_plumber(anot, alto)
        destino = documento
        if rect:
            for el in a.arbol.elementos:
                if el.tipo not in ("P", "LBody", "TD", "TH", "H1", "H2", "H3", "H4", "H5", "H6", "Span", "Caption"):
                    continue
                pag, caja = a.caja(el)
                if pag == pagina and caja and caja[0] - 2 <= (rect[0] + rect[2]) / 2 <= caja[2] + 2 and caja[1] - 2 <= (rect[1] + rect[3]) / 2 <= caja[3] + 2:
                    destino = el.obj
        link = pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.Link, P=destino, Pg=pagina_obj,
                                            K=Array([Dictionary(Type=Name.OBJR, Obj=anot, Pg=pagina_obj)])))
        k = destino.get("/K")
        if isinstance(k, pikepdf.Array):
            k.append(link)
        elif k is None:
            destino.K = Array([link])
        else:
            destino.K = Array([k, link])
        anot.StructParent = clave
        entradas[clave] = link
        clave += 1


# ---------------------------------------------------------------------------
# Correcciones comunes
# ---------------------------------------------------------------------------


def corregir_metadatos(pdf, texto_total: str, registro, idioma: str | None, titulo: str | None, primer_titulo: str | None, nombre: str) -> tuple[str, str]:
    declarado = _texto_pdf(pdf.Root.get("/Lang"))
    probable = _idioma_probable(texto_total)
    codigo = idioma or (_CODIGOS.get(probable) if probable else None) or (declarado if declarado else IDIOMA_POR_DEFECTO)
    if probable and declarado and declarado.lower().startswith(probable) and not idioma:
        codigo = declarado
    if codigo != declarado:
        pdf.Root.Lang = String(codigo)
        registro("Idioma", "3.1.1", f"Idioma del documento fijado en «{codigo}»." + (f" Antes: «{declarado}»." if declarado else ""))

    from .pdf import _titulo

    actual = _titulo(pdf)
    generico = not actual or _TITULOS_GENERICOS.match(actual) or re.search(r"\.(docx?|pdf|pptx?|xlsx?)$", actual, re.IGNORECASE)
    nuevo = (titulo or "").strip()
    if not nuevo and generico:
        nuevo = primer_titulo or PurePath(nombre).stem.replace("_", " ").replace("-", " ").strip() or "Documento"
    if nuevo and nuevo != actual:
        pdf.docinfo["/Title"] = String(nuevo)
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                with pdf.open_metadata(set_pikepdf_as_editor=False) as meta:
                    meta["dc:title"] = nuevo
        except Exception:
            pass
        registro("Metadatos", "2.4.2", f"Título del documento: «{nuevo}».", f"Antes: «{actual}»." if actual else None, revisar=not titulo)
    final = nuevo or actual
    preferencias = pdf.Root.get("/ViewerPreferences")
    if not (isinstance(preferencias, pikepdf.Dictionary) and bool(preferencias.get("/DisplayDocTitle", False))):
        if not isinstance(preferencias, pikepdf.Dictionary):
            pdf.Root.ViewerPreferences = Dictionary()
        pdf.Root.ViewerPreferences.DisplayDocTitle = True
        registro("Metadatos", "2.4.2", "Al abrir el PDF, la ventana muestra el título del documento en lugar del nombre del archivo.")
    mark = pdf.Root.get("/MarkInfo")
    if "/StructTreeRoot" in pdf.Root and not (isinstance(mark, pikepdf.Dictionary) and bool(mark.get("/Marked", False))):
        pdf.Root.MarkInfo = Dictionary(Marked=True)
        registro("Etiquetado", "1.3.1", "El PDF se declara como etiquetado (/MarkInfo).")
    return codigo, final


def corregir_tabulacion(pdf, registro) -> None:
    n = 0
    for pagina in pdf.pages:
        anots = [a for a in _como_lista(pagina.obj.get("/Annots")) if isinstance(a, pikepdf.Dictionary) and _nombre(a.get("/Subtype")) in ("Link", "Widget")]
        if anots and _nombre(pagina.obj.get("/Tabs")) != "S":
            pagina.obj.Tabs = Name.S
            n += 1
    if n:
        registro("Etiquetado", "2.4.3", f"Orden de tabulación según la estructura en {n} página(s).")


def corregir_marcadores(pdf, titulos: list[tuple[int, str, int, float]], registro) -> None:
    """Crea marcadores desde los títulos si el documento tiene 4 páginas o más y no tiene marcadores."""
    actuales = pdf.Root.get("/Outlines")
    if len(pdf.pages) < 4 or (isinstance(actuales, pikepdf.Dictionary) and "/First" in actuales) or not titulos:
        return
    raiz = pdf.make_indirect(Dictionary(Type=Name.Outlines))
    pila = [(0, raiz, [])]  # (nivel, nodo, hijos)
    todos = []
    for nivel, texto, pagina, top in titulos:
        alto = float(pdf.pages[pagina].mediabox[3]) - float(pdf.pages[pagina].mediabox[1])
        item = pdf.make_indirect(Dictionary(Title=String(_recortar(texto, 120)),
                                            Dest=Array([pdf.pages[pagina].obj, Name.XYZ, 0, round(alto - top + 10, 1), pikepdf.Object.parse(b"null")])))
        while pila and pila[-1][0] >= nivel:
            pila.pop()
        padre = pila[-1]
        item.Parent = padre[1]
        padre[2].append(item)
        nodo = (nivel, item, [])
        pila.append(nodo)
        todos.append(nodo)

    def enlazar(nodo, hijos):
        if not hijos:
            return
        nodo.First, nodo.Last = hijos[0], hijos[-1]
        for a, b in zip(hijos, hijos[1:]):
            a.Next, b.Prev = b, a
        nodo.Count = len(hijos)

    enlazar(raiz, pila[0][2] if pila and pila[0][1] is raiz else [])
    for _, item, hijos in todos:
        enlazar(item, hijos)
    pdf.Root.Outlines = raiz
    registro("Estructura", "2.4.5", f"Se crearon {len(titulos)} marcador(es) a partir de los títulos.")


def _etiqueta_cercana(texto: Texto, pagina: int, rect) -> str:
    """Texto a la izquierda en la misma línea, o justo encima del campo."""
    chars = texto.caracteres[pagina]
    izquierda = [c for c in chars if c["x1"] <= rect[0] + 2 and abs((c["top"] + c["bottom"]) / 2 - (rect[1] + rect[3]) / 2) < 8 and rect[0] - c["x1"] < 250]
    if izquierda:
        return " ".join("".join(c["text"] for c in sorted(izquierda, key=lambda c: c["x0"])).split()).strip(" :")
    encima = [c for c in chars if 0 <= rect[1] - c["bottom"] < 18 and c["x0"] >= rect[0] - 5 and c["x0"] <= rect[2]]
    return " ".join("".join(c["text"] for c in sorted(encima, key=lambda c: (round(c["top"]), c["x0"]))).split()).strip(" :")


def sugerir_campos(pdf, texto: Texto) -> list[Sugerencia]:
    sugerencias = []
    for i, pagina in enumerate(pdf.pages):
        alto = float(pagina.mediabox[3]) - float(pagina.mediabox[1])
        for n, w in enumerate(_anotaciones_pagina(pdf, i, "Widget")):
            campo, tu = w, None
            vistos = set()
            while isinstance(campo, pikepdf.Dictionary) and _objgen(campo) not in vistos:
                vistos.add(_objgen(campo))
                if "/TU" in campo:
                    tu = campo.TU
                    break
                campo = campo.get("/Parent")
            if _texto_pdf(tu):
                continue
            rect = _rect_plumber(w, alto)
            etiqueta = _etiqueta_cercana(texto, i, rect) if rect else ""
            nombre = _texto_pdf(w.get("/T")) or _texto_pdf((w.get("/Parent") or Dictionary()).get("/T"))
            valor = _recortar(etiqueta, 120) or re.sub(r"[_\-.]+", " ", nombre).strip().capitalize() or f"Campo {n + 1}"
            sugerencias.append(Sugerencia(
                id=f"campo-{i}-{n}", tipo="campo", regla="formulario-sin-descripcion", categoria="Formularios", criterio="4.1.2",
                descripcion="Descripción que leerá el lector de pantalla", fragmento=f"Campo «{nombre}», página {i + 1}" if nombre else f"Campo de la página {i + 1}",
                valor=valor, origen="heuristica", recomendada=True,
            ))
    return sugerencias


def aplicar_campos(pdf, sugerencias, aceptadas) -> None:
    for s in sugerencias:
        if s.tipo != "campo" or not _aceptada(s, aceptadas):
            continue
        _, i, n = s.id.split("-")
        widgets = _anotaciones_pagina(pdf, int(i), "Widget")
        if int(n) < len(widgets):
            valor = _valor(s, aceptadas)
            if valor:
                widgets[int(n)].TU = String(valor)
                s.aplicada, s.valor = True, valor


def sugerir_enlaces(pdf, texto: Texto) -> list[Sugerencia]:
    sugerencias = []
    for i, pagina in enumerate(pdf.pages):
        alto = float(pagina.mediabox[3]) - float(pagina.mediabox[1])
        for n, anot in enumerate(_anotaciones_pagina(pdf, i, "Link")):
            rect = _rect_plumber(anot, alto)
            if not rect:
                continue
            visible = "".join(c["text"] for c in texto.caracteres[i] if _dentro((c["x0"], c["top"], c["x1"], c["bottom"]), rect)).strip()
            normal = visible.lower().strip(" .:»«\"'")
            generico = normal in _ENLACES_GENERICOS
            url_larga = bool(re.match(r"^(https?://|www\.)", normal)) and len(visible) > 40
            if not (generico or url_larga) or descripcion_util(_texto_pdf(anot.get("/Contents"))):
                continue
            accion = anot.get("/A")
            url = _texto_pdf(accion.get("/URI")) if isinstance(accion, pikepdf.Dictionary) else ""
            propuesta = (texto_desde_url(url) if url else None) or (f"Enlace a {url}" if url else "Ir al destino")
            sugerencias.append(Sugerencia(
                id=f"enlace-{i}-{n}", tipo="enlace", regla="enlace-generico" if generico else "enlace-url-larga",
                categoria="Enlaces", criterio="2.4.4", descripcion="Descripción del enlace para el lector de pantalla",
                fragmento=f"«{_recortar(visible, 60)}»", valor=propuesta, origen="heuristica", recomendada=True,
                nota="En un PDF el texto visible no se cambia; la descripción se guarda en el enlace y la anuncian los lectores de pantalla.",
            ))
    return sugerencias


def aplicar_enlaces(pdf, sugerencias, aceptadas) -> None:
    for s in sugerencias:
        if s.tipo != "enlace" or not _aceptada(s, aceptadas):
            continue
        _, i, n = s.id.split("-")
        anots = _anotaciones_pagina(pdf, int(i), "Link")
        if int(n) < len(anots):
            valor = _valor(s, aceptadas)
            if valor:
                anots[int(n)].Contents = String(valor)
                s.aplicada, s.valor = True, valor
    # La etiqueta Link también recibe la descripción (Alt), que es lo que leen la mayoría de lectores.
    if "/StructTreeRoot" not in pdf.Root:
        return
    arbol = Arbol(pdf)
    for el in arbol.de_tipo("Link"):
        for o in el.objrs:
            anot = next((a for p in range(len(pdf.pages)) for a in _anotaciones_pagina(pdf, p, "Link") if _objgen(a) == o), None)
            if anot is not None and descripcion_util(_texto_pdf(anot.get("/Contents"))) and not descripcion_util(_texto_pdf(el.obj.get("/Alt"))):
                el.obj.Alt = anot.Contents


def colores_contraste(texto: Texto) -> dict[str, str]:
    """{color de texto: color corregido} para el texto que no alcanza el contraste sobre fondo claro."""
    casos = defaultdict(list)
    for (frente, fondo, tamano, negrita), f in analizar_contraste(texto).items():
        casos[frente].append((fondo, f["minimo"]))
    resultado = {}
    for frente, fondos in casos.items():
        if all(luminancia(f) > 0.18 for f, _ in fondos):
            resultado[frente] = _color_suficiente(frente, fondos, oscurecer=True)
    return resultado


# ---------------------------------------------------------------------------
# OCR de PDF escaneados
# ---------------------------------------------------------------------------


def ocr_disponible() -> bool:
    try:
        import ocrmypdf  # noqa: F401
    except ImportError:
        return False
    import shutil

    return shutil.which("tesseract") is not None


def aplicar_ocr(datos: bytes, idioma: str) -> bytes | None:
    """Reconoce el texto de las páginas escaneadas con ocrmypdf (Tesseract). None si no está disponible."""
    if not ocr_disponible():
        return None
    import ocrmypdf

    idiomas = ["spa", "eng"] if idioma.startswith("es") else ["eng", "spa"]
    for lenguas in (idiomas, idiomas[:1], ["eng"]):
        entrada, salida = io.BytesIO(datos), io.BytesIO()
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                ocrmypdf.ocr(entrada, salida, language=lenguas, skip_text=True, output_type="pdf",
                             progress_bar=False, optimize=0, deskew=False)
            return salida.getvalue()
        except Exception as exc:  # idioma no instalado u otro fallo: se intenta con menos idiomas
            log.warning("OCR con %s falló: %s", lenguas, exc)
    return None


# ---------------------------------------------------------------------------
# Corrección completa
# ---------------------------------------------------------------------------


def nombre_corregido_pdf(nombre: str | None) -> str:
    base = PurePath(nombre or "documento.pdf").stem or "documento"
    return f"{base}-accesible.pdf"


def _abrir(datos: bytes) -> pikepdf.Pdf:
    try:
        return pikepdf.open(io.BytesIO(datos))
    except pikepdf.PasswordError as exc:
        raise DocumentoInvalido("El PDF está protegido con contraseña de apertura; quítala para poder corregirlo.") from exc
    except Exception as exc:
        raise DocumentoInvalido("No se pudo abrir el archivo como PDF.") from exc


def corregir_pdf(
    archivo: str | bytes | BinaryIO,
    nombre: str | None = None,
    *,
    generador: GeneradorAlt | None | object = _POR_DEFECTO,
    titulo: str | None = None,
    idioma: str | None = None,
    alt_revisados: dict[int, AltRevisado] | None = None,
    sugerencias: str | dict[str, Aceptacion] = "recomendadas",
) -> tuple[bytes, ResultadoCorreccion]:
    """Corrige un PDF y devuelve (PDF corregido, resultado con informe de antes y después).

    Mismos parámetros que corregir_docx: sugerencias="recomendadas" aplica las recomendadas, "ninguna" ninguna,
    y un diccionario {id: Aceptacion} exactamente las que la persona aceptó en la pantalla de revisión.
    """
    if isinstance(archivo, (bytes, bytearray)):
        datos = bytes(archivo)
    elif isinstance(archivo, str):
        with open(archivo, "rb") as f:
            datos = f.read()
        nombre = nombre or PurePath(archivo).name
    else:
        datos = archivo.read()
    nombre = nombre or "documento.pdf"
    if generador is _POR_DEFECTO:
        generador = generador_por_defecto()

    antes = revisar_pdf(datos, nombre=nombre)
    registro = _Registro()
    reglas_antes = {h.regla for h in antes.hallazgos}

    trabajo = datos
    ocr_pendiente = False
    if reglas_antes & {"pdf-escaneado", "pdf-pagina-sin-texto"}:
        reconocido = aplicar_ocr(datos, idioma or IDIOMA_POR_DEFECTO)
        if reconocido is not None:
            trabajo = reconocido
            registro("Etiquetado", "1.1.1", "Se reconoció el texto de las páginas escaneadas (OCR).", "Revisa que el texto reconocido sea correcto.", revisar=True)
        else:
            ocr_pendiente = True

    pdf = _abrir(trabajo)
    with pdf:
        with pdfplumber.open(io.BytesIO(trabajo)) as plumber:
            texto = _leer_texto(plumber)
        texto_total = "".join(c["text"] for pag in texto.caracteres for c in pag)
        codigo = idioma or _CODIGOS.get(_idioma_probable(texto_total) or "", None) or IDIOMA_POR_DEFECTO
        colores = colores_contraste(texto)
        aceptadas = sugerencias

        propuestas_sug: list[Sugerencia] = []
        imagenes: list[PropuestaAlt] = []
        titulos: list = []
        etiquetado = "/StructTreeRoot" in pdf.Root and bool(Arbol(pdf).elementos)

        # Volver a etiquetar un PDF con etiquetas defectuosas (opcional, no recomendado por defecto salvo casos graves).
        reetiquetar = None
        if etiquetado and reglas_antes & {"pdf-contenido-sin-etiquetar", "pdf-orden-lectura", "pdf-tabla-mal-etiquetada", "pdf-lista-mal-etiquetada"}:
            graves = sum(1 for h in antes.hallazgos if h.regla in ("pdf-contenido-sin-etiquetar", "pdf-orden-lectura"))
            reetiquetar = Sugerencia(
                id="reetiquetar", tipo="reetiquetar", regla="pdf-contenido-sin-etiquetar" if "pdf-contenido-sin-etiquetar" in reglas_antes else "pdf-orden-lectura",
                categoria="Etiquetado", criterio="1.3.1",
                descripcion="Volver a etiquetar todo el documento automáticamente (párrafos, títulos, listas, imágenes y enlaces en el orden de la página)",
                origen="heuristica", recomendada=graves >= 2,
                nota="Las tablas quedan como párrafos: úsalo si las etiquetas actuales están muy dañadas.",
            )
            if _aceptada(reetiquetar, aceptadas):
                reetiquetar.aplicada = True
                etiquetado = False

        if not etiquetado:
            # Etiquetado desde cero: título y figuras salen del plan.
            limpiar = "/StructTreeRoot" in pdf.Root
            if limpiar:
                del pdf.Root["/StructTreeRoot"]
            sug_titulos, figuras, plan = etiquetar(pdf, generador, codigo, aceptadas, registro, colores, limpiar)
            propuestas_sug.extend(sug_titulos)
            for fig in figuras:
                ubicacion = f"Figura {fig.numero}, página {fig.unidad.pagina + 1}"
                png = _imagen_png(fig.unidad.xobjeto) if fig.unidad.xobjeto is not None and fig.unidad.tipo == "imagen" else None
                p = _texto_alternativo(fig.numero, "", png, fig.contexto, fig.siguiente, generador, codigo, alt_revisados, registro, ubicacion)
                if p.decorativa:
                    fig.nodo.tipo = "Artifact"
                    fig.nodo.atributos.pop("/A", None)
                else:
                    fig.nodo.atributos["/Alt"] = String(p.alt_propuesto[:1000])
                imagenes.append(p)
            aplicar_plan(pdf, plan, colores, limpiar)
            # Las figuras marcadas como decorativas quedan como artefacto en la estructura; se limpian del árbol.
            _quitar_artefactos_estructura(pdf)
            registro("Etiquetado", "1.3.1", "El PDF quedó etiquetado: párrafos, títulos, listas, imágenes, enlaces y campos con su orden de lectura." if not reetiquetar else "El PDF se volvió a etiquetar desde cero.")
            titulos = plan.titulos
        else:
            sug, imagenes, _ = corregir_etiquetado(pdf, texto, generador, codigo, aceptadas, registro, alt_revisados)
            _quitar_artefactos_estructura(pdf)
            propuestas_sug.extend(sug)
            if colores:
                for i in range(len(pdf.pages)):
                    reescribir_pagina(pdf, i, colores=colores)
            titulos = _titulos_existentes(pdf, texto)
        if reetiquetar is not None:
            propuestas_sug.append(reetiquetar)
        if colores:
            ejemplos = ", ".join(f"#{a} → #{b}" for a, b in list(colores.items())[:4])
            registro("Contraste", "1.4.3", f"Se oscureció el color de {len(colores)} tono(s) de texto para alcanzar el contraste mínimo.", ejemplos)

        primer = next((t for nivel, t, *_ in titulos if nivel == 1), None) or next((t for _, t, *_ in titulos), None) \
            or _primera_linea(texto)
        codigo, final = corregir_metadatos(pdf, texto_total, registro, codigo if idioma else None, titulo, primer, nombre)
        corregir_tabulacion(pdf, registro)
        corregir_marcadores(pdf, titulos, registro)

        sug_campos = sugerir_campos(pdf, texto)
        aplicar_campos(pdf, sug_campos, aceptadas)
        sug_enlaces = sugerir_enlaces(pdf, texto)
        aplicar_enlaces(pdf, sug_enlaces, aceptadas)
        propuestas_sug.extend(sug_campos + sug_enlaces)

        salida = io.BytesIO()
        pdf.save(salida, encryption=False if not pdf.is_encrypted else None)
        corregido = salida.getvalue()

    archivo_corregido = nombre_corregido_pdf(nombre)
    despues = revisar_pdf(corregido, nombre=archivo_corregido)
    if ocr_pendiente:
        for h in despues.hallazgos:
            if h.regla in ("pdf-escaneado", "pdf-pagina-sin-texto"):
                h.recomendacion = (
                    "Este servidor no tiene reconocimiento de texto (OCR). Instálalo y vuelve a corregir: en Mac, "
                    "«brew install ocrmypdf tesseract-lang» y luego «pip install ocrmypdf». " + h.recomendacion
                )
    return corregido, ResultadoCorreccion(
        archivo=nombre,
        archivo_corregido=archivo_corregido,
        antes=antes,
        despues=despues,
        cambios=registro.cambios,
        imagenes=imagenes,
        sugerencias=propuestas_sug,
        ia_disponible=generador is not None,
        modelo_ia=getattr(generador, "modelo", None),
    )


def _primera_linea(texto: Texto) -> str | None:
    """Primera línea de texto del documento, si es corta (sirve de título cuando no hay títulos)."""
    for chars in texto.caracteres:
        visibles = [c for c in chars if c["text"].strip()]
        if not visibles:
            continue
        top = min(c["top"] for c in visibles)
        linea = sorted((c for c in chars if abs(c["top"] - top) < 3), key=lambda c: c["x0"])
        t = " ".join("".join(c["text"] for c in linea).split())
        return t if 3 <= len(t) <= 100 else None
    return None


def _quitar_artefactos_estructura(pdf) -> None:
    """Un elemento /Artifact dentro del árbol (figura decorativa) se convierte en contenido de artefacto."""
    arbol = Arbol(pdf)
    entradas = None
    for el in arbol.elementos:
        if el.original != "Artifact" or el.padre is None:
            continue
        padre = el.padre.obj
        padre.K = Array([k for k in _como_lista(padre.get("/K")) if not (isinstance(k, pikepdf.Dictionary) and _objgen(k) == _objgen(el.obj))])
        if entradas is None:
            entradas = _parent_tree(pdf)
        for pagina, mcid in el.mcids:
            clave = pdf.pages[pagina].obj.get("/StructParents")
            arr = entradas.get(int(clave)) if clave is not None else None
            if isinstance(arr, pikepdf.Array) and mcid < len(arr):
                arr[mcid] = pikepdf.Object.parse(b"null")
            _a_artefacto(pdf, pagina, mcid)
    if entradas is not None:
        _guardar_parent_tree(pdf, entradas)


def _a_artefacto(pdf, pagina: int, mcid: int) -> None:
    instrucciones = pikepdf.parse_content_stream(pdf.pages[pagina])
    salida = []
    for ins in instrucciones:
        if str(ins.operator) == "BDC" and len(ins.operands) > 1 and isinstance(ins.operands[1], pikepdf.Dictionary) \
                and int(ins.operands[1].get("/MCID", -1)) == mcid:
            salida.append(_ins([Name.Artifact], "BMC"))
        else:
            salida.append(ins)
    pdf.pages[pagina].obj.Contents = pdf.make_stream(pikepdf.unparse_content_stream(salida))


def _titulos_existentes(pdf, texto: Texto) -> list:
    arbol = Arbol(pdf)
    resultado = []
    for el in arbol.elementos:
        if re.fullmatch(r"H[1-6]", el.tipo):
            mcids = el.todos_los_mcids()
            chars = [c for c in texto.caracteres_de(mcids) if c["text"].strip()]
            t = texto.de_mcids(mcids)
            if chars and t:
                resultado.append((int(el.tipo[1]), t, mcids[0][0], min(c["top"] for c in chars)))
    return resultado


# ---------------------------------------------------------------------------
# Vista previa y miniaturas
# ---------------------------------------------------------------------------


def miniaturas_pdf(datos: bytes, numeros: set[int], max_bytes: int = 1_500_000) -> dict[int, str]:
    """Imagen de cada figura que necesita texto alternativo, para la pantalla de revisión."""
    import base64

    try:
        corregido, resultado = corregir_pdf(datos, generador=None, sugerencias="ninguna")
    except Exception:
        return {}
    vistas = {}
    try:
        pdf = pikepdf.open(io.BytesIO(corregido))
    except Exception:
        return {}
    with pdf:
        imagenes = _imagenes_marcadas(pdf)
        arbol = Arbol(pdf)
        figuras = [e for e in arbol.elementos if e.tipo == "Figure"]
        for numero, fig in enumerate(figuras, start=1):
            if numero not in numeros:
                continue
            xo = next((imagenes.get(m) for m in fig.todos_los_mcids() if m in imagenes), None)
            png = _imagen_png(xo) if xo is not None else None
            if png and len(png) <= max_bytes:
                vistas[numero] = "data:image/png;base64," + base64.b64encode(png).decode("ascii")
    return vistas


def paginas_png(datos: bytes, maximo: int = 8, ancho: int = 900) -> list[str]:
    """Las primeras páginas del PDF como imágenes (data URL), para ver cómo quedó."""
    import base64

    try:
        import pypdfium2 as pdfium
    except ImportError:
        return []
    resultado = []
    try:
        documento = pdfium.PdfDocument(datos)
    except Exception:
        return []
    try:
        for i in range(min(len(documento), maximo)):
            pagina = documento[i]
            escala = ancho / max(pagina.get_width(), 1)
            imagen = pagina.render(scale=escala).to_pil()
            salida = io.BytesIO()
            imagen.convert("RGB").save(salida, format="JPEG", quality=80)
            resultado.append("data:image/jpeg;base64," + base64.b64encode(salida.getvalue()).decode("ascii"))
    finally:
        documento.close()
    return resultado


def vista_estructura(datos: bytes) -> tuple[str, list[tuple[int, str]]]:
    """HTML con el contenido tal como lo recorre un lector de pantalla (según las etiquetas) y el esquema de títulos."""
    from html import escape

    pdf = pikepdf.open(io.BytesIO(datos))
    with pdf, pdfplumber.open(io.BytesIO(datos)) as plumber:
        texto = _leer_texto(plumber)
        arbol = Arbol(pdf)
        esquema: list[tuple[int, str]] = []
        partes: list[str] = []
        raices = [e for e in arbol.elementos if e.padre is None]

        def contenido(el: Elemento) -> str:
            return escape(texto.de_mcids(el.todos_los_mcids()))

        def recorrer(el: Elemento, n: list) -> None:
            if n[0] > 1500:
                return
            n[0] += 1
            t = el.tipo
            if re.fullmatch(r"H[1-6]?", t):
                nivel = int(t[1]) if len(t) == 2 else 1
                tx = texto.de_mcids(el.todos_los_mcids())
                esquema.append((nivel, tx))
                partes.append(f'<h{min(6, nivel + 2)}><span class="marca">H{nivel}</span> {escape(tx)}</h{min(6, nivel + 2)}>')
            elif t in ("P", "Caption", "BlockQuote", "Note", "Code", "LBody", "Span"):
                bloques = [h for h in el.hijos if h.tipo in ("Figure", "Table", "L")]
                if bloques:
                    for h in el.hijos:
                        recorrer(h, n)
                    propio = escape(texto.de_mcids(el.mcids))
                    if propio:
                        partes.append(f"<p>{propio}</p>")
                else:
                    tx = contenido(el)
                    if tx:
                        partes.append(f"<p>{tx}</p>")
                    for h in el.hijos:
                        if h.tipo == "Link":
                            recorrer(h, n)
            elif t == "Figure":
                alt = _texto_pdf(el.obj.get("/Alt"))
                partes.append(f'<p class="alt">Imagen: «{escape(alt)}»</p>' if alt else '<p class="alt">Imagen sin texto alternativo</p>')
            elif t == "L":
                partes.append("<ul>")
                for h in el.hijos:
                    if h.tipo == "LI":
                        partes.append(f"<li>{contenido(h)}</li>")
                partes.append("</ul>")
            elif t == "Table":
                partes.append("<table>")
                summary = el.atributo("Table", "Summary")
                if summary is not None:
                    partes.append(f"<caption>{escape(_texto_pdf(summary))}</caption>")
                for fila in (d for d in el.descendientes() if d.tipo == "TR"):
                    celdas = "".join(
                        f"<{'th' if c.tipo == 'TH' else 'td'}>{contenido(c)}</{'th' if c.tipo == 'TH' else 'td'}>"
                        for c in fila.hijos if c.tipo in ("TH", "TD")
                    )
                    partes.append(f"<tr>{celdas}</tr>")
                partes.append("</table>")
            elif t == "Link":
                tx = contenido(el)
                desc = _texto_pdf(el.obj.get("/Alt"))
                partes.append(f'<p class="sangria"><span class="marca">Enlace</span> {tx}' + (f' <span class="meta">(se anuncia: «{escape(desc)}»)</span>' if desc else "") + "</p>")
            elif t == "Form":
                partes.append('<p><span class="marca">Campo de formulario</span></p>')
            else:
                for h in el.hijos:
                    recorrer(h, n)
                propio = escape(texto.de_mcids(el.mcids))
                if propio and t not in ("Document", "Part", "Sect", "Div", "Art"):
                    partes.append(f"<p>{propio}</p>")

        contador = [0]
        for r in raices:
            recorrer(r, contador)
        if not raices:
            partes.append("<p>El PDF no tiene etiquetas: el lector de pantalla no recibe estructura.</p>")
    return "\n".join(partes), esquema
