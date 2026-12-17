"""Sugerencias que la persona acepta con un clic.

Son correcciones que cambian el contenido o dependen del sentido del texto
(qué párrafo es un título, cómo describir un enlace), así que no se aplican
a ciegas: se proponen ya marcadas en la pantalla de revisión y basta con
descargar. Los identificadores se basan en la posición del elemento en el
documento ya corregido, que es la misma en cada ejecución, para poder volver
a aplicarlas cuando llega el formulario.
"""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .modelos import Sugerencia
from .motor import (
    _ENLACES_GENERICOS,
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


@dataclass
class Aceptacion:
    """Lo que la persona aceptó en el formulario, con el valor que haya editado."""

    valor: str | None = None
    nivel: int | None = None
    fragmento: str | None = None  # texto que se vio en pantalla, para no aplicar sobre otro párrafo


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
    # Debe introducir un bloque de texto más largo.
    return len(siguiente) >= max(80, 2 * len(texto))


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


def sugerir_titulos(cuerpo, estilos: Estilos, generador, idioma: str) -> list[Sugerencia]:
    parrafos = _parrafos_fuera_de_tablas(cuerpo)
    if any(nivel_encabezado(p, estilos) is not None and _texto(p).strip() for p in parrafos):
        return []  # ya tiene estructura; los títulos falsos se corrigen automáticamente
    textos = [_texto(p).strip() for p in parrafos]
    no_vacios = [(i, t) for i, t in enumerate(textos) if t]

    propuestas: list[tuple[int, int]] | None = None
    origen = "heuristica"
    estructurar = getattr(generador, "estructurar", None)
    if estructurar is not None and no_vacios:
        tamanos = Counter(
            _tamano_pt(estilos, r, parrafos[i]) for i, _ in no_vacios for r, _ in _runs_con_texto(parrafos[i])
        )
        tam_base = tamanos.most_common(1)[0][0] if tamanos else 11.0
        entrada = [(i, _marcas(parrafos[i], estilos, tam_base) + t) for i, t in no_vacios]
        propuestas = estructurar(entrada, idioma)
        if propuestas:
            origen = "ia"
    if not propuestas:
        propuestas = []
        siguiente_de = {}
        for k, (i, t) in enumerate(no_vacios):
            siguiente_de[i] = no_vacios[k + 1][1] if k + 1 < len(no_vacios) else ""
        for i, t in no_vacios:
            if estilos.prop_parrafo(parrafos[i], "numPr") is not None:
                continue  # elemento de lista
            if _parece_titulo_suelto(t, siguiente_de[i]):
                propuestas.append((i, _nivel_por_forma(t, primero=not propuestas)))

    # Normaliza la jerarquía de lo propuesto: empieza en 1 y no salta niveles.
    sugerencias = []
    anterior = 0
    for i, nivel in sorted(propuestas):
        nivel = max(1, min(nivel, anterior + 1))
        anterior = nivel
        sugerencias.append(
            Sugerencia(
                id=f"titulo-{i}",
                tipo="titulo",
                categoria="Estructura",
                criterio="1.3.1",
                descripcion=f"Convertir en «Título {nivel}»",
                fragmento=_recortar(textos[i], 100),
                nivel=nivel,
                origen=origen,
                recomendada=True,
            )
        )
    return sugerencias


def sugerir_titulos_tabla(cuerpo) -> list[Sugerencia]:
    sugerencias = []
    for i, tabla in enumerate(_xp(cuerpo, ".//w:tbl[not(ancestor::mc:Fallback)]"), start=1):
        filas = _xp(tabla, "w:tr")
        columnas = max((len(_xp(f, "w:tc")) for f in filas), default=0)
        if len(filas) <= 1 or columnas <= 1:
            continue
        if _xp(tabla, "w:tblPr/w:tblCaption[@w:val!=''] | w:tblPr/w:tblDescription[@w:val!='']"):
            continue
        encabezados = [_texto(c).strip() for c in _xp(filas[0], "w:tc")]
        encabezados = [e for e in encabezados if e]
        if not encabezados:
            continue
        valor = _recortar(f"Tabla {i}: " + ", ".join(encabezados), 120)
        sugerencias.append(
            Sugerencia(
                id=f"tabla-{i}",
                tipo="tabla-titulo",
                categoria="Tablas",
                criterio="1.3.1",
                descripcion=f"Poner título a la tabla {i} (lo anuncia el lector de pantalla)",
                fragmento=_recortar(" | ".join(encabezados), 80),
                valor=valor,
                origen="heuristica",
                recomendada=True,
                nota="Puedes reemplazarlo por un título que diga qué muestra la tabla.",
            )
        )
    return sugerencias


def _enlaces(cuerpo) -> list:
    return _xp(cuerpo, ".//w:hyperlink[not(ancestor::mc:Fallback)]")


def sugerir_enlaces(documento, cuerpo, generador, idioma: str) -> list[Sugerencia]:
    genericos = []
    for i, enlace in enumerate(_enlaces(cuerpo)):
        texto = _texto(enlace).strip()
        if texto and texto.lower().strip(" .:»«\"'") in _ENLACES_GENERICOS:
            rid = enlace.get(qn("r:id"))
            url = documento.part.rels[rid].target_ref if rid and rid in documento.part.rels else ""
            parrafo = next(iter(_xp(enlace, "ancestor::w:p[1]")), None)
            genericos.append((i, texto, url, _texto(parrafo).strip() if parrafo is not None else ""))
    if not genericos:
        return []
    textos_enlace = getattr(generador, "textos_enlace", None)
    propuestos = textos_enlace(genericos, idioma) if textos_enlace is not None else None
    if not propuestos:
        return []
    return [
        Sugerencia(
            id=f"enlace-{i}",
            tipo="enlace",
            categoria="Enlaces",
            criterio="2.4.4",
            descripcion=f"Cambiar el texto del enlace «{texto}»",
            fragmento=_recortar(parrafo, 120),
            valor=propuestos[i],
            origen="ia",
            recomendada=True,
            nota=f"Lleva a {url}" if url else None,
        )
        for i, texto, url, parrafo in genericos
        if i in propuestos
    ]


def _vacio(parrafo) -> bool:
    if _texto(parrafo).strip():
        return False
    return not _xp(parrafo, ".//w:drawing | .//w:pict | .//w:br[@w:type='page'] | .//w:sectPr | .//w:fldChar | .//w:instrText")


def _rachas_vacias(cuerpo) -> list[list]:
    rachas, actual = [], []
    for p in _xp(cuerpo, "w:p"):  # solo párrafos de primer nivel del cuerpo
        if _vacio(p):
            actual.append(p)
            continue
        if len(actual) >= 3:
            rachas.append(actual)
        actual = []
    if len(actual) >= 3:
        rachas.append(actual)
    return rachas


def sugerir_parrafos_vacios(cuerpo) -> list[Sugerencia]:
    rachas = _rachas_vacias(cuerpo)
    if not rachas:
        return []
    sobran = sum(len(r) - 1 for r in rachas)
    return [
        Sugerencia(
            id="parrafos-vacios",
            tipo="parrafos-vacios",
            categoria="Estructura",
            criterio="1.3.1",
            descripcion=f"Quitar {sobran} párrafo(s) vacío(s) que se usan como espacio (se deja uno en cada lugar)",
            origen="heuristica",
            recomendada=False,
            nota="Puede mover contenido de una página a otra; revisa portadas y firmas.",
        )
    ]


def calcular(documento, cuerpo, generador, idioma: str) -> list[Sugerencia]:
    estilos = Estilos(documento)
    return (
        sugerir_titulos(cuerpo, estilos, generador, idioma)
        + sugerir_titulos_tabla(cuerpo)
        + sugerir_enlaces(documento, cuerpo, generador, idioma)
        + sugerir_parrafos_vacios(cuerpo)
    )


def _coincide(fragmento: str | None, texto: str) -> bool:
    return fragmento is None or _recortar(texto, 100) == fragmento or _recortar(texto, 120) == fragmento


def aplicar(documento, cuerpo, aceptadas: dict[str, Aceptacion], registro, estilo_titulo, poner_estilo, insertar_caption) -> list[str]:
    """Aplica las sugerencias aceptadas. Devuelve los id aplicados."""
    aplicadas = []
    parrafos = _parrafos_fuera_de_tablas(cuerpo)
    tablas = _xp(cuerpo, ".//w:tbl[not(ancestor::mc:Fallback)]")
    enlaces = _enlaces(cuerpo)

    for sid, a in sorted(aceptadas.items()):
        tipo, _, numero = sid.rpartition("-")
        if not numero.isdigit():
            continue
        n = int(numero)
        if tipo == "titulo" and n < len(parrafos):
            parrafo = parrafos[n]
            texto = _texto(parrafo).strip()
            if not texto or not _coincide(a.fragmento, texto):
                continue
            nivel = max(1, min(6, a.nivel or 2))
            num_pr = _xp(parrafo, "w:pPr/w:numPr")
            for el in num_pr:
                el.getparent().remove(el)
            poner_estilo(parrafo, estilo_titulo(documento, nivel))
            registro("Estructura", "1.3.1", f"Aceptado: «Título {nivel}».", f"«{_recortar(texto)}»", revisar=False)
            aplicadas.append(sid)
        elif tipo == "tabla" and 1 <= n <= len(tablas) and (a.valor or "").strip():
            insertar_caption(tablas[n - 1], a.valor.strip()[:200])
            registro("Tablas", "1.3.1", f"Aceptado: título de la tabla {n}.", f"«{_recortar(a.valor.strip())}»")
            aplicadas.append(sid)
        elif tipo == "enlace" and n < len(enlaces) and (a.valor or "").strip():
            enlace = enlaces[n]
            antes = _texto(enlace).strip()
            if antes.lower().strip(" .:»«\"'") not in _ENLACES_GENERICOS:
                continue
            ts = _xp(enlace, ".//w:t")
            ts[0].text = a.valor.strip()[:120]
            ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            for t in ts[1:]:
                t.text = ""
            registro("Enlaces", "2.4.4", "Aceptado: texto del enlace más descriptivo.", f"«{antes}» → «{a.valor.strip()}»")
            aplicadas.append(sid)

    if "parrafos-vacios" in aceptadas:
        quitados = 0
        for racha in _rachas_vacias(cuerpo):
            for p in racha[1:]:
                p.getparent().remove(p)
                quitados += 1
        if quitados:
            registro("Estructura", "1.3.1", f"Aceptado: se quitaron {quitados} párrafo(s) vacío(s) usados como espacio.")
            aplicadas.append("parrafos-vacios")
    return aplicadas


def insertar_caption_factory(insertar_antes, despues_de_caption):
    def insertar_caption(tabla, texto: str) -> None:
        tbl_pr = tabla.find(W + "tblPr")
        if tbl_pr is None:
            tbl_pr = OxmlElement("w:tblPr")
            tabla.insert(0, tbl_pr)
        for el in tbl_pr.findall(W + "tblCaption"):
            tbl_pr.remove(el)
        cap = OxmlElement("w:tblCaption")
        cap.set(qn("w:val"), texto)
        insertar_antes(tbl_pr, cap, despues_de_caption)

    return insertar_caption
