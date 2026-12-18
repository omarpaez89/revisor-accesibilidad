"""Genera el informe HTML accesible a partir del resultado de la revisión."""

from __future__ import annotations

import io
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from jinja2 import Environment, FileSystemLoader, select_autoescape

from .criterios import CRITERIOS
from .modelos import Informe, ResultadoCorreccion

_entorno = Environment(
    loader=FileSystemLoader(Path(__file__).parent / "plantillas"),
    autoescape=select_autoescape(["html"]),
)

ETIQUETAS = {"error": "Error", "advertencia": "Advertencia", "sugerencia": "Sugerencia"}


def informe_html(informe: Informe, original: bytes | None = None) -> str:
    """Informe de la revisión. Con el documento original, incluye los botones para corregirlo."""
    import base64

    fecha = datetime.now(ZoneInfo("America/Bogota")).strftime("%d/%m/%Y %H:%M")
    return _entorno.get_template("informe.html").render(
        informe=informe, criterios=CRITERIOS, etiquetas=ETIQUETAS, fecha=fecha, tipo=_tipo(informe.formato),
        original_b64=base64.b64encode(original).decode("ascii") if original else None,
    )


def _tipo(formato: str) -> str:
    return "PDF" if formato == "pdf" else "Word"


def _fecha() -> str:
    return datetime.now(ZoneInfo("America/Bogota")).strftime("%d/%m/%Y %H:%M")


def correccion_html(resultado: ResultadoCorreccion, original: bytes) -> str:
    """Pantalla de revisión: antes y después, cambios aplicados y textos alternativos editables."""
    import base64

    numeros = {p.numero for p in resultado.imagenes}
    if resultado.antes.formato == "pdf":
        from .corrector_pdf import miniaturas_pdf

        vistas = miniaturas_pdf(original, numeros) if numeros else {}
    else:
        from .corrector import miniaturas

        vistas = miniaturas(original, numeros)
    errores_antes = sum(r.errores for r in resultado.antes.resumen)
    errores_despues = sum(r.errores for r in resultado.despues.resumen)
    return _entorno.get_template("correccion.html").render(
        r=resultado,
        tipo=_tipo(resultado.antes.formato),
        criterios=CRITERIOS,
        etiquetas=ETIQUETAS,
        fecha=_fecha(),
        vistas=vistas,
        original_b64=base64.b64encode(original).decode("ascii"),
        errores_antes=errores_antes,
        errores_despues=errores_despues,
        por_revisar=sum(c.revisar for c in resultado.cambios),
        resumen=list(zip(resultado.antes.resumen, resultado.despues.resumen)),
        sugerencias_por_regla={s.regla: s for s in reversed(resultado.sugerencias)},
        grupos=_agrupar(resultado),
        automaticas=[c for c in resultado.cambios if not c.descripcion.startswith("Aceptado") and c.categoria != "Imágenes"],
    )


# Cómo se le explica a la persona cada problema que tiene sugerencia.
PROBLEMAS = {
    "sin-encabezados": "El documento no tiene títulos que el lector de pantalla pueda usar para navegar. Estos parecen ser los títulos:",
    "lista-manual": "Estos títulos están numerados a mano:",
    "encabezado-muy-largo": "Este título es tan largo que parece un párrafo:",
    "cuadros-de-texto": "El texto dentro de cuadros de texto puede leerse fuera de orden:",
    "tabla-de-diseno": "Esta tabla parece usarse solo para acomodar contenido:",
    "tabla-encabezado-vacio": "Hay columnas sin nombre en el encabezado:",
    "tabla-sin-descripcion": "Estas tablas no tienen título:",
    "tabla-celdas-combinadas": "Las celdas combinadas confunden a los lectores de pantalla:",
    "tabla-anidada": "Hay tablas dentro de otras tablas:",
    "imagen-flotante": "Estas imágenes flotan sobre el texto y alteran el orden de lectura:",
    "imagen-alt-largo": "Este texto alternativo es demasiado largo:",
    "enlace-generico": "Estos enlaces no dicen a dónde llevan:",
    "enlace-url-larga": "Estos enlaces muestran una dirección web larga, que se lee letra por letra:",
    "parrafos-vacios-repetidos": "Hay líneas vacías usadas para dar espacio, que el lector de pantalla anuncia una por una:",
    "titulo-falso": "Estos textos parecen títulos pero están etiquetados como párrafos:",
    "formulario-sin-descripcion": "Estos campos del formulario no dicen qué piden al lector de pantalla:",
    "pdf-contenido-sin-etiquetar": "Las etiquetas del PDF están incompletas:",
    "pdf-orden-lectura": "El orden de lectura de las etiquetas no coincide con el de la página:",
}


def _agrupar(resultado: ResultadoCorreccion) -> list[tuple[str, str, list]]:
    """Sugerencias agrupadas por problema, en el orden en que aparecen: (regla, explicación, sugerencias)."""
    grupos: dict[str, list] = {}
    for s in resultado.sugerencias:
        grupos.setdefault(s.regla, []).append(s)
    return [(regla, PROBLEMAS.get(regla, lista[0].descripcion), lista) for regla, lista in grupos.items()]


def pagina_inicio() -> str:
    return _entorno.get_template("inicio.html").render()


# ---------------------------------------------------------------------------
# Vista previa del documento corregido
# ---------------------------------------------------------------------------

_HREF_SEGURO = ("http://", "https://", "mailto:", "#")


def _imagen_reducida(imagen) -> dict:
    """Imágenes de la vista previa como data URL, reducidas para que la página no pese demasiado."""
    import base64

    with imagen.open() as f:
        datos = f.read()
    tipo = imagen.content_type or "image/png"
    try:
        from PIL import Image

        with Image.open(io.BytesIO(datos)) as img:
            if max(img.size) > 900 or len(datos) > 400_000:
                img.thumbnail((900, 900))
                salida = io.BytesIO()
                img.convert("RGB").save(salida, format="JPEG", quality=80)
                datos, tipo = salida.getvalue(), "image/jpeg"
    except Exception:
        pass
    return {"src": f"data:{tipo};base64,{base64.b64encode(datos).decode('ascii')}"}


def vista_previa_documento(datos: bytes) -> tuple[str, list[tuple[int, str]]]:
    """HTML del documento corregido, marcado para revisar su accesibilidad, y su esquema de títulos.

    Los títulos del documento bajan dos niveles (h1 -> h3) para no romper la estructura de la página,
    y cada uno lleva una etiqueta visible con su nivel en Word. Cada imagen muestra su texto alternativo.
    """
    import mammoth
    from lxml import html as lhtml

    resultado = mammoth.convert_to_html(io.BytesIO(datos), convert_image=mammoth.images.img_element(_imagen_reducida))
    raiz = lhtml.fragment_fromstring(resultado.value or "<p></p>", create_parent="div")
    esquema = []
    for el in raiz.iter():
        if not isinstance(el.tag, str):
            continue
        if el.tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
            nivel = int(el.tag[1])
            texto = el.text_content().strip()
            esquema.append((nivel, texto))
            el.tag = f"h{min(6, nivel + 2)}"
            marca = lhtml.Element("span")
            marca.set("class", "marca")
            marca.text = f"Título {nivel}"
            marca.tail = " " + (el.text or "")
            el.text = None
            el.insert(0, marca)
        elif el.tag == "img":
            alt = (el.get("alt") or "").strip()
            nota = lhtml.Element("span")
            nota.set("class", "alt")
            nota.text = f"Texto alternativo: «{alt}»" if alt else "Imagen decorativa (el lector de pantalla la omite)"
            el.addnext(nota)
        elif el.tag == "a":
            href = el.get("href", "")
            if not href.lower().startswith(_HREF_SEGURO):
                el.attrib.pop("href", None)
        for atributo in list(el.attrib):
            if atributo.lower().startswith("on"):
                del el.attrib[atributo]
    for script in raiz.xpath(".//script | .//style | .//iframe | .//object"):
        script.getparent().remove(script)
    return lhtml.tostring(raiz, encoding="unicode"), esquema


def vista_previa_html(resultado: ResultadoCorreccion, datos: bytes, campos: list[tuple[str, str]]) -> str:
    paginas: list[str] = []
    if resultado.antes.formato == "pdf":
        from .corrector_pdf import paginas_png, vista_estructura

        documento, esquema = vista_estructura(datos)
        paginas = paginas_png(datos)
    else:
        documento, esquema = vista_previa_documento(datos)
    return _entorno.get_template("vista_previa.html").render(
        r=resultado,
        tipo=_tipo(resultado.antes.formato),
        paginas=paginas,
        documento=documento,
        esquema=esquema,
        campos=campos,
        fecha=_fecha(),
        errores_despues=sum(x.errores for x in resultado.despues.resumen),
    )