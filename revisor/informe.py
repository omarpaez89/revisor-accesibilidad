"""Genera el informe HTML accesible a partir del resultado de la revisión."""

from __future__ import annotations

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
        informe=informe, criterios=CRITERIOS, etiquetas=ETIQUETAS, fecha=fecha,
        original_b64=base64.b64encode(original).decode("ascii") if original else None,
    )


def _fecha() -> str:
    return datetime.now(ZoneInfo("America/Bogota")).strftime("%d/%m/%Y %H:%M")


def correccion_html(resultado: ResultadoCorreccion, original: bytes) -> str:
    """Pantalla de revisión: antes y después, cambios aplicados y textos alternativos editables."""
    import base64

    from .corrector import miniaturas

    vistas = miniaturas(original, {p.numero for p in resultado.imagenes})
    errores_antes = sum(r.errores for r in resultado.antes.resumen)
    errores_despues = sum(r.errores for r in resultado.despues.resumen)
    return _entorno.get_template("correccion.html").render(
        r=resultado,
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
}


def _agrupar(resultado: ResultadoCorreccion) -> list[tuple[str, str, list]]:
    """Sugerencias agrupadas por problema, en el orden en que aparecen: (regla, explicación, sugerencias)."""
    grupos: dict[str, list] = {}
    for s in resultado.sugerencias:
        grupos.setdefault(s.regla, []).append(s)
    return [(regla, PROBLEMAS.get(regla, lista[0].descripcion), lista) for regla, lista in grupos.items()]


def pagina_inicio() -> str:
    return _entorno.get_template("inicio.html").render()
