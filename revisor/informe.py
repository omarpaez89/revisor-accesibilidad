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


def informe_html(informe: Informe) -> str:
    fecha = datetime.now(ZoneInfo("America/Bogota")).strftime("%d/%m/%Y %H:%M")
    return _entorno.get_template("informe.html").render(
        informe=informe, criterios=CRITERIOS, etiquetas=ETIQUETAS, fecha=fecha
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
    )


def pagina_inicio() -> str:
    return _entorno.get_template("inicio.html").render()
