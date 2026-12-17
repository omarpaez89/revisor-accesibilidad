"""Genera el informe HTML accesible a partir del resultado de la revisión."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from jinja2 import Environment, FileSystemLoader, select_autoescape

from .criterios import CRITERIOS
from .modelos import Informe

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


def pagina_inicio() -> str:
    return _entorno.get_template("inicio.html").render()
