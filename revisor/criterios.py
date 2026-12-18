"""Catálogo de criterios WCAG 2.1 que revisa el motor.

Todos los criterios usados aquí existen desde WCAG 2.0, por lo que la NTC 5854
(basada en WCAG 2.0) los recoge con el mismo numeral. La correspondencia exacta
con el Anexo 1 de la Resolución MinTIC 1519 de 2020 está pendiente de verificar.
"""

from dataclasses import dataclass


@dataclass(frozen=True)
class Criterio:
    numeral: str
    nombre: str
    nivel: str
    url: str

    @property
    def ntc5854(self) -> str:
        return f"NTC 5854 {self.numeral}"


_BASE = "https://www.w3.org/WAI/WCAG21/Understanding/"

CRITERIOS: dict[str, Criterio] = {
    c.numeral: c
    for c in [
        Criterio("1.1.1", "Contenido no textual", "A", _BASE + "non-text-content"),
        Criterio("1.3.1", "Información y relaciones", "A", _BASE + "info-and-relationships"),
        Criterio("1.3.2", "Secuencia significativa", "A", _BASE + "meaningful-sequence"),
        Criterio("1.4.3", "Contraste (mínimo)", "AA", _BASE + "contrast-minimum"),
        Criterio("1.4.5", "Imágenes de texto", "AA", _BASE + "images-of-text"),
        Criterio("2.4.2", "Titulado de páginas", "A", _BASE + "page-titled"),
        Criterio("2.4.3", "Orden del foco", "A", _BASE + "focus-order"),
        Criterio("2.4.4", "Propósito de los enlaces (en contexto)", "A", _BASE + "link-purpose-in-context"),
        Criterio("2.4.5", "Múltiples vías", "AA", _BASE + "multiple-ways"),
        Criterio("2.4.6", "Encabezados y etiquetas", "AA", _BASE + "headings-and-labels"),
        Criterio("3.1.1", "Idioma de la página", "A", _BASE + "language-of-page"),
        Criterio("4.1.2", "Nombre, función, valor", "A", _BASE + "name-role-value"),
    ]
}
