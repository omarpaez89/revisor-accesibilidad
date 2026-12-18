"""Revisor de accesibilidad para documentos Word (.docx) y PDF según WCAG 2.1 AA / NTC 5854."""

__version__ = "0.5.0"

from .comun import DocumentoInvalido  # noqa: E402
from .motor import revisar_docx  # noqa: E402
from .pdf import revisar_pdf  # noqa: E402

FORMATOS = (".docx", ".pdf")


def es_pdf(datos: bytes, nombre: str | None = None) -> bool:
    """Por el contenido (y, si no se reconoce, por la extensión)."""
    if b"%PDF-" in datos[:1024]:
        return True
    if datos[:2] == b"PK":
        return False
    return (nombre or "").lower().endswith(".pdf")


def revisar(datos: bytes, nombre: str | None = None):
    """Revisa un .docx o un .pdf."""
    return revisar_pdf(datos, nombre=nombre) if es_pdf(datos, nombre) else revisar_docx(datos, nombre=nombre)


def corregir(datos: bytes, nombre: str | None = None, **opciones):
    """Corrige un .docx o un .pdf; devuelve (documento corregido, ResultadoCorreccion)."""
    if es_pdf(datos, nombre):
        from .corrector_pdf import corregir_pdf

        return corregir_pdf(datos, nombre, **opciones)
    from .corrector import corregir_docx

    return corregir_docx(datos, nombre, **opciones)


__all__ = ["revisar", "corregir", "es_pdf", "revisar_docx", "revisar_pdf", "DocumentoInvalido", "FORMATOS", "__version__"]
