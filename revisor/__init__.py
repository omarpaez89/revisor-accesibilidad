"""Revisor de accesibilidad para documentos Word (.docx) y PDF según WCAG 2.1 AA / NTC 5854."""

__version__ = "0.2.0"

from .comun import DocumentoInvalido  # noqa: E402
from .motor import revisar_docx  # noqa: E402
from .pdf import revisar_pdf  # noqa: E402

FORMATOS = (".docx", ".pdf")


def revisar(datos: bytes, nombre: str | None = None):
    """Revisa un .docx o un .pdf según su contenido (y, si no se reconoce, según la extensión)."""
    if datos[:1024].lstrip().startswith(b"%PDF") or b"%PDF-" in datos[:1024]:
        return revisar_pdf(datos, nombre=nombre)
    if datos[:2] == b"PK":
        return revisar_docx(datos, nombre=nombre)
    if (nombre or "").lower().endswith(".pdf"):
        return revisar_pdf(datos, nombre=nombre)
    return revisar_docx(datos, nombre=nombre)


__all__ = ["revisar", "revisar_docx", "revisar_pdf", "DocumentoInvalido", "FORMATOS", "__version__"]
