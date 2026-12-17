"""Revisor de accesibilidad para documentos Word (.docx) según WCAG 2.1 AA / NTC 5854."""

__version__ = "0.3.0"

from .motor import revisar_docx  # noqa: E402

__all__ = ["revisar_docx", "__version__"]
