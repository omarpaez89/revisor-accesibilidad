"""Cálculo de contraste según la fórmula de WCAG 2.x (criterio 1.4.3)."""

from __future__ import annotations

# Colores de resaltado de Word (w:highlight) a hexadecimal.
RESALTADOS = {
    "yellow": "FFFF00", "green": "00FF00", "cyan": "00FFFF", "magenta": "FF00FF",
    "blue": "0000FF", "red": "FF0000", "darkBlue": "000080", "darkCyan": "008080",
    "darkGreen": "008000", "darkMagenta": "800080", "darkRed": "800000",
    "darkYellow": "808000", "darkGray": "808080", "lightGray": "C0C0C0",
    "black": "000000", "white": "FFFFFF",
}


def normalizar_hex(valor: str | None) -> str | None:
    """Devuelve RRGGBB en mayúsculas, o None si el valor no es un color explícito."""
    if not valor:
        return None
    valor = valor.strip().lstrip("#").upper()
    if valor == "AUTO" or len(valor) != 6:
        return None
    try:
        int(valor, 16)
    except ValueError:
        return None
    return valor


def _canal(c: int) -> float:
    s = c / 255
    return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4


def luminancia(hex_color: str) -> float:
    r, g, b = (int(hex_color[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * _canal(r) + 0.7152 * _canal(g) + 0.0722 * _canal(b)


def razon_contraste(color_a: str, color_b: str) -> float:
    la, lb = luminancia(color_a), luminancia(color_b)
    claro, oscuro = max(la, lb), min(la, lb)
    return (claro + 0.05) / (oscuro + 0.05)


def color_automatico(fondo: str) -> str:
    """Word pinta el texto 'automático' en negro, o en blanco sobre fondos oscuros."""
    return "FFFFFF" if luminancia(fondo) < 0.18 else "000000"


def es_texto_grande(tamano_pt: float, negrita: bool) -> bool:
    """WCAG: texto grande es 18 pt o más, o 14 pt o más en negrita."""
    return tamano_pt >= 18 or (negrita and tamano_pt >= 14)


def minimo_requerido(tamano_pt: float, negrita: bool) -> float:
    return 3.0 if es_texto_grande(tamano_pt, negrita) else 4.5
