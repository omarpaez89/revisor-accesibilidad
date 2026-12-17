"""Modelos de datos del resultado de la revisión."""

from __future__ import annotations

from enum import Enum

from pydantic import BaseModel, Field


class Severidad(str, Enum):
    ERROR = "error"            # Incumple un criterio WCAG 2.1 AA
    ADVERTENCIA = "advertencia"  # Probable incumplimiento, requiere revisión humana
    SUGERENCIA = "sugerencia"    # Buena práctica, no bloquea el cumplimiento


class Hallazgo(BaseModel):
    regla: str = Field(description="Identificador estable de la regla, p. ej. 'imagen-sin-alt'")
    categoria: str = Field(description="Estructura, Imágenes, Tablas, Contraste, Idioma, Metadatos, Enlaces")
    severidad: Severidad
    criterio: str = Field(description="Numeral WCAG 2.1, p. ej. '1.1.1'")
    mensaje: str
    recomendacion: str
    ubicacion: str | None = Field(default=None, description="Dónde está el problema en el documento")
    fragmento: str | None = Field(default=None, description="Texto de ejemplo del lugar afectado")


class ResumenCategoria(BaseModel):
    categoria: str
    errores: int = 0
    advertencias: int = 0
    sugerencias: int = 0


class EstadisticasDocumento(BaseModel):
    parrafos: int
    encabezados: int
    imagenes: int
    tablas: int
    enlaces: int
    palabras: int


class Informe(BaseModel):
    archivo: str
    puntaje: int = Field(ge=0, le=100)
    nivel: str = Field(description="Texto corto que interpreta el puntaje")
    cumple_aa: bool = Field(description="True si no hay errores (las advertencias requieren revisión humana)")
    titulo: str | None
    idioma: str | None
    estadisticas: EstadisticasDocumento
    resumen: list[ResumenCategoria]
    hallazgos: list[Hallazgo]
    version_motor: str
