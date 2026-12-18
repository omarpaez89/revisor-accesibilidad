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
    categoria: str = Field(description="Metadatos, Idioma, Etiquetado, Estructura, Imágenes, Tablas, Contraste, Enlaces, Formularios")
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
    paginas: int | None = Field(default=None, description="Solo PDF")
    etiquetado: bool | None = Field(default=None, description="Solo PDF: si tiene árbol de estructura (etiquetas)")


class Informe(BaseModel):
    archivo: str
    formato: str = Field(default="docx", description="'docx' o 'pdf'")
    puntaje: int = Field(ge=0, le=100)
    nivel: str = Field(description="Texto corto que interpreta el puntaje")
    cumple_aa: bool = Field(description="True si no hay errores (las advertencias requieren revisión humana)")
    titulo: str | None
    idioma: str | None
    estadisticas: EstadisticasDocumento
    resumen: list[ResumenCategoria]
    hallazgos: list[Hallazgo]
    version_motor: str


# ---------------------------------------------------------------------------
# Corrección automática
# ---------------------------------------------------------------------------


class Cambio(BaseModel):
    """Una corrección aplicada al documento."""

    categoria: str
    criterio: str = Field(description="Numeral WCAG 2.1 que mejora")
    descripcion: str
    detalle: str | None = Field(default=None, description="Antes y después, o el texto afectado")
    revisar: bool = Field(default=False, description="True si conviene que una persona confirme el cambio")


class PropuestaAlt(BaseModel):
    """Texto alternativo propuesto para una imagen; requiere revisión humana."""

    numero: int
    ubicacion: str
    motivo: str = Field(description="Por qué se propone: sin texto, genérico o automático de Word")
    alt_original: str = ""
    alt_propuesto: str = ""
    decorativa: bool = False
    origen: str = Field(description="'ia', 'leyenda' (tomado de la leyenda de la figura), 'persona' o 'pendiente'")
    contexto: str | None = None


class Sugerencia(BaseModel):
    """Corrección que conviene que una persona acepte con un clic (puede editar el valor antes)."""

    id: str = Field(description="Identificador estable dentro del documento, p. ej. 'titulo-12'")
    tipo: str = Field(description="titulo | insertar-titulo | tabla-titulo | enlace | cuadro | ...")
    regla: str = Field(description="Regla del revisor que resuelve, p. ej. 'sin-encabezados'")
    categoria: str
    criterio: str
    descripcion: str
    fragmento: str | None = Field(default=None, description="Texto del documento al que se refiere")
    valor: str | None = Field(default=None, description="Texto propuesto (editable)")
    nivel: int | None = Field(default=None, description="Nivel de título propuesto (editable)")
    origen: str = Field(description="'ia' o 'heuristica'")
    recomendada: bool = Field(description="Si aparece marcada por defecto")
    aplicada: bool = False
    nota: str | None = None


class ResultadoCorreccion(BaseModel):
    archivo: str
    archivo_corregido: str
    antes: Informe
    despues: Informe
    cambios: list[Cambio]
    imagenes: list[PropuestaAlt]
    sugerencias: list[Sugerencia] = []
    ia_disponible: bool
    modelo_ia: str | None = None
