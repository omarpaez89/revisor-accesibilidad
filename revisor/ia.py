"""Texto alternativo de imágenes propuesto con IA (Claude con visión).

La IA solo propone: el texto queda marcado como «pendiente de revisión humana»
en el informe y en la pantalla de revisión, porque solo quien conoce el
documento sabe qué información debe transmitir cada imagen.

Configuración por variables de entorno:
  ANTHROPIC_API_KEY   clave de la API de Claude (sin ella, no se usa IA)
  REVISOR_MODELO_IA   modelo a usar (por defecto claude-opus-5-5)
  REVISOR_IA=0        desactiva la IA aunque haya clave
"""

from __future__ import annotations

import base64
import io
import json
import logging
import os
from dataclasses import dataclass
from typing import Protocol

log = logging.getLogger(__name__)

MODELO_POR_DEFECTO = "claude-opus-5-5"
MAX_ALT = 250

# Formatos de imagen que acepta la API de Claude directamente.
_TIPOS_ACEPTADOS = {"image/png", "image/jpeg", "image/gif", "image/webp"}
_MAX_BYTES = 3_500_000
_MAX_LADO = 1568

_SISTEMA = (
    "Eres especialista en accesibilidad digital y escribes el texto alternativo de imágenes de documentos "
    "Word que publican entidades públicas, según WCAG 2.1 (criterio 1.1.1) y la NTC 5854. "
    "Reglas: escribe en {idioma}; describe la información o función que la imagen aporta al documento, "
    "no su apariencia, usando el texto cercano para entender el propósito; una o dos frases, máximo 200 "
    "caracteres; no empieces con «Imagen de», «Foto de» ni «Gráfico de» salvo que el tipo importe; si la "
    "imagen contiene texto relevante (un aviso, un logo con nombre, un título), inclúyelo; si es una gráfica, "
    "resume la tendencia o el dato principal; si es un logo, di de qué entidad es. "
    "Marca decorativa=true solo si la imagen no aporta información (adornos, líneas, fondos, separadores); "
    "en ese caso deja texto_alternativo vacío. Nunca inventes datos que no se vean en la imagen."
)

_ESQUEMA = {
    "type": "object",
    "properties": {
        "decorativa": {"type": "boolean"},
        "texto_alternativo": {"type": "string"},
    },
    "required": ["decorativa", "texto_alternativo"],
    "additionalProperties": False,
}

_SISTEMA_ESTRUCTURA = (
    "Eres especialista en accesibilidad de documentos (WCAG 2.1, criterio 1.3.1). Recibes los párrafos de un "
    "documento Word que no usa estilos de título, numerados entre corchetes, con marcas de formato como "
    "[negrita] o [16 pt]. Indica cuáles son títulos o subtítulos de sección y su nivel (1 para el título "
    "principal o las secciones mayores, 2 para subsecciones, 3 para el siguiente nivel). No marques como "
    "título frases del cuerpo, elementos de listas, firmas, fechas, saludos, destinatarios ni leyendas de "
    "tablas o figuras. Si el documento no tiene títulos, devuelve una lista vacía. El documento está en {idioma}."
)

_ESQUEMA_ESTRUCTURA = {
    "type": "object",
    "properties": {
        "titulos": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {"indice": {"type": "integer"}, "nivel": {"type": "integer"}},
                "required": ["indice", "nivel"],
                "additionalProperties": False,
            },
        }
    },
    "required": ["titulos"],
    "additionalProperties": False,
}

_SISTEMA_ENLACES = (
    "Eres especialista en accesibilidad (WCAG 2.1, criterio 2.4.4). Recibes enlaces de un documento cuyo texto "
    "no dice a dónde llevan («clic aquí», «ver más»...), con su dirección y el párrafo donde están. Para cada "
    "uno propone un texto de enlace corto (2 a 8 palabras, en {idioma}) que describa el destino, para "
    "reemplazar solo las palabras del enlace dentro de la frase. Usa la información del párrafo y de la "
    "dirección; no inventes nombres de documentos que no aparezcan."
)

_ESQUEMA_ENLACES = {
    "type": "object",
    "properties": {
        "enlaces": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {"indice": {"type": "integer"}, "texto": {"type": "string"}},
                "required": ["indice", "texto"],
                "additionalProperties": False,
            },
        }
    },
    "required": ["enlaces"],
    "additionalProperties": False,
}

_NOMBRES_IDIOMA = {"es": "español", "en": "inglés"}


@dataclass
class DescripcionIA:
    texto: str
    decorativa: bool
    modelo: str


class GeneradorAlt(Protocol):
    """Cualquier objeto que proponga texto alternativo para una imagen."""

    modelo: str

    def describir(self, imagen: bytes, tipo_mime: str, contexto: str, idioma: str) -> DescripcionIA | None: ...


def preparar_imagen(datos: bytes, tipo_mime: str) -> tuple[bytes, str] | None:
    """Devuelve la imagen en un formato y tamaño que acepte la API, o None si no se puede convertir."""
    tipo_mime = (tipo_mime or "").lower()
    if tipo_mime == "image/jpg":
        tipo_mime = "image/jpeg"
    if tipo_mime in _TIPOS_ACEPTADOS and len(datos) <= _MAX_BYTES:
        return datos, tipo_mime
    # Cualquier otro caso (EMF, TIFF, BMP o imágenes muy pesadas) se convierte a PNG/JPEG con Pillow.
    try:
        from PIL import Image
    except ImportError:
        return None
    try:
        with Image.open(io.BytesIO(datos)) as img:
            img.load()
            img.thumbnail((_MAX_LADO, _MAX_LADO))
            if img.mode not in ("RGB", "RGBA", "L"):
                img = img.convert("RGBA")
            salida = io.BytesIO()
            img.save(salida, format="PNG", optimize=True)
            if salida.tell() > _MAX_BYTES:
                salida = io.BytesIO()
                img.convert("RGB").save(salida, format="JPEG", quality=85)
                return salida.getvalue(), "image/jpeg"
            return salida.getvalue(), "image/png"
    except Exception:  # EMF/WMF y otros formatos vectoriales que Pillow no abre en Linux
        return None


class GeneradorClaude:
    """Propone texto alternativo con Claude (visión + salida estructurada)."""

    def __init__(self, modelo: str | None = None, cliente=None):
        import anthropic

        self.modelo = modelo or os.environ.get("REVISOR_MODELO_IA") or MODELO_POR_DEFECTO
        self._anthropic = anthropic
        self._cliente = cliente or anthropic.Anthropic(timeout=60.0)

    def describir(self, imagen: bytes, tipo_mime: str, contexto: str, idioma: str) -> DescripcionIA | None:
        preparada = preparar_imagen(imagen, tipo_mime)
        if preparada is None:
            return None
        datos, tipo = preparada
        nombre_idioma = _NOMBRES_IDIOMA.get((idioma or "es")[:2].lower(), "español")
        pedido = (
            "Propón el texto alternativo de esta imagen del documento."
            + (f"\n\nTexto cercano a la imagen en el documento:\n«{contexto[:1500]}»" if contexto else "")
        )
        contenido = [
            {
                "type": "image",
                "source": {"type": "base64", "media_type": tipo, "data": base64.standard_b64encode(datos).decode("ascii")},
            },
            {"type": "text", "text": pedido},
        ]
        datos_json = self._json(_SISTEMA.format(idioma=nombre_idioma), contenido, _ESQUEMA)
        if datos_json is None:
            return None
        alt = " ".join(str(datos_json.get("texto_alternativo", "")).split())[:MAX_ALT]
        decorativa = bool(datos_json.get("decorativa"))
        if not alt and not decorativa:
            return None
        return DescripcionIA(texto=alt, decorativa=decorativa, modelo=self.modelo)

    def _json(self, sistema: str, contenido, esquema: dict, max_tokens: int = 4000) -> dict | None:
        """Una petición con salida estructurada; None si falla, se rechaza o no es JSON válido."""
        try:
            respuesta = self._cliente.beta.messages.create(
                model=self.modelo,
                max_tokens=max_tokens,
                betas=["server-side-fallback-2026-07-01"],
                fallbacks="default",
                system=sistema,
                output_config={"effort": "medium", "format": {"type": "json_schema", "schema": esquema}},
                messages=[{"role": "user", "content": contenido}],
            )
        except self._anthropic.APIError as exc:
            log.warning("Fallo la petición a la IA: %s", exc)
            return None
        if respuesta.stop_reason in ("refusal", "max_tokens"):
            return None
        texto = next((b.text for b in respuesta.content if b.type == "text"), "")
        try:
            datos = json.loads(texto)
        except json.JSONDecodeError:
            return None
        return datos if isinstance(datos, dict) else None

    def estructurar(self, parrafos: list[tuple[int, str]], idioma: str) -> list[tuple[int, int]] | None:
        """Propone qué párrafos son títulos y su nivel. parrafos: (índice, texto con marcas de formato)."""
        lista = "\n".join(f"[{i}] {t[:200]}" for i, t in parrafos[:400])
        datos = self._json(
            _SISTEMA_ESTRUCTURA.format(idioma=_NOMBRES_IDIOMA.get((idioma or "es")[:2].lower(), "español")),
            f"Párrafos del documento, en orden:\n{lista}",
            _ESQUEMA_ESTRUCTURA,
        )
        if datos is None:
            return None
        validos = {i for i, _ in parrafos}
        resultado = []
        for t in datos.get("titulos", []):
            try:
                i, n = int(t["indice"]), int(t["nivel"])
            except (KeyError, TypeError, ValueError):
                continue
            if i in validos and 1 <= n <= 6:
                resultado.append((i, n))
        return sorted(set(resultado))

    def textos_enlace(self, enlaces: list[tuple[int, str, str, str]], idioma: str) -> dict[int, str] | None:
        """Propone texto descriptivo para enlaces genéricos. enlaces: (índice, texto actual, url, párrafo)."""
        lista = "\n".join(f"[{i}] enlace «{t}» → {u}\n    párrafo: «{p[:300]}»" for i, t, u, p in enlaces[:50])
        datos = self._json(
            _SISTEMA_ENLACES.format(idioma=_NOMBRES_IDIOMA.get((idioma or "es")[:2].lower(), "español")),
            lista,
            _ESQUEMA_ENLACES,
        )
        if datos is None:
            return None
        validos = {i for i, *_ in enlaces}
        resultado = {}
        for e in datos.get("enlaces", []):
            try:
                i, texto = int(e["indice"]), " ".join(str(e["texto"]).split())
            except (KeyError, TypeError, ValueError):
                continue
            if i in validos and 2 <= len(texto) <= 120:
                resultado[i] = texto
        return resultado


def generador_por_defecto() -> GeneradorAlt | None:
    """GeneradorClaude si hay credenciales configuradas; None si la IA está desactivada o no hay clave."""
    if os.environ.get("REVISOR_IA", "1").strip() in ("0", "false", "no"):
        return None
    if not (os.environ.get("ANTHROPIC_API_KEY") or os.environ.get("ANTHROPIC_AUTH_TOKEN")):
        return None
    try:
        return GeneradorClaude()
    except Exception as exc:  # SDK no instalado o mal configurado
        log.warning("IA no disponible: %s", exc)
        return None
