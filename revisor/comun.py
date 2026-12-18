"""Piezas compartidas por los revisores de Word y PDF: recolección de hallazgos, puntaje e informe."""

from __future__ import annotations

from collections import Counter, defaultdict

from . import __version__ as VERSION_MOTOR
from .modelos import EstadisticasDocumento, Hallazgo, Informe, ResumenCategoria, Severidad

# Máximo de hallazgos individuales por regla, para que el informe sea legible.
MAX_POR_REGLA = 15


class DocumentoInvalido(ValueError):
    """El archivo no es un documento que se pueda abrir."""


class Recolector:
    """Acumula hallazgos y limita cuántos casos de una misma regla se listan."""

    def __init__(self) -> None:
        self.hallazgos: list[Hallazgo] = []
        self._conteo: Counter = Counter()
        self._omitidos: Counter = Counter()

    def agregar(self, **datos) -> None:
        regla = datos["regla"]
        self._conteo[regla] += 1
        if self._conteo[regla] > MAX_POR_REGLA:
            self._omitidos[regla] += 1
            return
        self.hallazgos.append(Hallazgo(**datos))

    def cerrar(self) -> None:
        """Agrega una nota por cada regla que tuvo más casos de los que se listan."""
        for regla, n in self._omitidos.items():
            base = next(h for h in self.hallazgos if h.regla == regla)
            self.hallazgos.append(
                base.model_copy(
                    update={
                        "mensaje": f"Hay {n} casos más de este mismo problema que no se listan uno a uno.",
                        "ubicacion": None,
                        "fragmento": None,
                    }
                )
            )


_PENALIZACION = {
    # (primer caso, cada caso adicional, tope por regla)
    Severidad.ERROR: (12, 2, 25),
    Severidad.ADVERTENCIA: (5, 1, 10),
    Severidad.SUGERENCIA: (1, 0, 2),
}


def calcular_puntaje(hallazgos: list[Hallazgo]) -> int:
    por_regla: dict[str, list[Hallazgo]] = defaultdict(list)
    for h in hallazgos:
        por_regla[h.regla].append(h)
    descuento = 0
    for lista in por_regla.values():
        primero, adicional, tope = _PENALIZACION[lista[0].severidad]
        descuento += min(tope, primero + adicional * (len(lista) - 1))
    return max(0, 100 - descuento)


def interpretar_puntaje(puntaje: int, errores: int) -> str:
    if errores == 0 and puntaje >= 90:
        return "Accesible: revisa las advertencias con criterio humano"
    if puntaje >= 75:
        return "Casi accesible: faltan correcciones puntuales"
    if puntaje >= 50:
        return "Con barreras importantes"
    return "No accesible: requiere corrección completa"


def construir_informe(
    *,
    recolector: Recolector,
    categorias: list[str],
    archivo: str,
    formato: str,
    titulo: str | None,
    idioma: str | None,
    estadisticas: EstadisticasDocumento,
) -> Informe:
    recolector.cerrar()
    orden = {Severidad.ERROR: 0, Severidad.ADVERTENCIA: 1, Severidad.SUGERENCIA: 2}
    hallazgos = sorted(recolector.hallazgos, key=lambda h: (orden[h.severidad], categorias.index(h.categoria)))

    resumen = []
    for categoria in categorias:
        de_cat = [h for h in hallazgos if h.categoria == categoria]
        resumen.append(
            ResumenCategoria(
                categoria=categoria,
                errores=sum(h.severidad == Severidad.ERROR for h in de_cat),
                advertencias=sum(h.severidad == Severidad.ADVERTENCIA for h in de_cat),
                sugerencias=sum(h.severidad == Severidad.SUGERENCIA for h in de_cat),
            )
        )

    errores = sum(r.errores for r in resumen)
    puntaje = calcular_puntaje(hallazgos)
    return Informe(
        archivo=archivo,
        formato=formato,
        puntaje=puntaje,
        nivel=interpretar_puntaje(puntaje, errores),
        cumple_aa=errores == 0,
        titulo=titulo,
        idioma=idioma,
        estadisticas=estadisticas,
        resumen=resumen,
        hallazgos=hallazgos,
        version_motor=VERSION_MOTOR,
    )
