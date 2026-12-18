"""Uso por línea de comandos:

  python -m revisor documento.docx|documento.pdf [--html informe.html] [--json]
  python -m revisor documento.docx --corregir documento-accesible.docx [--html antes-despues.html] [--sin-ia]
  python -m revisor documento.pdf --corregir documento-accesible.pdf
"""

import argparse
import sys
from pathlib import Path

from . import DocumentoInvalido, corregir, revisar
from .informe import correccion_html, informe_html


def main() -> int:
    p = argparse.ArgumentParser(description="Revisa y corrige la accesibilidad de un documento Word (.docx) o PDF.")
    p.add_argument("documento", type=Path)
    p.add_argument("--html", type=Path, help="Guarda el informe en HTML en esta ruta")
    p.add_argument("--json", action="store_true", help="Imprime el resultado completo en JSON")
    p.add_argument("--corregir", type=Path, metavar="SALIDA", help="Guarda aquí el documento corregido")
    p.add_argument("--titulo", help="Título del documento corregido (por defecto, el primer título)")
    p.add_argument("--sin-ia", action="store_true", help="No usar IA (texto alternativo, títulos, enlaces)")
    p.add_argument("--sin-sugerencias", action="store_true", help="No aplicar las sugerencias recomendadas (títulos, títulos de tabla, enlaces)")
    args = p.parse_args()
    datos = args.documento.read_bytes()

    if args.corregir:
        opciones = {"generador": None} if args.sin_ia else {}
        opciones["sugerencias"] = "ninguna" if args.sin_sugerencias else "recomendadas"
        try:
            corregido, resultado = corregir(datos, args.documento.name, titulo=args.titulo, **opciones)
        except DocumentoInvalido as exc:
            print(exc, file=sys.stderr)
            return 2
        args.corregir.write_bytes(corregido)
        if args.html:
            args.html.write_text(correccion_html(resultado, datos), encoding="utf-8")
        if args.json:
            print(resultado.model_dump_json(indent=2))
            return 0 if resultado.despues.cumple_aa else 1
        print(f"{resultado.archivo}: {resultado.antes.puntaje}/100 -> {resultado.despues.puntaje}/100 · {resultado.despues.nivel}")
        print(f"Guardado en {args.corregir}")
        for c in resultado.cambios:
            print(f"  [{'revisar' if c.revisar else 'hecho'}] {c.descripcion}" + (f" {c.detalle}" if c.detalle else ""))
        pendientes = resultado.despues.hallazgos
        if pendientes:
            print("Queda por corregir a mano:")
            for h in pendientes:
                print(f"  [{h.severidad.value}] {h.criterio} {h.mensaje}")
        if not resultado.ia_disponible and resultado.imagenes:
            print("Nota: sin ANTHROPIC_API_KEY no se propuso texto alternativo con IA.")
        return 0 if resultado.despues.cumple_aa else 1

    try:
        informe = revisar(datos, nombre=args.documento.name)
    except DocumentoInvalido as exc:
        print(exc, file=sys.stderr)
        return 2
    if args.html:
        args.html.write_text(informe_html(informe), encoding="utf-8")
    if args.json:
        print(informe.model_dump_json(indent=2))
    else:
        print(f"{informe.archivo}: {informe.puntaje}/100 · {informe.nivel}")
        for h in informe.hallazgos:
            print(f"  [{h.severidad.value}] {h.criterio} {h.mensaje}" + (f" ({h.ubicacion})" if h.ubicacion else ""))
    return 0 if informe.cumple_aa else 1


if __name__ == "__main__":
    sys.exit(main())
