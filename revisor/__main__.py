"""Uso por línea de comandos:  python -m revisor documento.docx|documento.pdf [--html informe.html]"""

import argparse
import sys
from pathlib import Path

from . import DocumentoInvalido, revisar
from .informe import informe_html


def main() -> int:
    p = argparse.ArgumentParser(description="Revisa la accesibilidad de un documento Word (.docx) o PDF.")
    p.add_argument("documento", type=Path)
    p.add_argument("--html", type=Path, help="Guarda el informe en HTML en esta ruta")
    p.add_argument("--json", action="store_true", help="Imprime el informe completo en JSON")
    args = p.parse_args()
    try:
        informe = revisar(args.documento.read_bytes(), nombre=args.documento.name)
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
