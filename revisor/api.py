"""API web del revisor (FastAPI).

Ejecutar:  uvicorn revisor.api:app --reload
"""

from __future__ import annotations

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import HTMLResponse

from . import __version__
from .informe import informe_html, pagina_inicio
from .modelos import Informe
from .motor import DocumentoInvalido, revisar_docx

TAMANO_MAXIMO = 20 * 1024 * 1024  # 20 MB

app = FastAPI(
    title="Revisor de accesibilidad para Word",
    description="Revisa documentos .docx frente a WCAG 2.1 AA (Resolución MinTIC 1519 de 2020) y NTC 5854.",
    version=__version__,
)


async def _leer(archivo: UploadFile) -> bytes:
    nombre = (archivo.filename or "").lower()
    if not nombre.endswith(".docx"):
        raise HTTPException(415, "Solo se aceptan documentos Word en formato .docx. Si es .doc, guárdalo como .docx desde Word.")
    datos = await archivo.read(TAMANO_MAXIMO + 1)
    if len(datos) > TAMANO_MAXIMO:
        raise HTTPException(413, "El archivo supera el máximo de 20 MB.")
    return datos


def _revisar(datos: bytes, nombre: str | None) -> Informe:
    try:
        return revisar_docx(datos, nombre=nombre)
    except DocumentoInvalido as exc:
        raise HTTPException(422, str(exc)) from exc


@app.get("/", response_class=HTMLResponse, include_in_schema=False)
def inicio() -> str:
    return pagina_inicio()


@app.get("/salud")
def salud() -> dict:
    return {"estado": "ok", "version": __version__}


@app.post("/revisar", response_model=Informe, summary="Revisa un .docx y devuelve el informe en JSON")
async def revisar(archivo: UploadFile = File(...)) -> Informe:
    return _revisar(await _leer(archivo), archivo.filename)


@app.post("/revisar/informe", response_class=HTMLResponse, summary="Revisa un .docx y devuelve el informe en HTML")
async def revisar_informe(archivo: UploadFile = File(...)) -> str:
    return informe_html(_revisar(await _leer(archivo), archivo.filename))
