"""API web del revisor (FastAPI).

Ejecutar:  uvicorn revisor.api:app --reload
"""

from __future__ import annotations

import base64
import binascii
from urllib.parse import quote

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse, Response

from . import FORMATOS, DocumentoInvalido, __version__
from . import corregir as corregir_documento
from . import revisar as revisar_documento
from .corrector import AltRevisado
from .informe import correccion_html, informe_html, pagina_inicio, vista_previa_html
from .modelos import Informe, ResultadoCorreccion
from .sugerencias import Aceptacion

TAMANO_MAXIMO = 100 * 1024 * 1024  # 100 MB
TIPO_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
TIPO_PDF = "application/pdf"

app = FastAPI(
    title="Revisor y corrector de accesibilidad para Word y PDF",
    description=(
        "Revisa y corrige documentos .docx y .pdf frente a WCAG 2.1 AA (Resolución MinTIC 1519 de 2020) y NTC 5854. "
        "La corrección propone el texto alternativo de las imágenes con IA (Claude) si hay ANTHROPIC_API_KEY."
    ),
    version=__version__,
)


async def _leer(archivo: UploadFile) -> bytes:
    nombre = (archivo.filename or "").lower()
    if not nombre.endswith(FORMATOS):
        raise HTTPException(
            415, "Solo se aceptan documentos Word (.docx) o PDF. Si es .doc, guárdalo como .docx desde Word."
        )
    datos = await archivo.read(TAMANO_MAXIMO + 1)
    if len(datos) > TAMANO_MAXIMO:
        raise HTTPException(413, "El archivo supera el máximo de 100 MB.")
    return datos


def _revisar(datos: bytes, nombre: str | None) -> Informe:
    try:
        return revisar_documento(datos, nombre=nombre)
    except DocumentoInvalido as exc:
        raise HTTPException(422, str(exc)) from exc


@app.get("/", response_class=HTMLResponse, include_in_schema=False)
def inicio() -> str:
    return pagina_inicio()


@app.get("/salud")
def salud() -> dict:
    return {"estado": "ok", "version": __version__}


@app.post("/revisar", response_model=Informe, summary="Revisa un .docx o .pdf y devuelve el informe en JSON")
async def revisar(archivo: UploadFile = File(...)) -> Informe:
    return _revisar(await _leer(archivo), archivo.filename)


@app.post("/revisar/informe", response_class=HTMLResponse, summary="Revisa un .docx o .pdf y devuelve el informe en HTML")
async def revisar_informe(archivo: UploadFile = File(...)) -> str:
    datos = await _leer(archivo)
    return informe_html(_revisar(datos, archivo.filename), datos)


# ---------------------------------------------------------------------------
# Corrección
# ---------------------------------------------------------------------------


def _corregir(datos: bytes, nombre: str | None, **opciones) -> tuple[bytes, ResultadoCorreccion]:
    try:
        return corregir_documento(datos, nombre, **opciones)
    except DocumentoInvalido as exc:
        raise HTTPException(422, str(exc)) from exc


def _respuesta_docx(datos: bytes, resultado: ResultadoCorreccion) -> Response:
    nombre = resultado.archivo_corregido
    pdf = resultado.antes.formato == "pdf"
    return Response(
        content=datos,
        media_type=TIPO_PDF if pdf else TIPO_DOCX,
        headers={
            "Content-Disposition": f"attachment; filename=\"documento-accesible.{'pdf' if pdf else 'docx'}\"; filename*=UTF-8''{quote(nombre)}",
            "X-Puntaje-Antes": str(resultado.antes.puntaje),
            "X-Puntaje-Despues": str(resultado.despues.puntaje),
            "X-Cumple-AA": "si" if resultado.despues.cumple_aa else "no",
        },
    )


def _opciones(usar_ia: bool, aplicar_sugerencias: bool) -> dict:
    opciones: dict = {"sugerencias": "recomendadas" if aplicar_sugerencias else "ninguna"}
    if not usar_ia:
        opciones["generador"] = None
    return opciones


@app.post(
    "/corregir",
    summary="Corrige un .docx o .pdf y devuelve el documento accesible",
    response_class=Response,
    responses={200: {"content": {TIPO_DOCX: {}, TIPO_PDF: {}}, "description": "Documento corregido"}},
)
async def corregir(
    archivo: UploadFile = File(...),
    titulo: str | None = Form(None, description="Título del documento; si se omite se toma del primer título"),
    usar_ia: bool = Form(True, description="Usar IA para texto alternativo, títulos y enlaces"),
    aplicar_sugerencias: bool = Form(True, description="Aplicar también las sugerencias recomendadas (títulos, títulos de tabla, enlaces)"),
) -> Response:
    datos, resultado = _corregir(
        await _leer(archivo), archivo.filename, titulo=titulo or None, **_opciones(usar_ia, aplicar_sugerencias)
    )
    return _respuesta_docx(datos, resultado)


class ResultadoConDocumento(ResultadoCorreccion):
    documento_base64: str


@app.post("/corregir/json", response_model=ResultadoConDocumento, summary="Corrige un .docx o .pdf y devuelve cambios, informes y el documento en base64")
async def corregir_json(
    archivo: UploadFile = File(...),
    titulo: str | None = Form(None),
    usar_ia: bool = Form(True),
    aplicar_sugerencias: bool = Form(True),
) -> ResultadoConDocumento:
    datos, resultado = _corregir(
        await _leer(archivo), archivo.filename, titulo=titulo or None, **_opciones(usar_ia, aplicar_sugerencias)
    )
    return ResultadoConDocumento(**resultado.model_dump(), documento_base64=base64.b64encode(datos).decode("ascii"))


@app.post("/corregir/revision", response_class=HTMLResponse, summary="Corrige un .docx o .pdf y muestra la pantalla de revisión")
async def corregir_revision(request: Request) -> str:
    """Recibe el archivo (campo `archivo`) o, desde el botón del informe, el original en base64 (campo `original`)."""
    formulario = await request.form(max_part_size=TAMANO_MAXIMO * 2)
    archivo = formulario.get("archivo")
    if archivo is not None and hasattr(archivo, "read"):
        original, nombre = await _leer(archivo), archivo.filename
    else:
        original = _original_del_formulario(formulario)
        nombre = str(formulario.get("nombre", "")) or None
    titulo = str(formulario.get("titulo", "") or "").strip() or None
    _, resultado = _corregir(original, nombre, titulo=titulo)
    return correccion_html(resultado, original)


def _original_del_formulario(formulario) -> bytes:
    try:
        original = base64.b64decode(str(formulario.get("original", "")), validate=True)
    except (binascii.Error, ValueError) as exc:
        raise HTTPException(400, "El formulario no trae el documento original.") from exc
    if not original or len(original) > TAMANO_MAXIMO:
        raise HTTPException(400, "El formulario no trae el documento original.")
    return original


@app.post(
    "/corregir/descargar",
    summary="Aplica los textos alternativos revisados y descarga el documento",
    response_class=Response,
    responses={200: {"content": {TIPO_DOCX: {}, TIPO_PDF: {}}}},
)
async def corregir_descargar(request: Request) -> Response:
    """Recibe el formulario de la pantalla de revisión (o de la vista previa) y entrega el documento."""
    datos, resultado, _ = await _corregir_formulario(request)
    return _respuesta_docx(datos, resultado)


@app.post("/corregir/vista-previa", response_class=HTMLResponse, summary="Muestra el documento corregido antes de descargarlo")
async def corregir_vista_previa(request: Request) -> str:
    datos, resultado, formulario = await _corregir_formulario(request)
    campos = [(k, v) for k, v in formulario.multi_items() if isinstance(v, str)]
    return vista_previa_html(resultado, datos, campos)


async def _corregir_formulario(request: Request):
    """Aplica al original lo que la persona eligió en la pantalla de revisión."""
    formulario = await request.form(max_part_size=TAMANO_MAXIMO * 2)
    original = _original_del_formulario(formulario)
    revisados: dict[int, AltRevisado] = {}
    for clave in formulario.keys():
        if clave.startswith("alt_") and clave[4:].isdigit():
            n = int(clave[4:])
            decorativa = formulario.get(f"alt_tipo_{n}") == "decorativa" or formulario.get(f"decorativa_{n}") is not None
            revisados[n] = AltRevisado(texto=str(formulario.get(clave, ""))[:1000], decorativa=decorativa)

    # Cada sugerencia llega como opcion_<id>: "si", "no" o el nivel de título ("1", "2", "3").
    # Se acepta también acepta_<id> (casilla) por compatibilidad.
    aceptadas: dict[str, Aceptacion] = {}
    for clave in formulario.keys():
        if clave.startswith("opcion_"):
            sid, opcion = clave[len("opcion_"):], str(formulario.get(clave, "no"))
        elif clave.startswith("acepta_"):
            sid, opcion = clave[len("acepta_"):], str(formulario.get(f"nivel_{clave[len('acepta_'):]}", "si") or "si")
        else:
            continue
        if opcion == "no":
            continue
        valor = formulario.get(f"valor_{sid}")
        fragmento = formulario.get(f"fragmento_{sid}")
        aceptadas[sid] = Aceptacion(
            valor=str(valor)[:300] if valor is not None else None,
            nivel=int(opcion) if opcion.isdigit() else None,
            fragmento=str(fragmento) if fragmento is not None else None,
        )
    titulo = str(formulario.get("titulo", "")).strip() or None
    datos, resultado = _corregir(
        original,
        str(formulario.get("nombre", "")) or None,
        titulo=titulo,
        generador=None,
        alt_revisados=revisados,
        sugerencias=aceptadas,
    )
    return datos, resultado, formulario
