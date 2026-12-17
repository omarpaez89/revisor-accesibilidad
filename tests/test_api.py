from fastapi.testclient import TestClient

from fabrica import documento_con_problemas
from fabrica_pdf import pdf_etiquetado_con_problemas
from revisor.api import app

cliente = TestClient(app)
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def test_revisar_json():
    r = cliente.post("/revisar", files={"archivo": ("malo.docx", documento_con_problemas(), DOCX)})
    assert r.status_code == 200
    datos = r.json()
    assert datos["archivo"] == "malo.docx"
    assert datos["hallazgos"]


def test_revisar_html():
    r = cliente.post("/revisar/informe", files={"archivo": ("malo.docx", documento_con_problemas(), DOCX)})
    assert r.status_code == 200
    assert '<html lang="es-CO">' in r.text
    assert "Cómo corregirlo" in r.text


def test_revisar_pdf():
    r = cliente.post("/revisar", files={"archivo": ("malo.pdf", pdf_etiquetado_con_problemas(), "application/pdf")})
    assert r.status_code == 200
    datos = r.json()
    assert datos["formato"] == "pdf"
    assert datos["estadisticas"]["paginas"] == 1
    r = cliente.post("/revisar/informe", files={"archivo": ("malo.pdf", pdf_etiquetado_con_problemas(), "application/pdf")})
    assert r.status_code == 200
    assert "PDF etiquetado" in r.text


def test_rechaza_otros_formatos():
    r = cliente.post("/revisar", files={"archivo": ("hoja.xlsx", b"PK", "application/octet-stream")})
    assert r.status_code == 415


def test_pdf_corrupto():
    r = cliente.post("/revisar", files={"archivo": ("roto.pdf", b"%PDF-1.4 roto", "application/pdf")})
    assert r.status_code == 422


def test_docx_corrupto():
    r = cliente.post("/revisar", files={"archivo": ("roto.docx", b"no es zip", DOCX)})
    assert r.status_code == 422


def test_inicio():
    assert cliente.get("/").status_code == 200
