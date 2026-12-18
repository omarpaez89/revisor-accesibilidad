"""Construye PDF de prueba.

Los PDF etiquetados se arman a mano con pikepdf (flujo de contenido con BDC/EMC y árbol de
estructura), porque las librerías de generación de PDF en Python no etiquetan. Los PDF sin
etiquetas y el escaneado se generan con reportlab.
"""

from __future__ import annotations

import io
from dataclasses import dataclass, field

import pikepdf
from pikepdf import Array, Dictionary, Name, String

TEXTO = (
    "La entidad publica este informe para que la ciudadanía conozca los resultados de la gestión del año. "
    "En el documento se presentan los programas, las metas y el presupuesto ejecutado por cada una de las "
    "dependencias, así como los retos para la siguiente vigencia y las acciones de mejora que se han definido."
)


def _cadena(texto: str) -> bytes:
    datos = texto.encode("cp1252")
    return b"(" + datos.replace(b"\\", b"\\\\").replace(b"(", b"\\(").replace(b")", b"\\)") + b")"


@dataclass
class Nodo:
    tipo: str
    hijos: list = field(default_factory=list)  # Nodo o int (MCID) u ("objr", anotación)
    extra: dict = field(default_factory=dict)


class PdfEtiquetado:
    """Arma una página etiquetada. Cada método dibuja contenido y devuelve el MCID usado."""

    def __init__(self, etiquetado: bool = True):
        self.pdf = pikepdf.new()
        self.ops: list[bytes] = []
        self.mcid = 0
        self.y = 760
        self.anotaciones: list = []
        self.etiquetado = etiquetado
        fuente = Dictionary(Type=Name.Font, Subtype=Name.Type1, BaseFont=Name.Helvetica, Encoding=Name.WinAnsiEncoding)
        negrita = Dictionary(Type=Name.Font, Subtype=Name.Type1, BaseFont=Name("/Helvetica-Bold"), Encoding=Name.WinAnsiEncoding)
        imagen = pikepdf.Stream(self.pdf, b"\x80\x80\x80" * 4, Type=Name.XObject, Subtype=Name.Image, Width=2,
                                Height=2, ColorSpace=Name.DeviceRGB, BitsPerComponent=8)
        self.recursos = Dictionary(Font=Dictionary(F1=fuente, F2=negrita), XObject=Dictionary(Im1=self.pdf.make_indirect(imagen)))

    def _marcar(self, etiqueta: str, cuerpo: bytes) -> int:
        mcid = self.mcid
        self.mcid += 1
        self.ops.append(f"/{etiqueta} <</MCID {mcid}>> BDC ".encode() + cuerpo + b" EMC\n")
        return mcid

    def texto(self, etiqueta: str, texto: str, tamano: float = 11, negrita: bool = False,
              color: tuple = (0, 0, 0), marcar: bool = True, x: float = 72) -> int | None:
        r, g, b = color
        cuerpo = (
            f"BT {r} {g} {b} rg /{'F2' if negrita else 'F1'} {tamano} Tf {x} {self.y} Td ".encode()
            + _cadena(texto) + b" Tj ET"
        )
        self.y -= tamano * 1.8
        if not marcar:
            self.ops.append(cuerpo + b"\n")
            return None
        return self._marcar(etiqueta, cuerpo)

    def imagen(self, etiqueta: str = "Figure") -> int:
        self.y -= 60
        return self._marcar(etiqueta, f"q 100 0 0 50 72 {self.y} cm /Im1 Do Q".encode())

    def artefacto(self, texto: str) -> None:
        self.ops.append(b"/Artifact BMC BT /F1 9 Tf 72 30 Td " + _cadena(texto) + b" Tj ET EMC\n")

    def enlace(self, texto: str, url: str, etiquetar: bool = True) -> tuple:
        y = self.y
        mcid = self.texto("Link", texto)
        anot = self.pdf.make_indirect(Dictionary(
            Type=Name.Annot, Subtype=Name.Link, Rect=Array([70, y - 3, 72 + 6 * len(texto), y + 12]),
            Border=Array([0, 0, 0]), A=Dictionary(S=Name.URI, URI=String(url)),
        ))
        self.anotaciones.append(anot)
        return (mcid, ("objr", anot)) if etiquetar else (mcid, None)

    def campo(self, nombre: str, descripcion: str | None) -> tuple:
        campo = Dictionary(
            Type=Name.Annot, Subtype=Name.Widget, FT=Name.Tx, T=String(nombre),
            Rect=Array([72, self.y - 5, 250, self.y + 15]),
        )
        if descripcion:
            campo.TU = String(descripcion)
        campo = self.pdf.make_indirect(campo)
        self.y -= 30
        self.anotaciones.append(campo)
        return ("objr", campo)

    def guardar(self, raiz: Nodo | None, titulo: str | None = None, idioma: str | None = None,
                mostrar_titulo: bool = True, tabs: bool = True) -> bytes:
        contenido = pikepdf.Stream(self.pdf, b"".join(self.ops))
        pagina = Dictionary(Type=Name.Page, MediaBox=Array([0, 0, 612, 792]), Resources=self.recursos,
                            Contents=self.pdf.make_indirect(contenido))
        if self.anotaciones:
            pagina.Annots = Array(self.anotaciones)
            if tabs:
                pagina.Tabs = Name.S
        self.pdf.pages.append(pikepdf.Page(pagina))
        pagina = self.pdf.pages[0].obj
        for a in self.anotaciones:
            a.P = pagina
        campos = [a for a in self.anotaciones if a.Subtype == Name.Widget]
        if campos:
            self.pdf.Root.AcroForm = Dictionary(Fields=Array(campos))
        if titulo:
            self.pdf.docinfo["/Title"] = String(titulo)
        if idioma:
            self.pdf.Root.Lang = String(idioma)
        if mostrar_titulo:
            self.pdf.Root.ViewerPreferences = Dictionary(DisplayDocTitle=True)
        if raiz is not None:
            arbol = self.pdf.make_indirect(Dictionary(Type=Name.StructTreeRoot))
            self.por_mcid, self.objrs = {}, []
            arbol.K = self._elemento(raiz, arbol, pagina)
            pagina.StructParents = 0
            n = max(self.por_mcid) + 1 if self.por_mcid else 0
            nums = [0, Array([self.por_mcid.get(m, pikepdf.Object.parse(b"null")) for m in range(n)])]
            for k, (anot, el) in enumerate(self.objrs, start=1):
                anot.StructParent = k
                nums += [k, el]
            arbol.ParentTree = Dictionary(Nums=Array(nums))
            arbol.ParentTreeNextKey = len(self.objrs) + 1
            self.pdf.Root.StructTreeRoot = arbol
            self.pdf.Root.MarkInfo = Dictionary(Marked=True)
        salida = io.BytesIO()
        self.pdf.save(salida)
        return salida.getvalue()

    def _elemento(self, nodo: Nodo, padre, pagina):
        el = self.pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name("/" + nodo.tipo), P=padre, Pg=pagina))
        for clave, valor in nodo.extra.items():
            el[clave] = valor
        hijos = []
        for h in nodo.hijos:
            if isinstance(h, Nodo):
                hijos.append(self._elemento(h, el, pagina))
            elif isinstance(h, tuple) and h and h[0] == "objr":
                hijos.append(Dictionary(Type=Name.OBJR, Obj=h[1], Pg=pagina))
                self.objrs.append((h[1], el))
            elif isinstance(h, int):
                hijos.append(h)
                self.por_mcid[h] = el
        el.K = Array(hijos)
        return el


def N(tipo: str, *hijos, **extra) -> Nodo:  # noqa: N802
    return Nodo(tipo, [h for h in hijos if h is not None],
                {"/" + k: (String(v) if isinstance(v, str) else v) for k, v in extra.items()})


def _scope(valor: str) -> Dictionary:
    return Dictionary(O=Name("/Table"), Scope=Name("/" + valor))


def pdf_accesible() -> bytes:
    c = PdfEtiquetado()
    h1 = c.texto("H1", "Informe de gestión 2026", tamano=24, negrita=True)
    p1 = c.texto("P", TEXTO[:90])
    p2 = c.texto("P", TEXTO[90:200])
    p3 = c.texto("P", TEXTO[200:])
    h2 = c.texto("H2", "Programas", tamano=16, negrita=True)
    fig = c.imagen()
    th1 = c.texto("TH", "Programa", negrita=True)
    th2 = c.texto("TH", "Meta", negrita=True, x=250)
    td1 = c.texto("TD", "Vías")
    td2 = c.texto("TD", "120 km", x=250)
    cap = c.texto("Caption", "Metas por programa")
    enlace = c.enlace("Resolución 1519 de 2020", "https://www.mintic.gov.co")
    c.artefacto("Página 1")
    raiz = N(
        "Document",
        N("H1", h1), N("P", p1), N("P", p2), N("P", p3), N("H2", h2),
        N("Figure", fig, Alt="Gráfica de barras: el presupuesto ejecutado subió de 60 % a 85 % entre 2024 y 2026."),
        N("Table", N("Caption", cap),
          N("TR", N("TH", th1, A=_scope("Column")), N("TH", th2, A=_scope("Column"))),
          N("TR", N("TD", td1), N("TD", td2))),
        N("P", N("Link", *enlace)),
    )
    return c.guardar(raiz, titulo="Informe de gestión 2026", idioma="es-CO")


def pdf_etiquetado_con_problemas() -> bytes:
    c = PdfEtiquetado()
    falso = c.texto("P", "Informe de gestión", tamano=18, negrita=True)
    h1 = c.texto("H1", "Resultados", tamano=20, negrita=True)
    h3 = c.texto("H3", "Detalle", tamano=13, negrita=True)
    p1 = c.texto("P", TEXTO[:90])
    p2 = c.texto("P", TEXTO[90:200])
    lista = c.texto("P", "- primer punto escrito a mano")
    gris = c.texto("P", "Texto gris claro poco legible", color=(0.75, 0.75, 0.75))
    fig = c.imagen()
    fig2 = c.imagen()
    img_en_p = c.imagen("P")
    celdas = [c.texto("TD", f"dato {i}") for i in range(4)]
    enlace = c.enlace("clic aquí", "https://www.mintic.gov.co", etiquetar=False)
    c.texto("P", "Texto suelto sin etiquetar", marcar=False)
    campo = c.campo("nombre", None)
    raiz = N(
        "Document",
        N("P", falso), N("H1", h1), N("H3", h3), N("P", p1), N("P", p2), N("P", lista), N("P", gris),
        N("Figure", fig), N("Figure", fig2, Alt="imagen1.png"), N("P", img_en_p),
        N("Table", N("TR", N("TD", celdas[0]), N("TD", celdas[1])), N("TR", N("TD", celdas[2]), N("TD", celdas[3]))),
        N("P", enlace[0]),
        N("Form", campo),
    )
    return c.guardar(raiz, titulo="Documento1", idioma=None, mostrar_titulo=False, tabs=False)


def pdf_sin_etiquetas() -> bytes:
    from reportlab.lib.colors import Color
    from reportlab.pdfgen import canvas

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pageCompression=0)
    c.setFont("Helvetica", 11)
    c.drawString(72, 750, "Informe de gestión")
    c.setFillColor(Color(0.8, 0.8, 0.8))
    c.drawString(72, 720, "Texto gris claro poco legible para nadie")
    c.setFillColor(Color(0, 0, 0))
    c.drawString(72, 690, "clic aquí")
    c.linkURL("https://www.mintic.gov.co", (70, 685, 130, 700))
    from reportlab.lib.utils import ImageReader

    from fabrica import png

    c.drawImage(ImageReader(io.BytesIO(png(8, 8))), 72, 500, 120, 120)
    c.drawString(72, 480, "Figura 1. Presupuesto ejecutado por año")
    c.save()
    return buf.getvalue()


def pdf_escaneado() -> bytes:
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    from fabrica import png

    buf = io.BytesIO()
    c = canvas.Canvas(buf)
    c.drawImage(ImageReader(io.BytesIO(png(20, 20))), 0, 0, 612, 792)
    c.showPage()
    c.drawImage(ImageReader(io.BytesIO(png(20, 20))), 0, 0, 612, 792)
    c.save()
    return buf.getvalue()
