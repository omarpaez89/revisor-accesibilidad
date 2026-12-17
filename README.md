# Revisor de accesibilidad para Word y PDF (MVP)

Motor en Python + API FastAPI que revisa documentos Word (`.docx`) y PDF frente a **WCAG 2.1 nivel AA**
(Resolución MinTIC 1519 de 2020) y la **NTC 5854**, y genera un informe con recomendaciones en español.

## Qué revisa en Word (.docx)

| Categoría | Verificación | Criterio WCAG 2.1 / NTC 5854 | Severidad |
|---|---|---|---|
| Metadatos | Título del documento vacío o genérico («Documento1», nombre de archivo) | 2.4.2 | Error / Advertencia |
| Idioma | Idioma por defecto sin definir o distinto al del texto (detección es/en) | 3.1.1 | Error |
| Idioma | Más del 10 % del texto marcado en otro idioma (copiar y pegar) | 3.1.1 | Advertencia |
| Estructura | Documento sin estilos de título; saltos de nivel; primer título que no es nivel 1; títulos vacíos o muy largos | 1.3.1, 2.4.6 | Error / Advertencia |
| Estructura | «Títulos falsos»: párrafos cortos en negrita o ≥ 14 pt sin estilo de título | 1.3.1 | Advertencia |
| Estructura | Listas escritas a mano (guiones, números), párrafos vacíos repetidos, cuadros de texto | 1.3.1, 1.3.2 | Advertencia / Sugerencia |
| Imágenes | Sin texto alternativo (cuerpo, encabezados y pies de página; DrawingML y VML), respeta «Decorativa» | 1.1.1 | Error |
| Imágenes | Texto alternativo genérico o nombre de archivo; «Descripción generada automáticamente» sin revisar; muy largo; imágenes flotantes | 1.1.1, 1.3.2 | Error / Advertencia / Sugerencia |
| Tablas | Sin fila de encabezado; encabezados vacíos; celdas combinadas; tablas anidadas; tablas de diseño; sin título/descripción | 1.3.1 | Error / Advertencia / Sugerencia |
| Contraste | Razón de contraste de cada fragmento de texto (color resuelto por estilos, resaltado, sombreado de texto, párrafo, celda y página) contra 4.5:1, o 3:1 para texto grande | 1.4.3 | Error |
| Enlaces | Textos como «clic aquí», «ver más»; URL largas visibles | 2.4.4 | Advertencia / Sugerencia |

Los criterios revisados existen desde WCAG 2.0, por eso la NTC 5854 los tiene con el mismo numeral.
**Pendiente:** cruzar cada regla con el numeral exacto del Anexo 1 de la Resolución 1519.

El puntaje (0 a 100) descuenta por regla incumplida: 12 puntos el primer error (hasta 25 por regla),
5 la primera advertencia (hasta 10) y 1 por sugerencia (hasta 2). `cumple_aa` es verdadero solo si no hay errores.

## Qué revisa en PDF

Además de WCAG 2.1 AA / NTC 5854, aplica las técnicas PDF del W3C y los requisitos de **PDF/UA (ISO 14289-1)**
que se pueden comprobar de forma automática. Lee la estructura con `pikepdf` y el texto visible (posición, fuente,
color y MCID) con `pdfplumber`.

| Categoría | Verificación | Criterio WCAG 2.1 / NTC 5854 | Severidad |
|---|---|---|---|
| Metadatos | Sin título o título genérico; el visor muestra el nombre del archivo en vez del título (`DisplayDocTitle`) | 2.4.2 | Error / Advertencia |
| Metadatos | La seguridad bloquea la extracción de texto para lectores de pantalla | 4.1.2 | Error |
| Idioma | Sin `/Lang` en el catálogo, o distinto al idioma del texto | 3.1.1 | Error |
| Etiquetado | PDF sin etiquetas (sin árbol de estructura); etiquetado pero sin `/MarkInfo /Marked` | 1.3.1 | Error / Advertencia |
| Etiquetado | PDF escaneado (solo imágenes, sin texto); páginas sueltas sin texto | 1.1.1, 1.4.5 | Error / Advertencia |
| Etiquetado | Fuentes sin correspondencia Unicode (el texto se extrae como símbolos) | 1.3.1 | Error |
| Etiquetado | Texto o imágenes fuera de las etiquetas y no marcados como artefacto | 1.3.1 | Advertencia |
| Etiquetado | Páginas con enlaces o campos sin orden de tabulación por estructura (`/Tabs /S`) | 2.4.3 | Advertencia |
| Estructura | Sin encabezados; saltos de nivel; primer encabezado que no es H1; encabezados vacíos | 1.3.1, 2.4.6 | Error / Advertencia |
| Estructura | «Títulos falsos» (párrafos P cortos en negrita o letra grande); listas escritas a mano; `L` sin `LI` | 1.3.1 | Advertencia |
| Estructura | Orden de lectura sospechoso: las etiquetas vuelven hacia arriba en la misma columna | 1.3.2 | Advertencia |
| Estructura | Documento de 4 o más páginas sin marcadores | 2.4.5 | Advertencia |
| Imágenes | `Figure` sin texto alternativo, genérico, automático o muy largo; imágenes dentro de etiquetas que no son `Figure` | 1.1.1 | Error / Advertencia / Sugerencia |
| Tablas | Sin `TH`; encabezados vacíos; `TH` sin `Scope`; filas irregulares; celdas combinadas; tablas anidadas; sin `Caption` | 1.3.1 | Error / Advertencia / Sugerencia |
| Contraste | Color del texto contra el relleno que tiene debajo (o blanco), 4.5:1 o 3:1 para texto grande; cada combinación se reporta una vez | 1.4.3 | Error |
| Enlaces | Texto genérico o URL larga; anotaciones de enlace fuera de una etiqueta `Link` | 2.4.4, 4.1.2 | Advertencia / Sugerencia |
| Formularios | Campos sin descripción (`/TU`, «información sobre herramientas») | 4.1.2 | Error |

El puntaje, la severidad y el formato del informe son los mismos que para Word.

## Uso

```bash
python -m venv .venv && source .venv/bin/activate
pip install -r requirements-dev.txt

# Servidor web: formulario en http://localhost:8000 y documentación de la API en /docs
uvicorn revisor.api:app --reload

# Línea de comandos
python -m revisor documento.docx --html informe.html
python -m revisor documento.docx --json
python -m revisor documento.pdf --html informe.html

# Pruebas
pytest
```

### API

| Método | Ruta | Respuesta |
|---|---|---|
| `POST` | `/revisar` (campo `archivo`) | Informe en JSON |
| `POST` | `/revisar/informe` (campo `archivo`) | Informe en HTML accesible, listo para imprimir a PDF |
| `GET` | `/salud` | Estado del servicio |

Límite: 20 MB por archivo, `.docx` o `.pdf` (el formato se detecta por el contenido). Los archivos se procesan en memoria y no se guardan.

## Estructura

```
revisor/
  motor.py        verificaciones de Word (.docx)
  pdf.py          verificaciones de PDF
  comun.py        recolección de hallazgos, puntaje e informe compartidos
  contraste.py    fórmula de contraste WCAG
  criterios.py    catálogo de criterios WCAG 2.1 / NTC 5854
  modelos.py      modelos del informe (Pydantic)
  informe.py      informe HTML (Jinja2) — plantillas/
  api.py          API FastAPI
  __main__.py     línea de comandos
tests/            documentos de prueba generados con python-docx, pikepdf (PDF etiquetados) y reportlab
```

## Límites conocidos del MVP

- Los colores de tema (`themeColor`) se toman del valor hexadecimal que Word guarda junto a ellos; no se recalculan desde el tema.
- No detecta texto dentro de imágenes ni juzga si un texto alternativo es correcto: eso requiere revisión humana (o IA en la siguiente fase).
- La detección de idioma solo distingue español e inglés.
- PDF: el fondo para el contraste se toma de los rectángulos rellenos; el texto sobre imágenes o degradados no se evalúa.
- PDF: el orden de lectura y la calidad del etiquetado solo se detectan por heurística; conviene confirmarlos con
  PAC 2024 o el Comprobador de accesibilidad de Acrobat y una prueba con lector de pantalla.
- Aún no corrige el documento; la corrección asistida es la siguiente fase del plan.
