# Revisor de accesibilidad para Word (MVP)

Motor en Python + API FastAPI que revisa documentos Word (`.docx`) frente a **WCAG 2.1 nivel AA**
(Resolución MinTIC 1519 de 2020) y la **NTC 5854**, y genera un informe con recomendaciones en español.

## Qué revisa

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

## Uso

```bash
python -m venv .venv && source .venv/bin/activate
pip install -r requirements-dev.txt

# Servidor web: formulario en http://localhost:8000 y documentación de la API en /docs
uvicorn revisor.api:app --reload

# Línea de comandos
python -m revisor documento.docx --html informe.html
python -m revisor documento.docx --json

# Pruebas
pytest
```

### API

| Método | Ruta | Respuesta |
|---|---|---|
| `POST` | `/revisar` (campo `archivo`) | Informe en JSON |
| `POST` | `/revisar/informe` (campo `archivo`) | Informe en HTML accesible, listo para imprimir a PDF |
| `GET` | `/salud` | Estado del servicio |

Límite: 20 MB por archivo, solo `.docx`. Los archivos se procesan en memoria y no se guardan.

## Estructura

```
revisor/
  motor.py        verificaciones y cálculo del puntaje
  contraste.py    fórmula de contraste WCAG
  criterios.py    catálogo de criterios WCAG 2.1 / NTC 5854
  modelos.py      modelos del informe (Pydantic)
  informe.py      informe HTML (Jinja2) — plantillas/
  api.py          API FastAPI
  __main__.py     línea de comandos
tests/            documentos de prueba generados con python-docx
```

## Límites conocidos del MVP

- Los colores de tema (`themeColor`) se toman del valor hexadecimal que Word guarda junto a ellos; no se recalculan desde el tema.
- No detecta texto dentro de imágenes ni juzga si un texto alternativo es correcto: eso requiere revisión humana (o IA en la siguiente fase).
- La detección de idioma solo distingue español e inglés.
- Aún no corrige el documento; la corrección asistida es la siguiente fase del plan.
