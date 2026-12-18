# Revisor y corrector de accesibilidad para Word

Motor en Python + API FastAPI que revisa documentos Word (`.docx`) frente a **WCAG 2.1 nivel AA**
(Resolución MinTIC 1519 de 2020) y la **NTC 5854**, genera un informe con recomendaciones en español
y **entrega el documento corregido**, con un informe de antes y después.

## Qué corrige automáticamente

| Problema | Corrección | ¿Revisar? |
|---|---|---|
| Título del documento vacío o genérico | Toma el primer «Título 1», el primer párrafo o el nombre del archivo | Sí |
| Idioma sin definir o equivocado | Detecta el idioma del texto y lo fija en los valores por defecto y en los estilos (es → es-CO) | No |
| Más del 10 % del texto marcado en otro idioma | Lo pasa al idioma principal | Sí |
| Títulos falsos (párrafo corto en negrita o letra grande) | Aplica «Título 1/2/3» según el tamaño de letra; crea el estilo si el documento no lo tiene | Sí |
| Saltos de nivel o primer título que no es nivel 1 | Renumera la jerarquía sin saltos | No |
| Encabezados vacíos | Los pasa a texto normal | No |
| Listas escritas a mano (`-`, `•`, `1.`, `a)`) | Las convierte en listas reales de Word con viñetas o numeración | No |
| Tabla sin fila de encabezado | Marca la primera fila como encabezado | Sí |
| Tabla sin título | Usa la leyenda «Tabla N…» que la precede, si existe | No |
| Contraste insuficiente | Oscurece (o aclara) el color conservando el tono, en el estilo si viene de un estilo | No |
| Imágenes sin texto alternativo, genérico o «generado automáticamente» | La IA (Claude con visión) propone el texto o la marca como decorativa | **Sí, siempre** |

Cada cambio queda listado en el resultado. Los marcados «Revisar» se basan en heurísticas y conviene
confirmarlos. Lo que no se corrige solo (celdas combinadas, enlaces «clic aquí», cuadros de texto, párrafos
vacíos) queda en «Lo que queda por corregir a mano», con la recomendación.

### Sugerencias para aceptar con un clic

Todo lo que el revisor encuentra y no se corrige solo llega como una propuesta concreta en la pantalla de
revisión. Las seguras van marcadas (basta con descargar); las que pueden cambiar el diseño van sin marcar.

| Hallazgo | Sugerencia | Marcada |
|---|---|---|
| Sin estilos de título | IA, o líneas cortas que introducen un bloque de texto (también elementos sueltos de una lista numerada de Word, «1. Servicios»); si no hay ninguna, el primer párrafo o insertar un «Título 1» | Sí, nivel editable |
| «1. Introducción» escrito a mano junto a títulos | Convertirlo en título en vez de lista | Sí |
| Título de más de 150 caracteres | Dejar la primera frase como título y el resto como párrafo | Sí (o pasar a texto normal, sin marcar) |
| Tabla sin título | «Tabla N: encabezados», editable | Sí |
| Encabezado de tabla vacío | Nombres «Concepto», «Columna N», editables | Sí |
| Enlace «clic aquí» o URL larga visible | IA, o texto deducido de la dirección («Resolución 1519 2020 (PDF)») | Sí |
| Texto alternativo de más de 250 caracteres | Primera frase | Sí |
| Cuadros de texto | Pasar su texto al cuerpo en el mismo lugar | Sí |
| Celdas combinadas | Separarlas repitiendo el texto | No |
| Tablas anidadas | Ponerlas debajo de la tabla principal | No |
| Tabla de una fila o columna | Pasar su contenido a párrafos | No |
| Imagen flotante | Ponerla en línea con el texto | No |
| Párrafos vacíos repetidos | Dejar uno en cada lugar | No |

Sin IA, las imágenes reciben su leyenda («Figura 1. …») como texto alternativo o, si no tienen, uno
provisional con el título de su sección, marcado para revisar.

`/corregir` y la línea de comandos aplican las recomendadas; `aplicar_sugerencias=false` o `--sin-sugerencias` las omite.

### Texto alternativo con IA

Si el servidor tiene `ANTHROPIC_API_KEY`, cada imagen que lo necesita se envía a Claude (modelo
`claude-opus-5-5`, configurable con `REVISOR_MODELO_IA`) junto con el texto cercano. La propuesta se escribe
en el documento y aparece en la pantalla de revisión para que una persona la edite antes de descargar.
`REVISOR_IA=0` desactiva la IA. Sin clave, la pantalla pide escribir el texto a mano.
Ojo: las imágenes del documento salen hacia la API de Anthropic; si un documento es reservado, usa `usar_ia=false`.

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
python -m revisor documento.docx --corregir documento-accesible.docx --html antes-despues.html
python -m revisor documento.docx --corregir documento-accesible.docx --sin-ia --sin-sugerencias

# Pruebas
pytest
```

### API

| Método | Ruta | Respuesta |
|---|---|---|
| `POST` | `/revisar` (campo `archivo`) | Informe en JSON |
| `POST` | `/revisar/informe` (campo `archivo`) | Informe en HTML accesible, listo para imprimir a PDF |
| `POST` | `/corregir` (campos `archivo`, `titulo`, `usar_ia`, `aplicar_sugerencias`) | Documento `.docx` corregido; cabeceras `X-Puntaje-Antes`, `X-Puntaje-Despues`, `X-Cumple-AA` |
| `POST` | `/corregir/json` (mismos campos) | Cambios, informe antes y después, propuestas de texto alternativo y documento en base64 |
| `POST` | `/corregir/revision` (campo `archivo`) | Pantalla HTML de revisión: antes/después, cambios, textos alternativos editables y botón de descarga |
| `POST` | `/corregir/descargar` | Lo envía la pantalla de revisión; aplica los textos revisados y descarga el `.docx` |
| `GET` | `/salud` | Estado del servicio |

Límite: 20 MB por archivo, solo `.docx`. Los archivos se procesan en memoria y no se guardan.

## Estructura

```
revisor/
  motor.py        verificaciones y cálculo del puntaje
  corrector.py    corrección automática del .docx
  sugerencias.py  correcciones que la persona acepta con un clic
  ia.py           texto alternativo, títulos y enlaces propuestos con Claude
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
- La corrección no toca celdas combinadas, tablas anidadas, cuadros de texto ni el texto de los enlaces:
  cambiarlos altera el contenido y requiere una persona.
- El nivel de los títulos falsos se deduce del tamaño de letra; puede requerir ajuste.
- Los gráficos de Word y SmartArt no tienen imagen que enviar a la IA: su texto alternativo queda pendiente.
- Pendiente probar la corrección con documentos reales de entidades abiertos en Microsoft Word
  (las pruebas automáticas abren el resultado con python-docx y LibreOffice).
