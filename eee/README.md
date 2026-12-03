# Minuta EEE

Minuta de la Encuesta de Expectativas Económicas (EEE) del Banco Central, en dos formatos:

- **Presentación formato Santander** (`Presentación_EEE_<mes>_<año>.pptx` y `.pdf`, gráficos nativos
  editables con `formato_graficos.py`, autor Gerencia de Estudios): portada, visión, principales resultados,
  inflación (medianas y distribución a 23 meses), % de encuestados sobre la meta a dos años, TPM, tipo de
  cambio, actividad, consumo e inversión y anexo con todas las preguntas. Sus datos quedan en `_datos.xlsx`.
- **HTML** (`Minuta_EEE_<AAAA-MM>.html`) con la visión al inicio y la pestaña **Vs. mes anterior**.

**Texto de visión.** `Code/vision_eee.py` escribe un borrador interpretativo (inflación, política monetaria,
tipo de cambio, actividad y síntesis) en `Inputs/vision_<AAAA-MM>.txt` la primera vez. Ese archivo manda:
editarlo y volver a correr el script; la presentación y el HTML usan el texto editado.
`--regenerar-vision` lo reescribe desde los datos (se pierde lo editado).

| Carpeta | Contenido |
|---|---|
| (raíz) | `run_minuta_eee.py`: lanzador (F5 en Spyder / VS Code). |
| `Code/` | `datos_eee.py` (descarga, hoja Resumen, distribuciones por OCR, evolución histórica), `vision_eee.py` (texto de visión), `presentacion_eee.py` (PPTX/PDF Santander), `minuta_eee.py` (corre todo: HTML, Excel y presentación) y `minuta_eee.css`. |
| `Inputs/` | `raw/` planillas del BCCh (no se suben a GitHub), `distribuciones_AAAA-MM.json` (caché del OCR) y `glifos_eee.npz` (plantillas de caracteres del eje X). |
| `Outputs/` | `Presentación_EEE_<mes>_<año>.pptx/.pdf/_datos.xlsx`, `Minuta_EEE_AAAA-MM.html` y `Datos_EEE_AAAA-MM.xlsx` (comparación, distribuciones y serie de umbrales). |

## Pestañas

Resumen · Inflación · TPM · Tipo de cambio · Actividad · Componentes PIB · **Vs. mes anterior**:
cambios de mediana y D1–D9 de las variables clave; % de encuestados con inflación > 3,0%, ≥ 3,2% y
< 3,0% (11, 23 y 35 meses, sin volátiles y diciembre del próximo año) y su serie de 12 meses a 23
meses; distribuciones de respuestas del mes anterior y del actual lado a lado; evolución de las
medianas (12 meses) y la tabla con todas las preguntas.

## Datos

- **Datos mensuales** (hoja Resumen): mediana, deciles y N. **Evolución histórica**: medianas desde 2007.
- **Distribuciones**: el BCCh solo las publica como imágenes (hojas Graf1–Graf43, igual en el PDF).
  Se leen así: barras detectadas por color, % por OCR (`rapidocr`) contrastado con la escala del eje,
  número de respuestas k = % × N, y rótulos del eje X por comparación de glifos con plantillas
  aprendidas de los rótulos que el OCR lee bien. Cada gráfico se valida (suma = N, rótulos
  crecientes, la mediana publicada cae en su tramo) y se avisa en consola si algo no calza.
- Los % sobre umbrales salen vacíos cuando un tramo abierto del gráfico cruza el umbral
  (por ejemplo, `≤3,2` no permite saber cuántos esperan más de 3,0%).
- `formato_graficos.py` se busca como en IMCE/IPEC (00_Administrativos\Manual de Estilo, OneDrive/SharePoint,
  iCloud o `FORMATO_GRAFICOS_DIR`). El PDF sale con PowerPoint (Windows/Mac) o LibreOffice.

## Cortafuego (Python sin internet)

El sitio del BCCh (Incapsula) solo entrega las planillas a un navegador real. Si Python no puede descargar:

1. Correr `run_descarga_eee.py` (F5): abre cada planilla que falta en el navegador predeterminado, espera a que
   llegue a Descargas y la deja en `Inputs/raw` con el nombre correcto. Si el navegador pregunta, elegir
   "Mantener"/"Guardar". También recoge las planillas bajadas a mano desde la página de resultados anteriores.
2. Correr `run_minuta_eee.py` con `SIN_DESCARGA = True`.

`run_minuta_eee.py` hace lo mismo solo cuando falla la descarga con Python, y siempre recoge de Descargas lo
que haya. Sin `rapidocr_onnxruntime`, las distribuciones se leen por la altura de las barras y las plantillas
de `Inputs/glifos_eee.npz` (idéntico al OCR en 170 gráficos). Sin la planilla de Evolución histórica, la
evolución se arma con las planillas mensuales de `Inputs/raw`.

## Uso

```bash
python -m pip install pandas openpyxl pillow numpy scipy playwright rapidocr_onnxruntime
python -m playwright install chromium     # en Windows, si falta, usa Microsoft Edge
python eee/Code/minuta_eee.py                 # última encuesta vs la anterior
python eee/Code/minuta_eee.py --mes 2026-10   # una encuesta en particular
python eee/Code/minuta_eee.py --sin-descarga  # solo con lo que hay en Inputs/raw
python eee/Code/minuta_eee.py --regenerar-vision   # rehace el borrador de visión
python eee/Code/minuta_eee.py --sin-presentacion   # solo HTML
```

La primera corrida lee con OCR ~80 gráficos (≈1 minuto); después queda en caché.
