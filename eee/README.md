# Minuta EEE

Minuta HTML de la Encuesta de Expectativas Económicas (EEE) del Banco Central, con el diseño de la
minuta EEE y una pestaña nueva **Vs. mes anterior**.

| Carpeta | Contenido |
|---|---|
| (raíz) | `run_minuta_eee.py`: lanzador (F5 en Spyder / VS Code). |
| `Code/` | `datos_eee.py` (descarga, hoja Resumen, distribuciones por OCR, evolución histórica), `minuta_eee.py` (arma el HTML y el Excel) y `minuta_eee.css`. |
| `Inputs/` | `raw/` planillas del BCCh (no se suben a GitHub), `distribuciones_AAAA-MM.json` (caché del OCR) y `glifos_eee.npz` (plantillas de caracteres del eje X). |
| `Outputs/` | `Minuta_EEE_AAAA-MM.html` y `Datos_EEE_AAAA-MM.xlsx` (comparación, distribuciones y serie de umbrales). |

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
- Los textos de "Señales clave" se generan desde los datos; editar en el HTML si se quiere visión propia.

## Uso

```bash
python -m pip install pandas openpyxl pillow numpy scipy playwright rapidocr_onnxruntime
python -m playwright install chromium     # en Windows, si falta, usa Microsoft Edge
python eee/Code/minuta_eee.py                 # última encuesta vs la anterior
python eee/Code/minuta_eee.py --mes 2026-10   # una encuesta en particular
python eee/Code/minuta_eee.py --sin-descarga  # solo con lo que hay en Inputs/raw
```

La primera corrida lee con OCR ~80 gráficos (≈1 minuto); después queda en caché.
