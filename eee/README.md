# Minuta EEE

Minuta de la Encuesta de Expectativas Económicas (EEE) del Banco Central. Todo sale de los **microdatos**:
la planilla `BASE EEE <MMAAAA>.xlsx` (https://www.bcentral.cl/areas/encuestas-economicas, "Descarga de
microdatos"), que trae las respuestas individuales (anónimas) de todas las encuestas desde 2001.

- **Presentación formato Santander** (`Presentación_EEE_<mes>_<año>.pptx` y `.pdf`, gráficos nativos
  editables con `formato_graficos.py`, autor Gerencia de Estudios):
  1. Portada y visión de Estudios.
  2. Principales resultados (incluye consumo e inversión del año en curso y del siguiente).
  3. Inflación esperada a 11 y 23 meses desde 2010 (un gráfico a todo el ancho, eje desde 2%).
  4. Distribución de respuestas a 11 y 23 meses (mes anterior vs actual).
  5. Inflación a 23 meses: % del total de respuestas en 3,2% o más, en 3,0% y en 2,8% o menos, cada mes
     desde 2010 (tres gráficos).
  6. TPM efectiva vs esperada: la TPM de fin de mes (BDE) contra lo que esperaba la encuesta del mes anterior
     para la próxima reunión y la de 11 meses antes, más la trayectoria de la encuesta actual.
  7. Tipo de cambio, actividad, y consumo e inversión del año en curso y del siguiente.
  8. Parámetros estructurales (se preguntan en febrero, mayo, agosto y noviembre): última medición vs la anterior.
  9. Anexo con todas las preguntas. Los datos de cada gráfico quedan en `_datos.xlsx`.
- **HTML** (`Minuta_EEE_<AAAA-MM>.html`) con la visión al inicio y la pestaña **Vs. mes anterior**.

**Texto de visión.** `Code/vision_eee.py` escribe un borrador interpretativo (inflación, política monetaria,
tipo de cambio, actividad y síntesis) en `Inputs/vision_<AAAA-MM>.txt` la primera vez. Ese archivo manda:
editarlo y volver a correr el script; la presentación y el HTML usan el texto editado.
`--regenerar-vision` lo reescribe desde los datos (se pierde lo editado).

| Carpeta | Contenido |
|---|---|
| (raíz) | `run_minuta_eee.py`: lanzador (F5 en Spyder / VS Code). |
| `Code/` | `microdatos_eee.py` (BASE EEE: medianas, deciles, distribuciones, evolución, % sobre umbrales y TPM efectiva), `vision_eee.py` (texto de visión), `presentacion_eee.py` (PPTX/PDF Santander), `minuta_eee.py` (corre todo: HTML, Excel y presentación), `descarga_bcch.py` (descarga y cortafuego; mismo archivo que en `eof/Code`), `datos_eee.py` (utilidades y lectura de las planillas antiguas) y `minuta_eee.css`. |
| `Inputs/` | `raw/` BASE EEE (no se sube a GitHub), `tpm_efectiva.csv` (TPM diaria del BDE; se actualiza sola) y `vision_AAAA-MM.txt`. |
| `Outputs/` | `Presentación_EEE_<mes>_<año>.pptx/.pdf/_datos.xlsx`, `Minuta_EEE_AAAA-MM.html` y `Datos_EEE_AAAA-MM.xlsx`. |

## Datos

- **Medianas y deciles**: se calculan con las respuestas igual que el BCCh (percentil SAS 5, promedio cuando
  cae entre dos respuestas, redondeado a 0,1; TPM a 0,25 y tipo de cambio sin redondear). Calzan con lo
  publicado en las 484 cifras de los últimos 12 meses (y en 99% de la evolución histórica desde 2018).
- **Distribuciones**: exactas (% de encuestados en cada valor respondido). Para graficar se agrupan los
  extremos en tramos abiertos (≤ / ≥) como en los gráficos del BCCh.
- **% sobre umbrales**: exacto para cualquier umbral (antes dependía de los tramos del gráfico).
- **Una sola BASE alcanza**: la más nueva trae todos los meses, así que `--mes 2026-10` usa la misma planilla.
- **TPM efectiva**: web pública del BDE (no requiere usuario). Si no hay internet, usa `Inputs/tpm_efectiva.csv`.
- **Revisión de la base**: si las respuestas de consumo o inversión de un año aparecen en la columna del otro
  año respecto del mes anterior (encuestado por encuestado), la lámina de demanda lo advierte. En la BASE
  112026 pasa con la inversión entre septiembre y octubre de 2026.
- `formato_graficos.py` se busca como en IMCE/IPEC (00_Administrativos\Manual de Estilo, OneDrive/SharePoint,
  iCloud o `FORMATO_GRAFICOS_DIR`). El PDF sale con PowerPoint (Windows/Mac) o LibreOffice.

## Descarga

**Cortafuego (Python sin internet).** Se activa solo, sin clics ni ventanas, con el mismo `Lanzador_IPC.xlsm` de la
Minuta IPC (`VIA_EXCEL = True` o `--via-excel` lo fuerza):

1. El script escribe `Inputs/descargas_macro.csv`, abre el lanzador en un Excel oculto y la macro baja lo de esa lista.
2. El sitio del Banco Central, a diferencia del INE, no le entrega archivos a Excel (responde una página de bloqueo). Por
   eso, para la BASE EEE, la macro usa Edge oculto (o Chrome), con un perfil temporal que no toca el Edge abierto ni la carpeta
   Descargas. La TPM la baja Excel directo del BDE.
3. Son dos pasadas: primero la página de encuestas, donde se lee el enlace de lo recién publicado, y luego las planillas.
4. Lo que no llegue con la macro lo pide Python con el mismo Edge oculto. Si nada resulta, se usa lo guardado en `Inputs/`.

**Una sola vez:** importar la versión nueva de `minuta_ipc/Code/LanzadorIPC.bas` en `Lanzador_IPC.xlsm` (Alt+F11, quitar el
módulo LanzadorIPC anterior, *Archivo* → *Importar archivo…*, guardar). También se puede correr desde el lanzador con la
macro `ActualizarMinutaEEE`.

## Uso

```bash
python -m pip install pandas openpyxl numpy lxml          # y Edge o Chrome instalado
python eee/Code/minuta_eee.py                 # última encuesta vs la anterior
python eee/Code/minuta_eee.py --mes 2026-10   # una encuesta en particular
python eee/Code/minuta_eee.py --sin-descarga  # solo con la BASE EEE de Inputs/raw
python eee/Code/minuta_eee.py --via-excel     # descarga con Lanzador_IPC.xlsm (automático con cortafuego)
python eee/Code/minuta_eee.py --regenerar-vision   # rehace el borrador de visión
python eee/Code/minuta_eee.py --sin-presentacion   # solo HTML
```

La primera lectura de la BASE EEE toma unos segundos; queda en caché (`Inputs/raw/BASE EEE <MMAAAA>.pkl`).
