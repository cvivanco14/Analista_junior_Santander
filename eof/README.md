# Minuta EOF

Minuta de la Encuesta de Operadores Financieros (EOF) del Banco Central: compara la encuesta **Pre RPM** con la
**Post RPM** de la misma reunión. Usa las planillas "EOF RESULTADOS Pre/Post RPM" de
https://www.bcentral.cl/areas/encuestas-economicas (la EOF no publica microdatos, sino medianas, deciles y número de
respuestas por nivel).

- **Presentación formato Santander** (`Presentación_EOF_<mes>_<año>.pptx` y `.pdf`, gráficos nativos editables, autor
  Gerencia de Estudios): visión, principales resultados, lectura del comunicado (sesgo), TPM por reunión y a 12 y 24
  meses, TPM efectiva vs esperada, inflación (historia, distribuciones, umbrales, IPC mensual), renta fija, tipo de
  cambio, factores, reacción a cada reunión, encuesta más reciente y anexo.
- **HTML** (`Minuta_EOF_<AAAA-MM>.html`) con la visión al inicio y pestañas por tema.
- **Excel** (`Datos_EOF_<AAAA-MM>.xlsx`) con fórmulas: comparación, distribuciones, reacción Post menos Pre de cada
  reunión, medianas históricas, umbrales del IPC a 24 meses y TPM.

**Qué reunión se compara.** La última con las dos encuestas publicadas. Si ya salió la Pre RPM siguiente, se agrega
como columna y lámina aparte; cuando se publique su Post RPM, la minuta pasa sola a esa reunión.

**Texto de visión.** `Code/vision_eof.py` escribe un borrador en `Inputs/vision_<AAAA-MM>.txt` la primera vez. Ese
archivo manda: editarlo y volver a correr. `--regenerar-vision` lo reescribe desde los datos (se pierde lo editado).

| Carpeta | Contenido |
|---|---|
| (raíz) | `run_minuta_eof.py`: lanzador (F5 en Spyder / VS Code). `run_descarga_eof.py`: descarga por el navegador (cortafuego). |
| `Code/` | `datos_eof.py` (descarga y lectura), `vision_eof.py` (texto), `presentacion_eof.py` (PPTX/PDF), `minuta_eof.py` (corre todo: HTML, Excel y presentación), `cortafuego_eof.py` y `minuta_eof.css`. |
| `Inputs/` | `historia_*.csv` (todas las encuestas ya leídas), `tpm_efectiva.csv`, `vision_AAAA-MM.txt` y `raw/` (planillas; no se sube a GitHub). |
| `Outputs/` | Presentación, HTML y Excel. |

## Datos

- **Fechas alineadas.** "Próxima RPM" y "mes actual" no son lo mismo en la Pre y en la Post: la TPM se compara por
  fecha de reunión y el IPC mensual por mes. Lo que solo pregunta una de las dos queda con "–".
- **El cambio Post menos Pre no es solo efecto de la reunión**: recoge también los datos conocidos entre ambas (por
  ejemplo, un IPC).
- **Compensación inflacionaria**: diferencia entre las medianas de BTP y BTU del mismo plazo; es una aproximación.
- **Historia**: Pre y Post desde febrero de 2018 (antes la encuesta era quincenal; solo medianas). El sesgo del
  comunicado existe desde octubre de 2021.
- **Control**: las medianas de las planillas calzan con la hoja de evolución del BCCh en las 2.302 cifras comparadas.
  Falta la planilla Post RPM de diciembre de 2021, que no está en el sitio del BCCh.
- **Octubre de 2026**: en la Pre y en la Post, las respuestas de tipo de cambio a 28 días son idénticas a las de 7
  días. No ocurre en ninguna otra encuesta desde 2018; la minuta lo advierte.

## Cortafuego (Python sin internet)

1. Planillas: correr `run_descarga_eof.py` (F5), hacer clic en la planilla en la página del BCCh y esperar; el script la
   recoge de Descargas. También sirve bajarla a mano: `run_minuta_eof.py` siempre revisa Descargas.
2. TPM: se baja con Excel oculto y `Lanzador_IPC.xlsm`, la macro común a todas las minutas. Se busca en la carpeta del
   proyecto, sus superiores, carpetas hermanas y `General\10_Bases y Analisis\Local`.
3. Si nada resulta, se usa lo guardado en `Inputs/`.

## Uso

```bash
python -m pip install -r requirements.txt
python eof/Code/minuta_eof.py                      # última reunión con Pre y Post
python eof/Code/minuta_eof.py --rpm 2026-09        # una reunión en particular
python eof/Code/minuta_eof.py --sin-descarga       # solo con lo que ya está en Inputs
python eof/Code/minuta_eof.py --regenerar-vision   # rehace el borrador de visión
python eof/Code/minuta_eof.py --sin-presentacion   # solo HTML y Excel
python eof/Code/minuta_eof.py --via-excel          # la TPM se baja con Lanzador_IPC.xlsm
```
