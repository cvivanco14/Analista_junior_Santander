# Minuta EOF

Minuta de la Encuesta de Operadores Financieros (EOF) del Banco Central: compara la **última encuesta
publicada con la anterior**, sea Pre o Post RPM. Usa las planillas "EOF RESULTADOS Pre/Post RPM" de
https://www.bcentral.cl/areas/encuestas-economicas (la EOF no publica microdatos, sino medianas, deciles y número de
respuestas por nivel).

- **Presentación formato Santander** (`Presentación_EOF_<Pre|Post>_RPM_<mes>_<año>.pptx` y `.pdf`, gráficos nativos editables, autor
  Gerencia de Estudios): visión, principales resultados, TPM por reunión y a 12 y 24 meses, TPM efectiva vs esperada,
  lectura del último comunicado (sesgo), inflación (historia, distribuciones, umbrales, IPC mensual), renta fija, tipo de
  cambio, factores, historia de la reacción a cada reunión (Post menos Pre) y anexo.
- **HTML** (`Minuta_EOF_<AAAA-MM>_<Pre|Post>.html`) con la visión al inicio y pestañas por tema.
- **Excel** (`Datos_EOF_<AAAA-MM>_<Pre|Post>.xlsx`) con fórmulas: comparación, distribuciones, reacción Post menos Pre de cada
  reunión, medianas históricas, umbrales del IPC a 24 meses y TPM.

**Qué se compara.** Al salir una Pre RPM, se compara con la Post RPM de la reunión previa; al salir una Post RPM, con la
Pre RPM de la misma reunión. La minuta pasa sola a la encuesta más nueva.

**Texto de visión.** `Code/vision_eof.py` escribe un borrador en `Inputs/vision_<AAAA-MM>_<Pre|Post>.txt` la primera vez. Ese
archivo manda: editarlo y volver a correr. `--regenerar-vision` lo reescribe desde los datos (se pierde lo editado).

| Carpeta | Contenido |
|---|---|
| (raíz) | `run_minuta_eof.py`: lanzador (F5 en Spyder / VS Code). `run_descarga_eof.py`: descarga por el navegador (cortafuego). |
| `Code/` | `datos_eof.py` (descarga y lectura), `vision_eof.py` (texto), `presentacion_eof.py` (PPTX/PDF), `minuta_eof.py` (corre todo: HTML, Excel y presentación), `cortafuego_eof.py` y `minuta_eof.css`. |
| `Inputs/` | `historia_*.csv` (todas las encuestas ya leídas), `tpm_efectiva.csv`, `vision_*.txt` y `raw/` (planillas; no se sube a GitHub). |
| `Outputs/` | Presentación, HTML y Excel. |

## Datos

- **Fechas alineadas.** "Próxima RPM" y "mes actual" cambian de fecha de una encuesta a otra: la TPM se compara por
  fecha de reunión y el IPC mensual por mes. Lo que solo pregunta una de las dos queda con "–".
- **El cambio entre una Pre y su Post no es solo efecto de la reunión**: recoge también los datos conocidos entre ambas (por
  ejemplo, un IPC).
- **Compensación inflacionaria**: diferencia entre las medianas de BTP y BTU del mismo plazo; es una aproximación.
- **Historia**: Pre y Post desde febrero de 2018 (antes la encuesta era quincenal; solo medianas). El sesgo del
  comunicado existe desde octubre de 2021.
- **Control**: las medianas de las planillas calzan con la hoja de evolución del BCCh en las 2.302 cifras comparadas.
  Falta la planilla Post RPM de diciembre de 2021, que no está en el sitio del BCCh.
- **Octubre de 2026**: en la Pre y en la Post RPM, las respuestas de tipo de cambio a 28 días son idénticas a las de 7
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
python eof/Code/minuta_eof.py                          # última encuesta vs la anterior
python eof/Code/minuta_eof.py --encuesta 2026-10-Post  # una encuesta vs la que la precede
python eof/Code/minuta_eof.py --sin-descarga           # solo con lo que ya está en Inputs
python eof/Code/minuta_eof.py --regenerar-vision       # rehace el borrador de visión
python eof/Code/minuta_eof.py --sin-presentacion       # solo HTML y Excel
python eof/Code/minuta_eof.py --via-excel              # la TPM se baja con Lanzador_IPC.xlsm
```
