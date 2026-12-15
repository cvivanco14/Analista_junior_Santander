# Minuta ENE (Encuesta Nacional de Empleo, INE)

Descarga del INE los cuadros de la ENE (series vigentes) y arma, en `Outputs/`, todo lo necesario para el
flash de empleo: minuta PDF, presentación PPTX/PDF (formato Santander, autor Gerencia de Estudios), bullets
del flash y el Excel de trabajo `Base_ENE.xlsx` (datos + fórmulas).

| Carpeta / archivo | Contenido |
|---|---|
| `run_minuta_ene.py` | Lanzador (F5 en Spyder): corre `Code/minuta_ene.py`. Arriba: `EXPECTATIVA`, `SIN_DESCARGA`, `VIA_EXCEL`. |
| `Code/datos_ene.py` | URLs del INE, descarga y lectura de los tabulados (una hoja por tema, columnas con nombre claro). |
| `Code/base_ene.py` | Arma `Base_ENE.xlsx`: hojas de datos y hojas de cálculo con fórmulas de Excel. |
| `Code/desestacionalizacion_ene.py` | X-13ARIMA-SEATS con calendario chileno de las tasas de participación y de ocupación (hoja SA, desde la columna R) y `Inputs/Calendario_Chile.xlsx`. |
| `Code/minuta_ene.py` | Textos, flash, cuadros, figuras, documento, presentación, respaldos y cortafuego. |
| `Inputs/` | Archivos del INE (`*.xlsx`), `descargas_macro.csv` (cortafuego), `vision_flash.txt` y `Figuras/`. |
| `Outputs/` | `Minuta_ENE_<trim>_<año>.pdf`, `Presentación_ENE_<trim>_<año>.pptx/.pdf/_datos.xlsx`, `Flash_ENE_<trim>_<año>.txt` y `Base_ENE.xlsx`. Al correr, los anteriores pasan a `Outputs/<año>/` con la fecha al inicio del nombre (`AAAAMMDD_...`). |

```bash
python ene/run_minuta_ene.py                              # descarga y arma todo
python ene/Code/minuta_ene.py --sin-descarga              # con lo que ya está en Inputs
python ene/Code/minuta_ene.py --expectativa 8.9           # compara la tasa con lo esperado por el mercado
python ene/Code/minuta_ene.py --via-excel                 # cortafuego: descarga con Excel
```

## Datos del INE (a `Inputs/`)

| Archivo | Hoja de `Base_ENE.xlsx` |
|---|---|
| `indicadores_principales.xlsx` | `Indicadores`: PET, FT, ocupados, desocupados, tasas (total, hombres, mujeres) |
| `ajuste_estacional.xlsx` | `SA`: tasa de desocupación, FT, ocupados y desocupados desestacionalizados (total, H, M); desde la columna R, tasas de participación y de ocupación desestacionalizadas por la minuta (X-13) |
| `categoria_cise.xlsx` / `categoria_ciso.xlsx` | `Categoria` / `Categoria_CISO`: categoría ocupacional (CISE-93 desde 2010; CISE-18 desde 2020) |
| `rama.xlsx` | `Rama`: ocupados por rama (CIIU, 22 sectores) |
| `informalidad_tasas.xlsx` | `Informalidad`: tasa de informalidad, formales e informales |
| `horas.xlsx` | `Horas`: horas efectivas y habituales |
| `ocupados_ausentes.xlsx` | `Ausentes`: ocupados ausentes |
| `complementarios.xlsx` | `Complementarios`: subocupación horaria, fuerza de trabajo potencial y tasas combinadas (SU1-SU4) |
| `comparacion_ene_rraa.xlsx` | `Cotizantes`: cotizantes dependientes ENE (con intervalo de confianza) vs Superintendencia de Pensiones |

Las URLs están en `URLS` de `datos_ene.py` (si el INE cambia el parámetro `sfvrsn`, se reintenta sin él).
Cada trimestre móvil se fecha con su **último mes** (ago-oct 2026 → 2026-10-01).

## `Base_ENE.xlsx`

- **Hojas de datos** (una fila por trimestre móvil desde 2010; columna A = fecha, B = trimestre).
- **Calculos**: variaciones a/a y t/t (fórmulas), tasas en pp, participación vs mismo trimestre de 2019,
  diferencia de ocupados SA con dic-feb 2020, % de ausentes, SP − ENE y si la SP cae dentro del IC.
- **Rama_aa** y **Categoria_aa**: diferencia a/a (miles), variación % e incidencia (pp) por sector y categoría
  (incluye "Servicios (agregado)" e "Independientes y servicio doméstico").
- **Estacional**: diferencia t/t por mes calendario y año, con mín., máx. y promedio 2010-2019 (formalidad 2017-2019),
  la base de los gráficos estacionales.
- **Resumen**: elige el trimestre en `C1` y se recalculan Cuadro 1, Cuadro 2 y el ranking de sectores (fórmulas).
- **Léeme**: fuentes y descripción de cada hoja.

**Qué hojas escribe el script**: solo las suyas **sin color de pestaña**, y nunca `Calculos` (la editas tú;
lista `HOJAS_PROPIAS` en `minuta_ene.py`). Si le pones color a una pestaña (p. ej. `Resumen`, `Perfiles`,
`Gráficos`), el script no la toca; las hojas de cálculo que borres no se vuelven a crear (las de datos sí).
Lo mismo con el cortafuego: la macro solo pega las hojas permitidas.

**Tasas de participación y de ocupación SA (hoja `SA`, columnas R y S)**: el INE no las publica
desestacionalizadas; la minuta las ajusta con X-13ARIMA-SEATS (`desestacionalizacion_ene.py`): transformación y
ARIMA automáticos, outliers AO/LS/TC y regresores de calendario chileno del trimestre móvil (días hábiles y
Semana Santa, desviados de su promedio mensual; X-13 los deja si mejoran el modelo). El mismo procedimiento
aplicado a la tasa de desocupación reproduce la serie SA del INE con diferencias de a lo más 0,17 pp. Los
feriados y días hábiles por mes (2009-2028) están en `Inputs/Calendario_Chile.xlsx` (hoja `Feriados`, editable:
agrega feriados especiales y se usan en la corrida siguiente; `Dias_habiles` con fórmulas DIAS.LAB). X-13 se
busca en `X13PATH`, `Inputs/X13/` (o el de `minuta_ipc/Inputs/X13/`) y el paquete `x13binary`.

El script reescribe solo sus hojas y columnas: tus hojas propias (gráficos internos) y lo que agregues a la
derecha se conservan. Si el libro tiene gráficos guardados por Excel, se actualiza con Excel (xlwings).

## Minuta y presentación

- Título: tasa de desocupación SA y su cambio t/t. Fecha y autor.
- **Principales resultados** (9 bullets): empleo a/a y t/t (SA), recuperación vs prepandemia, desocupación SA y
  desocupados, participación vs 2019, sectores y categorías que más crean/destruyen empleo, informalidad,
  horas y cotizantes SP vs ENE.
- **Cuadro 1** (tasas, FT, informalidad y horas) y **Cuadro 2** (ocupados por sexo, categoría y formalidad):
  2019, últimos 4 años, trimestre anterior, var. a/a y t/t.
- **30 figuras**: mercado laboral, informalidad, cotizantes (con IC), horas, variación anual por sector y
  categoría, sectores (industria, comercio, construcción, servicios, agricultura, alojamiento) y gráficos
  estacionales por categoría y formalidad. En la presentación son gráficos nativos (editables).
- **Glosario**.

## Flash de empleo

`Outputs/Flash_ENE_<trim>_<año>.txt` (y la lámina 2): tasa de desocupación vs expectativa (`EXPECTATIVA` en
`run_minuta_ene.py`) y vs hace un año, SA t/t; ocupados, FT y participación; sectores y categorías; informalidad.
Si escribes un texto en `Inputs/vision_flash.txt` (líneas sin `#`), se agrega como último bullet.

## Cortafuego

Como en las demás minutas: si Python no tiene internet y está `Lanzador_IPC.xlsm` (común a todas las minutas, en
`...\General\10_Bases y Analisis\Local`; se busca en la carpeta del proyecto y sus superiores, en carpetas hermanas
y en esa ruta de OneDrive), el script lo abre en un Excel oculto: Excel descarga lo listado en
`Inputs/descargas_macro.csv`, corre `minuta_ene.py --desde-macro` y pega las hojas en `Base_ENE.xlsx`
(sin respaldo). También se puede correr la macro `ActualizarMinutaENE` desde el lanzador. Tras actualizar
`minuta_ipc/Code/LanzadorIPC.bas`, vuelve a importarlo en `Lanzador_IPC.xlsm` (Alt+F11 > Archivo > Importar).
