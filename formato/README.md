# Formato de gráficos Santander

`formato_graficos.py` es el módulo común de datos y formato de la Gerencia de Estudios. Lo usan
el [chartpack de Expectativas](../chartpack_expectativas/), la [Minuta IMCE](../imce/) y la
[Minuta de Remuneraciones](../remuneraciones/).

**Esta carpeta guarda la versión vigente.** En SharePoint debe haber una copia idéntica en
`Estudios - Documentos\General\00_Administrativos\Manual de Estilo\formato_graficos.py`: cada vez que
cambie aquí, reemplazar esa copia (y borrar las copias antiguas, por ejemplo en `Administrativos\`).
La constante `VERSION` indica la fecha de la versión; `build_chartpack.py` la muestra al partir
(`Formato: <ruta> (versión ...)`), así se ve qué copia se está usando.

Contenido:

- Datos: API BDE del BCCh (`bde`, `buscar_bde`), FRED, FMI (WEO) y GSCPI de la Fed de Nueva York.
  Acceso al BDE con API token (`BDE_TOKEN`) o con usuario y clave (`BDE_USER` y `BDE_PASS`); ver el
  docstring del módulo y el README principal para guardarlos en Windows (VS Code) o macOS.
- Transformaciones explícitas que devuelven su nota metodológica (`var_anual`, `media_movil`,
  `base100`, `promedio`).
- Gráficos de líneas nativos y editables (`agregar_grafico`, `grafico_lineas`): líneas de 2,25 pt
  mensuales y 1,75 pt diarias, fechas horizontales, números sin ceros sobrantes, último dato
  etiquetado (con el día en series diarias), descriptor de la serie en 11, nota y fuente en
  Santander Text Light 9, eje derecho, columnas, leyenda automática (`leyenda="auto"`) y rótulos
  "▲ optimista / ▼ pesimista" para índices de difusión (`zonas=`).
- Barras nativas (`agregar_barras`) con el formato de la plantilla y `PALETA_BARRAS`.
- Presentación con la plantilla de la minuta de Estudios: `nueva_presentacion`, `portada`, `lamina`,
  `pie` y `exportar_pdf`.

Para usarlo desde otra carpeta del repositorio (los scripts ya lo buscan solos):

```python
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "formato"))
import formato_graficos as fg
```

## Desestacionalización: `desestacionalizacion_x13.py` y `Calendario_Chile.xlsx`

Módulo común para desestacionalizar con **X-13ARIMA-SEATS y calendario chileno**. Toda minuta que
desestacionalice lo usa (no se copia el código en la minuta): hoy la Minuta ENE (tasas de participación y de
ocupación, trimestre móvil) y la Minuta IPC (índices por subclase; si no lo encuentra, usa su código local, con
el mismo resultado). Va en la misma carpeta que `formato_graficos.py`; en SharePoint, copiar
`desestacionalizacion_x13.py` y `Calendario_Chile.xlsx` a `00_Administrativos\Manual de Estilo`.

```python
import desestacionalizacion_x13 as dx
sa, metodo = dx.desestacionalizar(serie)                         # mensual (DatetimeIndex o PeriodIndex)
sa, metodo = dx.desestacionalizar(serie, trimestre_movil=True)   # trimestres móviles (ENE)
df_sa, metodos = dx.desestacionalizar_df(df, transform="log")    # varias series en paralelo
```

- **Especificación**: transformación (`auto`, `log` o `none`), ARIMA automático (máx. (2,1)(1,1)), outliers
  AO/LS/TC, regresores de calendario (con `aictest`: X-13 los deja solo si mejoran el modelo) y tabla d11.
  Si no converge, se reintenta con menos (`intentos`).
- **Regresores** (`variables`, por defecto `dias_hab`, `s_santa`, `d_sept`, `d_esc`): desvío del promedio de su
  mes calendario; en trimestre móvil, suma de los 3 meses.
- **`Calendario_Chile.xlsx`** (se crea solo, 2000-2028, y se amplía si faltan años):
  - `Calendario`: una fila por mes (`AAAA MM`) con `lun`..`dom` (días de cada tipo), `lun_f`..`sab_f` (feriados
    que caen ese día), `dias_hab` (lunes a viernes menos feriados), `d_sept` (1 si en septiembre hay un feriado de
    Fiestas Patrias además del 18 y 19), `d_esc` (columna manual, 0 por defecto; se conserva) y `s_santa`
    (proporción de los 8 días previos a Pascua en el mes). Los conteos son fórmulas sobre `Feriados`.
  - `Feriados`: fecha, día y nombre (paquete `holidays`). Puedes agregar feriados especiales en filas nuevas:
    Excel recalcula y Python los usa en la corrida siguiente.
- **X-13**: variable `X13PATH`, carpeta `X13\` (en las carpetas que pase la minuta, p. ej. su `Inputs`, o junto
  al módulo) o el paquete `x13binary` (`python -m pip install x13binary`).

