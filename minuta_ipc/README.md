# Minuta IPC

Descarga los índices del INE (canasta 2023=100), calcula los agregados con la matriz de volátiles del Banco Central
y genera, en formato Santander (autor: Gerencia de Estudios), la minuta en PDF y una presentación en PowerPoint con
los mismos resultados, los Cuadros 1 y 2 y los gráficos (sin anexos). Actualiza `Base_IPC.xlsx`.

| Carpeta | Contenido |
|---|---|
| (raíz) | `run_minuta_ipc.py`: lanzador (F5 en Spyder / VS Code). |
| `Code/` | `minuta_ipc.py` (minuta, presentación y Base_IPC), `ipc.py` (datos, cálculos y velocidad), `graficos_ipc.py` (gráficos en colores Santander), `anexo_subclases.py` (anexo), `desestacionalizacion.py` (X-13 con calendario chileno: usa el módulo común `formato/desestacionalizacion_x13.py` si lo encuentra), `cortafuego.py` (descargas vía Excel y pegado en `Base_IPC.xlsx`) y `LanzadorIPC.bas` (macro del lanzador, común con la proyección). |
| `Inputs/` | Insumos fijos: `matriz_productos.csv`, `historico_bcch_indices.csv`, `pesos_canasta_2018.csv`, `difusion_historica.csv` y `subclases_bcch_1989_2023.csv` (este último, solo para el anexo). |
| `Inputs/INE/` | Excel descargados del INE (`ipc-base-2023.xlsx`, `ipc-referencial-2023.xlsx`); se reemplazan en cada corrida. |
| `Outputs/` | `Minuta_IPC_<mes>_<año>.pdf`, `Presentación_IPC_<mes>_<año>.pptx` (y `.pdf`) del mes, `Base_IPC.xlsx`, `IPC_Base_Subclases.xlsx` (datos del anexo) y `figuras/`. Como en la Minuta IMCE, las minutas y presentaciones anteriores pasan a `Outputs/<año>/` con la fecha al inicio del nombre (`AAAAMMDD_...`). |

**Lanzador:** `run_minuta_ipc.py` (junto a `Code`, `Inputs` y `Outputs`): abrirlo en Spyder o VS Code y presionar
F5 / Run. Las opciones van al inicio del archivo (`SIN_DESCARGA`, `MES`, `SIN_ANEXO`, `SIN_PRESENTACION`, `SIN_X13`,
`VIA_EXCEL`). También se puede correr el script directamente:

```bash
cd minuta_ipc/Code
python minuta_ipc.py                 # descarga del INE y genera la minuta del último mes
python minuta_ipc.py --sin-descarga  # usa los Excel ya guardados en Inputs/INE/
python minuta_ipc.py --mes 2026-07   # minuta de un mes anterior
python minuta_ipc.py --sin-anexo     # sin el anexo de subclases en el PDF (más rápido)
python minuta_ipc.py --sin-presentacion  # sin el PowerPoint
python minuta_ipc.py --via-excel     # cortafuego: Excel descarga (automático si Python no tiene internet)
```

- Las rutas se arman desde la ubicación del script (`Path(__file__)`): funciona en cualquier
  computador y también con F5 en Spyder / VS Code.
- Antes de cada minuta, completar `EXPECTATIVAS` (y `COMENTARIO` si corresponde) al inicio de
  `minuta_ipc.py`.
- Si falta algún insumo en `Inputs/`, el script lo avisa con la lista de archivos.
- **Principales resultados.** Parten con dos bullets al estilo de un flash: (1) el dato del mes frente a las
  expectativas y su efecto en la inflación anual, con la mayor incidencia del mes; (2) la tendencia: la velocidad del
  IPC sin volátiles frente a la meta de 3% y por componentes. `VISION` (al inicio del script) agrega al segundo la
  lectura de la Gerencia (proyección de fin de año, TPM...). Ya no se incluye la Canasta Básica de Alimentos.
- **Velocidad (Gráfico 6).** Como el Banco Central en el IPoM: se desestacionalizan por separado los índices de bienes
  SV y servicios SV (STL robusto sobre el logaritmo), se agregan con sus ponderaciones de la canasta 2023 para obtener
  el IPC SV desestacionalizado. La velocidad es la variación del promedio de los últimos 3 meses respecto de los 3
  anteriores, anualizada: ((PROMEDIO(I_t-2..I_t) / PROMEDIO(I_t-5..I_t-3))^4 − 1) × 100. En la hoja `Velocidad` de
  `Base_IPC.xlsx` (desde ene-2014) la velocidad y la var. m/m quedan como fórmulas sobre los índices desestacionalizados.
- **Presentación.** Usa `formato_graficos.py` (carpeta `formato/` del repositorio o `00_Administrativos\Manual de
  Estilo` en SharePoint; variable `FORMATO_GRAFICOS_DIR` para otra ruta): portada, principales resultados, Cuadros 1 y
  2 como tablas nativas y los gráficos, dos por lámina.
- **`Base_IPC.xlsx`** es la base de datos del IPC, **sin proyecciones** (esas están en
  `proyeccion_ipc/Outputs/Base_Proyecciones_IPC.xlsx`). No se reescribe:
  - la minuta pega las hojas `Cuadro 1`, `Cuadro 2` (como en el PDF) y `Velocidad` (índices desestacionalizados y
    velocidad), completas desde A1;
  - escribe los índices publicados de los últimos 12 meses en `Indices` (172 subclases) y `Productos` (283 productos),
    solo en esas celdas (mes en la fila 1, código en la columna A);
  - las hojas de fórmulas (`Agregados`, `Var_mm`, `Var_12m`, `Var_mm_subclases`, `Incidencias`, `Difusion`,
    `Subclases`, `Matriz`) tienen columnas hasta dic-2027 y quedan en blanco mientras el mes no tenga datos: al
    escribir un mes nuevo, se calculan solas. Esa estructura se creó una vez con
    `python proyeccion_ipc.py --crear-base-ipc`;
  - pega `Indices_SA`: los índices por subclase desestacionalizados con **X-13ARIMA-SEATS** y calendario chileno
    (mismo diseño que `Indices`; `desestacionalizacion.py`), y `Agregados_SA`: las fórmulas de `Agregados` apuntando
    a `Indices_SA`, con los ponderadores de `Subclases`. Se reestiman cada mes (~3 minutos; `--sin-x13` lo omite);
  - las demás hojas (por ejemplo, `Perfil_Agregados`) no se tocan.
- **X-13ARIMA-SEATS** (Census Bureau): por subclase, logaritmo, ARIMA automático, outliers y dos regresores de
  calendario chileno (días hábiles lunes a viernes sin feriados de Chile, y Semana Santa), ambos como desvío del
  promedio del mes calendario. Si una subclase no converge, se reintenta con especificaciones más simples (solo
  outliers AO, sin calendario, sin outliers). **Instalar una vez** el ejecutable: `python -m pip install x13binary`
  (o dejar `x13as.exe` / `x13as_html.exe` en `Inputs/X13/`, o definir la variable `X13PATH`). Sin él, la minuta avisa
  y no actualiza esas dos hojas. Feriados: paquete `holidays` si está instalado; si no, tabla de feriados legales.
- `IPC_Base_Subclases.xlsx` trae los datos de los cuatro gráficos del anexo para las 172 subclases
  (una columna por subclase, en el orden del IPC): `Resumen` (peso, m/m, incidencia, a/a y
  clasificación analítica del mes), `Perfil prom 2013-19` y `Perfil de 2013-19` (promedio y desviación
  estándar por mes calendario), `Perfil <año>` de los últimos años, `Var m-m` y `Var a-a` de los
  últimos 5 años e `Índice 2023=100` desde 2010. Con `--sin-anexo` no se genera.

## Cortafuego: Lanzador_IPC.xlsm

Si Python no tiene internet, la descarga la hace Excel con un libro lanzador (el mismo para la minuta y la proyección):

1. **Una vez:** libro en blanco → Alt+F11 → *Archivo* → *Importar archivo…* → `Code/LanzadorIPC.bas` → guardarlo
   como *Libro de Excel habilitado para macros* con el nombre `Lanzador_IPC.xlsm` en
   `...\General\10_Bases y Analisis\Local` (común a todas las minutas; el script lo busca en sus carpetas superiores
   y en esa ruta de OneDrive/SharePoint).
2. **Cada mes:** `python minuta_ipc.py` desde VS Code o Spyder. Si no hay internet, el script abre Excel oculto con
   el lanzador; la macro descarga lo listado en `Inputs/descargas_macro.csv`, vuelve a correr el script con
   `--desde-macro` (log en `Outputs/temporal/log_macro.txt`) y pega las hojas en `Base_IPC.xlsx`. Requiere `pywin32`
   (viene con Anaconda). También se puede abrir el lanzador y correr `ActualizarMinutaIPC` (o un botón con esa macro).
