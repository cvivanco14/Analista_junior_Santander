# Proyección del IPC (modelos, nowcast, Excel y reporte)

Descarga el IPC base 2023 del INE (283 productos y 172 subclases) y las variables macro y de expectativas de la BDE,
proyecta la inflación hasta diciembre de 2027 con dos modelos y un nowcast de combustibles, los evalúa fuera de
muestra y genera un Excel autocontenido con fórmulas y un reporte HTML (formato de `Apuntes_IPC_Chile.html`).

| Carpeta | Contenido |
|---|---|
| `Code/` | `proyeccion_ipc.py`: un solo script con todo el flujo (descargas, base, modelos, nowcast, evaluación, Excel y reporte). |
| `Inputs/` | Insumos fijos: `IPC_2023_Automatizado_v2.xlsx` (historia 2018-2022 de productos y 1998-2017 de bloques), `matriz_productos.csv` (clasificación sin volátiles / volátiles), `difusion_historica.csv` y `Apuntes_IPC_Chile.html` (plantilla del reporte). |
| `Inputs/INE/` | Excel del INE (`ipc_base2023.xlsx`, `ipc_referencial_2023.xlsx`, `analiticos_base2023.xlsx`); se reemplazan en cada corrida. |
| `Inputs/BDE/` | Series de la BDE (`bde_mensual.csv`, `bde_diario.csv`, `catalogo_bde.csv`); se reemplazan en cada corrida. |
| `Inputs/Supermercados/` | Fotos diarias de precios online (Jumbo, Santa Isabel, Tottus) de 34 productos de alimentos del IPC; se acumulan y se versionan en git. |
| `Outputs/` | `Base_Proyecciones_IPC.xlsx` (libro de trabajo), `Proyeccion_IPC_completo.xlsx`, `Proyeccion_IPC_Chile_modelos.html` y `tablas/` (CSV). |

```bash
cd proyeccion_ipc/Code
python proyeccion_ipc.py                 # descarga BDE e INE, modela y genera las salidas (~2 min)
python proyeccion_ipc.py --sin-descarga  # usa lo ya descargado en Inputs/INE e Inputs/BDE (~30 s)
python proyeccion_ipc.py --sin-reporte   # sin el HTML (no requiere pandoc)
python proyeccion_ipc.py --solo-scraping # solo la foto diaria de precios de supermercados
```

En Spyder: abrir `proyeccion_ipc.py` y correr con F5. Las rutas se arman desde la ubicación del script
(`Path(__file__)`), así que funciona en cualquier computador.

## Credenciales del BCCh

Igual que en la minuta IMCE: una vez por computador y nunca dentro del script. API Key Token:

- macOS (consola de Spyder; queda en el Llavero):
  `import keyring, getpass; keyring.set_password('estudios_santander', 'BDE_TOKEN', getpass.getpass('Token BCCh: '))`
- Windows, Anaconda Prompt o cmd: `setx BDE_TOKEN "tu_token"` (PowerShell: `setx BDE_TOKEN 'tu_token'`); después cerrar y
  abrir Spyder / VS Code.

También acepta la variable `BCCH_API_token`, o usuario y clave de la API en `BCCH_USER` y `BCCH_PASS`. Si el BCCh
rechaza la credencial, el script dice de dónde la tomó y cómo corregirla, sin mostrarla.

## Libros: Base_Proyecciones_IPC.xlsx y Base_IPC.xlsx

- **`Outputs/Base_Proyecciones_IPC.xlsx`** (este proyecto) es el libro de trabajo de la proyección: las hojas de datos
  y fórmulas del IPC, la proyección central y `Resultados_Modelo_B`, `Velocidad` y `Perfil_Agregados` (copiada una vez
  desde `Base_IPC.xlsx`). Nunca se reemplaza; ver "Hojas" más abajo.
- **`Base_IPC.xlsx`** es la base de la Minuta IPC, **sin proyecciones**. `python proyeccion_ipc.py --crear-base-ipc`
  (una vez) le deja las hojas de datos y fórmulas con columnas hasta dic-2027 y borra las de proyección y la CBA;
  después la mantiene la minuta.

La carpeta de la minuta (la que tiene `Code/minuta_ipc.py`) se busca sin rutas de usuario: `MINUTA_IPC_DIR`, una
carpeta hermana, o subiendo hasta `10_Bases y Analisis/Local/IPC` (en SharePoint: la proyección en
`General/03_Personales/CV/Proyecciones IPC`). El lanzador `Lanzador_IPC.xlsm` se busca en las mismas carpetas.

## Si el cortafuego no deja correr las descargas: Lanzador_IPC.xlsm

Excel sí puede descargar, así que un libro lanzador hace las descargas y Python corre sin red. El lanzador es el
mismo de la Minuta IPC (macro `minuta_ipc/Code/LanzadorIPC.bas`, con `ActualizarMinutaIPC` y
`ActualizarProyeccionIPC`).

1. **Una vez:** libro en blanco → Alt+F11 → *Archivo* → *Importar archivo…* → `minuta_ipc/Code/LanzadorIPC.bas` →
   guardarlo como *Libro de Excel habilitado para macros* con el nombre `Lanzador_IPC.xlsm` en
   `...\General\10_Bases y Analisis\Local` (común a todas las minutas; el script lo busca en sus carpetas
   superiores y en esa ruta de OneDrive/SharePoint).
2. **Cada mes, desde VS Code o Spyder:** `python Code/proyeccion_ipc.py`. Si Python no tiene internet, el script
   abre Excel oculto con el lanzador; la macro descarga lo listado en `Inputs/descargas_macro.csv` (IPC del INE,
   series de la BDE si existen `BCCH_USER` y `BCCH_PASS`, y búsquedas de supermercados), vuelve a correr el script
   con `--desde-macro` (log en `Outputs/temporal/log_macro.txt`) y pega los resultados en `Base_Proyecciones_IPC.xlsx`. Para
   forzarlo: `--via-excel`. Requiere `pywin32` (viene con Anaconda). También se puede abrir el lanzador y correr
   `ActualizarProyeccionIPC` (o un botón asignado a esa macro).
3. **Pegado en `Base_Proyecciones_IPC.xlsx`:** se guarda un respaldo en `Outputs/respaldo/` y se pega cada hoja del
   script (fórmulas, valores y formatos desde A1; se vacían las filas que sobran). Las hojas de la minuta, las hojas
   propias y las columnas a la derecha de lo que escribe el script no se tocan.
4. Variable opcional `PYTHON_IPC`: ruta de `python.exe` para el botón, si no está en las ubicaciones habituales de
   Anaconda.

Para el nowcast de alimentos conviene descargar varias veces en el mes: cada día con descarga queda como una foto en
`Inputs/Supermercados/AAAA-MM-DD.csv` (los HTML se borran al procesarlos). La tabla de precios ENAP está escrita en el
script (`ENAP_INFORMES`): se agrega una fila por informe semanal.

## Modelos

**Proyección central = Modelo C (Carlomagno y Torres, 2020: "Uso de modelos econométricos para la proyección de
inflación en el Banco Central de Chile") con nowcast de combustibles.** Los modelos A y B quedan como referencia en
`Outputs/Proyeccion_IPC_completo.xlsx`. La minuta `Outputs/Minuta_Modelos_IPC_<mes>.pdf` (formato Santander, se
regenera en cada corrida) explica los tres y compara los principales agregados y sus errores fuera de muestra.

- **Modelo C (principal)**: las 54 series de la tabla 1 de la minuta llevadas a la canasta 2023 (`COMPONENTES_C` y
  `AGREGADOS_C` al inicio del script): 34 componentes (cada subclase pertenece a uno: pan y cereales, carnes, lácteos,
  frutas y verduras, electricidad, combustibles, vestuario, automóvil nuevo, arriendo, salud, educación, etc.), 17
  agregados (bienes y servicios SAE, alimentos, energía, servicios administrados e indexados, partición SV/volátiles...)
  y los 3 de interés (IPC, IPC SAE, IPC sin volátiles). Para cada serie y cada horizonte, una ecuación única con rezagos
  propios (1-5, 12, 13), estacionalidad, rezagos de los demás componentes y de variables macro (Imacec, desempleo,
  remuneraciones, dólar, WTI, Brent, FAO); predicción directa (un modelo por horizonte); selección
  general-a-específico al 1% (aproximación de Autometrics) y saturación de impulsos simplificada. Las series que parten
  en 2018 usan un modelo general más chico. Los candidatos se restringen por grupo económico (`GRUPOS_C`: alimentos,
  energía, bienes y servicios, cada uno con sus bloques y variables macro; servicios también con el IPC rezagado por
  indexación); los agregados amplios no se restringen. Fuera de muestra (orígenes ene-22 a sep-26) la restricción
  baja el RMSE del IPC central de 0,38 a 0,35 pp a 1 mes y de 1,88 a 1,77 pp a 12 meses. Los componentes se cuadran con las proyecciones directas del IPC SAE y de
  los alimentos (Hendry y Hubrich; la energía no se cuadra) y cada subclase toma la variación de su componente;
  gasolina, diésel y parafina quedan en el nowcast. `Base_Proyecciones_IPC.xlsx` replica exactamente el Modelo C.
- **Modelo A (referencia)**: 11 bloques de la partición SV/volátiles (Carlomagno, Fornero y Sansone), cuatro ecuaciones
  por bloque ancladas a expectativas (estacional, AR, impulsores macro y corrección de error de tendencias comunes por
  pares, Carlomagno y Espasa), combinadas por su error fuera de muestra.
- **Modelo B (referencia)**: una ecuación por cada una de las 172 subclases, anclada a expectativas, con corrección de
  error frente a su bloque cuando el test lo acepta.
- **Nowcast**: precio diario de gasolina y diésel reconstruido con los informes semanales de ENAP (tabla
  `ENAP_INFORMES` al inicio del script; agregar cada informe nuevo) y el escenario vigente (`ENAP_ESCENARIOS`).

## Hojas de Base_Proyecciones_IPC.xlsx

**Cada mes se pegan solo las hojas con datos y supuestos** (`HOJAS_MENSUALES`): `Velocidad`, `Resumen_Proyecciones`,
`Bloques`, `Proy_mm Modelo`, `Proy_mm`, `Nowcast_ENAP`, `Supermercados` y `Macro_BDE`; y se escriben celda a celda los
meses publicados de `Indices` y `Productos`.

**Lo que el script no toca:** `Proy_mm Juicio` e `Incidencias` (solo se crean si faltan; nunca se reemplazan, ni con
`--rehacer-base`), y en cualquier hoja que pegue conserva las celdas cuya fórmula apunta a la hoja `MEPCO` del usuario
(p. ej. gasolina y diésel de `Proy_mm Modelo`). Lo mismo hace la macro de `Lanzador_IPC.xlsm`.

Proyección por subclase en tres hojas (mismas columnas que `Indices`):

- `Bloques`: variación m/m del Modelo C de los 34 componentes (amarillo, editables; meses publicados = efectivo) y,
  como referencia, la proyección directa de los 17 agregados y los 3 de interés.
- `Proy_mm Modelo`: cada subclase = su componente en `Bloques` (fórmula). Gasolina y diésel enlazados a
  `Nowcast_ENAP`; parafina con la regla del INE (verde).
- `Proy_mm Juicio`: ajustes por subclase en pp de variación m/m (parte en cero). **No se reemplaza** en la
  actualización mensual: solo se pega si falta o si cambia la estructura de meses.
- `Proy_mm` = `Proy_mm Modelo` + `Proy_mm Juicio` en los meses proyectados; efectivo en los publicados.
 Los modelos A y B, y la especificación del C, quedan en `Proyeccion_IPC_completo.xlsx`. Las demás son fórmulas que se nutren de ellas: `Indices` (proyección =
índice anterior × (1 + `Proy_mm`)), `Productos`, `Agregados`, `Var_mm`, `Var_12m`, `Incidencias`, `Difusion`,
`Var_mm_subclases`, `Subclases` y `Matriz`. `Proy_mm` tiene las mismas columnas que `Indices` (2018-01 a 2027-12).
Todas las hojas se pegan solo la primera vez, si el libro no tiene la estructura vigente o con `--rehacer-base`.
El libro completo de cada corrida (con `LEEME`, `Resumen`, `Modelo_agregados`, `Evaluacion`, `Test_DM`...) queda en
`Outputs/Proyeccion_IPC_completo.xlsx`.

Detalle de las hojas (la hoja `Perfil_Agregados` del libro es propia: el script no la toca):

Hojas agregadas al estilo del Excel automatizado:

- `Resumen_Proyecciones`: var. mensual y en 12 meses 2025-2027 de las 20 clases del BCCh (IPC, sin volátiles,
  bienes y servicios SV con sus subclases, volátiles con energía, electricidad, combustibles, alimentos, FyV y resto),
  más alimentos, energía y SAE del INE; memo con el Modelo A y la EEE, y dic/dic y promedios anuales.
- `Productos`: los 283 productos con su historia y la proyección = índice del último mes × variación de su
  subclase (hoja `Indices`); la última fila recalcula el IPC desde los productos como control.

Libro autocontenido con fórmulas: `Matriz` (283 productos) → `Subclases` (pesos con SUMIF) → `Indices`
(historia + proyección = índice anterior × (1 + `Proy_mm`)) → `Agregados`, `Var_mm`, `Var_12m`, `Incidencias`,
`Difusion` y `Resumen`. Las celdas amarillas de `Bloques`, `Proy_mm Juicio` y `Nowcast_ENAP` son supuestos editables; gasolina y diésel
de nov-dic están enlazados al nowcast. Si hay LibreOffice instalado, el script deja el libro recalculado; Excel lo
recalcula al abrirlo.

## Precios de supermercados (referencia)

No entran en la proyección central (que solo usa el nowcast de combustibles); se registran en la hoja `Supermercados`.

Cada corrida (o `--solo-scraping`) guarda en `Inputs/Supermercados/AAAA-MM-DD.csv` los precios online de Jumbo,
Santa Isabel y Tottus para 34 productos de alimentos del IPC (~16% del IPC). La lista de búsquedas y filtros está en
`CANASTA_SUPER`, al inicio de la sección de supermercados del script. Con fotos en dos meses seguidos se calcula,
como el INE, un índice Jevons por producto (promedio mensual por SKU, relativo entre meses y media geométrica), que
puede reemplazar a los modelos en esos productos (`nowcast_fijos_productos(..., supermercados=True)`). Mientras no haya dos meses completos, con al menos dos fotos del mes separadas por una semana se usa el
*arrastre*: cuánto cambiaría el promedio del mes siguiente si los precios se quedaran en la última foto. Para que funcione hay que correr el scraping todos
los días. Lider (cola queue-it) y Unimarc (bloqueo anti-bots) no permiten descargas automáticas, y ODEPA tiene un
certificado TLS de una autoridad no reconocida.
