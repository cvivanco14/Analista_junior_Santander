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
| `Outputs/` | `Proyeccion_IPC_Chile_modelos.html` y `tablas/` (CSV). El Excel se pega en `minuta_ipc/Outputs/Base_IPC.xlsx`, compartido con la Minuta IPC. |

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

## Dónde está Base_IPC.xlsx

El libro de trabajo es `Outputs/Base_IPC.xlsx` de la carpeta de la Minuta IPC (la que tiene `Code/minuta_ipc.py`).
El script la busca sin rutas de usuario, en este orden:

1. la variable de entorno `MINUTA_IPC_DIR`, si existe;
2. una carpeta hermana de la proyección (`minuta_ipc`, `IPC` u otro nombre);
3. subiendo desde la carpeta de la proyección, `10_Bases y Analisis/Local/IPC` (en SharePoint: la proyección en
   `General/03_Personales/CV/Proyecciones IPC` y la minuta en `General/10_Bases y Analisis/Local/IPC`).

El lanzador `Lanzador_IPC.xlsm` se busca en las mismas carpetas. Al inicio de cada corrida el script muestra qué
`Base_IPC.xlsx` va a usar. `BASE_IPC` fija directamente la ruta del libro.

## Si el cortafuego no deja correr las descargas: Lanzador_IPC.xlsm

Excel sí puede descargar, así que un libro lanzador hace las descargas y Python corre sin red. El lanzador es el
mismo de la Minuta IPC (macro `minuta_ipc/Code/LanzadorIPC.bas`, con `ActualizarMinutaIPC` y
`ActualizarProyeccionIPC`).

1. **Una vez:** libro en blanco → Alt+F11 → *Archivo* → *Importar archivo…* → `minuta_ipc/Code/LanzadorIPC.bas` →
   guardarlo como *Libro de Excel habilitado para macros* con el nombre `Lanzador_IPC.xlsm` en la carpeta que
   contiene `minuta_ipc` y `proyeccion_ipc` (o dentro de una de ellas).
2. **Cada mes, desde VS Code o Spyder:** `python Code/proyeccion_ipc.py`. Si Python no tiene internet, el script
   abre Excel oculto con el lanzador; la macro descarga lo listado en `Inputs/descargas_macro.csv` (IPC del INE,
   series de la BDE si existen `BCCH_USER` y `BCCH_PASS`, y búsquedas de supermercados), vuelve a correr el script
   con `--desde-macro` (log en `Outputs/temporal/log_macro.txt`) y pega los resultados en `Base_IPC.xlsx`. Para
   forzarlo: `--via-excel`. Requiere `pywin32` (viene con Anaconda). También se puede abrir el lanzador y correr
   `ActualizarProyeccionIPC` (o un botón asignado a esa macro).
3. **Pegado en `Base_IPC.xlsx`:** se guarda un respaldo en `minuta_ipc/Outputs/respaldo/` y se pega cada hoja del
   script (fórmulas, valores y formatos desde A1; se vacían las filas que sobran). Las hojas de la minuta, las hojas
   propias y las columnas a la derecha de lo que escribe el script no se tocan. Si `Base_IPC.xlsx` no existe pero sí
   el libro antiguo `Outputs/IPC_Chile_Proyecciones.xlsx`, se parte de este (con sus hojas propias).
4. Variable opcional `PYTHON_IPC`: ruta de `python.exe` para el botón, si no está en las ubicaciones habituales de
   Anaconda.

Para el nowcast de alimentos conviene descargar varias veces en el mes: cada día con descarga queda como una foto en
`Inputs/Supermercados/AAAA-MM-DD.csv` (los HTML se borran al procesarlos). La tabla de precios ENAP está escrita en el
script (`ENAP_INFORMES`): se agrega una fila por informe semanal.

## Modelos

**Proyección central = Modelo A con nowcast de combustibles.** Se reparte entre las 172 subclases (variación relativa
del Modelo B dentro de cada bloque más una constante por bloque, con gasolina, diésel y parafina fijas en su nowcast),
de modo que los agregados de `Base_IPC.xlsx` replican exactamente el Modelo A.

- **Modelo A (agregados, central)**: 11 bloques de la partición sin volátiles / volátiles
  (Carlomagno, Fornero y Sansone), con cuatro ecuaciones por bloque ancladas a las expectativas: estacional, AR, con
  impulsores macro, y con corrección de error frente a las tendencias comunes detectadas por pares (Carlomagno y
  Espasa). Se combinan por el error fuera de muestra.
- **Modelo B (subclases)**: una ecuación por cada una de las 172 subclases, con corrección de error frente a su bloque
  cuando el test lo acepta. Da la dinámica relativa entre subclases y sirve de referencia.
- **Nowcast**: precio diario de gasolina y diésel reconstruido con los informes semanales de ENAP (tabla
  `ENAP_INFORMES` al inicio del script; agregar cada informe nuevo) y el escenario vigente (`ENAP_ESCENARIOS`): techo legal de la Ley 21.857 hasta el 7-abr-2027.

## Hojas de la proyección en `Base_IPC.xlsx`

**Cada mes la proyección pega en `Base_IPC.xlsx` solo las hojas con datos y supuestos** (lista `HOJAS_MENSUALES`):
`Resumen_Proyecciones`, `Proy_mm`, `Nowcast_ENAP`, `Supermercados` y `Macro_BDE`. Las demás son fórmulas que se
nutren de ellas: `Indices` (proyección = índice anterior × (1 + `Proy_mm`)), `Productos` (índice anterior × variación de
su subclase), `Agregados`, `Var_mm`, `Var_12m`, `Incidencias`, `Difusion`, `Var_mm_subclases`, `Subclases` y `Matriz`.
Para que no dependan del mes, `Proy_mm` tiene las mismas columnas que `Indices` (2018-01 a 2027-12): en los meses
publicados trae la variación efectiva y en los proyectados el supuesto; el último IPC efectivo está bajo la tabla de
`Proy_mm`. Los meses publicados de `Indices` y `Productos` los escribe la Minuta IPC el día 8.

Todas las hojas de fórmulas (`HOJAS_BASE`) se pegan solo la primera vez, si `Base_IPC.xlsx` no tiene la estructura
vigente (el script lo revisa solo) o con `python proyeccion_ipc.py --rehacer-base` (p. ej. al extender el horizonte).
El libro completo de cada corrida (con `LEEME`, `Resumen`, `Modelo_agregados`, `Incidencias_bloques_A`, `Evaluacion`,
`Test_DM` y `Fuentes`) queda en `Outputs/Proyeccion_IPC_completo.xlsx`.

Detalle de las hojas (la hoja `Perfil_Agregados` del libro es propia: el script no la toca):

Hojas agregadas al estilo del Excel automatizado:

- `Resumen_Proyecciones`: var. mensual y en 12 meses 2025-2027 de las 20 clases del BCCh (IPC, sin volátiles,
  bienes y servicios SV con sus subclases, volátiles con energía, electricidad, combustibles, alimentos, FyV y resto),
  más alimentos, energía y SAE del INE; memo con el Modelo A y la EEE, y dic/dic y promedios anuales.
- `Productos`: los 283 productos con su historia y la proyección = índice del último mes × variación de su
  subclase (hoja `Indices`); la última fila recalcula el IPC desde los productos como control.

Libro autocontenido con fórmulas: `Matriz` (283 productos) → `Subclases` (pesos con SUMIF) → `Indices`
(historia + proyección = índice anterior × (1 + `Proy_mm`)) → `Agregados`, `Var_mm`, `Var_12m`, `Incidencias`,
`Difusion` y `Resumen`. Las celdas amarillas de `Proy_mm` y `Nowcast_ENAP` son supuestos editables; gasolina y diésel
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
