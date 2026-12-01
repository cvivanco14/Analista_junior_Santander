# Minuta IPC

Descarga los índices del INE (canasta 2023=100), calcula los agregados con la matriz de volátiles
del Banco Central y genera la minuta en PDF (destacados, cuadros, gráficos, difusión, CBA y anexo
de 172 subclases).

| Carpeta | Contenido |
|---|---|
| `Code/` | `minuta_ipc.py` (arma la minuta), `ipc.py` (datos y cálculos), `graficos_ipc.py` (gráficos), `anexo_subclases.py` (anexo), `cortafuego.py` (descargas vía Excel y pegado en `Base_IPC.xlsx`) y `LanzadorIPC.bas` (macro del lanzador, común con la proyección). |
| `Inputs/` | Insumos fijos: `matriz_productos.csv`, `historico_bcch_indices.csv`, `pesos_canasta_2018.csv`, `difusion_historica.csv`, `ipc_base2018_alimentos.csv` y `subclases_bcch_1989_2023.csv`. |
| `Inputs/INE/` | Excel descargados del INE (`ipc-base-2023.xlsx`, `ipc-referencial-2023.xlsx`); se reemplazan en cada corrida. |
| `Outputs/` | `Minuta IPC <mes> <año>.pdf`, `Base_IPC.xlsx` (libro de trabajo compartido con la proyección: datos de cada gráfico y cuadro, proyecciones y nowcast), `IPC_Base_Subclases.xlsx` (datos del anexo) y `figuras/` (PNG que se regeneran en cada corrida). |

```bash
cd minuta_ipc/Code
python minuta_ipc.py                 # descarga del INE y genera la minuta del último mes
python minuta_ipc.py --sin-descarga  # usa los Excel ya guardados en Inputs/INE/
python minuta_ipc.py --mes 2026-07   # minuta de un mes anterior
python minuta_ipc.py --sin-anexo     # sin el anexo de subclases (más rápido)
python minuta_ipc.py --via-excel     # cortafuego: Excel descarga (automático si Python no tiene internet)
```

- Las rutas se arman desde la ubicación del script (`Path(__file__)`): funciona en cualquier
  computador y también con F5 en Spyder / VS Code.
- Antes de cada minuta, completar `EXPECTATIVAS` (y `COMENTARIO` si corresponde) al inicio de
  `minuta_ipc.py`.
- Si falta algún insumo en `Inputs/`, el script lo avisa con la lista de archivos.
- `Base_IPC.xlsx` **no se reescribe** (respaldo previo en `Outputs/respaldo/`). La minuta deja ahí:
  - las hojas `Cuadro 1` y `Cuadro 2` (tal como salen en el PDF) y `CBA` (costo de la Canasta Básica de Alimentos
    y sus variaciones m/m y a/a), que se pegan completas desde A1;
  - los índices publicados de los últimos 12 meses en las hojas `Indices` (172 subclases) y `Productos` (283
    productos) de la proyección: solo se reemplazan esas celdas (mes en la fila 1, código en la columna A). Así el
    día 8 el mes recién publicado deja de ser fórmula de proyección y pasa a ser el dato del INE; los meses
    siguientes siguen proyectados y se encadenan a él.
  Las demás hojas (las de la proyección y las propias), columnas, gráficos y fórmulas se conservan. La proyección
  (`proyeccion_ipc/Code/proyeccion_ipc.py`) pega sus hojas en este mismo libro.
- `IPC_Base_Subclases.xlsx` trae los datos de los cuatro gráficos del anexo para las 172 subclases
  (una columna por subclase, en el orden del IPC): `Resumen` (peso, m/m, incidencia, a/a y
  clasificación analítica del mes), `Perfil prom 2013-19` y `Perfil de 2013-19` (promedio y desviación
  estándar por mes calendario), `Perfil <año>` de los últimos años, `Var m-m` y `Var a-a` de los
  últimos 5 años e `Índice 2023=100` desde 2010. Con `--sin-anexo` no se genera.

## Cortafuego: Lanzador_IPC.xlsm

Si Python no tiene internet, la descarga la hace Excel con un libro lanzador (el mismo para la minuta y la proyección):

1. **Una vez:** libro en blanco → Alt+F11 → *Archivo* → *Importar archivo…* → `Code/LanzadorIPC.bas` → guardarlo
   como *Libro de Excel habilitado para macros* con el nombre `Lanzador_IPC.xlsm` en la carpeta que contiene
   `minuta_ipc` y `proyeccion_ipc` (o dentro de una de ellas).
2. **Cada mes:** `python minuta_ipc.py` desde VS Code o Spyder. Si no hay internet, el script abre Excel oculto con
   el lanzador; la macro descarga lo listado en `Inputs/descargas_macro.csv`, vuelve a correr el script con
   `--desde-macro` (log en `Outputs/temporal/log_macro.txt`) y pega las hojas en `Base_IPC.xlsx`. Requiere `pywin32`
   (viene con Anaconda). También se puede abrir el lanzador y correr `ActualizarMinutaIPC` (o un botón con esa macro).
