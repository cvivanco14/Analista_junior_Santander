# IPEC: proceso mensual

## Minuta IPEC (`run_minuta_ipec.py`, `Code/`, `Inputs/`, `Outputs/`)

Presentación mensual de 12 láminas sobre el Índice de Percepción de la Economía (IPEC, GfK Adimark,
publicado en la BDE del Banco Central) en PPTX (gráficos nativos editables, con sus datos en "Editar
datos") y PDF, con `formato_graficos.py`. Misma estructura y formato que la Minuta IMCE:

| Carpeta / archivo | Contenido |
|---|---|
| `run_minuta_ipec.py` | Lanzador: corre `Code/minuta_ipec.py` (F5 en Spyder). `SIN_DESCARGA = True` usa el `Inputs/ipec.csv` existente. |
| `Code/` | `minuta_ipec.py` (arma la presentación y antes corre `datos_ipec.py`) y `datos_ipec.py` (descarga y Excel de bases). |
| `Inputs/` | `ipec.csv` (series de la API del BCCh). |
| `Outputs/` | `Base_IPEC.xlsx` y `Presentación_IPEC_<mes>_<año>.pptx`, `.pdf` y `_datos.xlsx` (datos de cada gráfico). Al empezar, las presentaciones anteriores pasan a `Outputs/<año>/` con la fecha al inicio del nombre; `Base_IPEC.xlsx` no se mueve. |

```bash
python ipec/run_minuta_ipec.py
```

**Series (BDE).** IPEC `F089.IPE.IND.75M2.M` y sus cinco componentes: situación económica personal
actual (`70M2`), del país actual (`71M2`), del país a 12 meses (`72M2`), del país a 5 años (`73M2`) y
expectativas de consumo de artículos para el hogar (`74M2`); además, el IMCE sin minería
(`G089.IME.IND.A04.M`) para comparar la confianza de consumidores y de empresas. Desde 2008 el IPEC es el
promedio simple de los cinco componentes (exacto desde 2019), por eso los promedios históricos de la
minuta se calculan desde enero de 2008.

**Láminas.** Cada lámina de gráficos lleva una viñeta por gráfico con el dato del mes y su diferencia
con el mes anterior (y, en los componentes, con su promedio desde 2008 y "el menor/mayor valor desde…"):

| Lámina | Contenido |
|---|---|
| 1 | Portada |
| 2 | Resumen y gráfico por mes calendario (año en curso, dos anteriores, 2019 y 2010) |
| 3 | Principales resultados: IPEC, cada componente y subíndices (m/m, a/a, distancia al promedio) |
| 4 | Tabla: últimos meses, var. m/m y a/a y promedio desde 2008 |
| 5 | IPEC desde 2002 |
| 6 | Los cinco componentes desde 2016 |
| 7 | Situación económica actual: personal y del país (con su promedio desde 2008) |
| 8 | Expectativas del país a 12 meses y a 5 años (con su promedio desde 2008) |
| 9 | Expectativas de consumo de artículos para el hogar |
| 10 | Subíndices: condiciones actuales (personal y país actual) y expectativas (país 12 meses, 5 años y consumo) |
| 11 | Distancia con el promedio desde 2008 (barras: mes actual y hace un año) |
| 12 | Confianza de consumidores y empresas: IPEC e IMCE sin minería |

**Excel de bases `Outputs/Base_IPEC.xlsx`** (misma lógica que `Base_IMCE.xlsx`):

- Si no existe, se crea con las hojas `IPEC` (fila 2: código BDE; fila 3: nombre; datos desde la fila 4),
  `Promedios` (fórmulas `=AVERAGE(...)` sobre la hoja `IPEC`: IPEC recalculado, condiciones actuales y
  expectativas), `Grafs` (gráficos de Excel sobre `IPEC` y `Promedios`) y `Léeme`.
- **No se sobrescribe nunca:** en cada hoja el script solo escribe sus columnas (las ubica por su nombre
  en la fila 3; si faltan, las agrega al final) y agrega los meses nuevos al final. Columnas, fórmulas,
  hojas y gráficos propios se conservan; los gráficos se extienden hasta el último mes.
- Si el archivo se guardó con Excel y tiene gráficos, se actualiza con Excel mediante `xlwings`; si
  `xlwings` no está, con openpyxl, dejando un respaldo en `Outputs/respaldo/`.
- `minuta_ipec.py` corre primero `datos_ipec.py`. Con `--sin-descarga` usa el `Inputs/ipec.csv` existente
  (en Spyder: `runfile('minuta_ipec.py', args='--sin-descarga')`). `datos_ipec.py` se puede correr solo
  para actualizar únicamente los datos y el Excel.
- `formato_graficos.py` se busca en `00_Administrativos\Manual de Estilo` (o `Administrativos`): subiendo
  desde `Code`, en OneDrive/SharePoint y en la carpeta Santander de iCloud Drive (o `FORMATO_GRAFICOS_DIR`).
- Las credenciales del BCCh las maneja `formato_graficos.py` (variable de entorno o Llavero; ver README
  principal). No hay credenciales en el código.
- El autor de la portada y del pie está en `AUTOR` (`Code/minuta_ipec.py`).
