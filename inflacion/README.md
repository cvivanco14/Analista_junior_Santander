# Senda IPC y TPM: actualización de INE_Oficial y Base_Central

Script `Code/actualizar_senda_ipc_tpm.py`: descarga de la BDE del Banco Central (API) las series de las hojas
`INE_Oficial` y `Base_Central` del libro **`Senda IPC y TPM.xlsx`** y las pega en el libro existente. Reemplaza
al complemento de Excel del BCCh.

## Dónde va

En SharePoint/OneDrive: `Estudios - Documentos\General\12_Proyecciones\Inflacion\`

| Carpeta | Contenido |
|---|---|
| `Inflacion\` | `Senda IPC y TPM.xlsx` (el libro que se actualiza; el script lo busca en la carpeta superior a `Code`). |
| `Code\` | `actualizar_senda_ipc_tpm.py`. |
| `Inputs\` | `descargas_macro.csv` (solo para el cortafuego) y `BDE\series_bde.csv` (última descarga). |

## Qué pega

Solo las fechas (columna A) y los valores, desde la fila 6 (01-01-2022, la fecha que ya está en A6) hasta el
último mes con datos. No toca encabezados (filas 1 a 5), otras columnas, otras hojas, fórmulas ni gráficos.

| Hoja | Col. | Serie | Código BDE |
|---|---|---|---|
| INE_Oficial | B | IPC variación mensual (empalmada, base 2023) | `F074.IPC.VAR.Z.EP23.C.M` |
| Base_Central | B | UF, promedio del mes | `F073.UFF.PRE.Z.D` (diaria) |
| Base_Central | C | IPC empalmado dic-2009 a la fecha, base 2023 = 100 | `F074.IPC.IND.Z.EP23.C.M` |
| Base_Central | D | TPM, promedio del mes | `F022.TPM.TIN.D001.NO.Z.D` (diaria) |
| Base_Central | E | EEE: TPM "en el mes" (hoy: en la siguiente reunión), mediana | `F089.TPM.TAS.11.M` |
| Base_Central | F | EEE: TPM "mes siguiente" (hoy: en la subsiguiente reunión), mediana | `F089.TPM.TAS.31.M` |
| Base_Central | G | EEE: TPM dentro de 11 meses, mediana | `F089.TPM.TAS.14.M` |
| Base_Central | H | EEE: TPM dentro de 23 meses, mediana | `F089.TPM.TAS.15.M` |

UF y TPM son el promedio mensual de la serie diaria, igual que el complemento (se verificó contra los valores
que tenía el libro: p. ej. dic-2025 UF 39.674,88 y TPM 4,64). El mes en curso queda con el promedio parcial de la
TPM, como antes.

## Uso

Abrir `Code/actualizar_senda_ipc_tpm.py` en Spyder o VS Code y F5. Puede estar abierto el libro: si está abierto
en Excel (Autoguardado), el script escribe en esa misma ventana y guarda; si está cerrado, lo abre en un Excel
oculto, guarda y cierra.

```bash
python actualizar_senda_ipc_tpm.py                 # descarga y pega
python actualizar_senda_ipc_tpm.py --sin-descarga  # pega lo último descargado
python actualizar_senda_ipc_tpm.py --via-excel     # cortafuego (ver abajo)
python actualizar_senda_ipc_tpm.py --openpyxl      # sin Excel: deja respaldo en Inputs\respaldo (puede perder gráficos)
```

Credenciales del BDE: las mismas de las otras minutas (`BDE_TOKEN` en variable de entorno o en el llavero
`estudios_santander`; o usuario y clave `BDE_USER`/`BDE_PASS`). Ver el README principal.

### Cortafuego

Si Python no tiene internet y encuentra `Lanzador_IPC.xlsm` (común a todas las minutas, en
`...\General\10_Bases y Analisis\Local`), abre ese lanzador en un Excel oculto, que baja las series listadas en
`Inputs\descargas_macro.csv` a `Inputs\BDE\` y corre el script con `--desde-macro` (arma `Inputs\BDE\series_bde.csv`).
Luego el mismo script pega en el libro con Excel. Se puede forzar con `--via-excel`.

Requisitos: `pandas`, `pywin32` (viene con Anaconda); `keyring` opcional.
