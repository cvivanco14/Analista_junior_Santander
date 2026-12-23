# Proyección de tarifas eléctricas a cliente final

`Code/proyeccion_electricidad.py` arma `Outputs/Proyeccion_Tarifas_Electricas.xlsx`: el sistema tarifario chileno
(contratos → precio de nudo promedio → transmisión, distribución y cargos → cuenta BT1a) en fórmulas, con tres
escenarios de dólar (−5%, +5% y +10%, editables, y Brent opcional) resumidos en `Panel`, para 17 comunas y las cuatro
fijaciones de 2027 y 2028.

| Archivo | Contenido |
|---|---|
| `Code/proyeccion_electricidad.py` | Descarga (BDE e índices de la CNE), cortafuego y armado. Es el que se corre. |
| `Code/libro_electricidad.py` | Hojas y fórmulas del Excel. |
| `Code/parametros_cne.py` | Parámetros oficiales con su fuente. **Se edita con cada fijación** (enero y julio). |
| `Inputs/volumenes_contratos.csv` | Energía contratada por distribuidora y contrato (Informe Final de Licitaciones 2025; 2025/01 según bases). |

```bash
python Code/proyeccion_electricidad.py                 # descarga y arma
python Code/proyeccion_electricidad.py --sin-descarga  # usa lo último descargado
python Code/proyeccion_electricidad.py --via-excel     # cortafuego: Lanzador_IPC.xlsm
python Code/proyeccion_electricidad.py --desde-cero    # descarta las celdas amarillas editadas
```

Al regenerar se conservan las palancas de `Panel`, las sendas propias y los supuestos editados, salvo los que vienen de
la EEE y de la EIA (dólar, Brent 2027, inflación de Chile): para esos, escribir la senda propia en la hoja `Sendas`.
El libro queda sin valores hasta abrirlo en Excel, que lo calcula solo.

**Ventanas:** la fijación de enero usa índices de feb-jul y dólar de abr-sep; la de julio, índices de ago-ene y dólar de
oct-mar. **Límites:** no modela reliquidaciones, el VAD 2024-2028 (en trámite), los sistemas medianos ni el límite de
invierno. El horizonte es fijo (ene-2027 a dic-2028): al publicarse la fijación de julio de 2027 hay que recalibrar.
