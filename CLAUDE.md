# Instrucciones para Claude

- Trabajar y hacer push directamente en `main` (no crear ramas ni PRs salvo que se pida).
- Cada minuta/proyecto va en su propia carpeta con `Code/`, `Inputs/` y `Outputs/`, rutas
  relativas al script con `Path(__file__)` (nada de rutas por usuario de Windows/OneDrive).
- La Minuta IPC vive en `minuta_ipc/` (lanzador `minuta_ipc/run_minuta_ipc.py`; script principal: `minuta_ipc/Code/minuta_ipc.py`). Formato Santander (autor Gerencia de Estudios): PDF y presentación. Su base `minuta_ipc/Outputs/Base_IPC.xlsx` no tiene proyecciones; la minuta pega Cuadro 1, Cuadro 2, Velocidad, Indices_SA (X-13 con calendario chileno, `desestacionalizacion.py`) y Agregados_SA, y escribe los meses publicados en Indices y Productos (nunca reemplaza el libro).
- Cortafuego: `minuta_ipc/Code/LanzadorIPC.bas` es la macro del lanzador `Lanzador_IPC.xlsm`, común a TODAS las minutas, que vive en `...\General\10_Bases y Analisis\Local` (SharePoint, Estudios - Documentos). Los scripts lo buscan en la carpeta del proyecto y todas sus carpetas superiores, en carpetas hermanas y en esa ruta dentro de la carpeta sincronizada de OneDrive; lo abren en Excel oculto si Python no tiene internet (`--via-excel` / `--desde-macro`). Toda minuta nueva con descargas debe usar ese mismo lanzador y esa búsqueda.
- La Minuta de Remuneraciones vive en `remuneraciones/` (un solo script: `remuneraciones/Code/minuta_remuneraciones.py`, que también descarga los datos).
- La Minuta IMCE vive en `imce/` (lanzador `imce/run_minuta_imce.py`; scripts `imce/Code/minuta_imce.py` y `datos_imce.py`).
- La Minuta IPEC vive en `ipec/` (lanzador `ipec/run_minuta_ipec.py`; scripts `ipec/Code/minuta_ipec.py` y `datos_ipec.py`; base `ipec/Outputs/Base_IPEC.xlsx`).
- El Chartpack de Expectativas vive en `chartpack_expectativas/` (lanzador `chartpack_expectativas/run_chartpack_expectativas.py`; `Code/encuestas_bcch.py` descarga EEE/EOF; `Code/build_chartpack.py` arma el chartpack y actualiza `Chartpack_Expectativas.xlsx`).
- La Proyección del IPC vive en `proyeccion_ipc/` (script único: `proyeccion_ipc/Code/proyeccion_ipc.py`; libro de trabajo `proyeccion_ipc/Outputs/Base_Proyecciones_IPC.xlsx`, proyección central = Modelo A con nowcast de combustibles).
- La Minuta EEE vive en `eee/` (lanzador `eee/run_minuta_eee.py`; scripts `eee/Code/minuta_eee.py`, `datos_eee.py`, `vision_eee.py` y `presentacion_eee.py`; presentación formato Santander (PPTX/PDF, autor Gerencia de Estudios) y HTML `eee/Outputs/Minuta_EEE_<AAAA-MM>.html` con pestaña vs el mes anterior; texto de visión editable en `eee/Inputs/vision_<AAAA-MM>.txt`; distribuciones leídas por OCR de los gráficos del BCCh).
- El módulo común `formato_graficos.py` vive en `formato/` (versión vigente; subir `VERSION` al cambiarlo y entregarlo para copiarlo a `00_Administrativos\Manual de Estilo` en SharePoint).
- Al terminar, entregar también el código para descargar.
