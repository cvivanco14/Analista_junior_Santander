"""Trabajo con el cortafuego y con Base_IPC.xlsx (Minuta IPC).

* Si Python no tiene internet, la descarga la hace Excel: el script abre el lanzador Lanzador_IPC.xlsm (macro
  LanzadorIPC.bas) en un Excel oculto; la macro descarga lo listado en Inputs/descargas_macro.csv, vuelve a llamar
  al script con --desde-macro (sin red) y pega los resultados en Base_IPC.xlsx.
* Base_IPC.xlsx nunca se reemplaza: se pegan solo las hojas que genera el script (fórmulas, valores y formatos
  desde A1). Las demás hojas, columnas, gráficos y fórmulas del libro se conservan.
"""

import shutil
import sys
import urllib.request
from pathlib import Path

import pandas as pd

NOMBRE_LANZADOR = "Lanzador_IPC.xlsm"


# ------------------------------------------------------------------ manifiesto y lanzador
def escribir_manifiesto(ruta: Path, filas) -> None:
    """filas: (tipo, url, archivo relativo a la carpeta del proyecto con separador \\)."""
    ruta.parent.mkdir(parents=True, exist_ok=True)
    pd.DataFrame(filas, columns=["tipo", "url", "archivo"]).to_csv(ruta, index=False, sep=";", encoding="utf-8")


def hay_internet(url: str) -> bool:
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=20) as r:
            return r.read(2) == b"PK"
    except Exception:  # noqa: BLE001
        return False


def buscar_lanzador(proyecto: Path):
    """Lanzador_IPC.xlsm en la carpeta del proyecto, en su carpeta madre o en minuta_ipc / proyeccion_ipc."""
    for c in (proyecto, proyecto.parent, proyecto.parent / "minuta_ipc", proyecto.parent / "proyeccion_ipc"):
        if (c / NOMBRE_LANZADOR).exists():
            return c / NOMBRE_LANZADOR
    return None


def usar_excel(proyecto: Path, url_prueba: str, forzar: bool) -> bool:
    """¿Correr a través de Excel? Si se pide (--via-excel) o si Python no tiene internet y hay lanzador."""
    if forzar:
        return True
    if sys.platform != "win32" or buscar_lanzador(proyecto) is None:
        return False
    if hay_internet(url_prueba):
        return False
    print("Python no tiene acceso a internet (cortafuego): se descarga a través de Excel.")
    return True


def correr_via_excel(proyecto: Path, script: str, argumentos=()) -> None:
    """Abre el lanzador en un Excel oculto y corre EjecutarDesdePython: Excel descarga, llama al script con
    --desde-macro y pega en Base_IPC.xlsx. Requiere Windows, Excel y pywin32 (viene con Anaconda)."""
    lanz = buscar_lanzador(proyecto)
    if lanz is None:
        sys.exit(f"No encuentro {NOMBRE_LANZADOR} (ni en {proyecto} ni en {proyecto.parent}): crea un libro en "
                 "blanco, importa minuta_ipc\\Code\\LanzadorIPC.bas (Alt+F11 > Archivo > Importar) y guárdalo "
                 f"como {NOMBRE_LANZADOR} en la carpeta que contiene minuta_ipc y proyeccion_ipc.")
    try:
        import win32com.client
    except ImportError:
        sys.exit("Falta pywin32 para manejar Excel desde Python (viene con Anaconda): pip install pywin32")
    print(f"Excel (oculto) con {lanz.name}: descargas, {script} y pegado en Base_IPC.xlsx; tarda unos minutos…")
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    wb, res = None, ""
    try:
        wb = xl.Workbooks.Open(str(lanz), 0, True)            # sin actualizar vínculos, solo lectura
        res = xl.Run(f"'{lanz.name}'!EjecutarDesdePython", str(proyecto), sys.executable, script,
                     " ".join(argumentos)) or ""
    finally:
        if wb is not None:
            wb.Close(False)
        xl.Quit()
    for linea in str(res).replace("\r", "").split("\n"):
        if linea.strip():
            print(f"  {linea}")
    print(f"Detalle de la corrida de Python en {proyecto / 'Outputs' / 'temporal' / 'log_macro.txt'}")
    if "Actualización terminada" not in str(res):
        sys.exit("La actualización a través de Excel no terminó bien (ver mensajes arriba).")


def dejar_para_la_macro(proyecto: Path, pares) -> None:
    """Outputs/temporal/pegar.txt: qué libro de resultados pega la macro en qué libro de trabajo."""
    ruta = proyecto / "Outputs" / "temporal" / "pegar.txt"
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text("\n".join(f"{Path(n).resolve()};{Path(d).resolve()}" for n, d in pares), encoding="utf-8")


# ------------------------------------------------------------------ pegar en el libro de trabajo
def actualizar_libro(nuevo: Path, destino: Path) -> Path:
    """Pega las hojas de `nuevo` en `destino` (como las minutas): con Excel (xlwings) si está disponible; si no,
    con openpyxl y respaldo previo. Si `destino` no existe, se copia `nuevo`."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    if not destino.exists():
        shutil.copy2(nuevo, destino)
        print(f"Excel: {destino} (nuevo)")
        return destino
    respaldo = destino.parent / "respaldo" / f"{destino.stem}_{pd.Timestamp.today():%Y%m%d_%H%M}{destino.suffix}"
    respaldo.parent.mkdir(parents=True, exist_ok=True)
    try:
        shutil.copy2(destino, respaldo)
    except PermissionError:
        pass
    try:
        _pegar_con_excel(nuevo, destino)
        print(f"Excel: {destino} (actualizado con Excel; respaldo en {respaldo.parent})")
    except PermissionError as e:
        sys.exit(str(e))
    except Exception as e:  # noqa: BLE001 - sin xlwings / Excel: openpyxl
        if not isinstance(e, ImportError):
            print(f"  Aviso: no pude usar Excel ({str(e)[:80]}); actualizo con openpyxl, que puede perder gráficos "
                  f"o imágenes de otras hojas. Respaldo: {respaldo}")
        try:
            _pegar_con_openpyxl(nuevo, destino)
        except PermissionError:
            sys.exit(f"No pude guardar {destino}: está abierto. Ciérralo y vuelve a correr.")
        print(f"Excel: {destino} (actualizado; respaldo en {respaldo})")
    return destino


def _pegar_con_excel(nuevo, destino):
    import xlwings as xw
    abierto = next((b for a in xw.apps for b in a.books if b.fullname.lower() == str(destino).lower()), None)
    app = None if abierto else xw.App(visible=False, add_book=False)
    try:
        if app:
            app.display_alerts = False
        excel = abierto.app if abierto else app
        src = excel.books.open(str(nuevo), read_only=True)
        dst = abierto or excel.books.open(str(destino))
        if dst.api.ReadOnly:
            src.close()
            raise PermissionError(f"{destino} está abierto por otra persona o es de solo lectura; ciérralo y vuelve "
                                  "a correr.")
        nombres = [h.name for h in dst.sheets]
        for hs in src.sheets:
            hd = dst.sheets[hs.name] if hs.name in nombres else dst.sheets.add(hs.name, after=dst.sheets[-1])
            usado = hs.used_range
            filas, cols = usado.last_cell.row, usado.last_cell.column
            previo = hd.used_range.last_cell.row
            if previo > filas:
                hd.range((filas + 1, 1), (previo, cols)).clear_contents()
            rango = hs.range((1, 1), (filas, cols))
            hd.range((1, 1), (filas, cols)).formula = rango.formula
            rango.api.Copy()
            hd.range((1, 1)).api.PasteSpecial(-4122)            # xlPasteFormats
            hd.range((1, 1)).api.PasteSpecial(8)                # xlPasteColumnWidths
        excel.api.CutCopyMode = False
        src.close()
        dst.save()
        if not abierto:
            dst.close()
    finally:
        if app:
            app.quit()


def _pegar_con_openpyxl(nuevo, destino):
    from copy import copy

    import openpyxl
    src = openpyxl.load_workbook(nuevo)
    dst = openpyxl.load_workbook(destino, keep_vba=destino.suffix.lower() == ".xlsm")
    for hs in src.worksheets:
        hd = dst[hs.title] if hs.title in dst.sheetnames else dst.create_sheet(hs.title)
        filas, cols = hs.max_row, hs.max_column
        for fila in hd.iter_rows(min_row=1, max_row=max(hd.max_row, filas), max_col=cols):
            for c in fila:
                c.value = None
        for fila in hs.iter_rows(min_row=1, max_row=filas, max_col=cols):
            for c in fila:
                d = hd.cell(c.row, c.column)
                d.value = c.value
                if c.has_style:
                    d.font, d.fill, d.border = copy(c.font), copy(c.fill), copy(c.border)
                    d.alignment, d.number_format = copy(c.alignment), c.number_format
        for letra, dim in hs.column_dimensions.items():
            hd.column_dimensions[letra].width = dim.width
        hd.freeze_panes = hs.freeze_panes
    dst.calculation.fullCalcOnLoad = True
    dst.save(destino)
