"""Trabajo con el cortafuego y con Base_IPC.xlsx (Minuta IPC).

* Si Python no tiene internet, la descarga la hace Excel: el script abre el lanzador Lanzador_IPC.xlsm (macro
  LanzadorIPC.bas) en un Excel oculto; la macro descarga lo listado en Inputs/descargas_macro.csv, vuelve a llamar
  al script con --desde-macro (sin red) y pega los resultados en Base_IPC.xlsx.
* Base_IPC.xlsx nunca se reemplaza: se pegan solo las hojas que genera el script (fórmulas y valores desde A1, sin
  formato: se respetan los colores del libro; solo se copia el formato de número), o solo las celdas de los meses publicados en Indices y Productos. Las demás hojas, columnas, gráficos
  y fórmulas del libro se conservan.
"""

import re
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


RUTA_LANZADOR = Path("10_Bases y Analisis") / "Local"   # Lanzador_IPC.xlsm, común a todas las minutas


def buscar_lanzador(proyecto: Path):
    """Lanzador_IPC.xlsm (común a todas las minutas; va en ...\\General\\10_Bases y Analisis\\Local): en la carpeta
    del proyecto o en cualquiera de sus carpetas superiores, en una carpeta hermana o, si no, en esa ruta dentro de
    la carpeta sincronizada de OneDrive/SharePoint (Santander Office 365)."""
    for c in (proyecto, *proyecto.parents):
        if (c / NOMBRE_LANZADOR).is_file():
            return c / NOMBRE_LANZADOR
    hermano = next(iter(sorted(proyecto.parent.glob(f"*/{NOMBRE_LANZADOR}"))), None)
    if hermano is not None:
        return hermano
    casa = Path.home()
    for base in (casa, casa / "Library" / "CloudStorage"):
        if not base.is_dir():
            continue
        for raiz in sorted(base.iterdir()):
            if raiz.is_dir() and re.search(r"santander|onedrive|sharepoint", raiz.name, re.I):
                for c in (raiz / "Estudios - Documentos" / "General" / RUTA_LANZADOR, raiz / "General" / RUTA_LANZADOR,
                          raiz / RUTA_LANZADOR):
                    if (c / NOMBRE_LANZADOR).is_file():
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
        sys.exit(f"No encuentro {NOMBRE_LANZADOR}. "
                 "Debe estar en ...\\General\\10_Bases y Analisis\\Local (común a todas las minutas). Si no existe: libro "
                 "en blanco, importa minuta_ipc\\Code\\LanzadorIPC.bas (Alt+F11 > Archivo > Importar) y guárdalo ahí "
                 f"como {NOMBRE_LANZADOR}.")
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


def dejar_para_la_macro(proyecto: Path, instrucciones) -> None:
    """Outputs/temporal/pegar.txt: qué libro de resultados pega la macro en qué libro de trabajo, y cómo:
    "hojas" (hojas completas desde A1) o "celdas" (solo las celdas de cada mes y código, ver actualizar_celdas)."""
    ruta = proyecto / "Outputs" / "temporal" / "pegar.txt"
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text("\n".join(f"{Path(n).resolve()};{Path(d).resolve()};{modo}" for n, d, modo in instrucciones),
                    encoding="utf-8")


# ------------------------------------------------------------------ pegar en el libro de trabajo
def actualizar_libro(nuevo: Path, destino: Path) -> Path:
    """Pega las hojas de `nuevo` en `destino` (como las minutas): con Excel (xlwings) si está disponible; si no,
    con openpyxl. Si `destino` no existe, se copia `nuevo`."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    if not destino.exists():
        shutil.copy2(nuevo, destino)
        print(f"Excel: {destino} (nuevo)")
        return destino
    try:
        _pegar_con_excel(nuevo, destino)
        print(f"Excel: {destino} (actualizado con Excel)")
    except PermissionError as e:
        sys.exit(str(e))
    except Exception as e:  # noqa: BLE001 - sin xlwings / Excel: openpyxl
        if not isinstance(e, ImportError):
            print(f"  Aviso: no pude usar Excel ({str(e)[:80]}); actualizo con openpyxl, que puede perder gráficos "
                  "o imágenes de otras hojas.")
        try:
            _pegar_con_openpyxl(nuevo, destino)
        except PermissionError:
            sys.exit(f"No pude guardar {destino}: está abierto. Ciérralo y vuelve a correr.")
        print(f"Excel: {destino} (actualizado)")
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
            nueva = hs.name not in nombres
            hd = dst.sheets.add(hs.name, after=dst.sheets[-1]) if nueva else dst.sheets[hs.name]
            usado = hs.used_range
            filas, cols = usado.last_cell.row, usado.last_cell.column
            previo = hd.used_range.last_cell.row
            if previo > filas:
                hd.range((filas + 1, 1), (previo, cols)).clear_contents()
            rango = hs.range((1, 1), (filas, cols))
            hd.range((1, 1), (filas, cols)).formula = _formulas_con_texto(rango)
            if nueva:                                           # hoja nueva: con el formato del script
                rango.api.Copy()
                hd.range((1, 1)).api.PasteSpecial(-4122)        # xlPasteFormats
                hd.range((1, 1)).api.PasteSpecial(8)            # xlPasteColumnWidths
            else:                                               # hoja existente: solo formato de número
                for j in range(1, cols + 1):
                    f1 = hs.range((1, j)).number_format
                    if f1 != "General":
                        hd.range((1, j)).number_format = f1
                    fd = hs.range((2, j)).number_format if filas > 1 else "General"
                    if fd != "General":
                        hd.range((2, j), (filas, j)).number_format = fd
        excel.api.CutCopyMode = False
        src.close()
        dst.save()
        if not abierto:
            dst.close()
    finally:
        if app:
            app.quit()



def _formulas_con_texto(rango):
    """Fórmulas de un rango de xlwings, con los textos marcados con ' para que Excel no los convierta al pegarlos
    (p. ej. el encabezado "2026-11" en una fecha)."""
    f = rango.formula
    f = ((f,),) if isinstance(f, str) else f
    v = rango.options(ndim=2).value
    return [["'" + fx if isinstance(vx, str) and fx and not fx.startswith("=") else fx for fx, vx in zip(ff, vv)]
            for ff, vv in zip(f, v)]

def _pegar_con_openpyxl(nuevo, destino):
    from copy import copy

    import openpyxl
    src = openpyxl.load_workbook(nuevo)
    dst = openpyxl.load_workbook(destino, keep_vba=destino.suffix.lower() == ".xlsm")
    for hs in src.worksheets:
        nueva = hs.title not in dst.sheetnames
        hd = dst.create_sheet(hs.title) if nueva else dst[hs.title]
        filas, cols = hs.max_row, hs.max_column
        for fila in hd.iter_rows(min_row=1, max_row=max(hd.max_row, filas), max_col=cols):
            for c in fila:
                c.value = None
        for fila in hs.iter_rows(min_row=1, max_row=filas, max_col=cols):
            for c in fila:
                d = hd.cell(c.row, c.column)
                d.value = c.value
                if nueva and c.has_style:                       # hoja nueva: con el formato del script
                    d.font, d.fill, d.border = copy(c.font), copy(c.fill), copy(c.border)
                    d.alignment = copy(c.alignment)
                if c.number_format != "General":                # siempre: formato de número (fechas, decimales)
                    d.number_format = c.number_format
        if nueva:
            for letra, dim in hs.column_dimensions.items():
                hd.column_dimensions[letra].width = dim.width
            hd.freeze_panes = hs.freeze_panes
    dst.calculation.fullCalcOnLoad = True
    dst.save(destino)


# ------------------------------------------------------------------ actualizar celdas (Indices y Productos)
def _texto(v):
    """Clave comparable de un código o encabezado (1111, "1111" y 1111.0 dan "1111")."""
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m")
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v).strip()


def actualizar_celdas(nuevo: Path, destino: Path) -> None:
    """Para cada hoja de `nuevo` (fila 1: meses "AAAA-MM"; columna A: códigos), escribe sus valores en la hoja del
    mismo nombre de `destino`, en la celda cuyo encabezado (fila 1) y código (columna A) coinciden. Reemplaza las
    fórmulas de esos meses por el dato publicado. Solo valores: no toca formatos ni nada más."""
    if not destino.exists():
        print(f"Aviso: no existe {destino}; Indices y Productos se actualizan cuando exista (corre la proyección).")
        return
    try:
        n = _celdas_con_excel(nuevo, destino)
        print(f"Excel: {destino} (Indices y Productos: {n} celdas con datos publicados)")
    except PermissionError as e:
        sys.exit(str(e))
    except Exception as e:  # noqa: BLE001 - sin xlwings / Excel: openpyxl
        if not isinstance(e, ImportError):
            print(f"  Aviso: no pude usar Excel ({str(e)[:80]}); actualizo Indices y Productos con openpyxl.")
        try:
            n = _celdas_con_openpyxl(nuevo, destino)
        except PermissionError:
            sys.exit(f"No pude guardar {destino}: está abierto. Ciérralo y vuelve a correr.")
        print(f"Excel: {destino} (Indices y Productos: {n} celdas con datos publicados)")


def _leer_tabla(nuevo):
    import openpyxl
    wb = openpyxl.load_workbook(nuevo, read_only=True)
    tablas = {}
    for ws in wb.worksheets:
        filas = list(ws.iter_rows(values_only=True))
        meses = [_texto(v) for v in filas[0][1:]]
        tablas[ws.title] = (meses, {_texto(f[0]): f[1:] for f in filas[1:] if f[0] is not None})
    wb.close()
    return tablas


def _celdas_con_excel(nuevo, destino):
    import xlwings as xw
    tablas = _leer_tabla(nuevo)
    abierto = next((b for a in xw.apps for b in a.books if b.fullname.lower() == str(destino).lower()), None)
    app = None if abierto else xw.App(visible=False, add_book=False)
    total = 0
    try:
        if app:
            app.display_alerts = False
        dst = abierto or app.books.open(str(destino))
        if dst.api.ReadOnly:
            raise PermissionError(f"{destino} está abierto por otra persona o es de solo lectura; ciérralo y vuelve "
                                  "a correr.")
        nombres = [h.name for h in dst.sheets]
        for hoja, (meses, datos) in tablas.items():
            if hoja not in nombres:
                print(f"  Aviso: Base_IPC.xlsx no tiene la hoja {hoja}; se omite.")
                continue
            ws = dst.sheets[hoja]
            ultima_col, ultima_fila = ws.used_range.last_cell.column, ws.used_range.last_cell.row
            cab = {_texto(v): j for j, v in enumerate(ws.range((1, 1), (1, ultima_col)).value, start=1)}
            cod = {_texto(v): i for i, v in enumerate(ws.range((1, 1), (ultima_fila, 1)).value, start=1) if i > 1}
            for k, mes in enumerate(meses):
                j = cab.get(mes)
                if j is None or j < 2:
                    continue
                for c, vals in datos.items():
                    i = cod.get(c)
                    if i is not None and vals[k] is not None:
                        ws.range((i, j)).value = vals[k]
                        total += 1
        if dst.app.api.CutCopyMode:
            dst.app.api.CutCopyMode = False
        dst.save()
        if not abierto:
            dst.close()
    finally:
        if app:
            app.quit()
    return total


def _celdas_con_openpyxl(nuevo, destino):
    import openpyxl
    tablas = _leer_tabla(nuevo)
    dst = openpyxl.load_workbook(destino, keep_vba=destino.suffix.lower() == ".xlsm")
    total = 0
    for hoja, (meses, datos) in tablas.items():
        if hoja not in dst.sheetnames:
            print(f"  Aviso: Base_IPC.xlsx no tiene la hoja {hoja}; se omite.")
            continue
        ws = dst[hoja]
        cab = {_texto(c.value): c.column for c in ws[1]}
        cod = {_texto(ws.cell(i, 1).value): i for i in range(2, ws.max_row + 1)}
        for k, mes in enumerate(meses):
            j = cab.get(mes)
            if j is None or j < 2:
                continue
            for c, vals in datos.items():
                i = cod.get(c)
                if i is not None and vals[k] is not None:
                    ws.cell(i, j).value = vals[k]
                    total += 1
    dst.calculation.fullCalcOnLoad = True
    dst.save(destino)
    return total
