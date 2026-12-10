# -*- coding: utf-8 -*-
r"""Actualiza las hojas INE_Oficial y Base_Central de "Senda IPC y TPM.xlsx" con datos de la BDE del Banco Central.

Reemplaza al complemento de Excel del BCCh: descarga las series por la API del BDE y pega solo los datos
(fechas y valores desde la fila 6) en el libro que ya existe. No toca encabezados, otras columnas, otras hojas,
fórmulas ni gráficos.

Carpetas (relativas a este script, sirven en cualquier computador):
    ...\General\12_Proyecciones\Inflacion\                       Senda IPC y TPM.xlsx (el libro que se actualiza)
    ...\General\12_Proyecciones\Inflacion\Code\                  este script
    ...\General\12_Proyecciones\Inflacion\Inputs\                descargas_macro.csv (solo para el cortafuego) y
                                                                 BDE\ (series descargadas)

Hojas y series (todas mensuales, desde la fecha que ya tiene A6; 01-01-2022):
    INE_Oficial   B  IPC variación mensual, empalmada base 2023 (INE)            F074.IPC.VAR.Z.EP23.C.M
    Base_Central  B  Unidad de fomento (UF), promedio del mes                    F073.UFF.PRE.Z.D (diaria)
                  C  IPC empalmado dic-2009 a la fecha, base 2023 = 100          F074.IPC.IND.Z.EP23.C.M
                  D  Tasa de política monetaria (TPM), promedio del mes          F022.TPM.TIN.D001.NO.Z.D (diaria)
                  E  EEE: TPM en la siguiente reunión ("en el mes"), mediana     F089.TPM.TAS.11.M
                  F  EEE: TPM en la subsiguiente reunión ("mes siguiente")       F089.TPM.TAS.31.M
                  G  EEE: TPM dentro de 11 meses, mediana                        F089.TPM.TAS.14.M
                  H  EEE: TPM dentro de 23 meses, mediana                        F089.TPM.TAS.15.M

Uso (no hay que editar nada; en Spyder o VS Code basta F5):
    python actualizar_senda_ipc_tpm.py               # descarga y pega en el libro (con Excel)
    python actualizar_senda_ipc_tpm.py --sin-descarga  # pega lo último descargado (Inputs\BDE\series_bde.csv)
    python actualizar_senda_ipc_tpm.py --via-excel   # cortafuego: Excel (Lanzador_IPC.xlsm) descarga; automático si
                                                     # Python no tiene internet y se encuentra el lanzador
    python actualizar_senda_ipc_tpm.py --openpyxl    # sin Excel (no recomendado: openpyxl puede perder gráficos;
                                                     # deja un respaldo en Inputs\respaldo)
    python actualizar_senda_ipc_tpm.py --libro "C:\ruta\otro.xlsx"   # otro libro con las mismas hojas

El libro se escribe con Excel: si está abierto (lo normal, con Autoguardado en OneDrive) se escribe en esa misma
ventana y se guarda; si está cerrado, se abre en un Excel oculto, se guarda y se cierra.

Credenciales del BDE (una vez por computador; nunca se escriben en este archivo), igual que el resto de las minutas:
    API token: variable de entorno BDE_TOKEN (o BCCH_API_token) o llavero 'estudios_santander' / 'BDE_TOKEN':
        python -c "import keyring, getpass; keyring.set_password('estudios_santander', 'BDE_TOKEN', getpass.getpass('Token BCCh: '))"
    o usuario y clave: BDE_USER / BDE_PASS (o BCCH_USER / BCCH_PASS), en variables de entorno o en el llavero.

Requisitos: pandas; pywin32 (viene con Anaconda) para escribir con Excel; keyring (opcional).
"""
import argparse
import datetime as dt
import json
import os
import re
import shutil
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

import pandas as pd

# -----------------------------------------------------------------------------------------------------------------
# Configuración
# -----------------------------------------------------------------------------------------------------------------
CODE = Path(__file__).resolve().parent
CARPETA = CODE.parent                                   # ...\12_Proyecciones\Inflacion
LIBRO = CARPETA / "Senda IPC y TPM.xlsx"
INPUTS = CARPETA / "Inputs"
D_BDE = INPUTS / "BDE"
CACHE = D_BDE / "series_bde.csv"
MANIFIESTO = INPUTS / "descargas_macro.csv"
TEMPORAL = CARPETA / "Outputs" / "temporal"

URL_BDE = "https://si3.bcentral.cl/SieteRestWS/SieteRestWS.ashx"
DESDE = "2000-01-01"                                    # se descarga desde aquí; se pega desde la fecha de A6
FILA_INICIO = 6                                         # primera fila de datos (filas 1-5: encabezados)
INICIO_POR_DEFECTO = "2022-01-01"                       # si A6 está vacía y B1 no tiene el año inicial

# (código BDE, nombre corto, agregación mensual de una serie diaria: "promedio" o None si ya es mensual)
SERIES = {
    "F074.IPC.VAR.Z.EP23.C.M": ("ipc_var_mensual", None),
    "F073.UFF.PRE.Z.D": ("uf", "promedio"),
    "F074.IPC.IND.Z.EP23.C.M": ("ipc_indice", None),
    "F022.TPM.TIN.D001.NO.Z.D": ("tpm", "promedio"),
    "F089.TPM.TAS.11.M": ("eee_tpm_sig_reunion", None),
    "F089.TPM.TAS.31.M": ("eee_tpm_subsig_reunion", None),
    "F089.TPM.TAS.14.M": ("eee_tpm_11m", None),
    "F089.TPM.TAS.15.M": ("eee_tpm_23m", None),
}

# hoja -> columnas desde B, en orden (la columna A es la fecha)
HOJAS = {
    "INE_Oficial": ["F074.IPC.VAR.Z.EP23.C.M"],
    "Base_Central": ["F073.UFF.PRE.Z.D", "F074.IPC.IND.Z.EP23.C.M", "F022.TPM.TIN.D001.NO.Z.D",
                     "F089.TPM.TAS.11.M", "F089.TPM.TAS.31.M", "F089.TPM.TAS.14.M", "F089.TPM.TAS.15.M"],
}

NOMBRE_LANZADOR = "Lanzador_IPC.xlsm"                   # común a todas las minutas (minuta_ipc\Code\LanzadorIPC.bas)
RUTA_LANZADOR = Path("10_Bases y Analisis") / "Local"
LLAVERO = "estudios_santander"


def log(msg):
    print(dt.datetime.now().strftime("%H:%M:%S"), msg, flush=True)


# -----------------------------------------------------------------------------------------------------------------
# Credenciales y descarga
# -----------------------------------------------------------------------------------------------------------------
def _llavero(nombre):
    try:
        import keyring
        return keyring.get_password(LLAVERO, nombre)
    except Exception:  # noqa: BLE001 - sin keyring o sin llavero
        return None


def _limpiar(v):
    return v.strip().strip("'\"").strip() if v else v


def credencial():
    """Parámetros de autenticación para la API: {"token": ...} o {"user": ..., "pass": ...}."""
    for nombre in ("BDE_TOKEN", "BCCH_API_token", "BCCH_API_TOKEN"):
        if os.environ.get(nombre):
            return {"token": _limpiar(os.environ[nombre])}
    token = _llavero("BDE_TOKEN")
    if token:
        return {"token": _limpiar(token)}
    for u, p in (("BDE_USER", "BDE_PASS"), ("BCCH_USER", "BCCH_PASS")):
        usuario, clave = os.environ.get(u) or _llavero(u), os.environ.get(p) or _llavero(p)
        if usuario and clave:
            return {"user": _limpiar(usuario), "pass": clave.strip("'\"")}
    sys.exit("No encuentro credenciales del BDE. Guarda el token una vez (luego no hay que repetirlo):\n"
             "    python -c \"import keyring, getpass; keyring.set_password('estudios_santander', 'BDE_TOKEN', "
             "getpass.getpass('Token BCCh: '))\"\n"
             "o en Windows: setx BDE_TOKEN \"tu_token\" (y cerrar y abrir Spyder / VS Code).")


def _obs_a_serie(data, origen):
    if not data or data.get("Codigo", 0) < 0:
        raise RuntimeError(f"{origen}: {(data or {}).get('Descripcion', 'respuesta vacía')}")
    obs = (data.get("Series") or {}).get("Obs") or []
    s = pd.Series({pd.to_datetime(o["indexDateString"], format="%d-%m-%Y"): o.get("value") for o in obs},
                  dtype=object)
    return pd.to_numeric(s, errors="coerce").dropna().sort_index()


def bajar_serie(codigo, cred):
    p = {**cred, "function": "GetSeries", "timeseries": codigo, "firstdate": DESDE}
    with urllib.request.urlopen(URL_BDE + "?" + urllib.parse.urlencode(p), timeout=120) as r:
        data = json.loads(r.read().decode("utf-8-sig", errors="replace"))
    return _obs_a_serie(data, codigo)


def leer_json(codigo):
    """Serie que bajó la macro de Excel (Inputs\\BDE\\<código>.json)."""
    crudo = (D_BDE / f"{codigo}.json").read_bytes()
    for cod in ("utf-8-sig", "latin-1"):
        try:
            return _obs_a_serie(json.loads(crudo.decode(cod)), codigo)
        except (UnicodeDecodeError, ValueError):
            continue
    raise RuntimeError(f"{codigo}.json no es una respuesta válida del BDE")


def a_mensual(s, agregacion):
    """Serie diaria → promedio del mes; serie mensual → primer día del mes."""
    if agregacion == "promedio":
        return s.resample("MS").mean()
    s = s.copy()
    s.index = s.index.to_period("M").to_timestamp()
    return s.groupby(level=0).last()


def obtener_series(desde_json=False):
    """Tabla mensual con todas las series (columnas = códigos). Guarda la tabla en Inputs\\BDE\\series_bde.csv."""
    previa = pd.read_csv(CACHE, index_col=0, parse_dates=True) if CACHE.exists() else pd.DataFrame()
    cred = None if desde_json else credencial()
    cols, ok = {}, 0
    for codigo, (nombre, agr) in SERIES.items():
        try:
            s = leer_json(codigo) if desde_json else bajar_serie(codigo, cred)
            if s.empty:
                raise RuntimeError("sin datos")
            cols[codigo] = a_mensual(s, agr)
            ok += 1
            log(f"  ✅ {codigo:<28} {nombre:<24} hasta {s.index.max():%d-%m-%Y}")
        except Exception as e:  # noqa: BLE001
            texto = str(e).lower()
            if "invalid" in texto and ("password" in texto or "credential" in texto or "token" in texto):
                sys.exit(f"El BCCh rechazó la credencial ({e}). Revisa el token o el usuario y la clave.")
            if codigo in previa.columns:
                cols[codigo] = previa[codigo].dropna()
                log(f"  ⚠️ {codigo}: {e}; se usan los datos anteriores")
            else:
                log(f"  ❌ {codigo}: {e}")
    if not ok:
        sys.exit("No se pudo descargar ninguna serie del BDE.")
    tabla = pd.DataFrame(cols).sort_index()
    tabla.index.name = "fecha"
    D_BDE.mkdir(parents=True, exist_ok=True)
    tabla.to_csv(CACHE)
    log(f"BDE: {ok} de {len(SERIES)} series descargadas ({CACHE})")
    return tabla


# -----------------------------------------------------------------------------------------------------------------
# Datos a pegar
# -----------------------------------------------------------------------------------------------------------------
def _fecha(v):
    """Valor de una celda (fecha, número de serie de Excel o texto dd-mm-aaaa) → Timestamp, o None."""
    if v is None or v == "":
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        return pd.Timestamp(v.year, v.month, 1)
    if isinstance(v, (int, float)):
        return (pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v))).replace(day=1)
    m = re.match(r"\s*(\d{1,2})[-/](\d{1,2})[-/](\d{4})", str(v))
    if m:
        return pd.Timestamp(int(m.group(3)), int(m.group(2)), 1)
    return None


def inicio_hoja(a6, b1):
    """Primer mes: la fecha que ya está en A6; si no, enero del 'Año inicial' (B1)."""
    f = _fecha(a6)
    if f is not None:
        return f
    try:
        return pd.Timestamp(int(float(b1)), 1, 1)
    except (TypeError, ValueError):
        return pd.Timestamp(INICIO_POR_DEFECTO)


def filas_hoja(tabla, hoja, inicio, hoy=None):
    """Filas [fecha, valores...] desde 'inicio' hasta el último mes con datos (sin pasar del mes actual)."""
    hoy = pd.Timestamp(hoy or dt.date.today())
    df = tabla.reindex(columns=HOJAS[hoja])
    df = df[(df.index >= inicio) & (df.index <= hoy.replace(day=1))].dropna(how="all")
    if df.empty:
        return []
    meses = pd.date_range(inicio, df.index.max(), freq="MS")
    df = df.reindex(meses)
    filas = []
    for f, fila in df.iterrows():
        filas.append([f.to_pydatetime()] + [None if pd.isna(v) else round(float(v), 10) for v in fila])
    return filas


# -----------------------------------------------------------------------------------------------------------------
# Escritura en el libro
# -----------------------------------------------------------------------------------------------------------------
def _serial_excel(f):
    return float((pd.Timestamp(f) - pd.Timestamp("1899-12-30")).days)


def _abrir_con_excel(ruta):
    """(excel, libro, abierto_por_mi). Si el libro está abierto en Excel se usa esa ventana (OneDrive/Autoguardado)."""
    try:
        import win32com.client
    except ImportError:
        sys.exit("Falta pywin32 para escribir con Excel (viene con Anaconda): pip install pywin32. "
                 "Sin Excel se puede usar --openpyxl (puede perder los gráficos del libro).")
    try:
        xl = win32com.client.GetActiveObject("Excel.Application")
        for wb in xl.Workbooks:
            if wb.Name.lower() == ruta.name.lower():
                log(f"Libro abierto en Excel: se escribe en esa ventana ({wb.Name})")
                return xl, wb, False
    except Exception:  # noqa: BLE001 - Excel no está abierto
        pass
    if not ruta.exists():
        sys.exit(f"No encuentro {ruta}. El script debe estar en la carpeta Code, junto al libro "
                 "(o indica el libro con --libro).")
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    wb = xl.Workbooks.Open(str(ruta), 0, False)                 # sin actualizar vínculos
    if wb.ReadOnly:
        wb.Close(False)
        xl.Quit()
        sys.exit(f"{ruta.name} está abierto por otra persona o es de solo lectura; no se actualizó.")
    return xl, wb, True


def escribir_con_excel(ruta, tabla):
    xl, wb, mio = _abrir_con_excel(ruta)
    try:
        nombres = [sh.Name for sh in wb.Worksheets]
        for hoja in HOJAS:
            if hoja not in nombres:
                log(f"  ❌ El libro no tiene la hoja {hoja}; se omite")
                continue
            sh = wb.Worksheets(hoja)
            n_col = 1 + len(HOJAS[hoja])
            inicio = inicio_hoja(sh.Cells(FILA_INICIO, 1).Value, sh.Range("B1").Value)
            filas = filas_hoja(tabla, hoja, inicio)
            if not filas:
                log(f"  ⚠️ {hoja}: sin datos desde {inicio:%m-%Y}")
                continue
            ultima_previa = sh.Cells(sh.Rows.Count, 1).End(-4162).Row     # xlUp
            ultima = FILA_INICIO + len(filas) - 1
            if ultima_previa > ultima:                                     # filas sobrantes de una corrida anterior
                sh.Range(sh.Cells(ultima + 1, 1), sh.Cells(ultima_previa, n_col)).ClearContents()
            valores = tuple(tuple([_serial_excel(f[0])] + f[1:]) for f in filas)
            sh.Range(sh.Cells(FILA_INICIO, 1), sh.Cells(ultima, n_col)).Value = valores
            # mismo formato de número que la primera fila de datos (fecha dd-mm-aaaa, decimales), para las filas nuevas
            for j in range(1, n_col + 1):
                fmt = sh.Cells(FILA_INICIO, j).NumberFormat
                if j == 1 and fmt == "General":
                    fmt = "dd-mm-yyyy"
                sh.Range(sh.Cells(FILA_INICIO + 1, j), sh.Cells(ultima, j)).NumberFormat = fmt
            log(f"  ✅ {hoja}: filas {FILA_INICIO}-{ultima} ({filas[0][0]:%m-%Y} a {filas[-1][0]:%m-%Y})")
        wb.Save()
        log(f"Guardado: {wb.Name}")
    finally:
        if mio:
            wb.Close(False)
            xl.Quit()


def escribir_con_openpyxl(ruta, tabla):
    """Sin Excel. Deja un respaldo antes: openpyxl puede perder gráficos, segmentaciones e imágenes del libro."""
    import openpyxl
    if not ruta.exists():
        sys.exit(f"No encuentro {ruta}.")
    resp = INPUTS / "respaldo" / f"{ruta.stem}_{dt.datetime.now():%Y%m%d_%H%M}{ruta.suffix}"
    resp.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(ruta, resp)
    log(f"Respaldo: {resp}")
    wb = openpyxl.load_workbook(ruta, keep_vba=ruta.suffix.lower() == ".xlsm")
    for hoja in HOJAS:
        if hoja not in wb.sheetnames:
            log(f"  ❌ El libro no tiene la hoja {hoja}; se omite")
            continue
        sh = wb[hoja]
        n_col = 1 + len(HOJAS[hoja])
        inicio = inicio_hoja(sh.cell(FILA_INICIO, 1).value, sh["B1"].value)
        filas = filas_hoja(tabla, hoja, inicio)
        if not filas:
            continue
        ultima_previa = max((c.row for c in sh["A"] if c.value not in (None, "")), default=FILA_INICIO)
        ultima = FILA_INICIO + len(filas) - 1
        for i in range(ultima + 1, ultima_previa + 1):
            for j in range(1, n_col + 1):
                sh.cell(i, j).value = None
        fmts = [sh.cell(FILA_INICIO, j).number_format for j in range(1, n_col + 1)]
        for i, fila in enumerate(filas, start=FILA_INICIO):
            for j, v in enumerate(fila, start=1):
                c = sh.cell(i, j)
                c.value = v
                c.number_format = fmts[j - 1] if not (j == 1 and fmts[0] == "General") else "dd-mm-yyyy"
        log(f"  ✅ {hoja}: filas {FILA_INICIO}-{ultima} ({filas[0][0]:%m-%Y} a {filas[-1][0]:%m-%Y})")
    wb.save(ruta)
    log(f"Guardado: {ruta}")


# -----------------------------------------------------------------------------------------------------------------
# Cortafuego: descarga a través de Excel (Lanzador_IPC.xlsm, común a todas las minutas)
# -----------------------------------------------------------------------------------------------------------------
def hay_internet():
    try:
        with urllib.request.urlopen(URL_BDE, timeout=20):
            return True
    except urllib.error.HTTPError:
        return True                                     # respondió el servidor: hay red
    except Exception:  # noqa: BLE001
        return False


def _raices_sincronizadas():
    casa = Path.home()
    for base in (casa, casa / "Library" / "CloudStorage"):
        if base.is_dir():
            for raiz in sorted(base.iterdir()):
                if raiz.is_dir() and re.search(r"santander|onedrive|sharepoint", raiz.name, re.I):
                    yield raiz


def buscar_lanzador():
    """Lanzador_IPC.xlsm: en esta carpeta o sus superiores, en una carpeta hermana o en
    ...\\General\\10_Bases y Analisis\\Local dentro de la carpeta sincronizada de OneDrive/SharePoint."""
    for c in (CARPETA, *CARPETA.parents):
        if (c / NOMBRE_LANZADOR).is_file():
            return c / NOMBRE_LANZADOR
    hermano = next(iter(sorted(CARPETA.parent.glob(f"*/{NOMBRE_LANZADOR}"))), None)
    if hermano is not None:
        return hermano
    for raiz in _raices_sincronizadas():
        for c in (raiz / "Estudios - Documentos" / "General" / RUTA_LANZADOR, raiz / "General" / RUTA_LANZADOR,
                  raiz / RUTA_LANZADOR):
            if (c / NOMBRE_LANZADOR).is_file():
                return c / NOMBRE_LANZADOR
    return None


def escribir_manifiesto():
    """Inputs\\descargas_macro.csv: las series que la macro baja a Inputs\\BDE\\<código>.json."""
    filas = [("BDE", f"{URL_BDE}?{{AUTH}}&function=GetSeries&timeseries={c}&firstdate={DESDE}", f"Inputs\\BDE\\{c}.json")
             for c in SERIES]
    MANIFIESTO.parent.mkdir(parents=True, exist_ok=True)
    pd.DataFrame(filas, columns=["tipo", "url", "archivo"]).to_csv(MANIFIESTO, index=False, sep=";", encoding="utf-8")


def _credencial_macro():
    c = credencial()
    q = lambda v: urllib.parse.quote(v, safe="")  # noqa: E731
    return f"token={q(c['token'])}" if "token" in c else f"user={q(c['user'])}&pass={q(c['pass'])}"


def descargar_via_excel():
    """Excel (oculto) con Lanzador_IPC.xlsm baja las series a Inputs\\BDE y corre este script con --desde-macro
    (que arma Inputs\\BDE\\series_bde.csv). El pegado en el libro lo hace después este mismo proceso."""
    lanz = buscar_lanzador()
    if lanz is None:
        sys.exit(f"No encuentro {NOMBRE_LANZADOR}. Debe estar en ...\\General\\10_Bases y Analisis\\Local (común a "
                 "todas las minutas).")
    try:
        import win32com.client
    except ImportError:
        sys.exit("Falta pywin32 para manejar Excel desde Python (viene con Anaconda): pip install pywin32")
    escribir_manifiesto()
    log(f"Excel (oculto) con {lanz.name}: descarga de {len(SERIES)} series del BDE…")
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    wb, res = None, ""
    try:
        wb = xl.Workbooks.Open(str(lanz), 0, True)                 # sin actualizar vínculos, solo lectura
        res = xl.Run(f"'{lanz.name}'!EjecutarDesdePython", str(CARPETA), sys.executable, Path(__file__).name, "",
                     _credencial_macro()) or ""
    finally:
        if wb is not None:
            wb.Close(False)
        xl.Quit()
    for linea in str(res).replace("\r", "").split("\n"):
        if linea.strip():
            log(f"  {linea}")
    if "Actualización terminada" not in str(res) or not CACHE.exists():
        sys.exit(f"La descarga a través de Excel no terminó bien (ver mensajes arriba y "
                 f"{TEMPORAL / 'log_macro.txt'}).")


# -----------------------------------------------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--libro", type=Path, default=LIBRO, help=f"libro a actualizar (por defecto {LIBRO.name})")
    ap.add_argument("--sin-descarga", action="store_true", help="usa lo ya descargado (Inputs\\BDE\\series_bde.csv)")
    ap.add_argument("--via-excel", action="store_true", help="cortafuego: Excel (Lanzador_IPC.xlsm) descarga")
    ap.add_argument("--desde-macro", action="store_true", help="(lo usa la macro) lee los JSON que bajó Excel")
    ap.add_argument("--openpyxl", action="store_true", help="escribir sin Excel (puede perder gráficos)")
    args = ap.parse_args()

    if args.desde_macro:                    # lo corre la macro, dentro de Excel: solo arma la tabla, no pega nada
        obtener_series(desde_json=True)
        TEMPORAL.mkdir(parents=True, exist_ok=True)
        (TEMPORAL / "pegar.txt").write_text("", encoding="utf-8")   # nada que pegar para la macro
        return

    if args.sin_descarga:
        if not CACHE.exists():
            sys.exit(f"No hay datos descargados en {CACHE}; corre sin --sin-descarga.")
        tabla = pd.read_csv(CACHE, index_col=0, parse_dates=True)
    elif args.via_excel or (sys.platform == "win32" and not hay_internet() and buscar_lanzador()):
        if not args.via_excel:
            log("Python no tiene acceso a internet (cortafuego): se descarga a través de Excel.")
        descargar_via_excel()
        tabla = pd.read_csv(CACHE, index_col=0, parse_dates=True)
    else:
        log("Descargando series del BDE…")
        tabla = obtener_series()

    ruta = args.libro.resolve()
    log(f"Actualizando {ruta}")
    if args.openpyxl or sys.platform != "win32":
        if not args.openpyxl:
            sys.exit("Para escribir sin Excel (fuera de Windows) usa --openpyxl (puede perder los gráficos del libro).")
        escribir_con_openpyxl(ruta, tabla)
    else:
        escribir_con_excel(ruta, tabla)
    log("Listo.")


if __name__ == "__main__":
    main()
