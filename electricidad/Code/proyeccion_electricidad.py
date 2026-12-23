# -*- coding: utf-8 -*-
r"""Proyección de tarifas eléctricas a cliente final (BT1a) ante cambios del petróleo y del dólar.

Baja del BDE el dólar observado, el IPC y las expectativas de la EEE, y de la CNE los índices mensuales de combustibles;
arma Outputs\Proyeccion_Tarifas_Electricas.xlsx con el sistema tarifario completo en fórmulas. Al regenerar se conservan
las palancas de Panel, las sendas propias y los supuestos editados (salvo los que vienen de la EEE, que se actualizan).

Uso (F5 en Spyder o VS Code):
    python proyeccion_electricidad.py                 # descarga y arma el Excel
    python proyeccion_electricidad.py --sin-descarga  # usa lo último descargado (Inputs)
    python proyeccion_electricidad.py --via-excel     # cortafuego: descarga con Lanzador_IPC.xlsm (automático en Windows)
    python proyeccion_electricidad.py --desde-cero    # descarta las celdas editadas

Índices de la CNE: Inputs\indices_cne.xlsx. La dirección cambia cada mes; se prueba desde el mes anterior hacia atrás.
Credenciales del BDE: las mismas de las otras minutas (BDE_TOKEN, o BDE_USER y BDE_PASS; variables de entorno o llavero).
Requisitos: openpyxl; pywin32 solo para el cortafuego.
"""
import argparse
import datetime as dt
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

CODE = Path(__file__).resolve().parent
sys.path.insert(0, str(CODE))
import libro_electricidad  # noqa: E402

CARPETA = CODE.parent
INPUTS = CARPETA / "Inputs"
D_BDE = INPUTS / "BDE"
CACHE = INPUTS / "series_bde.json"
IDX = INPUTS / "indices_cne.xlsx"
MANIFIESTO = INPUTS / "descargas_macro.csv"
TEMPORAL = CARPETA / "Outputs" / "temporal"
LIBRO = CARPETA / "Outputs" / "Proyeccion_Tarifas_Electricas.xlsx"
URL_BDE = "https://si3.bcentral.cl/SieteRestWS/SieteRestWS.ashx"
URL_CNE = "https://www.cne.cl/wp-content/uploads/"
NOMBRE_LANZADOR = "Lanzador_IPC.xlsm"
RUTA_LANZADOR = Path("10_Bases y Analisis") / "Local"
LLAVERO = "estudios_santander"
DESDE = "2024-01-01"
SERIES = {"tc_m": "F073.TCO.PRE.HIST.M", "tc_d": "F073.TCO.PRE.Z.D", "ipc": "G073.IPC.IND.2023.M",
          "tc_2m": "F089.TCN.PRE.13.M", "tc_11m": "F089.TCN.PRE.14.M", "tc_23m": "F089.TCN.PRE.15.M"}


def log(m):
    print(dt.datetime.now().strftime("%H:%M:%S"), m, flush=True)


# --- credenciales y descarga ------------------------------------------------------------------------------------------
def _llavero(nombre):
    try:
        import keyring
        return keyring.get_password(LLAVERO, nombre)
    except Exception:  # noqa: BLE001
        return None


def credenciales():
    """Formas de acceso disponibles, en orden: token y luego usuario y clave."""
    out = []
    for k in ("BDE_TOKEN", "BCCH_API_token", "BCCH_API_TOKEN"):
        if os.environ.get(k):
            out.append({"token": os.environ[k].strip().strip("'\"")}); break
    else:
        if _llavero("BDE_TOKEN"):
            out.append({"token": _llavero("BDE_TOKEN").strip()})
    for u, p in (("BDE_USER", "BDE_PASS"), ("BCCH_USER", "BCCH_PASS")):
        a, b = os.environ.get(u) or _llavero(u), os.environ.get(p) or _llavero(p)
        if a and b:
            out.append({"user": a.strip().strip("'\""), "pass": b.strip("'\"")}); break
    if not out:
        sys.exit("No encuentro credenciales del BDE (BDE_TOKEN, o BDE_USER y BDE_PASS). Ver el README principal.")
    return out


def _obs(crudo, codigo):
    for cod in ("utf-8-sig", "latin-1"):
        try:
            d = json.loads(crudo.decode(cod)); break
        except (UnicodeDecodeError, ValueError):
            continue
    else:
        raise RuntimeError(f"{codigo}: respuesta no válida del BDE")
    if d.get("Codigo", 0) < 0:
        raise RuntimeError(f"{codigo}: {d.get('Descripcion')}")
    out = {}
    for o in (d.get("Series") or {}).get("Obs") or []:
        if o.get("statusCode") == "OK":
            a = o["indexDateString"]
            out[f"{a[6:]}-{a[3:5]}-{a[:2]}"] = float(o["value"])
    if not out:
        raise RuntimeError(f"{codigo}: sin datos")
    return out


def bajar_bde(desde_json=False):
    datos = {}
    cred = [None] if desde_json else credenciales()
    for k, s in SERIES.items():
        error = None
        for c in cred:
            try:
                if desde_json:
                    crudo = (D_BDE / f"{s}.json").read_bytes()
                else:
                    q = urllib.parse.urlencode({**c, "function": "GetSeries", "timeseries": s, "firstdate": DESDE})
                    with urllib.request.urlopen(f"{URL_BDE}?{q}", timeout=60) as r:
                        crudo = r.read()
                datos[k] = _obs(crudo, s); error = None; break
            except (RuntimeError, OSError) as e:
                error = str(e)
        if error:
            sys.exit(f"No se pudo leer {s} del BDE: {error}")
        log(f"  ✅ {s} hasta {max(datos[k])}")
    CACHE.write_text(json.dumps(datos, indent=0), encoding="utf-8")


def urls_indices(hoy=None):
    """Direcciones posibles de la planilla mensual de índices, de la más nueva a la más antigua."""
    hoy = hoy or dt.date.today()
    k = hoy.year * 12 + hoy.month - 1
    for d in range(0, 4):                       # mes de publicación
        a, m = divmod(k - d, 12)
        b, n = divmod(k - d - 1, 12)            # mes del dato: el anterior
        yield f"{URL_CNE}{a}/{m+1:02d}/{b}_{n+1:02d}-indices_web_cne.xlsx"


def bajar_indices():
    for u in urls_indices():
        try:
            with urllib.request.urlopen(urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"}), timeout=60) as r:
                crudo = r.read()
            if crudo[:2] == b"PK":
                IDX.write_bytes(crudo); log(f"  ✅ Índices CNE: {u.rsplit('/', 1)[1]}"); return
        except OSError:
            continue
    log("  ⚠️ No se encontró una planilla nueva de índices de la CNE; se usa Inputs/indices_cne.xlsx")


def leer_indices():
    import openpyxl
    ws = openpyxl.load_workbook(IDX, data_only=True)["SERIE INDICES DE PRECIO"]
    out = {}
    for f in ws.iter_rows(values_only=True):
        x = [v for v in f if v is not None]
        if len(x) >= 6 and isinstance(x[0], dt.datetime):
            out[x[0].date().replace(day=1)] = (x[1], x[3], x[4], x[5])      # diésel, carbón, Henry Hub, Brent
    return out


# --- cortafuego: Excel (Lanzador_IPC.xlsm) ------------------------------------------------------------------------------
def hay_internet():
    try:
        urllib.request.urlopen(URL_BDE, timeout=20).close(); return True
    except urllib.error.HTTPError:
        return True
    except Exception:  # noqa: BLE001
        return False


def buscar_lanzador():
    for c in (CARPETA, *CARPETA.parents):
        if (c / NOMBRE_LANZADOR).is_file():
            return c / NOMBRE_LANZADOR
    h = next(iter(sorted(CARPETA.parent.glob(f"*/{NOMBRE_LANZADOR}"))), None)
    if h:
        return h
    casa = Path.home()
    for base in (casa, casa / "Library" / "CloudStorage"):
        for raiz in sorted(base.iterdir()) if base.is_dir() else []:
            if raiz.is_dir() and re.search(r"santander|onedrive|sharepoint", raiz.name, re.I):
                for c in (raiz / "Estudios - Documentos" / "General", raiz / "General", raiz):
                    if (c / RUTA_LANZADOR / NOMBRE_LANZADOR).is_file():
                        return c / RUTA_LANZADOR / NOMBRE_LANZADOR
    return None


def escribir_manifiesto():
    f = ["tipo;url;archivo"]
    f += [f"BDE;{URL_BDE}?{{AUTH}}&function=GetSeries&timeseries={s}&firstdate={DESDE};Inputs\\BDE\\{s}.json" for s in SERIES.values()]
    f += [f"ARCHIVO;{u};Inputs\\BDE\\indices_{i}.xlsx" for i, u in enumerate(urls_indices())]
    MANIFIESTO.write_text("\n".join(f) + "\n", encoding="utf-8")


def via_excel():
    lanz = buscar_lanzador()
    if lanz is None:
        sys.exit(f"No encuentro {NOMBRE_LANZADOR} (debe estar en ...\\General\\10_Bases y Analisis\\Local).")
    try:
        import win32com.client
    except ImportError:
        sys.exit("Falta pywin32 (viene con Anaconda): pip install pywin32")
    escribir_manifiesto(); D_BDE.mkdir(parents=True, exist_ok=True)
    for viejo in D_BDE.glob("indices_*.xlsx"):
        viejo.unlink()
    c = credenciales()[0]; q = lambda v: urllib.parse.quote(v, safe="")  # noqa: E731
    auth = f"token={q(c['token'])}" if "token" in c else f"user={q(c['user'])}&pass={q(c['pass'])}"
    log(f"Excel (oculto) con {lanz.name}: descarga de las series…")
    xl = win32com.client.DispatchEx("Excel.Application"); xl.Visible = False; xl.DisplayAlerts = False
    wb, res = None, ""
    try:
        wb = xl.Workbooks.Open(str(lanz), 0, True)
        res = xl.Run(f"'{lanz.name}'!EjecutarDesdePython", str(CARPETA), sys.executable, Path(__file__).name, "", auth) or ""
    finally:
        if wb is not None:
            wb.Close(False)
        xl.Quit()
    log(str(res))
    if "Actualización terminada" not in str(res):
        sys.exit("La descarga a través de Excel no terminó bien (ver el mensaje de arriba).")


def desde_macro():
    """Lo corre la macro: ordena lo que bajó Excel; el libro lo arma después el proceso principal."""
    bajar_bde(desde_json=True)
    for i in range(4):
        f = D_BDE / f"indices_{i}.xlsx"
        if f.exists() and f.read_bytes()[:2] == b"PK":
            IDX.write_bytes(f.read_bytes()); break
    TEMPORAL.mkdir(parents=True, exist_ok=True)
    (TEMPORAL / "pegar.txt").write_text("", encoding="utf-8")


# ---------------------------------------------------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    for a, h in (("--sin-descarga", "usa lo último descargado"), ("--via-excel", "cortafuego"), ("--desde-macro", "(lo usa la macro)"),
                 ("--desde-cero", "descarta las celdas editadas")):
        ap.add_argument(a, action="store_true", help=h)
    a = ap.parse_args()
    if a.desde_macro:
        return desde_macro()
    if not a.sin_descarga:
        if a.via_excel or (sys.platform == "win32" and not hay_internet() and buscar_lanzador()):
            via_excel()
        else:
            log("Descargando BDE y CNE…"); bajar_bde(); bajar_indices(); escribir_manifiesto()
    if not CACHE.exists():
        sys.exit("No hay datos descargados; corre sin --sin-descarga.")
    d = json.loads(CACHE.read_text(encoding="utf-8"))
    mes = lambda s: {dt.date(int(k[:4]), int(k[5:7]), 1): v for k, v in s.items()}  # noqa: E731
    dic = {k: v for k, v in d["tc_d"].items() if k.startswith("2026-12")}
    ult = lambda k: d[k]["2026-12-01"] if "2026-12-01" in d[k] else d[k][max(d[k])]  # noqa: E731
    base = dict(tc_dic=round(sum(dic.values()) / len(dic), 1), tc_dia=int(max(dic)[8:]), tc_2m=ult("tc_2m"), tc_11m=ult("tc_11m"), tc_23m=ult("tc_23m"))
    tc = mes(d["tc_m"])
    tc.pop(dt.date(2026, 12, 1), None)          # diciembre va en Supuestos (promedio parcial)
    libro_electricidad.armar(LIBRO, leer_indices(), {k: v for k, v in tc.items() if k < dt.date(2026, 12, 1)}, mes(d["ipc"]), base, not a.desde_cero)
    log(f"Listo: {LIBRO}")


if __name__ == "__main__":
    main()
