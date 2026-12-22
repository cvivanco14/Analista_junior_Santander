# -*- coding: utf-8 -*-
r"""
Cortafuego de la Minuta EOF (cuando Python no tiene internet)
=============================================================
- Planillas de la EOF: el sitio del BCCh (Incapsula) solo entrega archivos a un navegador real, así que la macro de
  Excel no sirve. descargar_con_navegador() abre la página de encuestas del BCCh; se hace clic en la planilla y el
  script la recoge de Descargas y la deja en Inputs/raw (run_descarga_eof.py).
- TPM efectiva (BDE): se baja con Excel a través de Lanzador_IPC.xlsm, la macro común a todas las minutas
  (minuta_ipc\Code\LanzadorIPC.bas), que se busca en la carpeta del proyecto y sus superiores, en carpetas hermanas y
  en ...\General\10_Bases y Analisis\Local dentro de la carpeta sincronizada de OneDrive.
"""
import json
import os
import re
import shutil
import sys
import time
import urllib.parse
import webbrowser
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
import datos_eof as D  # noqa: E402

NOMBRE_LANZADOR = "Lanzador_IPC.xlsm"
RUTA_LANZADOR = Path("10_Bases y Analisis") / "Local"
URL_BDE = "https://si3.bcentral.cl/SieteRestWS/SieteRestWS.ashx"
SERIE_TPM = "F022.TPM.TIN.D001.NO.Z.D"
MANIFIESTO = D.INPUTS / "descargas_macro.csv"
JSON_TPM = D.INPUTS / "BDE" / f"{SERIE_TPM}.json"
TEMPORAL = D.BASE / "Outputs" / "temporal"


# ─────────────────────────────────────────────────────────────────────────────
# Planillas EOF: navegador y carpeta Descargas
# ─────────────────────────────────────────────────────────────────────────────

def carpeta_descargas():
    """Carpeta Descargas del usuario (en Windows, la que tenga configurada, aunque esté en OneDrive)."""
    if sys.platform == "win32":
        try:
            import winreg
            clave = r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, clave) as k:
                ruta = winreg.QueryValueEx(k, "{374DE290-123F-4565-9164-39C4925E467B}")[0]
            return Path(os.path.expandvars(ruta))
        except OSError:
            pass
    for nombre in ("Downloads", "Descargas"):
        if (Path.home() / nombre).is_dir():
            return Path.home() / nombre
    return Path.home() / "Downloads"


def barrer_descargas():
    """Mueve a Inputs/raw las planillas 'EOF RESULTADOS Pre|Post RPM ...' que estén en Descargas. Devuelve cuántas."""
    carpeta, n = carpeta_descargas(), 0
    if not carpeta.is_dir():
        return 0
    D.RAW.mkdir(parents=True, exist_ok=True)
    for f in sorted(carpeta.iterdir(), key=lambda x: x.stat().st_mtime):
        c = D.reconocer(f.name) if f.is_file() else None
        if not c or f.stat().st_size < 10_000:
            continue
        try:
            with open(f, "rb") as h:
                if h.read(2) != b"PK":
                    continue
            shutil.move(str(f), str(D.RAW / D.nombre_archivo(*c)))
            n += 1
        except OSError as e:
            print(f"  aviso: no pude mover {f.name} ({e})")
    return n


def descargar_con_navegador(espera=180):
    """Abre la página de encuestas del BCCh y espera a que llegue a Descargas una planilla de la EOF."""
    n = barrer_descargas()
    if n:
        print(f"{n} planilla(s) recogidas de Descargas -> Inputs/raw")
        return n
    print("Se abre la página de encuestas del BCCh: en 'Encuesta de Operadores Financieros (EOF)', hacer clic en la "
          f"última planilla (si el navegador pregunta: Guardar). Espero hasta {espera // 60} minutos...")
    if sys.platform == "win32":
        os.startfile(D.URL_ENCUESTAS)
    else:
        webbrowser.open(D.URL_ENCUESTAS)
    fin = time.time() + espera
    while time.time() < fin:
        time.sleep(2)
        n = barrer_descargas()
        if n:
            print(f"ok: {n} planilla(s) -> Inputs/raw. Ahora correr run_minuta_eof.py")
            return n
    print("No llegó ninguna planilla. También se puede dejar a mano en Inputs/raw y correr run_minuta_eof.py.")
    return 0


# ─────────────────────────────────────────────────────────────────────────────
# TPM: Excel con Lanzador_IPC.xlsm
# ─────────────────────────────────────────────────────────────────────────────

def _raices_sincronizadas():
    casa = Path.home()
    for base in (casa, casa / "Library" / "CloudStorage"):
        if base.is_dir():
            for raiz in sorted(base.iterdir()):
                if raiz.is_dir() and re.search(r"santander|onedrive|sharepoint", raiz.name, re.I):
                    yield raiz


def buscar_lanzador():
    for c in (D.BASE, *D.BASE.parents):
        if (c / NOMBRE_LANZADOR).is_file():
            return c / NOMBRE_LANZADOR
    hermano = next(iter(sorted(D.BASE.parent.glob(f"*/{NOMBRE_LANZADOR}"))), None)
    if hermano is not None:
        return hermano
    for raiz in _raices_sincronizadas():
        for c in (raiz / "Estudios - Documentos" / "General" / RUTA_LANZADOR, raiz / "General" / RUTA_LANZADOR,
                  raiz / RUTA_LANZADOR):
            if (c / NOMBRE_LANZADOR).is_file():
                return c / NOMBRE_LANZADOR
    return None


def escribir_manifiesto():
    pd.DataFrame([("BDE", f"{URL_BDE}?{{AUTH}}&function=GetSeries&timeseries={SERIE_TPM}&firstdate=2009-01-01",
                   f"Inputs\\BDE\\{SERIE_TPM}.json")], columns=["tipo", "url", "archivo"]
                 ).to_csv(MANIFIESTO, index=False, sep=";", encoding="utf-8")


def _credencial():
    """Token o usuario y clave del BDE (variables de entorno o Administrador de credenciales), sin pedirlos."""
    def lee(n):
        if os.environ.get(n):
            return os.environ[n]
        try:
            import keyring
            return keyring.get_password("estudios_santander", n)
        except Exception:  # noqa: BLE001 - sin keyring: la macro usa sus propias variables
            return None
    q = lambda v: urllib.parse.quote(v, safe="")  # noqa: E731
    tok = lee("BDE_TOKEN") or lee("BCCH_API_token")
    if tok:
        return f"token={q(tok)}"
    u, p = lee("BDE_USER"), lee("BDE_PASS")
    return f"user={q(u)}&pass={q(p)}" if u and p else ""


def tpm_via_excel():
    """Excel oculto con el lanzador baja la TPM. True si quedó actualizada."""
    escribir_manifiesto()
    lanz = buscar_lanzador() if sys.platform == "win32" else None
    if lanz is None:
        return False
    try:
        import win32com.client
    except ImportError:
        print("  Falta pywin32 para manejar Excel desde Python: python -m pip install pywin32")
        return False
    print(f"  Excel (oculto) con {lanz.name}: descarga de la TPM…")
    antes = D.ARCHIVO_TPM.stat().st_mtime if D.ARCHIVO_TPM.exists() else 0
    xl, wb, res = None, None, ""
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(str(lanz), 0, True)
        res = xl.Run(f"'{lanz.name}'!EjecutarDesdePython", str(D.BASE), sys.executable, "minuta_eof.py", "",
                     _credencial()) or ""
    except Exception as e:  # noqa: BLE001 - se sigue con lo guardado
        print(f"  Excel no pudo descargar ({type(e).__name__}: {e})")
    finally:
        if wb is not None:
            wb.Close(False)
        if xl is not None:
            xl.Quit()
    ok = D.ARCHIVO_TPM.exists() and D.ARCHIVO_TPM.stat().st_mtime > antes
    if not ok and res:
        print("  " + str(res).replace("\r", "").replace("\n", "\n  "))
    return ok


def desde_macro():
    """La corre la macro después de descargar: pasa el JSON de la TPM a Inputs/tpm_efectiva.csv."""
    crudo = JSON_TPM.read_bytes()
    try:
        datos = json.loads(crudo.decode("utf-8-sig"))
    except UnicodeDecodeError:
        datos = json.loads(crudo.decode("latin-1"))
    obs = (datos.get("Series") or {}).get("Obs") or []
    s = pd.Series({pd.to_datetime(o["indexDateString"], format="%d-%m-%Y"): pd.to_numeric(o["value"], errors="coerce")
                   for o in obs}, dtype=float).dropna().sort_index()
    if not len(s):
        sys.exit(f"El BDE no entregó la TPM: {str(datos)[:200]}")
    D.guardar_tpm(s)
    TEMPORAL.mkdir(parents=True, exist_ok=True)
    (TEMPORAL / "pegar.txt").write_text("", encoding="utf-8")   # nada que pegar para la macro
    print(f"TPM actualizada hasta {s.index[-1]:%d-%m-%Y}")


if __name__ == "__main__":
    descargar_con_navegador()
