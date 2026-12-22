# -*- coding: utf-8 -*-
r"""
Descargas del Banco Central para las minutas EOF y EEE, sin clics y con cortafuego
==================================================================================
Mismo archivo en eof/Code y eee/Code (si se cambia uno, copiarlo en el otro).

www.bcentral.cl solo entrega sus páginas y planillas a un navegador: a Excel (MSXML2.XMLHTTP, que sí sirve con el INE) o a
Python les responde una página de bloqueo de 212 bytes. Por eso se usa Edge (o Chrome) OCULTO: no abre ventanas ni pide
nada. Quién lo maneja:

1. Con cortafuego: la macro Lanzador_IPC.xlsm (minuta_ipc\Code\LanzadorIPC.bas), en un Excel oculto, igual que en la
   Minuta IPC. Baja lo que lista Inputs\descargas_macro.csv: tipo;url;archivo, con los tipos
      EDGE_PAGINA  página del BCCh con los enlaces de las planillas (Edge oculto)
      EDGE         planilla (Edge oculto)
      ARCHIVO      TPM efectiva: web del BDE, que Excel puede leer directo y sin usuario
   Son dos pasadas: primero las páginas y la TPM; con los enlaces leídos, las planillas que falten.
2. Sin cortafuego, o si algo no llegó con la macro: Python maneja el mismo Edge oculto.
"""
import datetime as dt
import html
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.parse
import urllib.request
from pathlib import Path

import pandas as pd

NOMBRE_LANZADOR = "Lanzador_IPC.xlsm"
RUTA_LANZADOR = Path("10_Bases y Analisis") / "Local"
SITIO = "https://www.bcentral.cl"
URL_TPM = ("https://si3.bcentral.cl/Siete/ES/Siete/Cuadro/CAP_TASA_INTERES/MN_TASA_INTERES_09/TPM_C1/T12"
           "?cbFrecuencia=DAILY&cbCalculo=NONE&cbFechaBase=&cbFechaDiaria={anio}")
CARPETA = "BCCh"            # Inputs/BCCh: páginas y TPM recién bajadas (temporales)
ESPERA_SEG = 60             # máximo por página o planilla


# ─────────────────────────────────────────────────────────────────────────────
# qué es un archivo válido
# ─────────────────────────────────────────────────────────────────────────────

def _valido(tipo, ruta):
    """True si llegó de verdad (y no la página de bloqueo del BCCh)."""
    ruta = Path(ruta)
    if not ruta.is_file():
        return False
    if tipo == "EDGE":
        with open(ruta, "rb") as f:
            return f.read(2) in (b"PK", b"\xd0\xcf") and ruta.stat().st_size > 10_000
    texto = ruta.read_text(encoding="utf-8", errors="replace")
    return "/documents/" in texto if tipo == "EDGE_PAGINA" else "tica monetaria" in texto


# ─────────────────────────────────────────────────────────────────────────────
# Edge / Chrome oculto manejado por Python
# ─────────────────────────────────────────────────────────────────────────────

def navegadores():
    """Rutas de Edge y Chrome instalados (Edge primero)."""
    c = [os.environ.get("CHROMIUM_PATH", "")]
    for base in ("ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA"):
        if os.environ.get(base):
            c.append(os.path.join(os.environ[base], "Microsoft", "Edge", "Application", "msedge.exe"))
    for base in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        if os.environ.get(base):
            c.append(os.path.join(os.environ[base], "Google", "Chrome", "Application", "chrome.exe"))
    c += ["/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
          "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome", "/opt/pw-browsers/chromium"]
    c += [shutil.which(n) or "" for n in ("microsoft-edge", "google-chrome", "chromium")]
    return list(dict.fromkeys(x for x in c if x and Path(x).is_file()))


def _con_navegador(exe, tipo, url, destino):
    """Baja una página (DOM ya armado) o una planilla con un perfil temporal, que se borra al terminar."""
    perfil = Path(tempfile.mkdtemp(prefix="bcch_"))
    bajada = perfil / "bajada"
    (perfil / "Default").mkdir()
    bajada.mkdir()
    (perfil / "Default" / "Preferences").write_text(json.dumps(
        {"download": {"default_directory": str(bajada), "prompt_for_download": False, "directory_upgrade": True}}))
    cmd = [exe, "--headless=new", "--disable-gpu", "--no-first-run", "--no-default-browser-check", f"--user-data-dir={perfil}"]
    if sys.platform.startswith("linux") and os.geteuid() == 0:
        cmd.append("--no-sandbox")
    fin, p = time.time() + ESPERA_SEG, None
    try:
        if tipo == "EDGE_PAGINA":
            tmp = perfil / "pagina.html"
            with open(tmp, "wb") as f:
                p = subprocess.Popen(cmd + ["--virtual-time-budget=20000", "--dump-dom", url], stdout=f,
                                     stderr=subprocess.DEVNULL)
                try:
                    p.wait(ESPERA_SEG)
                except subprocess.TimeoutExpired:
                    pass
            listo = tmp
        else:
            p = subprocess.Popen(cmd + [url], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            listo, antes = None, -1
            while time.time() < fin and listo is None:
                time.sleep(0.7)
                for f in bajada.iterdir():
                    if f.suffix.lower().startswith(".xls"):
                        tam = f.stat().st_size
                        if tam > 0 and tam == antes:
                            listo = f
                        antes = tam
        if listo is None or not _valido(tipo, listo):
            return False
        destino.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(listo, destino)
        return True
    finally:
        if p is not None and p.poll() is None:
            p.kill()
            p.wait(10)
        shutil.rmtree(perfil, ignore_errors=True)


def _con_python(tipo, url, destino):
    try:
        if tipo == "ARCHIVO":
            with urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=60) as r:
                destino.parent.mkdir(parents=True, exist_ok=True)
                destino.write_bytes(r.read())
            return _valido(tipo, destino)
        return any(_con_navegador(exe, tipo, url, destino) for exe in navegadores())
    except Exception as e:  # noqa: BLE001 - se informa como no descargado
        print(f"    ({type(e).__name__}: {str(e)[:120]})")
        return False


# ─────────────────────────────────────────────────────────────────────────────
# Lanzador_IPC.xlsm (Excel oculto)
# ─────────────────────────────────────────────────────────────────────────────

def _raices_sincronizadas():
    casa = Path.home()
    for base in (casa, casa / "Library" / "CloudStorage"):
        if base.is_dir():
            for raiz in sorted(base.iterdir()):
                if raiz.is_dir() and re.search(r"santander|onedrive|sharepoint", raiz.name, re.I):
                    yield raiz


def buscar_lanzador(proyecto):
    for c in (proyecto, *proyecto.parents):
        if (c / NOMBRE_LANZADOR).is_file():
            return c / NOMBRE_LANZADOR
    hermano = next(iter(sorted(proyecto.parent.glob(f"*/{NOMBRE_LANZADOR}"))), None)
    if hermano is not None:
        return hermano
    for raiz in _raices_sincronizadas():
        for c in (raiz / "Estudios - Documentos" / "General" / RUTA_LANZADOR, raiz / "General" / RUTA_LANZADOR,
                  raiz / RUTA_LANZADOR):
            if (c / NOMBRE_LANZADOR).is_file():
                return c / NOMBRE_LANZADOR
    return None


def hay_internet():
    try:
        with urllib.request.urlopen("https://si3.bcentral.cl/Siete", timeout=10):
            return True
    except Exception:  # noqa: BLE001 - sin red, o el cortafuego respondió con un error
        return False


def escribir_manifiesto(proyecto, filas):
    """filas: [(tipo, url, ruta absoluta)]. Es lo que lee la macro."""
    lineas = ["tipo;url;archivo"] + [";".join((t, u, str(Path(r).relative_to(proyecto)).replace("/", "\\"))) for t, u, r in filas]
    (proyecto / "Inputs" / "descargas_macro.csv").write_text("\n".join(lineas) + "\n", encoding="utf-8")


def _con_lanzador(proyecto, script, lanzador):
    """Excel oculto corre la macro con el manifiesto vigente. Devuelve sus mensajes."""
    import win32com.client
    xl = wb = None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(str(lanzador), 0, True)
        return str(xl.Run(f"'{lanzador.name}'!EjecutarDesdePython", str(proyecto), sys.executable, script,
                          "--solo-descarga", "") or "")
    finally:
        if wb is not None:
            wb.Close(False)
        if xl is not None:
            xl.Quit()


def terminar_macro(proyecto):
    """Lo que espera la macro cuando corre el script: una lista (vacía) de libros por pegar."""
    t = proyecto / "Outputs" / "temporal"
    t.mkdir(parents=True, exist_ok=True)
    (t / "pegar.txt").write_text("", encoding="utf-8")


# ─────────────────────────────────────────────────────────────────────────────
# DESCARGA COMPLETA
# ─────────────────────────────────────────────────────────────────────────────

def _enlaces(paginas):
    """Enlaces a documentos de las páginas bajadas, sin repetir y en orden."""
    out = []
    for p in paginas:
        if _valido("EDGE_PAGINA", p):
            texto = p.read_text(encoding="utf-8", errors="replace")
            out += [urllib.parse.urljoin(SITIO, html.unescape(h)) for h in re.findall(r'href="([^"]*/documents/[^"]+)"', texto)]
    return list(dict.fromkeys(out))


def descargar(proyecto, script, paginas, elegir, csv_tpm, desde_tpm, via_excel=False, reusar=False):
    """Baja las planillas nuevas y la TPM. Nunca pide nada ni detiene la minuta: lo que falte se avisa.
    paginas: páginas del BCCh con los enlaces; elegir(enlaces) -> [(url, destino)] que faltan en Inputs/raw.
    via_excel: usar la macro aunque Python tenga internet. reusar: la macro ya dejó páginas y TPM (botón del lanzador)."""
    temporal = proyecto / "Inputs" / CARPETA
    temporal.mkdir(parents=True, exist_ok=True)
    primera = [("EDGE_PAGINA", u, temporal / f"pagina_{i}.html") for i, u in enumerate(paginas, start=1)]
    primera += [("ARCHIVO", URL_TPM.format(anio=a), temporal / f"tpm_{a}.html") for a in _anios_tpm(csv_tpm, desde_tpm)]
    if not reusar:
        for _, _, r in primera:
            r.unlink(missing_ok=True)

    lanz = None
    if not reusar and sys.platform == "win32" and (via_excel or not hay_internet()):
        lanz = buscar_lanzador(proyecto)
        if lanz is None:
            print(f"  aviso: no encuentro {NOMBRE_LANZADOR} (carpeta del proyecto, superiores, hermanas ni "
                  f"General\\{RUTA_LANZADOR} de OneDrive); pruebo con Edge desde Python.")
        else:
            print(f"  Descarga con {lanz} (Excel y Edge ocultos)")
    elif via_excel and not reusar:
        print("  aviso: el lanzador de Excel solo funciona en Windows; pruebo con el navegador oculto desde Python.")

    def bajar(filas):
        nonlocal lanz
        faltan = [f for f in filas if not _valido(f[0], f[2])]
        if faltan and lanz is not None:
            escribir_manifiesto(proyecto, faltan)
            try:
                res = _con_lanzador(proyecto, script, lanz)
            except Exception as e:  # noqa: BLE001 - se sigue con Edge desde Python
                res = f"{type(e).__name__}: {e}"
            quedan = [f for f in faltan if not _valido(f[0], f[2])]
            if quedan:
                print("  " + res.strip().replace("\r", "").replace("\n", "\n  "))
                if any(f[0].startswith("EDGE") for f in quedan) and "Banco Central (Edge)" not in res:
                    print(f"  aviso: {lanz.name} tiene la macro anterior, que no sabe bajar del Banco Central. Importar de nuevo "
                          "minuta_ipc\\Code\\LanzadorIPC.bas (Alt+F11).")
                    lanz = None
                print("  Lo que falta lo pido con Edge desde Python")
            faltan = quedan
        for t, u, r in faltan:
            ok = _con_python(t, u, r)
            if t == "EDGE":
                print(f"    {'ok' if ok else 'NO LLEGÓ'}: {r.name}")
        return [f for f in filas if not _valido(f[0], f[2])]

    if not navegadores():
        print("  aviso: no encuentro Edge ni Chrome en este computador.")
    mal = bajar(primera)
    enlaces = _enlaces([r for t, _, r in primera if t == "EDGE_PAGINA"])
    if not enlaces:
        print("  aviso: no pude leer la página de encuestas del BCCh; sigo con lo que está en Inputs.")
    planillas = [("EDGE", u + ("&" if "?" in u else "?") + "download=true", r) for u, r in elegir(enlaces)] if enlaces else []
    if planillas:
        print(f"  {len(planillas)} planilla(s) por bajar")
        n = len(bajar(planillas))
        print(f"  {len(planillas) - n} de {len(planillas)} quedaron en {planillas[0][2].parent}")
    elif enlaces:
        print("  Inputs/raw está al día")
    if any(t == "ARCHIVO" for t, _, _ in mal):
        print(f"  aviso: no pude actualizar la TPM; uso {csv_tpm.name}")
    _incorporar_tpm(csv_tpm, [r for t, _, r in primera if t == "ARCHIVO" and _valido(t, r)])
    escribir_manifiesto(proyecto, primera)      # queda listo para el botón del lanzador


# ─────────────────────────────────────────────────────────────────────────────
# TPM efectiva (web del BDE)
# ─────────────────────────────────────────────────────────────────────────────

def _leer_csv_tpm(csv):
    if not csv.exists():
        return pd.Series(dtype=float)
    return pd.read_csv(csv, index_col=0, parse_dates=True).iloc[:, 0].dropna().sort_index()


def _anios_tpm(csv, desde):
    """Años que faltan en el csv, más el último guardado y el actual."""
    s, hoy = _leer_csv_tpm(csv), dt.date.today().year
    tiene = set(s.index.year)
    return [a for a in range(desde, hoy + 1) if a not in tiene or a >= max(tiene)]


def _incorporar_tpm(csv, archivos):
    meses = {m: i for i, m in enumerate("ene feb mar abr may jun jul ago sep oct nov dic".split(), start=1)}
    datos = {}
    for a in archivos:
        t = pd.read_html(io.StringIO(a.read_text(encoding="utf-8", errors="replace")), decimal=",", thousands=".")[0]
        fila = t[t.iloc[:, 1].astype(str).str.contains("monetaria", case=False)].iloc[0]
        for k, v in fila.iloc[2:].items():
            m = re.match(r"^(\d{2})\.([A-Za-z]{3})\.(\d{4})$", str(k))
            if m and pd.notna(v):
                datos[pd.Timestamp(int(m.group(3)), meses[m.group(2).lower()], int(m.group(1)))] = float(v)
    if datos:
        s, nuevo = _leer_csv_tpm(csv), pd.Series(datos, dtype=float)
        s = pd.concat([s[~s.index.isin(nuevo.index)], nuevo]).sort_index()
        s.rename("TPM").to_csv(csv, index_label="fecha")
        print(f"  TPM efectiva hasta {s.index[-1]:%d-%m-%Y}")


# ─────────────────────────────────────────────────────────────────────────────
# planillas bajadas a mano (respaldo)
# ─────────────────────────────────────────────────────────────────────────────

def carpeta_descargas():
    """Carpeta Descargas del usuario (en Windows, la que tenga configurada, aunque esté en OneDrive)."""
    if sys.platform == "win32":
        try:
            import winreg
            clave = r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, clave) as k:
                return Path(os.path.expandvars(winreg.QueryValueEx(k, "{374DE290-123F-4565-9164-39C4925E467B}")[0]))
        except (ImportError, OSError):
            pass
    return next((Path.home() / n for n in ("Downloads", "Descargas") if (Path.home() / n).is_dir()), Path.home() / "Downloads")


def recoger_descargas(destino_de):
    """Mueve a Inputs/raw las planillas que ya estén en Descargas. destino_de(nombre) -> ruta o None."""
    carpeta, n = carpeta_descargas(), 0
    if not carpeta.is_dir():
        return 0
    for f in sorted((x for x in carpeta.iterdir() if x.is_file()), key=lambda x: x.stat().st_mtime):
        try:
            destino = destino_de(f.name)
            if destino is not None and _valido("EDGE", f):
                destino.parent.mkdir(parents=True, exist_ok=True)
                shutil.move(str(f), str(destino))
                n += 1
        except OSError as e:
            print(f"  aviso: no pude mover {f.name} ({e})")
    return n
