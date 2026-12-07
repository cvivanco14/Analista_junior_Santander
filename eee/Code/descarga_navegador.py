# -*- coding: utf-8 -*-
r"""
Descarga de la BASE EEE (microdatos) a través del navegador, para cuando el cortafuego bloquea a Python
======================================================================================================
El sitio del Banco Central está detrás de Incapsula: solo entrega archivos a un navegador real.
Si Python no tiene internet (cortafuego) o no está Playwright, este módulo:

1. Abre la "BASE EEE <MMAAAA>.xlsx" en el navegador predeterminado (Edge/Chrome), que sí sale a internet.
2. Espera a que llegue a la carpeta Descargas y la mueve a Inputs/raw.

También recoge la BASE EEE que ya esté en Descargas (por ejemplo, bajada a mano desde
https://www.bcentral.cl/areas/encuestas-economicas, "Descarga de microdatos").

Uso: run_descarga_eee.py (F5) o  python descarga_navegador.py [--mes 2026-11]
"""
import argparse
import datetime as dt
import os
import re
import shutil
import sys
import time
import webbrowser
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
import datos_eee as D  # noqa: E402
import microdatos_eee as M  # noqa: E402

ESPERA_SEG = 120         # tiempo máximo de espera por la descarga


# ─────────────────────────────────────────────────────────────────────────────
# carpeta Descargas y reconocimiento de archivos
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


def reconocer(nombre):
    """Period de una BASE EEE descargada ('BASE EEE 112026.xlsx', 'BASE+EEE+112026 (1).xlsx'), o None."""
    n = D._sin_tildes(nombre)
    if not re.search(r"\.xlsx?$", n, re.I):
        return None
    return M.periodo_de(n.replace("+", " "))


def _es_excel(ruta):
    try:
        with open(ruta, "rb") as f:
            return f.read(2) == b"PK" and ruta.stat().st_size > 100_000
    except OSError:
        return False


def destino(per):
    return D.RAW / M.nombre_base(per)


def barrer_descargas(desde=None):
    """Mueve a Inputs/raw las BASE EEE que estén en Descargas (la más nueva si hay repetidas).
    desde: solo archivos modificados después de ese instante (timestamp). Devuelve [periodo]."""
    D.RAW.mkdir(parents=True, exist_ok=True)
    carpeta = carpeta_descargas()
    if not carpeta.is_dir():
        return []
    movidas = []
    for f in sorted(carpeta.iterdir(), key=lambda x: x.stat().st_mtime):
        c = reconocer(f.name) if f.is_file() else None
        if not c or (desde and f.stat().st_mtime < desde) or not _es_excel(f):
            continue
        dst = destino(c)
        try:
            shutil.move(str(f), str(dst))       # la más nueva queda al final
            movidas.append(c)
        except OSError as e:
            print(f"  aviso: no pude mover {f.name} ({e})")
    return movidas


# ─────────────────────────────────────────────────────────────────────────────
# descarga con el navegador
# ─────────────────────────────────────────────────────────────────────────────

def url(per):
    return f"{M.URL_DOCS}BASE+EEE+{per.month:02d}{per.year}.xlsx"


def _abrir(u):
    if sys.platform == "win32":
        os.startfile(u)   # navegador predeterminado
    else:
        webbrowser.open(u)


def bajar(per, espera=ESPERA_SEG):
    """Abre la BASE EEE del mes en el navegador y espera que llegue a Descargas. True si quedó en Inputs/raw."""
    dst = destino(per)
    if dst.exists():
        return True
    inicio = time.time() - 2
    print(f"  abriendo en el navegador: {dst.name}")
    _abrir(url(per))
    while time.time() - inicio < espera:
        time.sleep(2)
        barrer_descargas(desde=inicio)
        if dst.exists():
            print(f"    ok -> Inputs/raw/{dst.name}")
            return True
    print("    no llegó (¿no publicada aún, o el navegador pidió confirmar la descarga?)")
    return False


def periodo_probable(hoy=None):
    """Última EEE publicada: sale alrededor del día 10-11 de cada mes."""
    hoy = pd.Timestamp(hoy or dt.date.today())
    per = pd.Period(hoy, "M")
    return per if hoy.day >= 12 else per - 1


def descargar(periodo=None):
    """Baja con el navegador la BASE EEE (la del mes pedido o la última publicada). Devuelve el periodo."""
    print(f">> Descarga con el navegador (carpeta de descargas: {carpeta_descargas()})")
    previas = barrer_descargas()
    if previas:
        print(f"  {len(previas)} BASE EEE recogida(s) de Descargas")
    if periodo is not None:
        if bajar(periodo):
            return periodo
    else:
        per = periodo_probable()
        if bajar(per, espera=60):
            return per
        print(f"  La BASE EEE de {D.nombre_mes(per)} no llegó; pruebo con el mes anterior.")
        if bajar(per - 1):
            return per - 1
    sys.exit("No pude bajar la BASE EEE. Bájala a mano desde https://www.bcentral.cl/areas/encuestas-economicas "
             "(Descarga de microdatos) y vuelve a correr: se recoge sola de Descargas.")


def main(argv=None):
    ap = argparse.ArgumentParser(description="Descarga la BASE EEE abriéndola en el navegador.")
    ap.add_argument("--mes", help="encuesta AAAA-MM (por defecto, la última publicada)")
    a = ap.parse_args(argv)
    return descargar(pd.Period(a.mes, "M") if a.mes else None)


if __name__ == "__main__":
    main()
