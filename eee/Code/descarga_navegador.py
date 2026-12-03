# -*- coding: utf-8 -*-
r"""
Descarga de la EEE a través del navegador (para cuando el cortafuego bloquea a Python)
=====================================================================================
El sitio del Banco Central está detrás de Incapsula: solo entrega las planillas a un navegador real.
Si Python no tiene internet (cortafuego) o no está Playwright, este módulo:

1. Abre cada planilla que falta en el navegador predeterminado (Edge/Chrome), que sí sale a internet.
2. Espera a que llegue a la carpeta Descargas y la mueve a Inputs/raw con el nombre que usa la minuta
   ("Datos mensuales noviembre 2026.xlsx", "Evolucion historica noviembre 2026.xlsx").

También recoge las planillas que ya estén en Descargas (por ejemplo, bajadas a mano desde
https://www.bcentral.cl/encuestas-economicas/resultados-anteriores-eee).

Uso: run_descarga_eee.py (F5) o  python descarga_navegador.py [--mes 2026-11] [--sin-historia]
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

URL_DOC = "https://www.bcentral.cl/documents/d/banco-central/"
ESPERA_SEG = 90          # tiempo máximo de espera por cada planilla
PATRON = re.compile(r"(datos|evolucion)[ _+-](mensuales|historica)[ _+-](" + "|".join(D.MESES) + r")[ _+-](\d{4})")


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
    """('datos'|'evolucion', Period) a partir del nombre de un archivo descargado, o None."""
    n = D._sin_tildes(nombre).lower()
    if not re.search(r"\.xlsx?$", n):
        return None
    m = PATRON.search(n)
    if not m:
        return None
    per = pd.Period(year=int(m.group(4)), month=D.MESES.index(m.group(3)) + 1, freq="M")
    return ("datos" if m.group(1) == "datos" else "evolucion"), per


def _es_excel(ruta):
    try:
        with open(ruta, "rb") as f:
            return f.read(2) == b"PK" and ruta.stat().st_size > 10_000
    except OSError:
        return False


def destino(tipo, per):
    return D.archivo_datos(per) if tipo == "datos" else D.archivo_evolucion(per)


def barrer_descargas(desde=None):
    """Mueve a Inputs/raw las planillas EEE que estén en Descargas (las más nuevas si hay repetidas).
    desde: solo archivos modificados después de ese instante (timestamp). Devuelve [(tipo, periodo)]."""
    D.RAW.mkdir(parents=True, exist_ok=True)
    carpeta = carpeta_descargas()
    if not carpeta.is_dir():
        return []
    movidas = []
    for f in sorted(carpeta.iterdir(), key=lambda x: x.stat().st_mtime):
        c = reconocer(f.name) if f.is_file() else None
        if not c or (desde and f.stat().st_mtime < desde) or not _es_excel(f):
            continue
        dst = destino(*c)
        try:
            shutil.move(str(f), str(dst))       # la más nueva queda al final
            movidas.append(c)
        except OSError as e:
            print(f"  aviso: no pude mover {f.name} ({e})")
    return movidas


# ─────────────────────────────────────────────────────────────────────────────
# descarga con el navegador
# ─────────────────────────────────────────────────────────────────────────────

def urls(tipo, per):
    mes = f"{D.MESES[per.month - 1]}-{per.year}"
    base = "datos-mensuales" if tipo == "datos" else "evolucion-historica"
    return [f"{URL_DOC}{base}-{mes}-xlsx", f"{URL_DOC}{base}-{mes}"]   # mayo 2026 se publicó sin "-xlsx"


def _abrir(url):
    if sys.platform == "win32":
        os.startfile(url)   # navegador predeterminado
    else:
        webbrowser.open(url)


def bajar(tipo, per, espera=ESPERA_SEG):
    """Abre la planilla en el navegador y espera que llegue a Descargas. True si quedó en Inputs/raw."""
    dst = destino(tipo, per)
    if dst.exists():
        return True
    for url in urls(tipo, per):
        inicio = time.time() - 2
        print(f"  abriendo en el navegador: {dst.name}")
        _abrir(url)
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


def descargar(periodo=None, meses_historia=12, evolucion=True):
    """Baja con el navegador lo que falte: Datos mensuales del mes, del anterior y de los meses de historia
    (para la serie de % sobre la meta) y la Evolución histórica del mes. Devuelve el periodo."""
    print(f">> Descarga con el navegador (carpeta de descargas: {carpeta_descargas()})")
    previas = barrer_descargas()
    if previas:
        print(f"  {len(previas)} planilla(s) recogidas de Descargas")
    if periodo is None:
        periodo = periodo_probable()
        if not bajar("datos", periodo, espera=60):
            print(f"  La EEE de {D.nombre_mes(periodo)} no llegó; pruebo con el mes anterior.")
            periodo -= 1
            if not bajar("datos", periodo):
                sys.exit("No pude bajar la EEE. Bájala a mano desde la página de resultados anteriores y vuelve a "
                         "correr (se recoge sola de Descargas).")
    pedidos = [("datos", periodo), ("datos", periodo - 1)]
    if evolucion:
        pedidos.append(("evolucion", periodo))
    pedidos += [("datos", periodo - i) for i in range(2, meses_historia)]
    faltan = [(t, p) for t, p in pedidos if not destino(t, p).exists()]
    print(f"  EEE {D.nombre_mes(periodo)}: {len(pedidos) - len(faltan)} de {len(pedidos)} planillas ya están; "
          f"faltan {len(faltan)}")
    malos = [destino(t, p).name for t, p in faltan if not bajar(t, p)]
    if malos:
        print("  ⚠️ No llegaron: " + ", ".join(malos) + ".\n     Se pueden bajar a mano desde "
              "https://www.bcentral.cl/encuestas-economicas/resultados-anteriores-eee (quedan en Descargas y "
              "la minuta las recoge sola).")
    return periodo


def main(argv=None):
    ap = argparse.ArgumentParser(description="Descarga la EEE abriendo las planillas en el navegador.")
    ap.add_argument("--mes", help="encuesta AAAA-MM (por defecto, la última publicada)")
    ap.add_argument("--sin-historia", action="store_true", help="solo el mes y el anterior (sin la serie de 12 meses)")
    a = ap.parse_args(argv)
    per = pd.Period(a.mes, "M") if a.mes else None
    return descargar(per, meses_historia=2 if a.sin_historia else 12)


if __name__ == "__main__":
    main()
