# -*- coding: utf-8 -*-
"""Corre la Minuta IPEC: run minuta_ipec.py

Va en la carpeta IPEC, junto a Code, Inputs y Outputs. Ejecuta Code/minuta_ipec.py, que descarga los datos
del BCCh, actualiza Outputs/Base_IPEC.xlsx y arma la presentación Presentación_IPEC_<mes>_<año> (PPTX y PDF)
en Outputs.

Uso: abre este archivo en Spyder y presiona F5 (o, en la terminal: python run_minuta_ipec.py).
"""
import runpy
import sys
from pathlib import Path

SIN_DESCARGA = False   # True: usa el Inputs/ipec.csv que ya existe (no descarga)

SCRIPT = Path(__file__).resolve().parent / "Code" / "minuta_ipec.py"

if __name__ == "__main__":
    print(f"run {SCRIPT.name}")
    sys.argv = [str(SCRIPT)] + (["--sin-descarga"] if SIN_DESCARGA else [])
    sys.path.insert(0, str(SCRIPT.parent))
    runpy.run_path(str(SCRIPT), run_name="__main__")
