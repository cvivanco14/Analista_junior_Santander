# -*- coding: utf-8 -*-
"""Corre la Minuta ENE (Encuesta Nacional de Empleo): run minuta_ene.py

Va en la carpeta ene, junto a Code, Inputs y Outputs. Ejecuta Code/minuta_ene.py, que descarga los cuadros de la ENE
del INE y arma en Outputs la minuta (PDF), la presentación (PPTX/PDF y _datos.xlsx), los bullets del flash de empleo
(Flash_ENE_<trimestre>.txt) y Base_ENE.xlsx. Las versiones anteriores pasan a Outputs/<año>/.

Uso: abre este archivo en Spyder y presiona F5 (o, en la terminal: python run_minuta_ene.py).
"""
import runpy
import sys
from pathlib import Path

EXPECTATIVA = None     # tasa de desocupación esperada por el mercado, en % (ej. 8.9); None: el flash no la menciona
SIN_DESCARGA = False   # True: usa los archivos del INE que ya están en Inputs (no descarga)
VIA_EXCEL = False      # True: fuerza la descarga a través de Excel (cortafuego; con Lanzador_IPC.xlsm). Si Python no
                       # tiene internet y está el lanzador, se usa Excel solo, aunque esto quede en False.

SCRIPT = Path(__file__).resolve().parent / "Code" / "minuta_ene.py"

if __name__ == "__main__":
    print(f"run {SCRIPT.name}")
    sys.argv = ([str(SCRIPT)] + (["--sin-descarga"] if SIN_DESCARGA else []) + (["--via-excel"] if VIA_EXCEL else [])
                + (["--expectativa", str(EXPECTATIVA)] if EXPECTATIVA is not None else []))
    sys.path.insert(0, str(SCRIPT.parent))
    runpy.run_path(str(SCRIPT), run_name="__main__")
