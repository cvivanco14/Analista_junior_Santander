# -*- coding: utf-8 -*-
"""DESCARGA de las planillas de la EOF con el navegador (cortafuego): abrir en Spyder o VS Code y F5.

Abre en el navegador los enlaces de las planillas que falten, las recoge de Descargas y las deja en Inputs/raw. Para una
encuesta recién publicada abre además la página del BCCh, donde hay que hacer clic en ella. Después correr
run_minuta_eof.py.
"""
import runpy
import sys
from pathlib import Path

TODAS = False           # True: bajar todas las planillas desde 2018 (70 MB), no solo las últimas

sys.argv = ["cortafuego_eof.py"] + (["--todas"] if TODAS else [])
runpy.run_path(str(Path(__file__).resolve().parent / "Code" / "cortafuego_eof.py"), run_name="__main__")
