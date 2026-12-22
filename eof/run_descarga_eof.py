# -*- coding: utf-8 -*-
"""DESCARGA de la EOF cuando el cortafuego bloquea a Python: abrir en Spyder o VS Code y F5.

Abre en el navegador la página de encuestas del BCCh; hay que hacer clic en la última planilla de la EOF. El script la
recoge de Descargas y la deja en Inputs/raw. Después correr run_minuta_eof.py.
"""
import runpy
from pathlib import Path

runpy.run_path(str(Path(__file__).resolve().parent / "Code" / "cortafuego_eof.py"), run_name="__main__")
