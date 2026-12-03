# -*- coding: utf-8 -*-
"""Lanzador de la Minuta EEE: abrir en Spyder o VS Code y presionar F5 / Run.

Descarga la última EEE publicada (y la anterior), lee las distribuciones de respuestas, arma la visión y genera
la presentación Santander (PPTX/PDF), Outputs/Minuta_EEE_<AAAA-MM>.html y Outputs/Datos_EEE_<AAAA-MM>.xlsx.
"""
import runpy
import sys
from pathlib import Path

MES = None              # p. ej. "2026-10" para una encuesta en particular; None = la última
SIN_DESCARGA = False    # True: usar solo las planillas que ya están en Inputs/raw

sys.argv = ["minuta_eee.py"] + (["--mes", MES] if MES else []) + (["--sin-descarga"] if SIN_DESCARGA else [])
runpy.run_path(str(Path(__file__).resolve().parent / "Code" / "minuta_eee.py"), run_name="__main__")
