# -*- coding: utf-8 -*-
"""Lanzador de la Minuta EEE: abrir en Spyder o VS Code y presionar F5 / Run.

Descarga la BASE EEE (microdatos: todas las respuestas desde 2001) y con ella recrea medianas, deciles y
distribuciones de la encuesta del mes y de la anterior; arma la visión y genera la presentación Santander
(PPTX/PDF), Outputs/Minuta_EEE_<AAAA-MM>.html y Outputs/Datos_EEE_<AAAA-MM>.xlsx.
"""
import runpy
import sys
from pathlib import Path

MES = None              # p. ej. "2026-10" para una encuesta en particular; None = la última
SIN_DESCARGA = False    # True: usar la BASE EEE que ya está en Inputs/raw (o en Descargas)
VIA_EXCEL = False       # True: descargar con Lanzador_IPC.xlsm; se activa solo si Python no tiene internet (cortafuego)

sys.argv = (["minuta_eee.py"] + (["--mes", MES] if MES else []) + (["--sin-descarga"] if SIN_DESCARGA else [])
            + (["--via-excel"] if VIA_EXCEL else []))
runpy.run_path(str(Path(__file__).resolve().parent / "Code" / "minuta_eee.py"), run_name="__main__")
