# -*- coding: utf-8 -*-
"""Lanzador de la Minuta EOF (última encuesta vs la anterior): abrir en Spyder o VS Code y presionar F5 / Run.

Descarga las planillas nuevas de la EOF y la TPM efectiva, compara la última encuesta publicada (Pre o Post RPM) con la
anterior y genera la presentación Santander (PPTX/PDF), Outputs/Minuta_EOF_<AAAA-MM>_<Pre|Post>.html y
Outputs/Datos_EOF_<AAAA-MM>_<Pre|Post>.xlsx.
"""
import runpy
import sys
from pathlib import Path

ENCUESTA = None         # p. ej. "2026-10-Post" para una encuesta en particular; None = la última publicada
SIN_DESCARGA = False    # True: usar solo lo que ya está en Inputs (o en Descargas)
BAJAR_RAW = False       # True: dejar en Inputs/raw TODAS las planillas desde 2018 (70 MB); False: solo las que faltan
VIA_EXCEL = False       # True: cortafuego (planillas con el navegador y TPM con Lanzador_IPC.xlsm); si Python no tiene
                        #       internet se activa solo

sys.argv = (["minuta_eof.py"] + (["--encuesta", ENCUESTA] if ENCUESTA else []) + (["--sin-descarga"] if SIN_DESCARGA else [])
            + (["--bajar-raw"] if BAJAR_RAW else []) + (["--via-excel"] if VIA_EXCEL else []))
runpy.run_path(str(Path(__file__).resolve().parent / "Code" / "minuta_eof.py"), run_name="__main__")
