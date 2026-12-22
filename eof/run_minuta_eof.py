# -*- coding: utf-8 -*-
"""Lanzador de la Minuta EOF (Pre RPM vs Post RPM): abrir en Spyder o VS Code y presionar F5 / Run.

Descarga las planillas nuevas de la EOF y la TPM efectiva, compara la encuesta previa y la posterior a la última
RPM que tiene ambas publicadas y genera la presentación Santander (PPTX/PDF), Outputs/Minuta_EOF_<AAAA-MM>.html y
Outputs/Datos_EOF_<AAAA-MM>.xlsx.
"""
import runpy
import sys
from pathlib import Path

RPM = None              # p. ej. "2026-09" para una reunión en particular; None = la última con Pre y Post
SIN_DESCARGA = False    # True: usar solo lo que ya está en Inputs (o en Descargas)
VIA_EXCEL = False       # True: bajar la TPM con Excel (Lanzador_IPC.xlsm); se activa solo si Python no tiene internet

sys.argv = (["minuta_eof.py"] + (["--rpm", RPM] if RPM else []) + (["--sin-descarga"] if SIN_DESCARGA else [])
            + (["--via-excel"] if VIA_EXCEL else []))
runpy.run_path(str(Path(__file__).resolve().parent / "Code" / "minuta_eof.py"), run_name="__main__")
