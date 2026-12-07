# -*- coding: utf-8 -*-
"""Lanzador de DESCARGA de la EEE para cuando el cortafuego bloquea a Python: abrir en Spyder o VS Code y F5.

Abre en el navegador (Edge/Chrome, que sí sale a internet) la BASE EEE (microdatos), espera a que llegue a la
carpeta Descargas y la deja en Inputs/raw. Después correr run_minuta_eee.py (con SIN_DESCARGA = True).

Si el navegador pregunta qué hacer con el archivo, elegir "Guardar"/"Mantener". La BASE EEE bajada a mano
desde https://www.bcentral.cl/areas/encuestas-economicas (Descarga de microdatos) también se recoge de Descargas.
"""
import runpy
import sys
from pathlib import Path

MES = None              # p. ej. "2026-11" para una encuesta en particular; None = la última publicada

sys.argv = ["descarga_navegador.py"] + (["--mes", MES] if MES else [])
runpy.run_path(str(Path(__file__).resolve().parent / "Code" / "descarga_navegador.py"), run_name="__main__")
