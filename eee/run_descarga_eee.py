# -*- coding: utf-8 -*-
"""Lanzador de DESCARGA de la EEE para cuando el cortafuego bloquea a Python: abrir en Spyder o VS Code y F5.

Abre en el navegador (Edge/Chrome, que sí sale a internet) cada planilla de la EEE que falte, espera a que
llegue a la carpeta Descargas y la deja en Inputs/raw con el nombre que usa la minuta. Después correr
run_minuta_eee.py (con SIN_DESCARGA = True).

Si el navegador pregunta qué hacer con el archivo, elegir "Guardar"/"Mantener". Las planillas bajadas a mano
desde https://www.bcentral.cl/encuestas-economicas/resultados-anteriores-eee también se recogen de Descargas.
"""
import runpy
import sys
from pathlib import Path

MES = None              # p. ej. "2026-11" para una encuesta en particular; None = la última publicada
SIN_HISTORIA = False    # True: solo el mes y el anterior (sin los 12 meses de la serie de % sobre la meta)

sys.argv = ["descarga_navegador.py"] + (["--mes", MES] if MES else []) + (["--sin-historia"] if SIN_HISTORIA else [])
runpy.run_path(str(Path(__file__).resolve().parent / "Code" / "descarga_navegador.py"), run_name="__main__")
