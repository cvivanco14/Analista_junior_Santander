# -*- coding: utf-8 -*-
"""Corre la Minuta IPC: run minuta_ipc.py

Va en la carpeta de la minuta (IPC), junto a Code, Inputs y Outputs. Ejecuta Code/minuta_ipc.py, que descarga los
índices del INE (o, si el cortafuego lo bloquea, los descarga a través de Excel con Lanzador_IPC.xlsm), arma la
Minuta_IPC_<mes>_<año>.pdf y la Presentación_IPC_<mes>_<año> (PPTX y PDF) en Outputs, y actualiza
Outputs/Base_IPC.xlsx (Cuadros, Velocidad, Indices_SA, Agregados_SA y los meses publicados de Indices y Productos).

Antes de cada minuta, completar EXPECTATIVAS (y VISION / COMENTARIO si corresponde) al inicio de Code/minuta_ipc.py.

Uso: abre este archivo en Spyder o VS Code y presiona F5 / Run (o, en la terminal: python run_minuta_ipc.py).
"""
import runpy
import sys
from pathlib import Path

SIN_DESCARGA = False       # True: usa los Excel del INE que ya están en Inputs/INE (no descarga)
MES = None                 # "2026-10" para rehacer la minuta de un mes anterior; None = último publicado
SIN_ANEXO = False          # True: el PDF sin el anexo de 172 subclases (más rápido)
SIN_PRESENTACION = False   # True: no arma la presentación
SIN_X13 = False            # True: no actualiza Indices_SA ni Agregados_SA (X-13 tarda ~3 minutos)
VIA_EXCEL = False          # True: fuerza la descarga a través de Excel (automático si Python no tiene internet)

SCRIPT = Path(__file__).resolve().parent / "Code" / "minuta_ipc.py"

if __name__ == "__main__":
    print(f"run {SCRIPT.name}")
    argumentos = ((["--sin-descarga"] if SIN_DESCARGA else []) + (["--mes", MES] if MES else [])
                  + (["--sin-anexo"] if SIN_ANEXO else []) + (["--sin-presentacion"] if SIN_PRESENTACION else [])
                  + (["--sin-x13"] if SIN_X13 else []) + (["--via-excel"] if VIA_EXCEL else []))
    sys.argv = [str(SCRIPT)] + argumentos
    sys.path.insert(0, str(SCRIPT.parent))
    runpy.run_path(str(SCRIPT), run_name="__main__")
