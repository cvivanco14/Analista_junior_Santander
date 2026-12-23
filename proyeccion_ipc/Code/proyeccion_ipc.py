# -*- coding: utf-8 -*-
r"""Proyección del IPC de Chile (base 2023=100): modelos, proyecciones, nowcast, Excel y reporte.

Un solo script que hace todo el flujo:
  1. Descargas  : BDE del Banco Central (macro y expectativas) e INE (IPC por producto y subclase).
  2. Base       : 283 productos y 172 subclases (2018 en adelante), 11 bloques sin volátiles / volátiles
                  (desde 1998), agregados analíticos y difusión. Se valida contra lo publicado por el INE.
  3. Nowcast    : combustibles con los informes semanales de ENAP (tabla incluida en este archivo) y alimentos con
                  fotos diarias de precios de supermercados (índice Jevons por producto, como el INE).
  4. Modelo A   : agregados por bloques (Carlomagno-Fornero-Sansone y Carlomagno-Espasa).
  5. Modelo B   : 172 subclases ancladas a expectativas, con corrección de error de tendencia común.
  6. Evaluación : recursiva fuera de muestra de ambos modelos, su combinación, benchmarks y la EEE.
  7. Salidas    : Excel autocontenido con fórmulas, reporte HTML y tablas CSV.

Carpetas (relativas a este script, sirven en cualquier computador):
    <proyeccion_ipc>\Code\       proyeccion_ipc.py (este archivo)
    <proyeccion_ipc>\Inputs\     insumos fijos: IPC_2023_Automatizado_v2.xlsx (historia 2018-2022 de productos
                                 y 1998-2017 de bloques), matriz_productos.csv, difusion_historica.csv y
                                 Apuntes_IPC_Chile.html (plantilla del reporte)
    <proyeccion_ipc>\Inputs\INE\ Excel descargados del INE (se reemplazan en cada corrida)
    <proyeccion_ipc>\Inputs\BDE\ series descargadas de la BDE (se reemplazan en cada corrida)
    <proyeccion_ipc>\Inputs\Supermercados\ fotos diarias de precios de Jumbo, Santa Isabel y Tottus (se acumulan)
    <proyeccion_ipc>\Outputs\    Base_Proyecciones_IPC.xlsx (libro de trabajo), Proyeccion_IPC_completo.xlsx (todas las
                                 hojas, se reescribe), Proyeccion_IPC_Chile_modelos.html y tablas\
    <minuta>\Outputs\Base_IPC.xlsx  base de la Minuta IPC (sin proyecciones): de ahí se copia una vez Perfil_Agregados

Uso (no hay que editar nada; en Spyder basta F5):
    python proyeccion_ipc.py                 # descarga BDE e INE, modela y genera las salidas
    python proyeccion_ipc.py --sin-descarga  # usa lo ya descargado en Inputs\INE y Inputs\BDE
    python proyeccion_ipc.py --sin-reporte   # sin el HTML (no requiere pandoc)
    python proyeccion_ipc.py --solo-scraping # solo la foto diaria de precios de supermercados (correr todos los días)
    python proyeccion_ipc.py --via-excel     # cortafuego: Excel oculto descarga y corre todo (automático si
                                             # Python no tiene internet y existe Lanzador_IPC.xlsm)
    python proyeccion_ipc.py --desde-macro   # sin red: lo llama la macro de Excel (Lanzador_IPC.xlsm)
    python proyeccion_ipc.py --rehacer-base  # pega en Base_Proyecciones_IPC.xlsx todas las hojas, no solo las mensuales
    python proyeccion_ipc.py --crear-base-ipc  # una vez: deja Base_IPC.xlsx de la minuta sin proyecciones (hojas de
                                             # datos y fórmulas hasta 2027, borra las de proyección y la CBA)

Base_Proyecciones_IPC.xlsx nunca se reemplaza: cada mes se pegan solo Velocidad, Resumen_Proyecciones, Bloques,
Proy_mm Modelo, Proy_mm, Nowcast_ENAP, Supermercados y Macro_BDE (Proy_mm Juicio, con los ajustes por subclase, no se
toca), y se escriben los meses publicados de Indices y Productos;
el resto del libro son fórmulas que se nutren de ellas. Si el cortafuego no deja que Python descargue, Lanzador_IPC.xlsm
(macro minuta_ipc\Code\LanzadorIPC.bas, común con la minuta) descarga con Excel, corre este script con --desde-macro y
pega los resultados (con respaldo en Outputs\respaldo).

Credenciales del BCCh (una vez por computador; nunca se escriben en este archivo). API Key Token:
  macOS (consola de Spyder; queda en el Llavero):
    import keyring, getpass; keyring.set_password('estudios_santander', 'BDE_TOKEN', getpass.getpass('Token BCCh: '))
  Windows, Anaconda Prompt o cmd (comillas DOBLES):   setx BDE_TOKEN "tu_token"
  Windows, PowerShell (comillas SIMPLES):             setx BDE_TOKEN 'tu_token'
  (con setx, luego cerrar y abrir Spyder / VS Code). También acepta la variable BCCH_API_token,
  o usuario y clave de la API en BCCH_USER y BCCH_PASS.

Requisitos: pandas, numpy, scipy, statsmodels, openpyxl, matplotlib, requests, bcchapi, keyring; pandoc para el
reporte HTML y, opcional, LibreOffice para dejar el Excel con los valores ya calculados.
"""
import os
# Un solo hilo para el álgebra lineal: con las matrices chicas de estos modelos, coordinar varios hilos cuesta más
# que el cálculo (el Modelo C estima miles de regresiones; con un hilo es ~20 veces más rápido). Antes de numpy.
for _v in ("OPENBLAS_NUM_THREADS", "OMP_NUM_THREADS", "MKL_NUM_THREADS"):
    os.environ.setdefault(_v, "1")

import argparse
import base64
import io
import json
import re
import shutil
import subprocess
import sys
import time
import urllib.parse
import urllib.request
import warnings
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd

warnings.filterwarnings("ignore")

# Carpetas del proyecto: Code/ (este archivo), Inputs/ y Outputs/
CODE = Path(__file__).resolve().parent
PROYECTO = CODE.parent
INPUTS = PROYECTO / "Inputs"
D_INE = INPUTS / "INE"                     # Excel descargados del INE
D_BDE = INPUTS / "BDE"                     # series descargadas de la BDE
OUTPUTS = PROYECTO / "Outputs"
TABLAS = OUTPUTS / "tablas"
XLS_AUTOMATIZADO = INPUTS / "IPC_2023_Automatizado_v2.xlsx"
H_FIN = pd.Period("2027-12", "M")            # último mes proyectado

# =====================================================================================================
# 0. PARÁMETROS Y DATOS INCLUIDOS EN EL SCRIPT
# =====================================================================================================
BDE_MENSUAL = [
    ("ipc", "G073.IPC.IND.2023.M", "IPC general, empalme BCCh"),
    ("ipc_sv", "G073.IPCSV.IND.2023.M", "IPC sin volátiles"),
    ("ipc_vol", "G073.IPCV.IND.2023.M", "IPC volátiles"),
    ("ipc_sae_ine", "F074.IPCSAE.IND.Z.EP23.Z.M", "IPC SAE (INE), empalmado base 2023"),
    ("ipc_ene_ine", "F074.IPCE.IND.Z.EP23.Z.M", "IPC Energía (INE), empalmado base 2023"),
    ("imacec_sa", "F032.IMC.IND.Z.Z.EP18.Z.Z.1.M", "Imacec desestacionalizado (2018=100)"),
    ("desempleo_sa", "F049.DES.TAS.INE.10.M", "Tasa de desocupación desestacionalizada (%)"),
    ("rem_nom", "G049.RMM.IND.INE23.NE.M", "Índice nominal de remuneraciones (2023=100)"),
    ("tcn", "F073.TCO.PRE.HIST.M", "Dólar observado, promedio mensual"),
    ("tcr", "F073.TCR.IND.199101.M", "Tipo de cambio real (1986=100)"),
    ("brent", "F019.PPB.PRE.41AB.M", "Petróleo Brent (US$/bbl)"),
    ("wti", "F019.PPB.PRE.41B.M", "Petróleo WTI (US$/bbl)"),
    ("cobre", "F019.PPB.PRE.40.M", "Cobre BML (US$/lb)"),
    ("fao", "F019.PPBA.INP.46T.M", "Índice FAO de alimentos (2014-16=100)"),
    ("eee_mm_mes", "F089.IPC.VAR.11.M", "EEE: inflación del mes (% m/m)"),
    ("eee_mm_sig", "F089.IPC.VAR.24.M", "EEE: inflación del mes siguiente (% m/m)"),
    ("eee_11m", "F089.IPC.V12.14.M", "EEE: inflación en 11 meses (% a/a)"),
    ("eee_23m", "F089.IPC.V12.15.M", "EEE: inflación en 23 meses (% a/a)"),
    ("eee_dic26", "F089.IPC.V12.2026.M", "EEE: inflación diciembre 2026 (% a/a)"),
    ("eee_dic27", "F089.IPC.V12.2027.M", "EEE: inflación diciembre 2027 (% a/a)"),
    ("eee_sv_dic26", "F089.IPCSV.V12.2026.M", "EEE: IPC SV diciembre 2026 (% a/a)"),
    ("eee_sv_dic27", "F089.IPCSV.V12.2027.M", "EEE: IPC SV diciembre 2027 (% a/a)"),
]
BDE_DIARIO = [
    ("tcn_d", "F073.TCO.PRE.Z.D", "Dólar observado diario"),
    ("wti_d", "F019.PPB.PRE.41B.D", "Petróleo WTI diario"),
    ("bei_swap_1a", "F022.SWSP.TAS.AN01.Z.Z.D", "Compensación inflacionaria swaps 1 año (%)"),
    ("bei_swap_2a", "F022.SWSP.TAS.AN02.Z.Z.D", "Compensación inflacionaria swaps 2 años (%)"),
]

# Archivos del INE (carpeta "Cuadros estadísticos" del IPC); se buscan por título en su API de archivos.
# Cuadros del IPC base 2023 del INE.
_INE_DOCS = ("https://www.ine.gob.cl/docs/default-source/%C3%ADndice-de-precios-al-consumidor/cuadros-estadisticos/"
             "base-anual-2023_100/")
INE_URLS = {   # archivo en Inputs\\INE -> URL estable (sin el parámetro de versión, entrega siempre la última)
    "ipc_base2023.xlsx": _INE_DOCS + "series-de-tiempo/ipc-xls.xlsx",
    "ipc_referencial_2023.xlsx": _INE_DOCS + "series-referenciales/ipc-referencial-base-2023-xls.xlsx",
    "analiticos_base2023.xlsx": _INE_DOCS + "series-de-tiempo/analiticos-xls.xlsx",
}

# Informes semanales de ENAP (variación del precio mayorista, $/litro, por fecha de vigencia).
# Recopilados desde la prensa porque enap.cl no es accesible desde el entorno; la fuente de cada fecha está
# en ENAP_FUENTES. Gasolina = 93 octanos (la de 97 varía igual o casi igual).
ENAP_INFORMES = [  # (vigencia, gasolina, diésel, parafina)
    ("2026-05-28", -0.3, -65.0, 0.0), ("2026-06-18", -95.0, -117.5, 0.0), ("2026-07-02", 0.0, 0.0, 0.0),
    ("2026-07-09", -100.3, -155.4, 0.0), ("2026-07-30", 32.9, 28.5, 0.0), ("2026-08-06", 0.0, 0.0, 0.0),
    ("2026-08-20", 34.8, 97.4, 0.0), ("2026-09-10", 35.0, 89.0, 0.0), ("2026-10-01", 39.4, 95.0, 281.8),
    ("2026-10-08", 0.0, 0.0, -32.7), ("2026-10-15", 0.0, 0.0, 5.1), ("2026-10-22", 41.3, 91.5, 24.8),
    ("2026-11-05", 0.0, 0.0, 0.0), ("2026-11-12", 38.7, 41.9, 11.5), ("2026-11-19", -38.7, -141.9, -9.4),
    ("2026-11-26", 0.0, 0.0, 54.1),
]
ENAP_FUENTES = {
    "2026-05-28": "https://www.meganoticias.cl/nacional/523134-baja-precio-bencina-petroleo-diesel-combustubles-27-05-2026.html",
    "2026-06-18": "https://www.t13.cl/noticia/nacional/negocios/enap-confirma-baja-precio-las-bencinas-17-6-2026",
    "2026-07-02": "https://www.concierto.cl/2026/07/enap-confirma-el-nuevo-precio-de-la-bencina-en-chile-desde-el-jueves-2-de-julio/",
    "2026-07-09": "https://www.biobiochile.cl/noticias/economia/actualidad-economica/2026/07/08/confirmado-bencinas-caen-100-por-litro-segun-informe-de-la-enap.shtml",
    "2026-07-30": "https://radio.uchile.cl/2026/07/30/enap-bencinas-de-93-y-97-aumentaran-329-pesos-por-litro/",
    "2026-08-06": "https://www.concierto.cl/2026/08/enap-confirma-el-nuevo-precio-de-la-bencina-en-chile-desde-el-jueves-6-de-agosto/",
    "2026-08-20": "https://www.meganoticias.cl/nacional/529754-sube-valor-bencina-precio-gasolina-combustibles-petroleo-diesel-jueves-20-agosto-parafina-19-08-2026.html",
    "2026-09-10": "https://www.epicentrochile.com/2026/09/09/nuevo-golpe-al-bolsillo-enap-anuncia-alzas-de-35-en-bencinas-y-casi-90-en-el-diesel/",
    "2026-10-01": "https://www.emol.com/noticias/Economia/2026/09/30/1212882/alza-precios-combustibles-diesel-enap.html",
    "2026-10-08": "https://www.redimin.cl/enap-anuncia-baja-de-32-7-en-la-parafina-y-mantiene-sin-variaciones-las-bencinas-y-el-diesel",
    "2026-10-15": "https://www.concierto.cl/2026/10/enap-confirma-el-nuevo-precio-de-las-bencinas-en-chile-desde-el-jueves-15-de-octubre/",
    "2026-10-22": "https://www.biobiochile.cl/noticias/economia/tu-bolsillo/2026/10/21/enap-confirma-fuerte-alza-de-combustibles-bencinas-subiran-413-y-diesel-se-dispara-915-por-litro.shtml",
    "2026-11-05": "https://www.diarioconcepcion.cl/ciudad/2026/11/05/enap-informe-semanal-precios-combustibles.html",
    "2026-11-12": "https://www.meganoticias.cl/nacional/536127-cuanto-sube-la-bencina-petroleo-diesel-jueves-informe-enap-paro-camioneros-combustibles-11-11-2026.html",
    "2026-11-19": "https://www.biobiochile.cl/noticias/economia/actualidad-economica/2026/11/18/combustibles-congelados-hasta-abril-de-2027-enap-confirma-baja-en-precios-a-partir-de-este-jueves.shtml",
    "2026-11-26": "https://duplos.cl/dato-util/enap-precios-combustibles-26-noviembre-2026-bencinas-diesel-parafina-af604b11fc/286904/2026/11/26/",
}
# Precio promedio a público (CNE, vía agregadores) en una fecha: ancla de la reconstrucción del precio diario.
ENAP_ANCLAS = {"gasolina": ("2026-09-29", 1459.0), "diesel": ("2026-10-25", 1586.0)}
# Escenario de los próximos meses. La Ley 21.857 (publicada el 18-nov-2026) fija un techo hasta el 7-abr-2027: las
# bencinas no pueden superar su precio del 5-nov y el diésel, ese valor menos $100/l. ENAP aplicó la rebaja el 19-nov.
# Con el petróleo alto el techo es vinculante: no se suponen nuevos cambios hasta abril. Desde abril vuelve el MEPCO y
# los combustibles se proyectan con los modelos.
ENAP_ESCENARIOS = {"Techo legal hasta 7-abr-2027": []}
ENAP_ESCENARIO_CENTRAL = "Techo legal hasta 7-abr-2027"
ENAP_HASTA = pd.Period("2027-03", "M")       # último mes con nowcast de combustibles (techo vigente)
ENAP_FUENTES_ESCENARIO = [
    "https://www.diarioconcepcion.cl/politica/2026/11/17/senado-despacha-ley-freno-alza-combustibles-rebaja.html",
    "https://www.latercera.com/pulso/noticia/subsecretario-de-hacienda-dice-que-los-precios-de-los-combustibles-podrian-volver-a-subir-en-abril-pero-destacarta-nuevo-bencinazo/",
]
PROD_ENAP = {"gasolina": 72221, "diesel": 72211}
PARAFINA = 44311      # el INE la deja sin variación fuera de la temporada de calefacción (abril-agosto)

# Bloques hoja de la descomposición IPC SV / volátiles (columna de matriz_productos.csv).
BLOQUES = {
    "Alim_SV": ("Alimentos no volátiles", "Alimentos no volátiles"),
    "Bs_sv_ex_alim": ("Bienes SV excl. alimentos", "Bienes sv. ex. alim."),
    "ss_sv_ai": ("Servicios SV administrados e indexados", "Servicios_A&I_sv"),
    "ss_sv_ex_ai": ("Servicios SV resto", "Servicios_ Resto_sv"),
    "elec": ("Electricidad", "Electricidad_v"),
    "comb": ("Combustibles", "Combustible_v"),
    "alim_rest_vol": ("Alimentos volátiles resto", "Alim. Resto_v"),
    "fyv": ("Frutas y verduras", "FyV (proxy)_v"),
    "bs_vol": ("Bienes volátiles", "Bienes volát."),
    "ss_v_ai": ("Servicios volátiles adm. e indexados", "Servicios_A&I_v"),
    "ss_v_ex_ai": ("Servicios volátiles resto", "Servicios_Resto_v"),
}
HOJAS = list(BLOQUES)
SV = ["Alim_SV", "Bs_sv_ex_alim", "ss_sv_ai", "ss_sv_ex_ai"]
VOL = [b for b in HOJAS if b not in SV]
ENERGIA_INE = [44111, 44211, 44221, 44311, 44411, 72211, 72221]
# Agregados que se reportan: (nombre, definición). Definición = lista de bloques o una regla por producto.
AGREGADOS = {
    "IPC": HOJAS,
    "IPC sin volátiles": SV,
    "Bienes SV": ["Alim_SV", "Bs_sv_ex_alim"],
    "Servicios SV": ["ss_sv_ai", "ss_sv_ex_ai"],
    "IPC volátiles": VOL,
    "Energía volátil": ["elec", "comb"],
    "Alimentos volátiles": ["alim_rest_vol", "fyv"],
    "Resto volátiles": ["bs_vol", "ss_v_ai", "ss_v_ex_ai"],
    "Volátiles excl. energía": ["alim_rest_vol", "fyv", "bs_vol", "ss_v_ai", "ss_v_ex_ai"],
    "Alimentos": ["Alim_SV", "alim_rest_vol", "fyv"],
    "Energía (INE)": "energia_ine",
    "IPC SAE (INE)": "sae_ine",
    # bloques hoja y servicios volátiles (clases del cuadro "Resumen Proyecciones" del Excel automatizado)
    "Alimentos no volátiles": ["Alim_SV"],
    "Bienes SV excl. alimentos": ["Bs_sv_ex_alim"],
    "Servicios SV adm. e indexados": ["ss_sv_ai"],
    "Servicios SV resto": ["ss_sv_ex_ai"],
    "Electricidad": ["elec"],
    "Combustibles": ["comb"],
    "Alimentos volátiles resto": ["alim_rest_vol"],
    "Frutas y verduras": ["fyv"],
    "Bienes volátiles": ["bs_vol"],
    "Servicios volátiles": ["ss_v_ai", "ss_v_ex_ai"],
    "Servicios volátiles adm. e indexados": ["ss_v_ai"],
    "Servicios volátiles resto": ["ss_v_ex_ai"],
}
# Componentes del Modelo C: los de la tabla 1 de Carlomagno y Torres (2020, canasta 2018) llevados a la canasta 2023.
# Hojas (componentes base): cada subclase pertenece a una; regla = [(división, prefijo de grupo-clase-subclase)].
COMPONENTES_C = [
    # código, nombre, grupo, reglas
    ("PAN", "Pan y cereales", "Resto de alimentos", [("1", "11")]),
    ("CAR", "Carnes, pescados y mariscos", "Resto de alimentos", [("1", "12"), ("1", "13")]),
    ("LAC", "Productos lácteos y huevos", "Resto de alimentos", [("1", "14")]),
    ("BEB", "Bebidas no alcohólicas", "Resto de alimentos", [("1", "2")]),
    ("FYV", "Frutas y verduras frescas", "Alimentos", [("1", "161"), ("1", "171"), ("1", "172"), ("1", "174"),
                                                          ("1", "175")]),
    ("OAL", "Otros alimentos", "Resto de alimentos", [("1", "")]),
    ("ELE", "Electricidad", "Energía (INE)", [("4", "411")]),
    ("COM", "Combustibles", "Energía (INE)", [("4", "42"), ("4", "43"), ("4", "44"), ("7", "22")]),
    ("ALC", "Bebidas alcohólicas", "Bienes SAE", [("2", "1")]),
    ("CIG", "Cigarrillos", "Bienes SAE", [("2", "2")]),
    ("VES", "Vestuario y calzado", "Bienes SAE", [("3", "11"), ("3", "12"), ("3", "2")]),
    ("VIV", "Vivienda (materiales)", "Bienes SAE", [("4", "211")]),
    ("EQE", "Equipamiento electrónico (hogar y TIC)", "Bienes SAE", [("5", "31"), ("5", "32"), ("8", "1")]),
    ("REQ", "Resto equipamiento vivienda", "Bienes SAE", [("5", "11"), ("5", "2"), ("5", "4"), ("5", "5"),
                                                           ("5", "61")]),
    ("BSA", "Bienes de salud", "Bienes SAE", [("6", "1")]),
    ("AUT", "Automóvil nuevo", "Bienes SAE", [("7", "111")]),
    ("OBT", "Otros bienes de transporte", "Bienes SAE", [("7", "1"), ("7", "21")]),
    ("PAQ", "Paquete turístico", "Bienes SAE", [("9", "811")]),
    ("REC", "Artículos de recreación y personales", "Bienes SAE", [("9", "1"), ("9", "2"), ("9", "3"), ("9", "5"),
                                                                    ("9", "7"), ("13", "11"), ("13", "2")]),
    ("ARR", "Arriendo", "Servicios SAE", [("4", "111")]),
    ("AGU", "Agua potable", "Servicios SAE", [("4", "311")]),
    ("GCO", "Gasto común", "Servicios SAE", [("4", "331")]),
    ("OSV", "Otros servicios de vivienda y reparaciones", "Servicios SAE", [("4", "221"), ("4", "321"), ("3", "131"),
                                                                            ("5", "121"), ("5", "331")]),
    ("SDO", "Servicios domésticos", "Servicios SAE", [("5", "621")]),
    ("SSA", "Servicios de salud", "Servicios SAE", [("6", "")]),
    ("AER", "Transporte aéreo", "Servicios SAE", [("7", "32")]),
    ("BUS", "Bus (transporte colectivo)", "Servicios SAE", [("7", "311")]),
    ("OST", "Otros servicios de transporte", "Servicios SAE", [("7", "")]),
    ("TEL", "Servicios de telecomunicaciones", "Servicios SAE", [("8", "2")]),
    ("SRE", "Servicios de recreación y alojamiento", "Servicios SAE", [("9", "4"), ("9", "6"), ("11", "2")]),
    ("EDU", "Educación", "Servicios SAE", [("10", "")]),
    ("SAL", "Servicios de alimentación", "Servicios SAE", [("11", "1")]),
    ("GFI", "Gasto financiero", "Servicios SAE", [("12", "2")]),
    ("OSE", "Otros servicios", "Servicios SAE", [("12", ""), ("13", "")]),
]
# Agregados del modelo (tabla 1): por componentes, por bloques SV/volátiles o por subclases. La clave es el nombre
# de la serie (los que ya existen en AGREGADOS usan ese nombre).
SAL_ALTA = ["5621", "4221", "3131", "5121", "5331", "7231", "13121", "13122", "13311", "9411", "13411"]
AGREGADOS_C = [
    # nombre, nombre en la tabla, definición
    ("IPC", "IPC", ("comp", None)),
    ("IPC SAE (INE)", "IPC SAE", ("comp", ["Bienes SAE", "Servicios SAE"])),
    ("IPC sin volátiles", "IPC sin volátiles", ("agr", None)),
    ("Alimentos", "Alimentos", ("comp", ["Resto de alimentos", "Alimentos"])),
    ("Resto de alimentos", "Resto de alimentos", ("comp", ["Resto de alimentos"])),
    ("Energía (INE)", "Energía", ("comp", ["Energía (INE)"])),
    ("Bienes SAE", "Bienes SAE", ("comp", ["Bienes SAE"])),
    ("Servicios SAE", "Servicios SAE", ("comp", ["Servicios SAE"])),
    ("Servicios adm. e indexados", "Servicios administrados e indexados", ("bloques", ["ss_sv_ai", "ss_v_ai"])),
    ("Servicios resto", "Servicios resto", ("bloques", ["ss_sv_ex_ai", "ss_v_ex_ai"])),
    ("Servicios elasticidad salario alta", "Servicios elasticidad salario alta", ("sc", SAL_ALTA)),
    ("Servicios correlacionados con salarios", "Servicios correlacionados con salarios",
     ("sc", SAL_ALTA + ["10111", "10211", "10311", "10411", "10412", "6211", "6221", "6311", "6411", "6412",
                        "11111"])),
    ("Bienes SV", "Bienes SV", ("agr", None)),
    ("Servicios SV", "Servicios SV", ("agr", None)),
    ("IPC volátiles", "IPC volátiles", ("agr", None)),
    ("Bienes SV excl. alimentos", "Bienes SV excl. alimentos", ("agr", None)),
    ("Alimentos no volátiles", "Alimentos no volátiles", ("agr", None)),
    ("Alimentos volátiles", "Alimentos volátiles", ("agr", None)),
    ("Energía volátil", "Energía volátil", ("agr", None)),
    ("Resto volátiles", "Resto volátiles", ("agr", None)),
]
AGREG_INTERES_C = ["IPC", "IPC SAE (INE)", "IPC sin volátiles"]      # en la minuta: los 3 que no son "bloques"
# historia antes de 2018 para los componentes (empalme con el bloque más parecido)
EMPALME_C = {"FYV": ["fyv"], "ELE": ["elec"], "COM": ["comb"]}
# Restricción por grupos (juicio económico sobre los candidatos del modelo general, como en el BCCh): cada serie solo
# puede usar los rezagos de los bloques y variables macro de su grupo. "Indexación" = rezagos del IPC (servicios).
GRUPOS_C = {
    "alimentos": {"bloques": ["Alimentos no volátiles", "Alimentos volátiles resto", "Frutas y verduras"],
                  "macro": ["fao", "dolar", "wti", "brent", "imacec", "desempleo"]},
    "energia": {"bloques": ["Electricidad", "Combustibles"], "macro": ["wti", "brent", "dolar", "fao"]},
    "bienes": {"bloques": ["Bienes SV excl. alimentos", "Bienes volátiles"],
               "macro": ["dolar", "imacec", "desempleo", "wti"]},
    "servicios": {"bloques": ["Servicios SV administrados e indexados", "Servicios SV resto",
                              "Servicios volátiles adm. e indexados", "Servicios volátiles resto"],
                  "macro": ["remuneraciones", "imacec", "desempleo"], "indexacion": True},
}
GRUPO_DE_C = {   # agregados (los componentes toman el de su grupo en COMPONENTES_C); los no listados: sin restricción
    "Alimentos": "alimentos", "Resto de alimentos": "alimentos", "Alimentos no volátiles": "alimentos",
    "Alimentos volátiles": "alimentos", "Energía (INE)": "energia", "Energía volátil": "energia",
    "Bienes SAE": "bienes", "Bienes SV excl. alimentos": "bienes", "Servicios SAE": "servicios",
    "Servicios SV": "servicios", "Servicios adm. e indexados": "servicios", "Servicios resto": "servicios",
    "Servicios elasticidad salario alta": "servicios", "Servicios correlacionados con salarios": "servicios",
}
GRUPO_COMPONENTE_C = {"Resto de alimentos": "alimentos", "Alimentos": "alimentos", "Energía (INE)": "energia",
                      "Bienes SAE": "bienes", "Servicios SAE": "servicios"}


def componente_de_subclase(codigo, division):
    """Código del componente del Modelo C al que pertenece una subclase (primera regla que calza)."""
    resto = str(codigo)[len(str(division)):]
    candidatos = [(len(pre), c) for c, _, _, reglas in COMPONENTES_C for d, pre in reglas
                  if d == str(division) and resto.startswith(pre)]
    return max(candidatos)[1]


# Clases del resumen, en el orden jerárquico del Excel automatizado (nombre, nivel de sangría)
CLASES_RESUMEN = [
    ("IPC", 0), ("IPC sin volátiles", 1), ("Bienes SV", 2), ("Alimentos no volátiles", 3),
    ("Bienes SV excl. alimentos", 3), ("Servicios SV", 2), ("Servicios SV adm. e indexados", 3),
    ("Servicios SV resto", 3), ("IPC volátiles", 1), ("Energía volátil", 2), ("Electricidad", 3), ("Combustibles", 3),
    ("Alimentos volátiles", 2), ("Alimentos volátiles resto", 3), ("Frutas y verduras", 3), ("Resto volátiles", 2),
    ("Bienes volátiles", 3), ("Servicios volátiles", 3), ("Servicios volátiles adm. e indexados", 4),
    ("Servicios volátiles resto", 4), ("Volátiles excl. energía", 1), ("Alimentos", 1), ("Energía (INE)", 1),
    ("IPC SAE (INE)", 1),
]
AGREG_PRINCIPALES = ["IPC", "IPC sin volátiles", "Bienes SV", "Servicios SV", "IPC volátiles", "Alimentos volátiles",
                     "Energía volátil", "Resto volátiles", "Volátiles excl. energía", "Alimentos", "Energía (INE)",
                     "IPC SAE (INE)"]
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
MESES_LARGOS = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
                "noviembre", "diciembre"]


def log(msg):
    print(time.strftime("%H:%M:%S"), msg, flush=True)


def mes_txt(p):
    p = pd.Period(p, "M")
    return f"{MESES[p.month - 1]}-{str(p.year)[2:]}"


# =====================================================================================================
# 1. DESCARGAS
# =====================================================================================================
# Credenciales del BCCh: token (variable de entorno o llavero) o usuario y clave de la API.
_ALIAS_TOKEN = ["BDE_TOKEN", "BCCH_API_token", "BCCH_API_TOKEN"]
LLAVERO = "estudios_santander"   # servicio en el Llavero de macOS / Administrador de credenciales
BDE_URL = "https://si3.bcentral.cl/SieteRestWS/SieteRestWS.ashx"


def _token_llavero():
    """Token guardado con keyring (Llavero de macOS o Administrador de credenciales de Windows)."""
    try:
        import keyring
        return keyring.get_password(LLAVERO, "BDE_TOKEN")
    except Exception:  # noqa: BLE001 - sin keyring o sin llavero disponible
        return None


def _como_guardar_token(variable="BDE_TOKEN"):
    if sys.platform == "darwin":
        return ("En la consola de Spyder (una vez; pide el token sin mostrarlo):\n"
                "    import keyring, getpass; keyring.set_password('estudios_santander', 'BDE_TOKEN', "
                "getpass.getpass('Token BCCh: '))\n"
                "Queda en el Llavero de macOS; no hace falta reiniciar Spyder.")
    return ("Ejecuta una vez y luego cierra y abre Spyder / VS Code:\n"
            f'    Anaconda Prompt o cmd:  setx {variable} "tu_token"\n'
            f"    PowerShell:             setx {variable} 'tu_token'\n"
            "(en PowerShell las comillas dobles borran las partes del token que empiezan con $)")


def _credenciales():
    """Token del BDE (variable de entorno o llavero) o usuario y clave de la API."""
    for nombre in _ALIAS_TOKEN:
        if os.environ.get(nombre):
            return {"token": os.environ[nombre].strip().strip("'\"").strip(), "origen": nombre}
    token = _token_llavero()
    if token:
        return {"token": token.strip().strip("'\"").strip(), "origen": "llavero"}
    usuario, clave = os.environ.get("BCCH_USER"), os.environ.get("BCCH_PASS")
    if usuario and clave:
        return {"user": usuario.strip().strip("'\""), "pass": clave.strip("'\""), "origen": "BCCH_USER / BCCH_PASS"}
    sys.exit("No encuentro el token del BCCh.\n" + _como_guardar_token())


def _diagnostico_credenciales(cred):
    """Pistas para corregir la credencial, sin mostrarla."""
    if "token" not in cred:
        return ("Se usaron BCCH_USER y BCCH_PASS. Revisa que sean el usuario y la clave de la API "
                "del BDE (si3.bcentral.cl), no los de otra cuenta.")
    t = cred["token"]
    donde = "del Llavero" if cred["origen"] == "llavero" else f"de la variable {cred['origen']}"
    lineas = [f"Se usó el token {donde}:",
              f"  - largo: {len(t)} caracteres (un token del BCCh suele tener 60)",
              f"  - empieza con '$2a$': {'sí' if t.startswith('$2a$') else 'NO'}"]
    if any(c in t for c in " '\""):
        lineas.append("  - contiene espacios o comillas: se copió con caracteres de más")
    variable = cred["origen"] if cred["origen"] in _ALIAS_TOKEN else "BDE_TOKEN"
    lineas += ["Vuelve a guardarlo. " + _como_guardar_token(variable),
               "Si sigue fallando, genera un token nuevo en si3.bcentral.cl."]
    return "\n".join(lineas)


_SIETE = None


def _bde_serie(codigo, desde, cred):
    """Una serie de la BDE como pd.Series (fechas → valor), con token (bcchapi) o usuario y clave (API REST)."""
    global _SIETE
    if "token" in cred:
        if _SIETE is None:
            import bcchapi
            _SIETE = bcchapi.Siete(token=cred["token"])
        s = _SIETE.cuadro(series=[codigo], desde=desde).iloc[:, 0]
        s.index = pd.to_datetime(s.index)
        return pd.to_numeric(s, errors="coerce").dropna()
    p = {"user": cred["user"], "pass": cred["pass"], "function": "GetSeries", "timeseries": codigo, "firstdate": desde}
    with urllib.request.urlopen(BDE_URL + "?" + urllib.parse.urlencode(p), timeout=60) as r:
        data = json.loads(r.read().decode("latin-1"))
    if data.get("Codigo", 0) < 0:
        raise RuntimeError(f"BCCh API error {data['Codigo']}: {data.get('Descripcion')}")
    obs = (data.get("Series") or {}).get("Obs") or []
    return pd.Series({pd.to_datetime(o["indexDateString"], format="%d-%m-%Y"): float(o["value"]) for o in obs},
                     dtype=float).dropna()


def _bde_desde_json(nombre):
    """Serie de la BDE desde el JSON que dejó la macro de Excel (Inputs\\BDE\\json\\<variable>.json)."""
    ruta = D_BDE / "json" / f"{nombre}.json"
    crudo = ruta.read_bytes()
    for cod in ("utf-8-sig", "latin-1"):
        try:
            data = json.loads(crudo.decode(cod))
            break
        except (UnicodeDecodeError, ValueError):
            data = None
    if not data or data.get("Codigo", 0) < 0:
        raise RuntimeError(f"respuesta de la BDE no válida en {ruta.name}: {(data or {}).get('Descripcion')}")
    obs = (data.get("Series") or {}).get("Obs") or []
    return pd.Series({pd.to_datetime(o["indexDateString"], format="%d-%m-%Y"): float(o["value"]) for o in obs
                      if o.get("value") not in (None, "", "NaN")}, dtype=float).dropna()


def descargar_bde(desde_json=False):
    """Series macro y de expectativas a Inputs\\BDE: por la API (Python) o desde los JSON que bajó la macro de
    Excel (desde_json=True). Una serie que falla (o sin JSON) conserva sus datos anteriores del CSV."""
    D_BDE.mkdir(parents=True, exist_ok=True)
    if desde_json:
        obtener = lambda nombre, cod, desde: _bde_desde_json(nombre)  # noqa: E731
        log("BDE: archivos JSON descargados por la macro")
    else:
        cred = _credenciales()
        obtener = lambda nombre, cod, desde: _bde_serie(cod, desde, cred)  # noqa: E731
        log(f"BDE: credencial {cred['origen']}")
    ruta_cat = D_BDE / "catalogo_bde.csv"
    cat_prev = pd.read_csv(ruta_cat) if ruta_cat.exists() else pd.DataFrame(columns=["variable"])
    cats, nuevas, viejas = [], 0, 0
    for frec, lista, desde in [("mensual", BDE_MENSUAL, "1998-12-01"), ("diario", BDE_DIARIO, "2025-01-01")]:
        ruta = D_BDE / f"bde_{frec}.csv"
        prev = pd.read_csv(ruta, index_col=0, parse_dates=True) if ruta.exists() else pd.DataFrame()
        series = []
        for nombre, cod, desc in lista:
            s = None
            if desde_json and not (D_BDE / "json" / f"{nombre}.json").exists():
                pass                                                  # la macro no la bajó (sin clave del BCCh)
            else:
                try:
                    s = obtener(nombre, cod, desde).rename(nombre)
                except Exception as e:  # noqa: BLE001
                    texto = f"{type(e).__name__} {e}".lower()
                    if not desde_json and ("invalidcredentials" in texto or "invalid username or password" in texto):
                        sys.exit("El BCCh rechazó la credencial.\n" + _diagnostico_credenciales(cred))
                    log(f"  ❌ BDE {cod}: {e}")
            if s is not None and not s.empty:
                if frec == "mensual":
                    s.index = s.index.to_period("M").to_timestamp()
                nuevas += 1
                cats.append({"variable": nombre, "codigo_bde": cod, "descripcion": desc, "frecuencia": frec,
                             "desde": s.index.min().date(), "hasta": s.index.max().date()})
            elif nombre in prev.columns:                              # se mantiene la serie anterior
                s = prev[nombre].dropna()
                viejas += 1
                cats += cat_prev[cat_prev.variable == nombre].to_dict("records")
            else:
                continue
            series.append(s)
        if series:
            df = pd.concat(series, axis=1, sort=True)
            df.index.name = "periodo" if frec == "mensual" else "fecha"
            df.to_csv(ruta)
    if cats:
        pd.DataFrame(cats).to_csv(ruta_cat, index=False)
    log(f"  {'✅' if nuevas else '⚠️'} BDE: {nuevas} series actualizadas y {viejas} con los datos anteriores en {D_BDE}")


def descargar_ine():
    """Descarga los cuadros del IPC base 2023 a Inputs\\INE. Si una descarga falla, conserva el archivo anterior."""
    D_INE.mkdir(parents=True, exist_ok=True)
    for nombre, url in INE_URLS.items():
        destino = D_INE / nombre
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0", "Cache-Control": "no-cache"})
            with urllib.request.urlopen(req, timeout=120) as r:
                contenido = r.read()
            if not contenido.startswith(b"PK"):          # un .xlsx es un zip; si no, es una página de error
                raise ValueError("la respuesta no es un archivo Excel")
            destino.write_bytes(contenido)
            log(f"  ✅ INE: {nombre}")
        except Exception as e:  # noqa: BLE001
            aviso = "se usa el archivo anterior" if destino.exists() else "no hay archivo anterior"
            log(f"  ❌ INE: no pude descargar {nombre} ({e}); {aviso}.")


# =====================================================================================================
# 2. BASE
# =====================================================================================================
def _leer_ine_ipc():
    """IPC por producto/subclase del INE: serie referencial 2023 + oficial desde 2024."""
    x = pd.concat([pd.read_excel(D_INE / f, header=3)
                   for f in ("ipc_referencial_2023.xlsx", "ipc_base2023.xlsx")])
    x = x[x["Año"].notna()].copy()
    x["periodo"] = pd.PeriodIndex([pd.Period(f"{int(a)}-{int(m):02d}", "M") for a, m in zip(x["Año"], x["Mes"])])
    niveles = ["División", "Grupo", "Clase", "Subclase", "Producto"]
    x["nivel"] = x[niveles].notna().sum(axis=1)
    x["codigo"] = x[niveles].apply(lambda r: "".join(str(int(v)) for v in r if pd.notna(v)), axis=1)
    x["cod_subclase"] = x[niveles[:4]].apply(lambda r: "".join(str(int(v)) for v in r if pd.notna(v)), axis=1)
    x["cod_division"] = x["División"].map(lambda v: str(int(v)) if pd.notna(v) else "")
    return x.drop_duplicates(["periodo", "nivel", "codigo"])


def _leer_excel_automatizado():
    wb = openpyxl.load_workbook(XLS_AUTOMATIZADO, read_only=True, data_only=True)
    rows = list(wb["Índice 2023"].iter_rows(min_row=1, max_row=284, max_col=110, values_only=True))
    cols = [c.strftime("%Y-%m") if hasattr(c, "strftime") else c for c in rows[0]]
    p = pd.DataFrame([r for r in rows[1:] if r[0]], columns=cols).set_index("Code")
    p = p.loc[:, "2018-01":"2022-12"].apply(pd.to_numeric, errors="coerce").T
    p.index = pd.PeriodIndex(p.index, freq="M")
    rows = list(wb["Historia"].iter_rows(min_row=3, max_col=23, values_only=True))
    h = pd.DataFrame([r for r in rows[1:] if r[0] is not None], columns=rows[0])
    h.index = pd.PeriodIndex(pd.to_datetime(h.pop("mes").astype(str).str[:7]), freq="M")
    h = h[[c for c in h.columns if c]].apply(pd.to_numeric, errors="coerce")
    return p, h


class Base:
    """Todos los datos que usan los modelos, el Excel y el reporte."""

    def __init__(self):
        ine = _leer_ine_ipc()
        self.ine = ine
        prod = ine[ine.nivel == 5]
        idx_ine = prod.pivot(index="periodo", columns="codigo", values="Índice")
        idx_ine.columns = idx_ine.columns.astype(int)
        self.T = idx_ine.index.max()                                   # último IPC publicado
        hist_p, hist_b = _leer_excel_automatizado()
        self.historia = hist_b.loc[:"2023-12"]           # agregados empalmados del Excel automatizado (oficiales)
        # productos: historia 2018-2022 del Excel (empalmada a base 2023) + INE oficial desde 2023
        self.prod_idx = pd.concat([hist_p[idx_ine.columns], idx_ine]).sort_index()
        m = pd.read_csv(INPUTS / "matriz_productos.csv").set_index("codigo")
        info = prod.drop_duplicates("codigo").set_index("codigo")[["Glosa", "Ponderación", "cod_subclase", "cod_division"]]
        info.index = info.index.astype(int)
        info.columns = ["glosa", "peso", "subclase", "division"]
        info["bloque"] = m.loc[info.index, [BLOQUES[b][1] for b in HOJAS]].values.argmax(axis=1)
        info["bloque"] = [HOJAS[i] for i in info.bloque]
        info["sv"] = info.bloque.isin(SV).astype(int)
        self.prod_info = info
        # subclases: glosa y peso del INE; índice = Laspeyres de sus productos (idéntico al INE desde 2023)
        sc = ine[ine.nivel == 4].drop_duplicates("codigo").set_index("codigo")[["Glosa", "Ponderación"]]
        sc.columns = ["glosa", "peso"]
        sc["bloque"] = info.groupby("subclase").apply(lambda g: g.groupby("bloque").peso.sum().idxmax())
        sc["division"] = [c[:-3] for c in sc.index]
        self.sc_info = sc
        self.sc_idx = self.agregar_por(self.prod_idx, info.subclase)
        # agregados por producto (pertenencia 0/1)
        self.M = pd.DataFrame({a: self._miembros(d) for a, d in AGREGADOS.items()}, index=info.index).astype(float)
        self.agr_idx = self.agregar_matriz(self.prod_idx)
        # bloques de largo plazo: Historia (1998-2017) empalmada con los productos desde 2018
        bl_prod = pd.DataFrame({b: self._indice(self.prod_idx, info.index[info.bloque == b]) for b in HOJAS})
        bl = hist_b[HOJAS].loc[:"2017-12"]
        bl = bl * (bl_prod.loc["2018-01"] / hist_b[HOJAS].loc["2018-01"])
        self.bloques = pd.concat([bl, bl_prod]).sort_index()
        self.validar()
        self.macro = self._macro()
        self.difusion = self._difusion()
        self.agr_largo = self._agregados_largos()

    def _miembros(self, d):
        info = self.prod_info
        if d == "energia_ine":
            return info.index.isin(ENERGIA_INE)
        if d == "sae_ine":
            return ~info.index.isin(ENERGIA_INE) & (info.division != "1")
        return info.bloque.isin(d)

    def _indice(self, idx, codigos):
        w = self.prod_info.peso.loc[codigos]
        return (idx[codigos] * w).sum(axis=1) / w.sum()

    def agregar_por(self, idx, grupo):
        w = self.prod_info.peso
        return pd.DataFrame({g: (idx[c.index] * w[c.index]).sum(axis=1) / w[c.index].sum()
                             for g, c in grupo.groupby(grupo)})

    def agregar_matriz(self, idx):
        """Índices de los agregados desde índices por producto (Laspeyres base 2023)."""
        w = self.prod_info.peso
        return pd.DataFrame({a: (idx * (w * self.M[a])).sum(axis=1) / (w * self.M[a]).sum() for a in self.M})

    def validar(self):
        ine = self.ine
        gen = ine[ine.nivel == 0].set_index("periodo")["Índice"]
        sc_ine = ine[ine.nivel == 4].pivot(index="periodo", columns="codigo", values="Índice")
        an = pd.read_excel(D_INE / "analiticos_base2023.xlsx", header=3).dropna(subset=["Año"])
        an["periodo"] = pd.PeriodIndex([pd.Period(f"{int(a)}-{int(m):02d}", "M") for a, m in zip(an["Año"], an["Mes"])])
        an = an.pivot(index="periodo", columns="Glosa", values="Índice")
        ref = {"IPC": gen, "Alimentos": an["Alimentos"], "Energía (INE)": an["Energía"],
               "IPC SAE (INE)": an["IPC General menos alimentos y energía"],
               "IPC sin volátiles": an["IPC Sin volátiles"], "IPC volátiles": an["IPC volátiles"]}
        filas = []
        for k, s in ref.items():
            a = self.agr_idx[k].loc[s.index]
            filas.append({"serie": k, "fuente": "INE", "dif_max_var_mm_pp": (a.pct_change() - s.pct_change()).abs().max() * 100,
                          "dif_max_nivel_%": ((a / s - 1).abs().max()) * 100})
        d = (self.sc_idx.loc["2023-01":, sc_ine.columns] / sc_ine - 1).abs().max().max() * 100
        filas.append({"serie": "172 subclases", "fuente": "INE", "dif_max_var_mm_pp": np.nan, "dif_max_nivel_%": d})
        self.validacion = pd.DataFrame(filas)

    def _macro(self):
        m = pd.read_csv(D_BDE / "bde_mensual.csv", index_col=0, parse_dates=True)
        m.index = m.index.to_period("M")
        d = pd.read_csv(D_BDE / "bde_diario.csv", index_col=0, parse_dates=True)
        dm = d.groupby(d.index.to_period("M")).mean()
        ult = dm["tcn_d"].dropna().index.max()
        m = m.reindex(pd.period_range(m.index.min(), max(m.index.max(), ult), freq="M"))
        for c, cd in [("tcn", "tcn_d"), ("wti", "wti_d")]:            # mes en curso: promedio de los diarios
            for p in dm.index:
                if pd.isna(m.loc[p, c]) if p in m.index else False:
                    m.loc[p, c] = dm.loc[p, cd]
        m["brent"] = m["brent"].fillna(m["brent"].shift(1) * m["wti"] / m["wti"].shift(1))
        for c in ["bei_swap_1a", "bei_swap_2a"]:
            m[c] = dm[c]
        m["petroleo_clp"] = m["wti"] * m["tcn"]
        m["fao_clp"] = m["fao"] * m["tcn"]
        self.diario = d
        return m

    def _agregados_largos(self):
        """Agregados desde 1998: por bloques (exacto, los bloques salen de los productos desde 2018) y, para los del
        INE (energía y SAE), la serie empalmada de la BDE antes de 2018."""
        w = self.prod_info.groupby("bloque").peso.sum()
        out = {}
        for a, d in AGREGADOS.items():
            if isinstance(d, list):
                out[a] = (self.bloques[d] * w[d]).sum(axis=1) / w[d].sum()
            else:
                col = {"energia_ine": "ipc_ene_ine", "sae_ine": "ipc_sae_ine"}[d]
                corto = self.agr_idx[a]
                largo = self.macro[col] if col in self.macro else pd.Series(dtype=float)
                if largo.dropna().empty:
                    out[a] = corto
                    continue
                largo = largo.loc[:"2017-12"] * corto.loc["2018-01"] / largo.loc["2018-01"]
                out[a] = pd.concat([largo, corto]).sort_index()
        return pd.DataFrame(out)

    def _difusion(self):
        mm = self.sc_idx.pct_change()
        dif = pd.DataFrame({"difusion_subclases": (mm > 0).mean(axis=1) * 100,
                            "difusion_productos": (self.prod_idx.pct_change() > 0).mean(axis=1) * 100}).iloc[1:]
        h = pd.read_csv(INPUTS / "difusion_historica.csv")
        h = h[h.agregado == "IPC"].pivot(index="mes", columns="estadistico", values="valor")
        for c in ["min", "prom", "max"]:
            dif[f"hist_{c}"] = dif.index.month.map(h[c])
        return dif


# =====================================================================================================
# 3. NOWCAST DE COMBUSTIBLES (ENAP)
# =====================================================================================================
def enap_tabla():
    t = pd.DataFrame(ENAP_INFORMES, columns=["vigencia", "gasolina", "diesel", "parafina"])
    t["vigencia"] = pd.to_datetime(t.vigencia)
    t["fuente"] = t.vigencia.dt.strftime("%Y-%m-%d").map(ENAP_FUENTES)
    return t


def enap_precio_diario(escenario, hasta=None):
    """Precio diario a público reconstruido: ancla CNE ± variaciones de ENAP por fecha de vigencia."""
    t = enap_tabla()
    fut = pd.DataFrame(ENAP_ESCENARIOS[escenario], columns=["vigencia", "gasolina", "diesel"])
    fut["vigencia"] = pd.to_datetime(fut.vigencia)
    t = pd.concat([t, fut], ignore_index=True)
    dias = pd.date_range("2026-05-01", hasta or ENAP_HASTA.to_timestamp(how="end").normalize(), freq="D")
    out = {}
    for prod, (fecha, precio) in ENAP_ANCLAS.items():
        acum = pd.Series(0.0, index=dias)
        for f, v in zip(t.vigencia, t[prod]):
            acum[acum.index >= f] += v
        out[prod] = acum - acum[pd.Timestamp(fecha)] + precio
    return pd.DataFrame(out)


def enap_mensual(escenario):
    """Variación % del promedio mensual del precio (el INE recolecta combustibles todas las semanas)."""
    p = enap_precio_diario(escenario)
    m = p.groupby(p.index.to_period("M")).mean()
    return m, m.pct_change() * 100


def enap_backtest(base):
    _, v = enap_mensual(ENAP_ESCENARIO_CENTRAL)
    filas = []
    for prod, cod in PROD_ENAP.items():
        ine = base.prod_idx[cod].pct_change() * 100
        for per in pd.period_range("2026-07", base.T, freq="M"):
            filas.append({"producto": prod, "periodo": str(per), "nowcast_enap": v.loc[per, prod],
                          "ine_efectivo": ine.loc[per], "error_pp": ine.loc[per] - v.loc[per, prod]})
    return pd.DataFrame(filas)


def nowcast_fijos_productos(base, escenario, supermercados=False):
    """Variaciones m/m impuestas por el nowcast para los meses posteriores al último IPC, por producto:
    combustibles (ENAP) y parafina (regla del INE). Con supermercados=True, también alimentos (fotos de
    supermercados); la proyección central usa solo combustibles."""
    _, v = enap_mensual(escenario)
    fijos = {}
    for per in pd.period_range(base.T + 1, ENAP_HASTA, freq="M"):
        fijos[per] = {PROD_ENAP[p]: v.loc[per, p] for p in PROD_ENAP}
        if per.month not in range(4, 9):
            fijos[per][PARAFINA] = 0.0
    if not supermercados:
        return fijos
    si = supermercados_indices()
    for tabla in (si["arrastre"], si["mm"]):          # si hay variación mensual completa, reemplaza al arrastre
        for per in tabla.columns:
            if per > base.T:
                fijos.setdefault(per, {}).update({int(c): float(x) for c, x in tabla[per].dropna().items()})
    return fijos


# ----------------------------------------------------------------------------------------------------
# Supermercados: foto diaria de precios online (Jumbo, Santa Isabel, Tottus) e índice Jevons por producto IPC
# ----------------------------------------------------------------------------------------------------
D_SUPER = INPUTS / "Supermercados"          # una foto por día: AAAA-MM-DD.csv (se acumulan; no se borran)
SUPER_TIENDAS = {
    "jumbo": "https://www.jumbo.cl/busqueda?ft={q}",
    "santa_isabel": "https://www.santaisabel.cl/busqueda?ft={q}",
    "tottus": "https://www.tottus.cl/tottus-cl/buscar?Ntt={q}",
}
# Lider (cola de espera queue-it) y Unimarc (bloqueo anti-bots) no responden a descargas automáticas.
# (código producto IPC, búsqueda, palabras que debe contener el nombre, palabras que lo excluyen).
# En frutas y verduras frescas (SUPER_FRESCOS) el nombre además debe empezar con la palabra clave, para no tomar
# compotas, jugos o snacks.
CANASTA_SUPER = [
    (11131, "pan marraqueta", ["marraqueta"], ["precocida", "gluten", "integral", "wholegrain"]),
    (11132, "queque", ["queque"], []),
    (11133, "galletas", ["galleta"], []),
    (11111, "arroz grado 1", ["arroz"], ["bebida", "galleta", "snack", "leche", "harina"]),
    (11121, "harina", ["harina"], ["maiz", "arroz", "almendra", "avena"]),
    (11151, "spaghetti", ["spaghetti"], ["salsa"]),
    (11211, "posta negra", ["posta negra"], ["charqui"]),
    (11212, "pechuga de pollo", ["pechuga", "pollo"], ["apanad", "nugget"]),
    (11213, "chuleta de cerdo", ["chuleta", "cerdo"], []),
    (11221, "jamon", ["jamon"], ["serrano", "crudo", "pavo"]),
    (11311, "salmon", ["salmon"], ["ahumado", "conserva", "lata"]),
    (11321, "atun", ["atun"], []),
    (11411, "leche entera", ["leche", "entera"], ["polvo", "condensada", "chocolate", "frutilla", "vainilla"]),
    (11441, "queso gauda", ["queso", "gauda"], []),
    (11451, "yoghurt", ["yog"], []),
    (11471, "huevos", ["huevo"], ["pascua", "chocolate", "codorniz"]),
    (11511, "aceite maravilla", ["aceite"], ["oliva", "spray"]),
    (11521, "mantequilla", ["mantequilla"], ["mani", "galleta"]),
    (11611, "palta hass", ["palta"], ["salsa", "guacamole"]),
    (11613, "platano", ["platano"], ["chips", "deshidratado", "frito"]),
    (11614, "limon", ["limon"], ["jugo", "bebida", "te ", "sucedaneo", "galleta"]),
    (11615, "naranja", ["naranja"], ["jugo", "nectar", "bebida", "mermelada"]),
    (11616, "manzana", ["manzana"], ["jugo", "compota", "nectar", "chips", "deshidratada", "vinagre"]),
    (11712, "tomate", ["tomate"], ["salsa", "pasta", "conserva", "pure", "ketchup", "deshidratado", "jugo"]),
    (11713, "lechuga", ["lechuga"], []),
    (11714, "cebolla", ["cebolla"], ["frita", "sopa", "polvo", "deshidratada", "encurtida", "aros"]),
    (11716, "zanahoria", ["zanahoria"], ["jugo"]),
    (11721, "papa", ["papa"], ["frita", "chips", "pure", "prefrita", "congelad", "papaya"]),
    (11811, "azucar", ["azucar"], ["sin azucar", "galleta"]),
    (11841, "chocolate", ["chocolate"], ["leche chocolate", "galleta", "helado", "cereal", "bebida"]),
    (12111, "nectar", ["nectar"], []),
    (12211, "cafe instantaneo", ["cafe"], ["capsula", "grano"]),
    (12411, "agua mineral", ["agua"], ["tonica", "colonia", "saborizada", "agua mas", "frutos", "sabor"]),
    (12511, "bebida coca cola", ["coca"], []),
]
SUPER_FRESCOS = {11611: "palta", 11613: "platano", 11614: "limon", 11615: "naranja", 11616: "manzana", 11712: "tomate",
                 11713: "lechuga", 11714: "cebolla", 11716: "zanahoria", 11721: "papa"}
_UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
                     "Chrome/124 Safari/537.36", "Accept-Language": "es-CL"}


def _normalizar(t):
    import unicodedata
    t = unicodedata.normalize("NFKD", str(t).lower())
    return "".join(c for c in t if not unicodedata.combining(c))


def _productos_ldjson(html):
    """Jumbo y Santa Isabel: lista schema.org (ItemList) embebida en la página de búsqueda."""
    import re
    out = []
    for m in re.finditer(r'<script type="application/ld\+json">(.*?)</script>', html, re.S):
        try:
            d = json.loads(m.group(1))
        except ValueError:
            continue
        if d.get("@type") == "ItemList":
            for it in d.get("itemListElement", []):
                p = it.get("item", {})
                precio = (p.get("offers") or {}).get("price")
                if p.get("name") and precio:
                    out.append({"sku": p.get("url"), "nombre": p["name"], "precio": float(precio)})
    return out


def _productos_tottus(html):
    """Tottus: __NEXT_DATA__; se usa el precio internet (oferta para todo público), no el de tarjeta CMR."""
    import re
    m = re.search(r'<script id="__NEXT_DATA__" type="application/json">(.*?)</script>', html, re.S)
    if not m:
        return []
    out = []
    for r in json.loads(m.group(1)).get("props", {}).get("pageProps", {}).get("results", []):
        pr = {x.get("type"): x.get("price", [None])[0] for x in r.get("prices", [])}
        precio = pr.get("internetPrice") or pr.get("normalPrice")
        if precio:
            out.append({"sku": r.get("productId"), "nombre": r.get("displayName"),
                        "precio": float(str(precio).replace(".", "").replace(",", "."))})
    return out


def _filas_super(html, tienda, cod, fecha):
    """Productos de una página de búsqueda que calzan con el producto IPC (filtros por nombre)."""
    _, _, req, excl = next(c for c in CANASTA_SUPER if c[0] == cod)
    items = _productos_tottus(html) if tienda == "tottus" else _productos_ldjson(html)
    filas = []
    for it in items:
        n = _normalizar(it["nombre"])
        if cod in SUPER_FRESCOS and not n.startswith(SUPER_FRESCOS[cod]):
            continue
        if all(w in n for w in req) and not any(w in n for w in excl):
            filas.append({"fecha": fecha, "tienda": tienda, "codigo_ipc": cod, **it})
    return filas


def _guardar_foto(filas, fecha, errores):
    df = pd.DataFrame(filas)
    if df.empty:
        log(f"  ⚠️ Supermercados: sin precios para {fecha} ({errores} búsquedas con error).")
        return df
    df = df.drop_duplicates(["tienda", "codigo_ipc", "sku"])
    df.to_csv(D_SUPER / f"{fecha}.csv", index=False)
    log(f"  ✅ Supermercados: {len(df)} precios de {df.codigo_ipc.nunique()} productos IPC "
        f"({errores} búsquedas con error) en {D_SUPER / (fecha + '.csv')}")
    return df


def scraping_supermercados():
    """Foto de precios del día en Inputs\\Supermercados\\AAAA-MM-DD.csv (una búsqueda por producto y tienda).
    Si una tienda no responde a la primera búsqueda, se salta completa."""
    D_SUPER.mkdir(parents=True, exist_ok=True)
    hoy = pd.Timestamp.today().strftime("%Y-%m-%d")
    filas, errores = [], 0
    for tienda, url in SUPER_TIENDAS.items():
        for k, (cod, termino, _, _) in enumerate(CANASTA_SUPER):
            try:
                q = urllib.parse.quote(termino)
                with urllib.request.urlopen(urllib.request.Request(url.format(q=q), headers=_UA), timeout=30) as r:
                    html = r.read().decode("utf-8", "ignore")
            except Exception as e:  # noqa: BLE001
                errores += 1
                log(f"  ❌ {tienda} / {termino}: {e}")
                if k == 0:
                    log(f"  ⚠️ {tienda} no responde: se salta.")
                    errores += len(CANASTA_SUPER) - 1
                    break
                continue
            filas += _filas_super(html, tienda, cod, hoy)
            time.sleep(0.3)
    return _guardar_foto(filas, hoy, errores)


def supermercados_desde_html():
    """Fotos desde las páginas que bajó la macro de Excel (Inputs\\Supermercados\\html\\AAAA-MM-DD\\
    <tienda>_<código>.html). Cada carpeta procesada se borra y queda solo su CSV."""
    raiz = D_SUPER / "html"
    if not raiz.exists():
        return
    for carpeta in sorted(p for p in raiz.iterdir() if p.is_dir()):
        fecha = carpeta.name
        filas, errores = [], 0
        for tienda in SUPER_TIENDAS:
            for cod, *_ in CANASTA_SUPER:
                f = carpeta / f"{tienda}_{cod}.html"
                if not f.exists() or f.stat().st_size < 1000:
                    errores += 1
                    continue
                filas += _filas_super(f.read_text(encoding="utf-8", errors="ignore"), tienda, cod, fecha)
        _guardar_foto(filas, fecha, errores)
        shutil.rmtree(carpeta, ignore_errors=True)       # ~150 MB por día: queda solo el CSV (o nada, si no hubo
        #                                                  precios: así no se reprocesa ni se repite el aviso)


# ----------------------------------------------------------------------------------------------------
# Manifiesto de descargas para la macro de Excel (cuando el cortafuego no deja que Python descargue)
# ----------------------------------------------------------------------------------------------------
MANIFIESTO = INPUTS / "descargas_macro.csv"


def escribir_manifiesto():
    """Lista de URLs y destinos (relativos a la carpeta del proyecto) que descarga la macro ActualizarProyeccionIPC.
    {USER}/{PASS}: usuario y clave de la API del BCCh (variables BCCH_USER y BCCH_PASS); {FECHA}: AAAA-MM-DD."""
    filas = [("INE", url, f"Inputs\\INE\\{nombre}") for nombre, url in INE_URLS.items()]
    for lista, desde in [(BDE_MENSUAL, "1998-12-01"), (BDE_DIARIO, "2025-01-01")]:
        for nombre, cod, _ in lista:
            url = f"{BDE_URL}?user={{USER}}&pass={{PASS}}&function=GetSeries&timeseries={cod}&firstdate={desde}"
            filas.append(("BDE", url, f"Inputs\\BDE\\json\\{nombre}.json"))
    for tienda, url in SUPER_TIENDAS.items():
        for cod, termino, _, _ in CANASTA_SUPER:
            filas.append(("SUPER", url.format(q=urllib.parse.quote(termino)),
                          f"Inputs\\Supermercados\\html\\{{FECHA}}\\{tienda}_{cod}.html"))
    pd.DataFrame(filas, columns=["tipo", "url", "archivo"]).to_csv(MANIFIESTO, index=False, sep=";", encoding="utf-8")


def supermercados_indices():
    """Índice Jevons por producto IPC: promedio mensual de cada SKU, relativo entre meses consecutivos con datos
    del mismo SKU y tienda, y media geométrica por producto (como el INE bajo el nivel de producto)."""
    archivos = sorted(D_SUPER.glob("*.csv")) if D_SUPER.exists() else []
    vacio = {"fotos": pd.DataFrame(), "mm": pd.DataFrame(), "n_sku": pd.DataFrame(), "dias": 0,
             "arrastre": pd.DataFrame(), "n_arrastre": pd.DataFrame(), "mes_arrastre": None}
    if not archivos:
        return vacio
    p = pd.concat([pd.read_csv(a, dtype={"sku": str}) for a in archivos], ignore_index=True)
    p["periodo"] = pd.PeriodIndex(pd.to_datetime(p.fecha), freq="M")
    prom = p.groupby(["tienda", "codigo_ipc", "sku", "periodo"]).precio.mean().unstack("periodo")
    meses = list(prom.columns)
    mm, n = {}, {}
    for a, b in zip(meses[:-1], meses[1:]):
        if (b - a).n != 1:
            continue
        rel = (prom[b] / prom[a]).dropna()
        rel = rel[(rel > 0.5) & (rel < 2)]                       # descarta cambios de formato o errores
        g = np.log(rel).groupby(level="codigo_ipc")
        mm[b] = (np.exp(g.mean()) - 1) * 100
        n[b] = g.size()
    # Arrastre: si el último mes con fotos tiene al menos dos días separados por 7 o más, el mes siguiente se estima
    # suponiendo que los precios se quedan en su nivel de la última foto: precio final / promedio del mes, por SKU.
    arrastre, n_arr, mes_arr = pd.DataFrame(), pd.DataFrame(), None
    ultimo = meses[-1]
    fechas_ult = pd.to_datetime(p.loc[p.periodo == ultimo, "fecha"].unique())
    if len(fechas_ult) >= 2 and (fechas_ult.max() - fechas_ult.min()).days >= 7 and (ultimo + 1) not in mm:
        f_fin = fechas_ult.max().strftime("%Y-%m-%d")
        fin = p[p.fecha == f_fin].groupby(["tienda", "codigo_ipc", "sku"]).precio.mean()
        rel = (fin / prom[ultimo]).dropna()
        rel = rel[(rel > 0.5) & (rel < 2)]
        g = np.log(rel).groupby(level="codigo_ipc")
        mes_arr = ultimo + 1
        arrastre = ((np.exp(g.mean()) - 1) * 100).to_frame(mes_arr)
        n_arr = g.size().to_frame(mes_arr)
    return {"fotos": p, "mm": pd.DataFrame(mm), "n_sku": pd.DataFrame(n), "dias": p.fecha.nunique(),
            "arrastre": arrastre, "n_arrastre": n_arr, "mes_arrastre": mes_arr}


def nowcast_bloque_comb(base, fijos, mm_modelo_resto, bloque="comb"):
    """m/m de un bloque con pesos efectivos: productos con nowcast (ENAP, supermercados, reglas) + resto con el modelo."""
    cods = base.prod_info.index[base.prod_info.bloque == bloque]
    wef = base.prod_info.peso[cods] * base.prod_idx.loc[base.T, cods]
    wef = wef / wef.sum()
    out = {}
    for per, f in fijos.items():
        out[per] = sum(wef[c] * (f[c] if c in f else mm_modelo_resto) for c in cods)
    return out, wef


# =====================================================================================================
# 4. MODELO A: AGREGADOS POR BLOQUES (Carlomagno-Fornero-Sansone + Carlomagno-Espasa)
# =====================================================================================================
def _lag(x, k):
    out = np.full_like(x, np.nan, dtype=float)
    out[k:] = x[:-k] if k else x
    return out


def _d(x):
    return x - _lag(x, 1)


def _mlag(x, a, b):
    return np.mean(np.vstack([_lag(x, k) for k in range(a, b + 1)]), axis=0)


def _pct(x, t, k):
    return 100 * (np.exp((x[t] - x[t - k]) / 100) - 1)


class ModeloBloques:
    """11 bloques, 4 ecuaciones por bloque (M0-M3), combinación por ECM fuera de muestra y agregación Laspeyres."""
    MODELOS = ["M0_estacional", "M1_AR_est", "M2_ARDL_macro", "M3_ECM_tc"]
    INICIO_EST, INICIO_EVAL, INICIO_COMB = "2010-01", "2019-01", "2020-01"
    DRIVERS = {
        "Alim_SV": ["fao_1_6", "tcn_1_6", "eee"], "Bs_sv_ex_alim": ["tcn_0_2", "tcn_3_8", "eee"],
        "ss_sv_ai": ["ipc_1_12", "eee"], "ss_sv_ex_ai": ["rem", "gap", "eee", "ipc_1_12"],
        "comb": ["oil_0", "oil_1", "oil_2"], "alim_rest_vol": ["fao_0_3", "fao_4_9", "tcn_0_3"], "fyv": ["ar12"],
        "bs_vol": ["tcn_0_2", "tcn_3_8"], "ss_v_ai": ["ipc_1_12"], "ss_v_ex_ai": ["oil_1_3", "tcn_0_2"],
    }

    def __init__(self, base):
        self.base = base
        self.H = (H_FIN - base.T).n
        self.per = pd.period_range("1998-12", H_FIN, freq="M")
        self.T0 = self.per.get_loc(base.T)
        self.mes = self.per.month.values
        w = base.prod_info.groupby("bloque").peso.sum()
        self.W = (w[HOJAS] / 100).values
        self.LOG = {b: 100 * np.log(base.bloques[b].reindex(self.per).values) for b in HOJAS}
        mac = base.macro.reindex(self.per)
        self.EXO = {"tcn": 100 * np.log(mac.tcn.values), "oil": 100 * np.log(mac.petroleo_clp.values),
                    "fao": 100 * np.log(mac.fao_clp.values), "rem": 100 * np.log(mac.rem_nom.values),
                    "ima": 100 * np.log(mac.imacec_sa.values), "eee": mac.eee_11m.values, "e23": mac.eee_23m.values}
        self.SEAS = np.vstack([(self.mes == m).astype(float) for m in range(2, 13)])
        self.SEAS_C = np.vstack([(self.mes == m).astype(float) - (self.mes == 12) for m in range(1, 12)])
        self._sl = slice(self.per.get_loc(pd.Period(self.INICIO_EST, "M")), self.per.get_loc(pd.Period("2019-12", "M")) + 1)
        dipc = _d(self.ipc_log(self.LOG))
        self.DELTA = {b: np.nanmean((_d(self.LOG[b]) - dipc)[self._sl]) for b in HOJAS}
        self.pares, self.grupos = self.tendencias_comunes()

    def ipc_log(self, L, cuales=HOJAS):
        idx = [HOJAS.index(b) for b in cuales]
        lv = np.vstack([np.exp(L[b] / 100) for b in cuales])
        return 100 * np.log(self.W[idx] @ lv / self.W[idx].sum())

    def tendencias_comunes(self):
        from statsmodels.tsa.stattools import adfuller
        sl = slice(self.per.get_loc(pd.Period(self.INICIO_EST, "M")), self.T0 + 1)
        pares = []
        for i, a in enumerate(HOJAS):
            for b in HOJAS[i + 1:]:
                p = adfuller((self.LOG[a] - self.LOG[b])[sl] / 100, regression="ct", autolag="AIC")[1]
                pares.append({"bloque_a": a, "bloque_b": b, "p_valor_adf": p, "comparte_tendencia": p < 0.05})
        pares = pd.DataFrame(pares)
        grupos = {}
        for b in HOJAS:
            s = pares[pares.comparte_tendencia & ((pares.bloque_a == b) | (pares.bloque_b == b))]
            grupos[b] = sorted((set(s.bloque_a) | set(s.bloque_b)) - {b})
        return pares, grupos

    def driver(self, nombre, b, L, E, ipc):
        pi = _d(L[b])
        if nombre == "ar12":
            return _lag(pi, 12)
        if nombre == "eee":
            return _lag(E["eee"] - E["e23"], 1) / 12
        if nombre == "rem":
            return _lag(E["rem"] - _lag(E["rem"], 12) - E["e23"], 2) / 12
        if nombre == "gap":
            return _lag(E["ima"] - _mlag(E["ima"], 1, 24), 2)
        v, a, *bb = nombre.split("_")
        a, bb = int(a), int(bb[0]) if bb else int(a)
        x = _d(ipc) - _lag(E["e23"], 1) / 12 if v == "ipc" else _d(E[v])
        return _mlag(x, a, bb)

    def ancla(self, b, E):
        return _lag(E["e23"], 1) / 12 + self.DELTA[b]

    def regresores(self, b, modelo, L, E, ipc):
        y = _d(L[b]) - self.ancla(b, E)
        cols = [*self.SEAS_C]
        if modelo != "M0_estacional":
            cols += [_lag(y, 1), _lag(y, 2)]
        if modelo in ("M2_ARDL_macro", "M3_ECM_tc"):
            cols += [self.driver(n, b, L, E, ipc) for n in self.DRIVERS[b]]
        if modelo == "M3_ECM_tc":
            g = self.grupos[b]
            tend = 100 * np.log(np.vstack([np.exp(L[j] / 100) for j in g]).T @ self.W[[HOJAS.index(j) for j in g]])
            rel, tt = L[b] - tend, np.arange(len(y), dtype=float)
            sl = slice(self.per.get_loc(pd.Period(self.INICIO_EST, "M")), E["_t_orig"] + 1)
            a, c = np.polyfit(tt[sl], rel[sl], 1)
            cols += [_lag(rel - (a * tt + c), 1)]
        return y, np.vstack(cols).T

    def disponible(self, b, modelo):
        if b == "elec":
            return modelo == "M1_AR_est"
        return modelo != "M3_ECM_tc" or len(self.grupos[b]) > 0

    def estimar(self, b, modelo, L, E, ipc, t_fin):
        y, X = self.regresores(b, modelo, L, E, ipc)
        sl = slice(self.per.get_loc(pd.Period(self.INICIO_EST, "M")), t_fin + 1)
        yy, XX = y[sl], X[sl]
        ok = np.isfinite(yy) & np.isfinite(XX).all(axis=1)
        beta, *_ = np.linalg.lstsq(XX[ok], yy[ok], rcond=None)
        return beta, (yy[ok] - XX[ok] @ beta).std(ddof=XX.shape[1])

    def regla_elec(self, t, ipc):
        return ipc[t - 1] - ipc[t - 7] if self.mes[t] in (1, 7) else 0.0

    def estado(self, t_orig, t_exo):
        L = {b: v.copy() for b, v in self.LOG.items()}
        for b in L:
            L[b][t_orig + 1:] = np.nan
        E = {k: v.copy() for k, v in self.EXO.items()}
        for k, x in E.items():
            last = np.max(np.where(np.isfinite(x[: t_exo + 1]))[0])
            if k in ("tcn", "oil", "fao", "e23"):
                x[last + 1:] = x[last]
            elif k == "eee":
                meta = E["e23"][np.max(np.where(np.isfinite(E["e23"][: t_exo + 1]))[0])]
                x[last + 1:] = x[last] + (meta - x[last]) * np.minimum(np.arange(1, len(x) - last), 12) / 12
            else:
                x[last + 1:] = x[last] + (x[last] - x[last - 12]) / 12 * np.arange(1, len(x) - last)
        E["_t_orig"] = t_orig
        return L, E

    def proyectar(self, t_orig, t_exo, pesos=None, h=None, fijos=None):
        """fijos: {t: {bloque: m/m en %}} impone variaciones (nowcast) en meses dados."""
        h = h or self.H
        L0, E = self.estado(t_orig, t_exo)
        ipc0 = self.ipc_log(L0)
        coefs = {(b, m): self.estimar(b, m, L0, E, ipc0, t_orig)
                 for b in HOJAS for m in self.MODELOS if self.disponible(b, m)}
        for b in HOJAS:
            if (b, "M3_ECM_tc") in coefs and coefs[(b, "M3_ECM_tc")][0][-1] >= 0:
                coefs.pop((b, "M3_ECM_tc"))
        tray = {}
        for modo in self.MODELOS + ["Combinado"]:
            L = {b: v.copy() for b, v in L0.items()}
            for t in range(t_orig + 1, min(t_orig + 1 + h, len(self.per))):   # hasta H_FIN
                ipc = self.ipc_log(L)
                for b in HOJAS:
                    if b == "elec":
                        p = self.regla_elec(t, ipc)
                    else:
                        preds = {}
                        for m in self.MODELOS:
                            if (b, m) in coefs and (modo == "Combinado" or m == modo):
                                _, X = self.regresores(b, m, L, E, ipc)
                                preds[m] = self.ancla(b, E)[t] + X[t] @ coefs[(b, m)][0]
                        if not preds:
                            _, X = self.regresores(b, "M2_ARDL_macro", L, E, ipc)
                            preds["M2"] = self.ancla(b, E)[t] + X[t] @ coefs[(b, "M2_ARDL_macro")][0]
                        w = np.array([pesos.get((b, m), 1.0) if pesos else 1.0 for m in preds])
                        p = np.dot(w / w.sum(), list(preds.values())) if modo == "Combinado" else next(iter(preds.values()))
                    if fijos and t in fijos and b in fijos[t]:
                        p = fijos[t][b](p) if callable(fijos[t][b]) else 100 * np.log1p(fijos[t][b] / 100)
                    L[b][t] = L[b][t - 1] + p
            tray[modo] = L
        return tray, coefs, E

    def directos(self, t_orig, h=None):
        h = h or self.H
        ipc = self.ipc_log(self.LOG)
        pi = _d(ipc)
        X = np.vstack([np.ones_like(pi), *self.SEAS, _lag(pi, 1), _lag(pi, 2)]).T
        sl = slice(self.per.get_loc(pd.Period(self.INICIO_EST, "M")), t_orig + 1)
        beta, *_ = np.linalg.lstsq(X[sl], pi[sl], rcond=None)
        ar = ipc.copy()
        ar[t_orig + 1:] = np.nan
        for t in range(t_orig + 1, min(t_orig + 1 + h, len(ar))):
            p = _d(ar)
            ar[t] = ar[t - 1] + np.r_[1, self.SEAS[:, t], p[t - 1], p[t - 2]] @ beta
        rw = ipc.copy()
        rw[t_orig + 1:] = np.nan
        n = min(h, len(rw) - t_orig - 1)
        rw[t_orig + 1: t_orig + 1 + n] = ipc[t_orig] + (ipc[t_orig] - ipc[t_orig - 12]) / 12 * np.arange(1, n + 1)
        return {"AR estacional agregado": ar, "Paseo aleatorio 12m": rw}

    def evaluar(self, h=15):
        """Evaluación recursiva: en cada origen se reestima todo y se proyecta h meses."""
        reg_b, reg_t = [], []
        t_ini = self.per.get_loc(pd.Period(self.INICIO_EVAL, "M"))
        for t in range(t_ini, self.T0):
            pesos = None
            if self.per[t] >= pd.Period(self.INICIO_COMB, "M") and reg_b:
                r = pd.DataFrame(reg_b)
                r = r[(r.t_obj <= t) & (r.h <= 12)]
                pesos = (1 / r.groupby(["bloque", "modelo"]).err_acum.apply(lambda e: np.mean(e ** 2))).to_dict()
            tray, _, _ = self.proyectar(t, t, pesos, h=h)
            if pesos is None:
                tray.pop("Combinado")
            for to in range(t + 1, min(t + h, self.T0) + 1):
                for modo, L in tray.items():
                    for b in HOJAS:
                        reg_b.append({"origen": self.per[t], "t_obj": to, "h": to - t, "bloque": b, "modelo": modo,
                                      "err_acum": (self.LOG[b][to] - self.LOG[b][t]) - (L[b][to] - L[b][t])})
            trays = {f"A_{k}": v for k, v in tray.items()}
            reg_t.append((t, trays, self.directos(t, h)))
        self.eval_bloques = pd.DataFrame(reg_b)
        return reg_t

    def correr(self, fijos_productos=None):
        log("Modelo A: evaluación fuera de muestra…")
        self.fijos_prod = fijos_productos
        self.eval_trays = self.evaluar()
        r = self.eval_bloques[(self.eval_bloques.h <= 12) & (self.eval_bloques.modelo != "Combinado")]
        mse = r.groupby(["bloque", "modelo"]).err_acum.apply(lambda e: np.mean(e ** 2))
        self.pesos = (1 / mse).to_dict()
        tp = (1 / mse).rename("inv_mse").reset_index()
        tp = tp[[self.disponible(b, m) for b, m in zip(tp.bloque, tp.modelo)]]
        tp["peso"] = tp.groupby("bloque").inv_mse.transform(lambda x: x / x.sum())
        self.tabla_pesos = tp
        # proyección final sin y con nowcast
        tray, self.coefs, self.E = self.proyectar(self.T0, self.T0 + 1, self.pesos)
        self.tray = tray
        if fijos_productos:
            fijos = {}
            for per, f in fijos_productos.items():
                t = self.per.get_loc(per)
                bloques = set(self.base.prod_info.bloque.reindex(list(f)).dropna())
                fijos[t] = {b: (lambda p, f=f, per=per, b=b: 100 * np.log1p(
                    nowcast_bloque_comb(self.base, {per: f}, 100 * np.expm1(p / 100), b)[0][per] / 100))
                    for b in bloques}
            tray_nc, _, _ = self.proyectar(self.T0, self.T0 + 1, self.pesos, fijos=fijos)
            self.tray_nc = tray_nc
        return self

    def niveles(self, L):
        """Índices de bloques (base 2023=100) desde log-niveles, como DataFrame."""
        return pd.DataFrame({b: np.exp(L[b] / 100) for b in HOJAS}, index=self.per)

    def agregados(self, L):
        lv = self.niveles(L)
        w = self.base.prod_info.groupby("bloque").peso.sum()
        out = {}
        for a, d in AGREGADOS.items():
            if isinstance(d, list):
                out[a] = (lv[d] * w[d]).sum(axis=1) / w[d].sum()
        return pd.DataFrame(out)


# =====================================================================================================
# 5. MODELO B: 172 SUBCLASES
# =====================================================================================================
class ModeloSubclases:
    """Una ecuación por subclase para su variación mensual, anclada a las expectativas (EEE 23 meses):

        π_s,t − a_s,t = Σ_m s_m (D_m − D_12) + φ (π_s,t−1 − a_s,t−1) + γ z_s,t−1 + ε

    a_s,t = π^e_23m/12 + δ_s, con δ_s = λ · promedio(π_s − π_IPC) (deriva relativa contraída, λ = 0,5).
    Por estabilidad, |φ| ≤ 0,8 (si la estimación lo excede, se fija en el límite y se reestima el resto).
    z_s = ln I_s − ln I_bloque(−s) desviado de su media: corrección de error frente a la tendencia común del
    bloque al que pertenece (Carlomagno-Espasa), incluida solo si el ADF del precio relativo rechaza raíz
    unitaria al 10% y γ̂ < 0. La electricidad usa la regla de indexación semestral de las tarifas reguladas.
    """
    INICIO_EVAL = "2021-01"
    LAMBDA = 0.5
    PHI_MAX = 0.8

    def __init__(self, base):
        self.base = base
        self.H = (H_FIN - base.T).n
        self.per = pd.period_range("2018-01", H_FIN, freq="M")
        self.T0 = self.per.get_loc(base.T)
        self.mes = self.per.month.values
        self.sc = list(base.sc_info.index)
        self.w = base.sc_info.peso.loc[self.sc].values
        self.bloque = base.sc_info.bloque.loc[self.sc].values
        self.L = 100 * np.log(base.sc_idx[self.sc].reindex(self.per).values)          # (T, N)
        e23 = base.macro.eee_23m.reindex(self.per).ffill().values
        self.a0 = np.r_[np.nan, e23[:-1]] / 12                                       # ancla común
        self.SEAS_C = np.vstack([(self.mes == m).astype(float) - (self.mes == 12) for m in range(1, 12)]).T
        self.elec = [i for i, c in enumerate(self.sc) if self.bloque[i] == "elec"]
        self.ecm = self._test_tendencias()

    def _bloque_excl(self, L):
        """ln índice del bloque de cada subclase, excluyéndola (T, N)."""
        lv = np.exp(L / 100) * self.w
        out = np.full_like(L, np.nan)
        for b in set(self.bloque):
            j = np.where(self.bloque == b)[0]
            tot, wt = lv[:, j].sum(axis=1, keepdims=True), self.w[j].sum()
            if len(j) > 1:
                out[:, j] = 100 * np.log((tot - lv[:, j]) / (wt - self.w[j]))
        return out

    def _test_tendencias(self):
        from statsmodels.tsa.stattools import adfuller
        rel = (self.L - self._bloque_excl(self.L))[: self.T0 + 1]
        ok = np.zeros(len(self.sc), bool)
        self.p_adf = np.full(len(self.sc), np.nan)
        for i in range(len(self.sc)):
            x = rel[:, i]
            if np.isfinite(x).sum() > 36 and np.nanstd(x) > 0:
                self.p_adf[i] = adfuller(x[np.isfinite(x)] / 100, regression="c", autolag="AIC")[1]
                ok[i] = self.p_adf[i] < 0.10
        return ok

    def ipc(self, L):
        return 100 * np.log((np.exp(L / 100) * self.w).sum(axis=1) / self.w.sum())

    def proyectar(self, t0, h=None, fijos=None):
        """fijos: {t: {índice de subclase: m/m %}} impone variaciones (nowcast)."""
        h = h or self.H
        L = self.L.copy()
        L[t0 + 1:] = np.nan
        pi = np.diff(np.vstack([np.full((1, L.shape[1]), np.nan), L]), axis=0)
        pipc = np.r_[np.nan, np.diff(self.ipc(L))]
        sl = slice(2, t0 + 1)
        delta = self.LAMBDA * np.nanmean(pi[sl] - pipc[sl, None], axis=0)
        a = self.a0[:, None] + delta[None, :]
        y = pi - a
        zraw = L - self._bloque_excl(L)
        zmed = np.nanmean(zraw[sl], axis=0)
        n, k = len(self.sc), 13
        B = np.zeros((n, k))
        for i in range(n):
            cols = [self.SEAS_C, np.r_[np.nan, y[:-1, i]][:, None]]
            if self.ecm[i]:
                cols.append(np.r_[np.nan, zraw[:-1, i] - zmed[i]][:, None])
            X = np.hstack(cols)[sl]
            yy = y[sl, i]
            ok = np.isfinite(yy) & np.isfinite(X).all(axis=1)
            X, yy = X[ok], yy[ok]
            if self.ecm[i]:
                b, *_ = np.linalg.lstsq(X, yy, rcond=None)
                if b[-1] >= 0:                      # sin corrección efectiva: se estima sin ECM
                    X = X[:, :-1]
            b, *_ = np.linalg.lstsq(X, yy, rcond=None)
            if abs(b[11]) > self.PHI_MAX:           # estabilidad: |φ| acotado y se reestima el resto
                phi = np.sign(b[11]) * self.PHI_MAX
                otros = [c for c in range(X.shape[1]) if c != 11]
                r, *_ = np.linalg.lstsq(X[:, otros], yy - phi * X[:, 11], rcond=None)
                b = np.insert(r, 11, phi)
            B[i, : len(b)] = b
        self.coef = B
        for t in range(t0 + 1, min(t0 + 1 + h, len(self.per))):
            z = (L[t - 1] - self._bloque_excl(L[t - 1: t])[0]) - zmed
            yhat = self.SEAS_C[t] @ B[:, :11].T + B[:, 11] * y[t - 1] + B[:, 12] * np.where(self.ecm, z, 0)
            p = a[t] + yhat
            ipcl = self.ipc(L[: t])
            for i in self.elec:
                p[i] = ipcl[t - 1] - ipcl[t - 7] if self.mes[t] in (1, 7) else 0.0
            if fijos and t in fijos:
                for i, v in fijos[t].items():
                    p[i] = 100 * np.log1p(v / 100)
            L[t] = L[t - 1] + p
            y[t] = p - a[t]
        return L

    def fijos_desde_productos(self, fijos_prod):
        """Traduce el nowcast por producto a subclases (promedio ponderado; el resto queda con el modelo)."""
        out = {}
        info = self.base.prod_info
        for per, f in fijos_prod.items():
            t = self.per.get_loc(per)
            out[t] = {}
            for cod, v in f.items():
                sc = info.subclase[cod]
                prods = info.index[info.subclase == sc]
                if len(prods) == 1 or all(c in f for c in prods):
                    w = info.peso[prods]
                    out[t][self.sc.index(sc)] = sum(w[c] * f[c] for c in prods) / w.sum()
        return out

    def niveles(self, L):
        return pd.DataFrame(np.exp(L / 100), index=self.per, columns=self.sc)

    def agregados(self, L):
        """Agregados por producto: cada producto hereda la variación proyectada de su subclase."""
        sc_lv = self.niveles(L)
        info = self.base.prod_info
        base_p = self.base.prod_idx.reindex(self.per)
        rel = sc_lv / sc_lv.loc[self.base.T]
        prod = base_p.copy()
        fut = self.per[self.per > self.base.T]
        sub = info.subclase.reindex(base_p.columns).values          # mismo orden de columnas que el panel
        prod.loc[fut] = rel.loc[fut, sub].values * base_p.loc[self.base.T].values
        return self.base.agregar_matriz(prod), prod

    def evaluar(self, h=15):
        trays = []
        for t in range(self.per.get_loc(pd.Period(self.INICIO_EVAL, "M")), self.T0):
            trays.append((t, self.proyectar(t, h=h)))
        return trays

    def correr(self, fijos_productos=None):
        log("Modelo B: evaluación fuera de muestra…")
        self.eval_trays = self.evaluar()
        self.Lp = self.proyectar(self.T0)
        self.coef_final = self.coef.copy()
        self.Lp_nc = self.proyectar(self.T0, fijos=self.fijos_desde_productos(fijos_productos)) if fijos_productos else self.Lp
        return self


# =====================================================================================================
# 5b. MODELO C (PRINCIPAL): CARLOMAGNO Y TORRES (2020), MINUTA DEL BANCO CENTRAL DE CHILE
# =====================================================================================================
def series_modelo_C(base):
    """Las 54 series del Modelo C (tabla 1 de la minuta, canasta 2023): 34 componentes base, 17 agregados y los 3
    agregados de interés. Desde 2018 salen de las subclases (Laspeyres con pesos 2023, exacto); antes de 2018 se
    empalman con el bloque o agregado de largo plazo más parecido cuando existe (si no, parten en 2018).
    Devuelve (series, ficha): ficha con nombre, tipo (componente/agregado), código, grupo y peso 2023."""
    sc = base.sc_info
    comp_sc = pd.Series([componente_de_subclase(c, d) for c, d in zip(sc.index, sc.division)], index=sc.index)
    w = sc.peso

    def por_subclases(cods):
        cods = list(cods)
        return (base.sc_idx[cods] * w[cods]).sum(axis=1) / w[cods].sum(), float(w[cods].sum())

    def empalme(corto, largo):
        largo = largo.dropna()
        if largo.empty or largo.index.min() >= corto.index.min():
            return corto
        return pd.concat([largo.loc[:"2017-12"] * corto.loc["2018-01"] / largo.loc["2018-01"], corto]).sort_index()

    wb = base.prod_info.groupby("bloque").peso.sum()
    bloq = lambda d: (base.bloques[d] * wb[d]).sum(axis=1) / wb[d].sum()
    series, ficha = {}, []
    grupo_de = {c: g for c, _, g, _ in COMPONENTES_C}
    for cod, nombre, grupo, _ in COMPONENTES_C:
        x, peso = por_subclases(comp_sc.index[comp_sc == cod])
        if cod in EMPALME_C:
            x = empalme(x, bloq(EMPALME_C[cod]))
        series[nombre] = x
        ficha.append({"serie": nombre, "tipo": "Componente", "codigo": cod, "grupo": grupo, "peso": peso})
    for nombre, etiqueta, (tipo, d) in AGREGADOS_C:
        if tipo == "comp":
            cods = comp_sc.index if d is None else comp_sc.index[comp_sc.map(grupo_de).isin(d)]
            x, peso = por_subclases(cods)
            if nombre in base.agr_largo:
                x = empalme(x, base.agr_largo[nombre])
        elif tipo == "bloques":
            x, peso = bloq(d), float(wb[d].sum())
        elif tipo == "sc":
            x, peso = por_subclases(d)
        else:
            x, peso = base.agr_largo[nombre], float((base.prod_info.peso * base.M[nombre]).sum())
        series[nombre] = x
        ficha.append({"serie": nombre, "tipo": "Agregado de interés" if nombre in AGREG_INTERES_C else "Agregado",
                      "codigo": "", "grupo": etiqueta, "peso": peso})
    return series, pd.DataFrame(ficha).set_index("serie"), comp_sc


class ModeloC:
    """Réplica, con los datos disponibles, de la minuta "Uso de modelos econométricos para la proyección de inflación
    en el Banco Central de Chile" (Carlomagno y Torres, 2020). Para cada serie j y cada horizonte h se estima una
    ecuación única (ecuación 1 de la minuta, estrategia c):

        Δy_j,t = c + Σ_m s_m S_m,t + Σ_l φ_l Δy_j,t-l + Σ_n Σ_l λ_n,l Δy_n,t-l + Σ_q Σ_l θ_q,l Δx_q,t-l + IIS + e_t

    * series: las 54 de la tabla 1 de la minuta llevadas a la canasta 2023 (series_modelo_C): 34 componentes base,
      17 agregados y los 3 agregados de interés (IPC, IPC SAE e IPC sin volátiles);
    * rezagos propios: AR de orden 13 con los coeficientes 6 a 11 en cero (l = 1..5, 12, 13);
    * S: dummies estacionales centradas;
    * Δy_n: en las series con historia desde antes de 2005, los demás componentes (los 11 bloques de la partición
      SV/volátiles), rezagos 1 a 5; en las que parten en 2018 (sin empalme posible), solo el IPC sin volátiles y el
      IPC volátiles, rezago h, para no agotar los grados de libertad;
    * Δx_q: variables macro (Imacec, desempleo, remuneraciones, dólar, WTI, Brent y FAO), rezagos 1 a 5 (2 en las
      series cortas);
    * predicción directa multi-período (Chevillon y Hendry, 2005): para el horizonte h todos los rezagos van de h a
      h+4 (y 12, 13 si ≥ h), así no hace falta proyectar las variables exógenas;
    * restricción por grupo económico (GRUPOS_C): cada componente solo usa los bloques y variables macro de su grupo
      (alimentos, energía, bienes, servicios), como el juicio que acompaña a la selección en el BCCh;
    * selección general-a-específico (aproximación de Autometrics, que solo existe en OxMetrics): se parte del modelo
      general y se elimina, de a una, la variable con menor |t| hasta que todas tienen |t| ≥ T_CRIT;
    * datos atípicos: saturación de impulsos simplificada (IIS): dummies para los meses con residuo estandarizado
      mayor a 2,58 en el modelo general, que luego pasan por la misma selección.
    La proyección puntual de cada agregado es directa (Hendry y Hubrich): su propia ecuación, con los rezagos de los
    componentes como regresores. Los componentes se cuadran después con el IPC y el IPC SAE directos
    (componentes_C_cuadrados).
    """
    INICIO_EST = "2005-01"
    INICIO_EVAL = "2021-01"
    T_CRIT = 2.58     # 1%: con ~110 regresores candidatos, 5% deja demasiados (Autometrics ajusta el nivel al tamaño)
    LAGS = 5
    LAGS_CORTAS = 2
    MACRO = {"imacec": "imacec_sa", "desempleo": "desempleo_sa", "remuneraciones": "rem_nom", "dolar": "tcn",
             "wti": "wti", "brent": "brent", "fao": "fao"}

    def __init__(self, base, restringir=True):
        self.base = base
        self.restringir = restringir
        self.H = (H_FIN - base.T).n
        self.per = pd.period_range("1998-12", H_FIN, freq="M")
        self.T0 = self.per.get_loc(base.T)
        series, self.ficha, self.comp_sc = series_modelo_C(base)
        self.series = {k: v.reindex(self.per) for k, v in series.items()}
        self.Y = pd.DataFrame({k: 100 * np.log(v).diff() for k, v in self.series.items()})     # Δlog x 100
        ini = pd.Period(self.INICIO_EST, "M")
        self.largas = {k for k, v in self.series.items() if v.loc[ini:base.T].notna().all()}
        bl = base.bloques.reindex(self.per)
        self.Yb = pd.DataFrame({BLOQUES[b][0]: 100 * np.log(bl[b]).diff() for b in HOJAS})
        self.comp = list(self.Yb)
        mac = base.macro.reindex(self.per)
        X = {}
        for k, c in self.MACRO.items():
            if c in mac and mac[c].notna().sum() > 120:
                x = mac[c].astype(float).ffill(limit=2)
                X[k] = x.diff() if c == "desempleo_sa" else 100 * np.log(x).diff()
        self.X = pd.DataFrame(X)
        mes = self.per.month.values
        self.S = pd.DataFrame({f"S{m}": (mes == m).astype(float) - (mes == 12) for m in range(1, 12)}, index=self.per)
        self.seleccion = {}
        self._cache = {}

    def _regresores(self, j, h):
        """Matriz del modelo general (GUM) para la serie j y el horizonte h (todo rezagado al menos h)."""
        if (j, h) in self._cache:
            return self._cache[(j, h)]
        larga = j in self.largas
        nl = self.LAGS if larga else self.LAGS_CORTAS
        g = GRUPOS_C.get(self.grupo(j)) if self.restringir else None
        bloques = g["bloques"] if g else self.comp
        macro = [q for q in self.X if q in g["macro"]] if g else list(self.X)
        cols = {"c": pd.Series(1.0, index=self.per)}
        cols.update({k: v for k, v in self.S.items()})
        for l_ in [l for l in range(h, h + self.LAGS)] + [l for l in (12, 13) if l >= h + self.LAGS]:
            cols[f"{j} (-{l_})"] = self.Y[j].shift(l_)
        if larga:
            for n in bloques:
                if n != j:
                    for l_ in range(h, h + self.LAGS):
                        cols[f"{n} (-{l_})"] = self.Yb[n].shift(l_)
        elif g:
            for n in bloques:
                cols[f"{n} (-{h})"] = self.Yb[n].shift(h)
        else:
            for n in ("IPC sin volátiles", "IPC volátiles"):
                cols[f"{n} (-{h})"] = self.Y[n].shift(h)
        if g and g.get("indexacion"):
            for l_ in range(h, h + nl):
                cols[f"IPC (-{l_})"] = self.Y["IPC"].shift(l_)
        for q in macro:
            for l_ in range(h, h + nl):
                cols[f"{q} (-{l_})"] = self.X[q].shift(l_)
        self._cache[(j, h)] = pd.DataFrame(cols, index=self.per)
        return self._cache[(j, h)]

    def grupo(self, j):
        """Grupo económico de la serie (restricción de candidatos); None = sin restricción (agregados amplios)."""
        f = self.ficha
        if f.tipo.get(j) == "Componente":
            return GRUPO_COMPONENTE_C[f.grupo[j]]
        return GRUPO_DE_C.get(j)

    def _gets(self, y, X):
        """IIS simplificado y eliminación hacia atrás por |t|. Devuelve (columnas, coeficientes)."""
        from scipy.linalg import qr, solve_triangular

        def ols(Xm):
            q, r = np.linalg.qr(Xm)
            b = solve_triangular(r, q.T @ y)
            e = y - Xm @ b
            s2 = e @ e / max(len(y) - Xm.shape[1], 1)
            ri = solve_triangular(r, np.eye(r.shape[0]))
            return b, e, np.abs(b) / np.sqrt(np.maximum((ri ** 2).sum(axis=1) * s2, 1e-18))

        # columnas linealmente dependientes (p. ej. el IPC y la suma de sus bloques): se quitan con QR con pivoteo
        _, rr, piv = qr(X, mode="economic", pivoting=True)
        rango = int((np.abs(np.diag(rr)) > 1e-8 * np.abs(rr[0, 0])).sum())
        orig = np.sort(piv[:rango])
        if 0 not in orig:
            orig = np.r_[0, orig]
        X = X[:, orig]
        b, e, _ = ols(X)
        z = (e - e.mean()) / e.std()
        imp = np.where(np.abs(z) > 2.58)[0]
        dummies = np.zeros((len(y), len(imp)))
        dummies[imp, np.arange(len(imp))] = 1.0
        Xa = np.hstack([X, dummies])
        activos = np.arange(Xa.shape[1])
        while True:
            b, e, t = ols(Xa[:, activos])
            t[0] = np.inf                                       # la constante se mantiene
            if t.min() >= self.T_CRIT:
                break
            muy_bajos = t < self.T_CRIT / 4                      # primero, de a bloques los claramente irrelevantes
            if muy_bajos.sum() > 5:
                activos = activos[~muy_bajos]
            else:
                activos = np.delete(activos, int(np.argmin(t)))
        modelo = activos < X.shape[1]
        return list(orig[activos[modelo]]), b[modelo]


    def _ajustar(self, j, h, t_fin):
        """Modelo de la serie j para el horizonte h estimado con datos hasta t_fin (índice de self.per)."""
        G = self._regresores(j, h)
        ini = self.per.get_loc(pd.Period(self.INICIO_EST, "M"))
        y = self.Y[j].iloc[ini:t_fin + 1]
        M = G.iloc[ini:t_fin + 1]
        ok = y.notna().values & M.notna().all(axis=1).values
        if ok.sum() < M.shape[1] + 24:          # series cortas en horizontes largos: sin macro, para tener grados de libertad
            keep = [k for k, c in enumerate(G.columns) if not any(c.startswith(q + " (") for q in self.X)]
            ok2 = y.notna().values & M.iloc[:, keep].notna().all(axis=1).values
            cols, b = self._gets(y.values[ok2], M.values[ok2][:, keep])
            return G, [keep[k] for k in cols], b
        cols, b = self._gets(y.values[ok], M.values[ok])
        return G, cols, b

    def proyectar(self, t_orig, series=None, h_max=None):
        """Trayectoria de log-nivel (x100) de cada serie: efectivo hasta t_orig y, después, la suma de las
        variaciones mensuales proyectadas con el modelo directo de cada horizonte."""
        series = series or list(self.series)
        h_max = min(h_max or self.H, len(self.per) - 1 - t_orig)
        out = {}
        for j in series:
            L = (100 * np.log(self.series[j])).values.copy()
            L[t_orig + 1:] = np.nan
            for h in range(1, h_max + 1):
                G, cols, b = self._ajustar(j, h, t_orig)
                fila = G.iloc[t_orig + h].values[cols]
                dy = float(fila @ b) if np.all(np.isfinite(fila)) else float(np.nanmean(self.Y[j].iloc[t_orig - 11:t_orig + 1]))
                L[t_orig + h] = L[t_orig + h - 1] + dy
                if t_orig == self.T0:
                    self.seleccion[(j, h)] = [G.columns[k] for k in cols]
            out[j] = L
        return out

    def evaluar(self, series=("IPC", "IPC sin volátiles", "IPC volátiles"), h=12):
        trays = {}
        for t in range(self.per.get_loc(pd.Period(self.INICIO_EVAL, "M")), self.T0):
            trays[t] = self.proyectar(t, [s_ for s_ in series if s_ in self.series], min(h, self.T0 - t))
        return trays

    def correr(self):
        log("Modelo C (Carlomagno-Torres): evaluación fuera de muestra…")
        self.eval_trays = self.evaluar()
        log("Modelo C: proyección…")
        self.tray = self.proyectar(self.T0)
        return self

    def niveles(self):
        return pd.DataFrame({k: np.exp(v / 100) for k, v in self.tray.items()}, index=self.per)


# =====================================================================================================
# 6. EVALUACIÓN COMPARADA
# =====================================================================================================
def _agr_log_bloques(A, L, cuales):
    return A.ipc_log(L, cuales)


def _agr_log_sub(B, L, cuales):
    j = np.isin(B.bloque, cuales)
    return 100 * np.log((np.exp(L[:, j] / 100) * B.w[j]).sum(axis=1) / B.w[j].sum())


def evaluacion_comparada(A, B, base, desde="2021-01", h=12, C=None):
    """Errores fuera de muestra de ambos modelos y su combinación sobre los mismos orígenes y objetivos."""
    obj = {"IPC": HOJAS, "IPC sin volátiles": SV, "IPC volátiles": VOL}
    obs = {k: 100 * np.log(base.agr_idx[k]) for k in obj}
    eee_m = base.macro.eee_mm_mes
    eee_s = base.macro.eee_mm_sig
    trays_b = dict(B.eval_trays)
    filas = []
    for t, tray_a, dirs in A.eval_trays:
        per_t = A.per[t]
        if per_t < pd.Period(desde, "M") or "A_Combinado" not in tray_a:
            continue
        tb = B.per.get_loc(per_t)
        if tb not in trays_b:
            continue
        for ag, cuales in obj.items():
            series = {}
            for k in ["A_Combinado", "A_M1_AR_est", "A_M3_ECM_tc"]:
                x = _agr_log_bloques(A, tray_a[k], cuales)
                series[k.replace("A_", "A: ").replace("_", " ")] = pd.Series(x, index=A.per)
            series["B: subclases"] = pd.Series(_agr_log_sub(B, trays_b[tb], cuales), index=B.per)
            if C is not None and t in C.eval_trays and ag in C.eval_trays[t]:
                series["C: Carlomagno-Torres"] = pd.Series(C.eval_trays[t][ag], index=C.per)
            series["Combinación A+B"] = (series["A: Combinado"].reindex(B.per) + series["B: subclases"]) / 2
            if ag == "IPC":
                for k, v in dirs.items():
                    series[k] = pd.Series(v, index=A.per)
            o = obs[ag]
            for hh in range(1, h + 1):
                per_o = per_t + hh
                if per_o > base.T:
                    break
                for k, x in series.items():
                    x = x.copy()
                    x.loc[:per_t] = o.reindex(x.index).loc[:per_t]
                    f_mm = 100 * np.expm1((x[per_o] - x[per_o - 1]) / 100)
                    f_12 = 100 * np.expm1((x[per_o] - x[per_o - 12]) / 100)
                    filas.append({"origen": str(per_t), "objetivo": str(per_o), "h": hh, "agregado": ag, "modelo": k,
                                  "err_mm": 100 * np.expm1((o[per_o] - o[per_o - 1]) / 100) - f_mm,
                                  "err_12m": 100 * np.expm1((o[per_o] - o[per_o - 12]) / 100) - f_12})
            if ag == "IPC":
                for hh, e in [(1, eee_m.get(per_t + 1)), (2, eee_s.get(per_t + 1))]:
                    per_o = per_t + hh
                    if per_o <= base.T and e is not None and np.isfinite(e):
                        filas.append({"origen": str(per_t), "objetivo": str(per_o), "h": hh, "agregado": ag,
                                      "modelo": "EEE (mediana)", "err_mm": 100 * np.expm1((o[per_o] - o[per_o - 1]) / 100) - e,
                                      "err_12m": np.nan})
    return pd.DataFrame(filas)


def resumen_rmse(ev):
    r = ev.groupby(["agregado", "modelo", "h"]).agg(
        rmse_mm=("err_mm", lambda e: np.sqrt(np.mean(e ** 2))), rmse_12m=("err_12m", lambda e: np.sqrt(np.mean(e ** 2))),
        sesgo_12m=("err_12m", "mean"), n=("err_mm", "size")).reset_index()
    return r


def dm_test(ev, m1, m2, h, col, agregado="IPC"):
    from scipy.stats import norm
    a = ev[(ev.modelo == m1) & (ev.h == h) & (ev.agregado == agregado)].set_index("objetivo")[col]
    b = ev[(ev.modelo == m2) & (ev.h == h) & (ev.agregado == agregado)].set_index("objetivo")[col]
    j = pd.concat([a, b], axis=1, keys=["a", "b"]).dropna()
    dd = (j.a ** 2 - j.b ** 2).values
    n = len(dd)
    if n < 10:
        return np.nan, np.nan, n
    g = [np.mean((dd[k:] - dd.mean()) * (dd[: n - k] - dd.mean())) for k in range(h)]
    v = (g[0] + 2 * sum((1 - k / h) * g[k] for k in range(1, h))) / n
    st = dd.mean() / np.sqrt(v)
    return st, 2 * (1 - norm.cdf(abs(st))), n


# =====================================================================================================
# 7. RESULTADOS
# =====================================================================================================
def _tabla_proy(agr, base, desde="2025-01"):
    """m/m, 12m, dic/dic y promedio anual de cada agregado."""
    agr = agr.loc[:H_FIN]
    mm, a12 = agr.pct_change() * 100, agr.pct_change(12) * 100
    anual = {}
    for y in (2025, 2026, 2027):
        prom = agr.loc[f"{y}-01":f"{y}-12"].mean() / agr.loc[f"{y - 1}-01":f"{y - 1}-12"].mean() * 100 - 100
        anual[f"dic-{str(y)[2:]} (12m)"] = a12.loc[f"{y}-12"]
        anual[f"promedio {y}"] = prom
    return mm.loc[desde:], a12.loc[desde:], pd.DataFrame(anual)


def modelo_A_en_subclases(base, A, B, con_nowcast=True, LA=None):
    """Proyección central por subclase (la que va al Excel): cada mes, el Modelo A (bloques, combinado y con nowcast de
    combustibles) se reparte entre las subclases de su bloque. Se parte de la variación del Modelo B (su dinámica
    relativa dentro del bloque) y se suma a todas las subclases libres del bloque la misma constante, de modo que el
    índice del bloque (agregado por producto, con pesos 2023) crezca exactamente lo que proyecta el Modelo A. Las
    subclases con nowcast (gasolina, diésel, parafina) quedan fijas."""
    if LA is None:
        LA = (A.tray_nc if con_nowcast and hasattr(A, "tray_nc") else A.tray)["Combinado"]
    LB = B.Lp_nc if con_nowcast else B.Lp
    fij = B.fijos_desde_productos(A.fijos_prod) if con_nowcast and getattr(A, "fijos_prod", None) else {}
    info = base.prod_info
    pos = {s: i for i, s in enumerate(B.sc)}
    ps = np.array([pos[s] for s in info.subclase])
    pb, w = info.bloque.values, info.peso.values
    IpT = base.prod_idx.loc[base.T, info.index].values
    bl_sc = np.array(base.sc_info.bloque.loc[B.sc].values)
    L = LB.copy()
    for t in range(B.T0 + 1, len(B.per)):
        tA = A.per.get_loc(B.per[t])
        objetivo = {b: LA[b][tA] - LA[b][tA - 1] for b in HOJAS}
        p0 = LB[t] - LB[t - 1]
        fijas = np.zeros(len(B.sc), bool)
        for i, v in fij.get(t, {}).items():
            p0[i], fijas[i] = 100 * np.log1p(v / 100), True
        c = dict.fromkeys(HOJAS, 0.0)
        I1 = IpT * np.exp((L[t - 1][ps] - L[B.T0][ps]) / 100)
        for _ in range(100):
            p = p0 + np.where(fijas, 0.0, [c[b] for b in bl_sc])
            It = IpT * np.exp((L[t - 1][ps] + p[ps] - L[B.T0][ps]) / 100)
            dif = 0.0
            for b in HOJAS:
                k = pb == b
                d = objetivo[b] - 100 * np.log((w[k] * It[k]).sum() / (w[k] * I1[k]).sum())
                c[b] += d
                dif = max(dif, abs(d))
            if dif < 1e-7:
                break
        L[t] = L[t - 1] + p0 + np.where(fijas, 0.0, [c[b] for b in bl_sc])
    return L


def componentes_C_cuadrados(base, C, tray=None, t0=None):
    """Variación mensual (Δlog x 100, en C.per) de los 34 componentes del Modelo C, cuadrada con las proyecciones
    directas de los agregados (como en la minuta del BCCh, la proyección puntual de los agregados es directa): cada mes
    se suma una misma constante a los hijos de cada nodo para que su agregado (con pesos 2023 y los niveles del mes
    anterior) crezca lo que proyecta el nodo:
        IPC SAE ← Bienes SAE, Servicios SAE;  Alimentos ← Resto de alimentos, Frutas y verduras;
        Resto de alimentos, Bienes SAE y Servicios SAE ← sus componentes.
    Así el IPC SAE y los alimentos de los componentes son exactamente sus proyecciones directas. La energía
    (electricidad y combustibles) no se cuadra: son precios regulados o con nowcast propio, y cargarles la diferencia
    de un agregado los distorsiona. El IPC resulta de los cuatro grupos (indirecto); su proyección directa queda como
    referencia en la hoja Bloques."""
    f = C.ficha
    comp = list(f.index[f.tipo == "Componente"])
    w = f.peso
    hijos = {"Bienes SAE": [], "Servicios SAE": [], "Resto de alimentos": [], "Energía (INE)": []}
    alim = ["Resto de alimentos"]
    for c in comp:
        g = f.grupo[c]
        (alim if g == "Alimentos" else hijos[g]).append(c)
    tray = C.tray if tray is None else tray
    t0 = C.T0 if t0 is None else t0
    t_fin = min(np.where(np.isfinite(tray["IPC"]))[0].max(), len(C.per) - 1)
    L = {c: (100 * np.log(C.series[c])).values.copy() for c in comp}
    d = {k: np.diff(v, prepend=np.nan) for k, v in tray.items()}
    for t in range(t0 + 1, t_fin + 1):
        p = {c: d[c][t] for c in comp}
        nivel = {c: w[c] * np.exp(L[c][t - 1] / 100) for c in comp}
        hojas_de = {}

        def hojas(nodo):
            if nodo not in hojas_de:
                if nodo in hijos:
                    hojas_de[nodo] = [h for x in hijos[nodo] for h in hojas(x)]
                elif nodo == "Alimentos":
                    hojas_de[nodo] = hojas("Resto de alimentos") + [x for x in alim if x != "Resto de alimentos"]
                elif nodo == "IPC SAE (INE)":
                    hojas_de[nodo] = hojas("Bienes SAE") + hojas("Servicios SAE")
                else:
                    hojas_de[nodo] = [nodo]
            return hojas_de[nodo]

        def crece(nodo):
            hs = hojas(nodo)
            return 100 * np.log(sum(nivel[h] * np.exp(p[h] / 100) for h in hs) / sum(nivel[h] for h in hs))

        def cuadrar(nodos, objetivo, fijos=()):
            """Suma a las hojas de `nodos` (cada nodo llevado antes a su directa) la constante que hace que el conjunto
            nodos + fijos crezca `objetivo`."""
            for n in nodos:
                if n in d and n not in hojas(n):
                    k = d[n][t] - crece(n)
                    for h in hojas(n):
                        p[h] += k
            hs = [h for n in nodos for h in hojas(n)]
            hf = [h for n in fijos for h in hojas(n)]
            total = sum(nivel[h] for h in hs + hf) * np.exp(objetivo / 100)
            fijo_v = sum(nivel[h] * np.exp(p[h] / 100) for h in hf)
            libre_v = sum(nivel[h] * np.exp(p[h] / 100) for h in hs)
            k = 100 * np.log(max(total - fijo_v, 1e-9) / libre_v)
            for h in hs:
                p[h] += k

        cuadrar(["Bienes SAE", "Servicios SAE"], d["IPC SAE (INE)"][t])
        cuadrar(alim, d["Alimentos"][t])
        cuadrar(hijos["Resto de alimentos"], crece("Resto de alimentos"))
        for g in ("Bienes SAE", "Servicios SAE"):
            cuadrar(hijos[g], crece(g))
        for c in comp:
            L[c][t] = L[c][t - 1] + p[c]
    return {c: np.diff(L[c], prepend=np.nan) for c in comp}


def central_C_subclases(base, B, C, A=None, con_nowcast=True, dcomp=None):
    """Proyección central por subclase (log x 100, en B.per): cada subclase toma la variación de su componente del
    Modelo C (cuadrado con los agregados directos); con nowcast, gasolina, diésel y parafina quedan en el nowcast
    (ENAP y la regla de la parafina). Es lo mismo que calcula el Excel: Proy_mm = Proy_mm Modelo + Proy_mm Juicio
    (en cero)."""
    dcomp = dcomp if dcomp is not None else componentes_C_cuadrados(base, C)
    fij = B.fijos_desde_productos(A.fijos_prod) if con_nowcast and A is not None and getattr(A, "fijos_prod", None) else {}
    nombre = dict(zip(C.ficha.codigo, C.ficha.index))
    comp_de = [nombre[C.comp_sc[s]] for s in B.sc]
    L = B.L.copy()
    for t in range(B.T0 + 1, len(B.per)):
        tc = C.per.get_loc(B.per[t])
        p = np.array([dcomp[c][tc] for c in comp_de])
        for i, v in fij.get(t, {}).items():
            p[i] = 100 * np.log1p(v / 100)
        L[t] = L[t - 1] + p
    return L


def resultados(base, A, B, C=None):
    R = {"base": base, "A": A, "B": B, "C": C, "T": base.T}
    # proyección central: Modelo A con nowcast de combustibles, llevado a subclases (igual que el Excel)
    R["L_central"] = modelo_A_en_subclases(base, A, B)
    R["agr_A"], R["prod_A"] = B.agregados(R["L_central"])
    R["agr_A_sin_nc"], _ = B.agregados(modelo_A_en_subclases(base, A, B, con_nowcast=False))
    R["agr_A_bloques"] = A.agregados(A.tray_nc["Combinado"]).loc["2018-01":]     # control: agregación por bloques
    comunes_A = [a for a in R["agr_A_bloques"].columns if a in R["agr_A"].columns]
    d12 = (R["agr_A"][comunes_A].pct_change(12) - R["agr_A_bloques"][comunes_A].pct_change(12)) * 100
    R["dif_central_A"] = float(d12.loc[base.T + 1:].abs().max().max())
    R["agr_A_mod"] = {m: A.agregados(A.tray_nc[m] if hasattr(A, "tray_nc") else A.tray[m]) for m in A.MODELOS}
    R["agr_B"], R["prod_B"] = B.agregados(B.Lp_nc)
    R["agr_B_sin_nc"], _ = B.agregados(B.Lp)
    # proyección central: Modelo C (Carlomagno-Torres), componentes cuadrados con sus directos; subclase = componente
    if C is not None:
        R["dcomp_C"] = componentes_C_cuadrados(base, C)
        R["L_central"] = central_C_subclases(base, B, C, A, dcomp=R["dcomp_C"])
        R["agr_C"], R["prod_C"] = B.agregados(R["L_central"])
        R["agr_C_sin_nc"], _ = B.agregados(central_C_subclases(base, B, C, A, con_nowcast=False, dcomp=R["dcomp_C"]))
        R["agr_C_directo"] = C.niveles().loc["2018-01":]
    else:
        R["agr_C"], R["agr_C_sin_nc"] = R["agr_A"], R["agr_A_sin_nc"]
    for k in ["A", "B", "A_sin_nc", "B_sin_nc", "C", "C_sin_nc"]:
        R[f"mm_{k}"], R[f"a12_{k}"], R[f"anual_{k}"] = _tabla_proy(R[f"agr_{k}"], base)
    # combinación A+B (promedio de log-niveles) para los agregados que ambos proyectan
    comunes = [a for a in R["agr_A"].columns if a in R["agr_B"].columns]
    R["agr_AB"] = np.exp((np.log(R["agr_A"][comunes]) + np.log(R["agr_B"].loc[R["agr_A"].index, comunes])) / 2)
    R["mm_AB"], R["a12_AB"], R["anual_AB"] = _tabla_proy(R["agr_AB"], base)
    # subclases: m/m proyectado (central, Modelo A con nowcast) e incidencias
    sc_lv = B.niveles(R["L_central"])
    R["sc_lv"] = sc_lv
    R["sc_mm"] = (sc_lv.pct_change() * 100).loc[base.T + 1:]
    w = base.sc_info.peso
    ipc = (sc_lv * w).sum(axis=1) / 100
    inc = lambda a, b: (sc_lv.loc[a] - sc_lv.loc[b]) * w / 100 / ipc.loc[b] * 100
    R["sc_inc"] = pd.DataFrame({"glosa": base.sc_info.glosa, "peso": w, "bloque": base.sc_info.bloque,
                                "var_12m_dic26": (sc_lv.loc["2026-12"] / sc_lv.loc["2025-12"] - 1) * 100,
                                "incid_dic26": inc(pd.Period("2026-12", "M"), pd.Period("2025-12", "M")),
                                "var_12m_dic27": (sc_lv.loc["2027-12"] / sc_lv.loc["2026-12"] - 1) * 100,
                                "incid_dic27": inc(pd.Period("2027-12", "M"), pd.Period("2026-12", "M"))})
    # bloques (modelo A) e incidencias
    nom_agr = {b: next(a for a, d_ in AGREGADOS.items() if d_ == [b]) for b in HOJAS}       # bloque → agregado
    lvA = (pd.DataFrame({b: R["agr_C"][nom_agr[b]] for b in HOJAS})
           if C is not None else A.niveles(A.tray_nc["Combinado"]))
    wb = base.prod_info.groupby("bloque").peso.sum()
    ipcA = (lvA * wb).sum(axis=1) / 100
    R["bloques_inc"] = pd.DataFrame({
        "bloque": [BLOQUES[b][0] for b in HOJAS], "peso_2023": wb[HOJAS].values,
        "var_12m_dic26": (lvA.loc["2026-12", HOJAS] / lvA.loc["2025-12", HOJAS] - 1).values * 100,
        "incid_dic26": ((lvA.loc["2026-12", HOJAS] - lvA.loc["2025-12", HOJAS]) * wb[HOJAS] / 100 / ipcA["2025-12"] * 100).values,
        "var_12m_dic27": (lvA.loc["2027-12", HOJAS] / lvA.loc["2026-12", HOJAS] - 1).values * 100,
        "incid_dic27": ((lvA.loc["2027-12", HOJAS] - lvA.loc["2026-12", HOJAS]) * wb[HOJAS] / 100 / ipcA["2026-12"] * 100).values})
    # evaluación
    log("Evaluación comparada…")
    R["ev"] = evaluacion_comparada(A, B, base, C=C)
    R["rmse"] = resumen_rmse(R["ev"])
    R["rmse_pos23"] = resumen_rmse(R["ev"][R["ev"].origen >= "2023-07"])
    dm = []
    for muestra, ev in [("2021-2026", R["ev"]), ("jul.2023-2026", R["ev"][R["ev"].origen >= "2023-07"])]:
        for m1, m2 in [("A: Combinado", "AR estacional agregado"), ("A: Combinado", "Paseo aleatorio 12m"),
                       ("A: M3 ECM tc", "A: Combinado"), ("B: subclases", "A: Combinado"),
                       ("Combinación A+B", "A: Combinado"), ("A: Combinado", "EEE (mediana)"),
                       ("C: Carlomagno-Torres", "A: Combinado"), ("C: Carlomagno-Torres", "AR estacional agregado"),
                       ("C: Carlomagno-Torres", "Paseo aleatorio 12m"), ("C: Carlomagno-Torres", "B: subclases")]:
            for h, col in [(1, "err_mm"), (3, "err_12m"), (12, "err_12m")]:
                if "EEE" in m2 and h != 1:
                    continue
                st, pv, n = dm_test(ev, m1, m2, h, col)
                dm.append({"muestra": muestra, "modelo": m1, "rival": m2, "h": h,
                           "variable": "m/m" if col == "err_mm" else "12m", "DM": st, "p_valor": pv, "n": n})
    R["dm"] = pd.DataFrame(dm)
    # nowcast
    R["enap_bt"] = enap_backtest(base)
    R["enap_mensual"] = {e: enap_mensual(e) for e in ENAP_ESCENARIOS}
    R["enap_diario"] = {e: enap_precio_diario(e) for e in ENAP_ESCENARIOS}
    # pronóstico del IPC de octubre hecho con información a septiembre (sin y con ENAP): validación
    t_sep = A.per.get_loc(base.T - 1)
    tray_sep, _, _ = A.proyectar(t_sep, t_sep + 1, A.pesos, h=1)
    R["oct_modelo_A"] = 100 * np.expm1((A.ipc_log(tray_sep["Combinado"])[t_sep + 1] - A.ipc_log(tray_sep["Combinado"])[t_sep]) / 100)
    Lb = B.proyectar(B.per.get_loc(base.T - 1), h=1)
    R["oct_modelo_B"] = 100 * np.expm1((B.ipc(Lb)[B.per.get_loc(base.T)] - B.ipc(Lb)[B.per.get_loc(base.T - 1)]) / 100)
    R["oct_efectivo"] = base.agr_idx["IPC"].pct_change().loc[base.T] * 100
    R["super"] = supermercados_indices()
    eb = A.eval_bloques
    x = eb[(eb.bloque == "comb") & (eb.h == 1) & (eb.modelo == "Combinado")].err_acum
    R["rmse_comb_h1"] = float(np.sqrt(np.mean(x ** 2)))
    return R


NOTA_VELOCIDAD = ("Velocidad: variación del promedio de los últimos 3 meses respecto de los 3 anteriores, anualizada, "
                  "((PROMEDIO(I_t-2..I_t) / PROMEDIO(I_t-5..I_t-3))^4 - 1) x 100 (fórmulas en la hoja), de los "
                  "índices desestacionalizados con STL (robusto, sobre el log). El IPC sin volátiles agrega bienes y "
                  "servicios sin volátiles, desestacionalizados por separado, con sus ponderaciones de la canasta 2023. "
                  "Incluye la proyección central (Modelo A con nowcast de combustibles).")


def velocidad_sv(agr, base):
    """Índices desestacionalizados y velocidad de bienes SV, servicios SV e IPC SV (efectivo y proyectado)."""
    from statsmodels.tsa.seasonal import STL
    w = {a: float((base.prod_info.peso * base.M[a]).sum()) for a in ("Bienes SV", "Servicios SV")}
    sa = {}
    for a in w:
        y = np.log(agr[a].dropna())
        y.index = y.index.to_timestamp()
        res = STL(y, period=12, seasonal=13, robust=True).fit()
        sa[a] = pd.Series(np.exp((y - res.seasonal).values), index=agr[a].dropna().index)
    mm = {a: s_.pct_change() for a, s_ in sa.items()}
    mm_sv = sum(w[a] * mm[a] for a in w) / sum(w.values())
    sa["IPC sin volátiles"] = 100 * (1 + mm_sv.fillna(0)).cumprod()
    out = pd.DataFrame({f"{a} (sa)": s_ for a, s_ in sa.items()})
    for a, s_ in sa.items():
        pm3 = s_.rolling(3).mean()
        out[f"Velocidad {a}"] = ((pm3 / pm3.shift(3)) ** 4 - 1) * 100
        out[f"Var. m/m {a} (sa)"] = s_.pct_change() * 100
    return out


def guardar_csv(R):
    TABLAS.mkdir(parents=True, exist_ok=True)
    for k in ["a12_C", "mm_C", "anual_C", "anual_C_sin_nc",
              "a12_A", "a12_B", "a12_AB", "mm_A", "mm_B", "anual_A", "anual_B", "anual_AB", "anual_A_sin_nc",
              "anual_B_sin_nc", "sc_mm", "rmse", "rmse_pos23", "dm", "enap_bt", "sc_inc", "bloques_inc"]:
        R[k].to_csv(TABLAS / f"{k}.csv")
    R["base"].validacion.to_csv(TABLAS / "validacion.csv", index=False)
    R["ev"].to_csv(TABLAS / "eval_errores.csv", index=False)


# =====================================================================================================
# 8. EXCEL AUTOCONTENIDO (con fórmulas)
# =====================================================================================================
def formato_santander(wb):
    """Formato de los libros de trabajo: primera fila rojo Santander (texto blanco en negrita) y el resto en blanco,
    sin rellenos de color. Se conservan negritas, formatos de número y anchos."""
    from openpyxl.styles import Font, PatternFill
    rojo, sin = PatternFill("solid", fgColor="EC0000"), PatternFill(fill_type=None)
    for ws in wb.worksheets:
        for fila in ws.iter_rows():
            for c in fila:
                if c.row == 1:
                    c.fill = rojo
                    c.font = Font(bold=True, color="FFFFFF")
                elif c.fill is not None and c.fill.fill_type:
                    c.fill = sin


def construir_excel(R, destino=None, hojas=None, base_ipc=False):
    """Libro con fórmulas. base_ipc=True: estructura de Base_IPC.xlsx (sin proyecciones): Indices y Productos solo con
    los meses publicados y las columnas hasta H_FIN vacías; las fórmulas de las demás hojas quedan en blanco
    mientras el mes no tenga datos (la Minuta IPC escribe los meses nuevos)."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as L_
    base, B = R["base"], R["B"]
    destino = destino or LIBRO_NUEVO
    Path(destino).parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    F_HEAD = PatternFill("solid", fgColor="DDE7F3")
    F_IN = PatternFill("solid", fgColor="FFF2CC")
    F_PROY = PatternFill("solid", fgColor="F3F3F3")
    B_ = Font(bold=True)
    meses = pd.period_range("2018-01", H_FIN, freq="M")
    fut = meses[meses > base.T]
    C0 = 3                                                   # primera columna de meses en hojas de series
    col_mes = {p: C0 + i for i, p in enumerate(meses)}
    sc = list(base.sc_info.index)
    n_sc = len(sc)
    r_sc = {c: 2 + i for i, c in enumerate(sc)}
    agr = list(AGREGADOS)
    flag_col = {a: 7 + i for i, a in enumerate(agr)}         # columnas de pertenencia en Matriz (G...)
    share_col = {a: 6 + i for i, a in enumerate(agr)}        # columnas de participación en Subclases (F...)
    last_sc = 1 + n_sc

    def hoja(nombre, encabezado, anchos=None):
        ws = wb.create_sheet(nombre)
        for j, h in enumerate(encabezado, start=1):
            c = ws.cell(1, j, h)
            c.font, c.fill = B_, F_HEAD
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for j, w in (anchos or {}).items():
            ws.column_dimensions[L_(j)].width = w
        return ws

    def mes_fecha(p):
        """Los meses se escriben como fecha (día 1) con formato mmm-yy, como en Base_IPC.xlsx."""
        return pd.Timestamp(p.year, p.month, 1).to_pydatetime()

    def celda_mes(ws, fila, col, p):
        c = ws.cell(fila, col, mes_fecha(p))
        c.number_format = "mmm-yy"
        return c

    def cab_meses(ws, primera_col=C0, desde=meses):
        for p in desde:
            c = celda_mes(ws, 1, col_mes[p] if primera_col == C0 else primera_col + list(desde).index(p), p)
            c.font, c.fill = B_, F_PROY if p > base.T and not base_ipc else F_HEAD

    # ---------------------------------------------------------------------- LEEME
    ws = wb.active
    ws.title = "LEEME"
    texto = [
        ("IPC Chile: base, proyecciones y nowcast (libro autocontenido)", True),
        (f"Último IPC efectivo: {mes_txt(base.T)}. Proyección: {mes_txt(base.T + 1)} a {mes_txt(H_FIN)}. "
         f"Generado por proyeccion_ipc.py el {pd.Timestamp.today():%d-%m-%Y}.", False),
        ("", False),
        ("Cómo funciona", True),
        ("1. Matriz: 283 productos del IPC 2023=100 con su subclase, peso y pertenencia (0/1) a cada agregado.", False),
        ("2. Subclases: 172 subclases; el peso y la participación en cada agregado se calculan con fórmulas desde Matriz.", False),
        ("3. Indices: historia efectiva (INE, y empalme del Excel automatizado para 2018-2022) y proyección por fórmula:", False),
        ("   índice(t) = índice(t-1) × (1 + Proy_mm(t)/100).", False),
        ("4. Proy_mm: variación mensual por subclase, con las mismas columnas que Indices. Meses publicados: variación efectiva;", False),
        ("   meses proyectados: Proy_mm = Proy_mm Modelo + Proy_mm Juicio (fórmula).", False),
        ("   - Bloques: proyección m/m del Modelo C (Carlomagno y Torres, 2020, minuta del BCCh) de los 34 componentes", False),
        ("     de la tabla 1 de la minuta llevados a la canasta 2023 (editables) y, como referencia, de sus 17 agregados", False),
        ("     y los 3 agregados de interés (proyección directa).", False),
        ("   - Proy_mm Modelo: cada subclase = variación de su componente en Bloques (fórmula). Gasolina y diésel hasta", False),
        ("     mar-27 enlazados a Nowcast_ENAP (al cambiar un informe de ENAP se recalcula todo); parafina con la regla del INE.", False),
        ("   - Proy_mm Juicio: ajustes por subclase en pp de variación m/m (parte en cero; no se reemplaza cada mes).", False),
        ("5. Agregados: índices de IPC, sin volátiles, volátiles, alimentos, energía, SAE, etc. con SUMPRODUCT.", False),
        ("6. Var_mm y Var_12m: variaciones de los agregados. Incidencias: aporte de cada componente al IPC.", False),
        ("7. Var_mm_subclases y Difusion: % de subclases con alza en cada mes, contra el rango histórico 2001-2023.", False),
        ("8. Resumen: dic/dic y promedio anual 2026-2027 de este libro (Modelo C, editable) y del Modelo A (referencia).", False),
        ("9. Resumen_Proyecciones: var. mensual y en 12 meses 2025-2027 de las clases del BCCh (como en el Excel automatizado),", False),
        ("   con el Modelo A (bloques) y la EEE como memo, y dic/dic y promedios anuales.", False),
        ("10. Productos: 283 productos; historia del INE y proyección = índice del último mes × variación de su subclase", False),
        ("    (hoja Indices). La última fila recalcula el IPC desde los productos como control.", False),
        ("11. Modelo_agregados, Evaluacion, Macro_BDE, Fuentes: resultados y datos de respaldo (valores).", False),
        ("", False),
        ("Colores: amarillo = supuesto editable; gris = mes proyectado; azul = encabezado.", False),
        ("Para actualizar con un nuevo IPC: correr `python proyeccion_ipc.py` (carpeta Code), que descarga BDE e INE y regenera este libro.", False),
    ]
    for i, (t, negrita) in enumerate(texto, start=1):
        c = ws.cell(i, 1, t)
        c.font = Font(bold=negrita, size=13 if i == 1 else 11)
    ws.column_dimensions["A"].width = 130

    # ---------------------------------------------------------------------- Matriz
    info = base.prod_info.sort_values("subclase")
    ws = hoja("Matriz", ["Código producto", "Glosa", "Subclase", "División", "Peso 2023", "Bloque"] + agr,
              {2: 42, 6: 16})
    for i, (cod, r) in enumerate(info.iterrows(), start=2):
        ws.cell(i, 1, int(cod)); ws.cell(i, 2, r.glosa); ws.cell(i, 3, str(r.subclase)); ws.cell(i, 4, str(r.division))
        ws.cell(i, 5, float(r.peso)); ws.cell(i, 6, BLOQUES[r.bloque][0])
        for a in agr:
            ws.cell(i, flag_col[a], int(base.M.loc[cod, a]))
    ws.freeze_panes = "C2"
    n_p = len(info) + 1
    rng = lambda col: f"Matriz!${L_(col)}$2:${L_(col)}${n_p}"

    # ---------------------------------------------------------------------- Subclases
    ws = hoja("Subclases", ["Código subclase", "Glosa", "División", "Bloque principal", "Peso 2023 (fórmula)"] +
              [f"Participación en {a}" for a in agr], {2: 40, 4: 22})
    for c in sc:
        r = r_sc[c]
        ws.cell(r, 1, str(c)); ws.cell(r, 2, base.sc_info.glosa[c]); ws.cell(r, 3, base.sc_info.division[c])
        ws.cell(r, 4, BLOQUES[base.sc_info.bloque[c]][0])
        ws.cell(r, 5, f"=SUMIF({rng(3)},$A{r},{rng(5)})")
        for a in agr:
            ws.cell(r, share_col[a], f"=IFERROR(SUMIFS({rng(5)},{rng(3)},$A{r},{rng(flag_col[a])},1)/$E{r},0)")
    ws.freeze_panes = "C2"

    # ---------------------------------------------------------------------- Proy_mm (supuestos)
    # Mismas columnas que Indices (2018-01 a H_FIN), para que las fórmulas de Indices no dependan del mes: en los meses
    # publicados va la variación efectiva y en los proyectados, el supuesto (amarillo). Así, cada mes basta con pegar
    # esta hoja (y Nowcast_ENAP, Resumen_Proyecciones, Supermercados, Macro_BDE) en Base_IPC.xlsx.
    ws = hoja("Proy_mm", ["Código subclase", "Glosa"], {2: 40})
    pcol = col_mes
    mm_sc = R["sc_lv"].pct_change() * 100
    cab_meses(ws)
    for c in sc:
        r = r_sc[c]
        ws.cell(r, 1, str(c)); ws.cell(r, 2, base.sc_info.glosa[c])
        for p in meses[1:]:
            if p > base.T:                                 # proyección = modelo + juicio
                x = L_(pcol[p])
                ws.cell(r, pcol[p], f"='Proy_mm Modelo'!{x}{r}+'Proy_mm Juicio'!{x}{r}").fill = F_PROY
                continue
            v = mm_sc.loc[p, c] if p in mm_sc.index else np.nan
            if np.isfinite(v):
                ws.cell(r, pcol[p], round(float(v), 4))
    fila_T = last_sc + 2
    ws.cell(fila_T, 1, "Último IPC efectivo").font = B_
    celda_mes(ws, fila_T, 2, base.T).font = B_
    ws.freeze_panes = "C2"

    # ---------------------------------------------------------------------- Nowcast_ENAP
    wn = hoja("Nowcast_ENAP", ["Vigencia", "Gasolina ($/l)", "Diésel ($/l)", "Fuente / escenario"], {1: 12, 4: 60})
    tab = enap_tabla()
    filas = [(r.vigencia, r.gasolina, r.diesel, r.fuente) for r in tab.itertuples()]
    filas += [(pd.Timestamp(f), g, d, f"Escenario {ENAP_ESCENARIO_CENTRAL} (editable)")
              for f, g, d in ENAP_ESCENARIOS[ENAP_ESCENARIO_CENTRAL]]
    n_inf = len(filas) + 1
    for i, (f, g, d, src) in enumerate(filas, start=2):
        wn.cell(i, 1, f.to_pydatetime()).number_format = "yyyy-mm-dd"
        wn.cell(i, 2, g); wn.cell(i, 3, d); wn.cell(i, 4, src)
        if "Escenario" in src:
            for j in (1, 2, 3):
                wn.cell(i, j).fill = F_IN
    for j, h in enumerate(["Producto", "Fecha ancla", "Precio ancla ($/l)"], start=6):
        c = wn.cell(1, j, h); c.font, c.fill = B_, F_HEAD
    for i, (prod, (f, v)) in enumerate(ENAP_ANCLAS.items(), start=2):
        wn.cell(i, 6, prod); wn.cell(i, 7, pd.Timestamp(f).to_pydatetime()).number_format = "yyyy-mm-dd"
        wn.cell(i, 8, v).fill = F_IN
    for j, h in enumerate(["Fecha", "Mes (aaaamm)", "Gasolina diario", "Diésel diario"], start=10):
        c = wn.cell(1, j, h); c.font, c.fill = B_, F_HEAD
    dias = pd.date_range("2026-05-01", ENAP_HASTA.to_timestamp(how="end").normalize(), freq="D")
    inf_rng = lambda col: f"${col}$2:${col}${n_inf}"
    for i, dday in enumerate(dias, start=2):
        wn.cell(i, 10, dday.to_pydatetime()).number_format = "yyyy-mm-dd"
        wn.cell(i, 11, f"=YEAR(J{i})*100+MONTH(J{i})")
        wn.cell(i, 12, f"=$H$2+SUMIFS({inf_rng('B')},{inf_rng('A')},\"<=\"&J{i})-SUMIFS({inf_rng('B')},{inf_rng('A')},\"<=\"&$G$2)")
        wn.cell(i, 13, f"=$H$3+SUMIFS({inf_rng('C')},{inf_rng('A')},\"<=\"&J{i})-SUMIFS({inf_rng('C')},{inf_rng('A')},\"<=\"&$G$3)")
    n_d = len(dias) + 1
    for j, h in enumerate(["Mes (aaaamm)", "Gasolina promedio", "Diésel promedio", "Gasolina % m/m", "Diésel % m/m"], start=15):
        c = wn.cell(1, j, h); c.font, c.fill = B_, F_HEAD
    meses_enap = pd.period_range("2026-05", ENAP_HASTA, freq="M")
    fila_mes_enap = {}
    for i, p in enumerate(meses_enap, start=2):
        fila_mes_enap[p] = i
        wn.cell(i, 15, p.year * 100 + p.month)
        wn.cell(i, 16, f"=AVERAGEIFS($L$2:$L${n_d},$K$2:$K${n_d},O{i})")
        wn.cell(i, 17, f"=AVERAGEIFS($M$2:$M${n_d},$K$2:$K${n_d},O{i})")
        if i > 2:
            wn.cell(i, 18, f"=(P{i}/P{i - 1}-1)*100"); wn.cell(i, 19, f"=(Q{i}/Q{i - 1}-1)*100")
    wn.freeze_panes = "A2"
    # ---------------------------------------------------------------------- Bloques (Modelo C) y Proy_mm Modelo / Juicio
    F_NC = PatternFill("solid", fgColor="E2EFDA")
    C = R.get("C")
    link_nc = {}                                           # (subclase, mes) -> fórmula del nowcast
    for prod, colx in [("gasolina", "R"), ("diesel", "S")]:
        c_sc = base.prod_info.subclase[PROD_ENAP[prod]]
        for p in fut:
            if p in fila_mes_enap:
                link_nc[(c_sc, p)] = f"=Nowcast_ENAP!{colx}{fila_mes_enap[p]}"
    wsm = hoja("Proy_mm Modelo", ["Código subclase", "Glosa"], {2: 40})
    wsj = hoja("Proy_mm Juicio", ["Código subclase", "Glosa"], {2: 40})
    for w_ in (wsm, wsj):
        cab_meses(w_)
        for c in sc:
            w_.cell(r_sc[c], 1, str(c)); w_.cell(r_sc[c], 2, base.sc_info.glosa[c])
        w_.freeze_panes = "C2"
    for c in sc:
        for p in fut:
            wsj.cell(r_sc[c], pcol[p], 0).fill = F_IN
    nota_m = ("Proy_mm Modelo: cada subclase toma la variación m/m de su componente en la hoja Bloques (Modelo C). "
              "Verde: nowcast de combustibles (gasolina y diésel enlazados a Nowcast_ENAP; parafina, regla del INE).")
    nota_j = ("Proy_mm Juicio: ajustes por subclase en puntos porcentuales de variación m/m (amarillo, editable). "
              "Proy_mm = Proy_mm Modelo + Proy_mm Juicio. Esta hoja no se reemplaza en la actualización mensual.")
    wsm.cell(fila_T, 1, nota_m).font = B_
    wsj.cell(fila_T, 1, nota_j).font = B_
    if C is not None and "dcomp_C" in R:
        f = C.ficha
        comps = list(f.index[f.tipo == "Componente"])
        agrs = list(f.index[f.tipo != "Componente"])
        etiqueta = {a: e for a, e, _ in AGREGADOS_C}
        wsb = hoja("Bloques", ["Código", "Componente / agregado"], {2: 44})
        cab_meses(wsb)
        r_comp = {c: 2 + i for i, c in enumerate(comps)}
        fila_ag = 2 + len(comps) + 2
        wsb.cell(fila_ag - 1, 2, "Agregados: proyección directa del Modelo C (referencia; no alimentan Proy_mm)").font = B_
        r_agr = {a: fila_ag + i for i, a in enumerate(agrs)}
        Yh = {k: v.pct_change() * 100 for k, v in C.series.items()}
        for k, r in list(r_comp.items()) + list(r_agr.items()):
            wsb.cell(r, 1, f.codigo[k] if k in r_comp else ("Interés" if k in AGREG_INTERES_C else "Agregado"))
            wsb.cell(r, 2, k if k in r_comp else etiqueta.get(k, k))
            for p in meses[1:]:
                if p <= base.T:
                    v = Yh[k].get(p, np.nan)
                else:
                    tc = C.per.get_loc(p)
                    dl = R["dcomp_C"][k][tc] if k in r_comp else C.tray[k][tc] - C.tray[k][tc - 1]
                    v = 100 * np.expm1(dl / 100)
                if np.isfinite(v):
                    cell = wsb.cell(r, col_mes[p], round(float(v), 4))
                    if p > base.T:
                        cell.fill = F_IN if k in r_comp else F_PROY
        n_b = fila_ag + len(agrs) + 1
        wsb.cell(n_b, 1, "Componentes (amarillo, editables): proyección del Modelo C por componente, cuadrada para que "
                 "el IPC SAE y los alimentos repliquen sus proyecciones directas; las subclases toman su variación "
                 "(Proy_mm Modelo). Meses publicados: variación efectiva.")
        wsb.freeze_panes = "C2"
        nombre = dict(zip(f.codigo, f.index))
        mm_c = R["sc_lv"].pct_change() * 100
        for c in sc:
            k = nombre[C.comp_sc[c]]
            for p in fut:
                x = L_(pcol[p])
                if (c, p) in link_nc:
                    wsm.cell(r_sc[c], pcol[p], link_nc[(c, p)]).fill = F_NC
                    continue
                v_comp = 100 * np.expm1(R["dcomp_C"][k][C.per.get_loc(p)] / 100)
                v_sc = float(mm_c.loc[p, c])
                if abs(v_sc - v_comp) > 1e-6:                # nowcast (parafina): valor fijo
                    wsm.cell(r_sc[c], pcol[p], round(v_sc, 4)).fill = F_NC
                else:
                    wsm.cell(r_sc[c], pcol[p], f"=Bloques!{x}{r_comp[k]}")
        wsc = wb["Subclases"]
        jc = wsc.max_column + 1
        wsc.cell(1, jc, "Componente Modelo C").font = B_
        for c in sc:
            wsc.cell(r_sc[c], jc, f"{C.comp_sc[c]} {nombre[C.comp_sc[c]]}")
    else:                                                  # sin Modelo C: Proy_mm Modelo con los valores centrales
        for c in sc:
            for p in fut:
                wsm.cell(r_sc[c], pcol[p], link_nc.get((c, p), round(float(mm_sc.loc[p, c]), 4)))

    # ---------------------------------------------------------------------- Indices (historia + fórmulas)
    ws = hoja("Indices", ["Código subclase", "Glosa"], {2: 40})
    cab_meses(ws)
    for c in sc:
        r = r_sc[c]
        ws.cell(r, 1, str(c)); ws.cell(r, 2, base.sc_info.glosa[c])
        for p in meses:
            j = col_mes[p]
            if p <= base.T:
                ws.cell(r, j, round(float(base.sc_idx.loc[p, c]), 4))
            elif not base_ipc:
                ws.cell(r, j, f"={L_(j - 1)}{r}*(1+Proy_mm!{L_(pcol[p])}{r}/100)").fill = F_PROY
    ws.freeze_panes = "C2"

    # ---------------------------------------------------------------------- Var_mm_subclases
    ws = hoja("Var_mm_subclases", ["Código subclase", "Glosa"], {2: 40})
    cab_meses(ws)
    for c in sc:
        r = r_sc[c]
        ws.cell(r, 1, str(c)); ws.cell(r, 2, base.sc_info.glosa[c])
        for p in meses[1:]:
            j = col_mes[p]
            ws.cell(r, j, f'=IF(OR(Indices!{L_(j)}{r}="",Indices!{L_(j - 1)}{r}=""),"",'
                          f'(Indices!{L_(j)}{r}/Indices!{L_(j - 1)}{r}-1)*100)')
    ws.freeze_panes = "C2"

    # ---------------------------------------------------------------------- Agregados, Var_mm, Var_12m
    w_rng = f"Subclases!$E$2:$E${last_sc}"
    sh_rng = lambda a: f"Subclases!${L_(share_col[a])}$2:${L_(share_col[a])}${last_sc}"
    r_ag = {a: 2 + i for i, a in enumerate(agr)}
    ws = hoja("Agregados", ["Agregado", "Peso 2023"], {1: 26})
    cab_meses(ws)
    for a in agr:
        r = r_ag[a]
        ws.cell(r, 1, a).font = B_ if a == "IPC" else Font()
        ws.cell(r, 2, f"=SUMPRODUCT({w_rng},{sh_rng(a)})")
        for p in meses:
            j = col_mes[p]
            ws.cell(r, j, f'=IF(COUNT(Indices!{L_(j)}$2:{L_(j)}${last_sc})=0,"",'
                          f'SUMPRODUCT({w_rng}*{sh_rng(a)},Indices!{L_(j)}$2:{L_(j)}${last_sc})/$B{r})')
    ws.freeze_panes = "C2"
    for nombre, k in [("Var_mm", 1), ("Var_12m", 12)]:
        ws = hoja(nombre, ["Agregado", ""], {1: 26})
        cab_meses(ws)
        for a in agr:
            r = r_ag[a]
            ws.cell(r, 1, a)
            for p in meses[k:]:
                j = col_mes[p]
                ws.cell(r, j, f'=IF(OR(Agregados!{L_(j)}{r}="",Agregados!{L_(j - k)}{r}=""),"",'
                              f'(Agregados!{L_(j)}{r}/Agregados!{L_(j - k)}{r}-1)*100)').number_format = "0.00"
        ws.freeze_panes = "C2"

    # ---------------------------------------------------------------------- Incidencias
    comp = ["Bienes SV", "Servicios SV", "Energía volátil", "Alimentos volátiles", "Resto volátiles"]
    ws = hoja("Incidencias", ["Componente", "Medida"], {1: 24, 2: 14})
    cab_meses(ws)
    fila = 2
    for medida, k in [("m/m (pp)", 1), ("12m (pp)", 12)]:
        for a in comp + ["Suma"]:
            ws.cell(fila, 1, a); ws.cell(fila, 2, medida)
            for p in meses[k:]:
                j = col_mes[p]
                if a == "Suma":
                    rg = f"{L_(j)}{fila - len(comp)}:{L_(j)}{fila - 1}"
                    ws.cell(fila, j, f'=IF(COUNT({rg})=0,"",SUM({rg}))').font = B_
                else:
                    ra, ri = r_ag[a], r_ag["IPC"]
                    ws.cell(fila, j, f'=IF(OR(Agregados!{L_(j)}{ra}="",Agregados!{L_(j - k)}{ra}=""),"",'
                                     f'Agregados!$B{ra}*(Agregados!{L_(j)}{ra}-Agregados!{L_(j - k)}{ra})/Agregados!{L_(j - k)}{ri})')
            fila += 1
        fila += 1
    ws.freeze_panes = "C2"

    # ---------------------------------------------------------------------- Difusion
    ws = hoja("Difusion", ["Mes", "Tipo", "% subclases con alza", "Mes del año", "Mín. histórico", "Promedio histórico",
                           "Máx. histórico"], {1: 10, 2: 12})
    dh = base.difusion[["hist_min", "hist_prom", "hist_max"]].groupby(base.difusion.index.month).first()
    ws.cell(1, 10, "Mes"); ws.cell(1, 11, "Mín"); ws.cell(1, 12, "Prom"); ws.cell(1, 13, "Máx")
    for mth in range(1, 13):
        ws.cell(1 + mth, 10, mth)
        for j, col in enumerate(["hist_min", "hist_prom", "hist_max"], start=11):
            ws.cell(1 + mth, j, round(float(dh.loc[mth, col]), 2))
    for i, p in enumerate(meses[1:], start=2):
        j = L_(col_mes[p])
        celda_mes(ws, i, 1, p)
        ws.cell(i, 2, f'=IF(C{i}="","","Efectivo")' if base_ipc else
                f'=IF(A{i}<=Proy_mm!$B${fila_T},"Efectivo","Proyección")')
        rg = f"Var_mm_subclases!{j}$2:{j}${last_sc}"
        ws.cell(i, 3, f'=IF(COUNT({rg})=0,"",COUNTIF({rg},">0")/COUNT({rg})*100)')
        ws.cell(i, 4, p.month)
        for k, col in enumerate(["K", "L", "M"]):
            ws.cell(i, 5 + k, f"=INDEX(${col}$2:${col}$13,D{i})")
    ws.freeze_panes = "A2"

    # ---------------------------------------------------------------------- Resumen
    ws = hoja("Resumen", ["Agregado", "Dic-26 12m (libro, Modelo C)", "Dic-27 12m (libro)", "Promedio 2026 (libro)",
                          "Promedio 2027 (libro)", "Dic-26 12m Modelo C (Python)", "Dic-27 12m Modelo C (Python)",
                          "Dic-26 12m Modelo A (referencia)", "Dic-27 12m Modelo A (referencia)"], {1: 26})
    j26, j27 = col_mes[pd.Period("2026-12", "M")], col_mes[pd.Period("2027-12", "M")]
    rango_anio = lambda y: f"{L_(col_mes[pd.Period(f'{y}-01', 'M')])}{{r}}:{L_(col_mes[pd.Period(f'{y}-12', 'M')])}{{r}}"
    for i, a in enumerate(agr, start=2):
        r = r_ag[a]
        ws.cell(i, 1, a)
        ws.cell(i, 2, f"=Var_12m!{L_(j26)}{r}"); ws.cell(i, 3, f"=Var_12m!{L_(j27)}{r}")
        for k, y in [(4, 2026), (5, 2027)]:
            ws.cell(i, k, f"=(AVERAGE(Agregados!{rango_anio(y).format(r=r)})/AVERAGE(Agregados!{rango_anio(y - 1).format(r=r)})-1)*100")
        for k, key, y in [(6, "anual_C", 2026), (7, "anual_C", 2027), (8, "anual_A", 2026), (9, "anual_A", 2027)]:
            t = R[key]
            col = f"dic-{str(y)[2:]} (12m)"
            if a in t.index:
                ws.cell(i, k, round(float(t.loc[a, col]), 3))
        for k in range(2, 10):
            ws.cell(i, k).number_format = "0.00"
    ws.cell(len(agr) + 3, 1, f"Último IPC efectivo: {mes_txt(base.T)}. Las columnas B-E se recalculan si se editan Proy_mm o Nowcast_ENAP.")

    # ---------------------------------------------------------------------- Productos (índices desde subclases)
    PC0 = 5                                                  # primera columna de meses en Productos
    pcol_mes = {p: PC0 + i for i, p in enumerate(meses)}
    ws = hoja("Productos", ["Código producto", "Glosa", "Subclase", "Peso 2023"], {2: 40})
    for p in meses:
        c = celda_mes(ws, 1, pcol_mes[p], p)
        c.font, c.fill = B_, F_PROY if p > base.T and not base_ipc else F_HEAD
    for i, (cod, r_) in enumerate(info.iterrows(), start=2):
        ws.cell(i, 1, int(cod)); ws.cell(i, 2, r_.glosa); ws.cell(i, 3, str(r_.subclase)); ws.cell(i, 4, float(r_.peso))
        rs = r_sc[str(r_.subclase)]
        for p in meses:
            j = pcol_mes[p]
            if p <= base.T:
                v = base.prod_idx.loc[p, cod]
                ws.cell(i, j, None if pd.isna(v) else round(float(v), 4))
            elif not base_ipc:
                ws.cell(i, j, f"={L_(j - 1)}{i}*Indices!{L_(col_mes[p])}${rs}/Indices!{L_(col_mes[p] - 1)}${rs}").fill = F_PROY
    n_prod = len(info) + 1
    fila_ctrl = n_prod + 2
    ws.cell(fila_ctrl, 2, "IPC desde productos (control = Agregados!IPC)").font = B_
    for p in meses:
        j = L_(pcol_mes[p])
        ws.cell(fila_ctrl, pcol_mes[p], f'=IF(COUNT({j}2:{j}{n_prod})=0,"",'
                                        f'SUMPRODUCT($D$2:$D${n_prod},{j}2:{j}{n_prod})/SUM($D$2:$D${n_prod}))')
    ws.freeze_panes = "E2"

    # ---------------------------------------------------------------------- Resumen_Proyecciones
    ws = wb.create_sheet("Resumen_Proyecciones")
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 9
    meses_res = [p for p in meses if p >= pd.Period("2025-01", "M")]
    rc0 = 3
    rcol = {p: rc0 + i for i, p in enumerate(meses_res)}
    ws.cell(1, 1, f"Resumen de proyecciones: variación mensual y en 12 meses por clase (%). Efectivo hasta "
                  f"{mes_txt(base.T)}; desde {mes_txt(base.T + 1)}, proyección del libro (Proy_mm y Nowcast_ENAP).").font = B_
    fila = 3
    eee_mes = base.macro["eee_mm_mes"]
    for titulo, hoja_var, memo in [("Var. mensual", "Var_mm", "mm_A"), ("Var. 12 meses", "Var_12m", "a12_A")]:
        ws.cell(fila, 1, titulo).font = Font(bold=True, size=12)
        fila += 1
        for j, h in [(1, "Clase"), (2, "Peso")]:
            c = ws.cell(fila, j, h); c.font, c.fill = B_, F_HEAD
        for p in meses_res:
            c = celda_mes(ws, fila, rcol[p], p); c.font, c.fill = B_, F_PROY if p > base.T and not base_ipc else F_HEAD
            ws.column_dimensions[L_(rcol[p])].width = 8
        fila += 1
        for nombre, nivel in CLASES_RESUMEN:
            ra = r_ag[nombre]
            c = ws.cell(fila, 1, nombre)
            c.alignment = Alignment(indent=nivel)
            c.font = B_ if nivel <= 1 else Font()
            ws.cell(fila, 2, f"=Agregados!$B{ra}").number_format = "0.00"
            for p in meses_res:
                c = ws.cell(fila, rcol[p], f"={hoja_var}!{L_(col_mes[p])}{ra}")
                c.number_format = "0.00"
                if p > base.T:
                    c.fill = F_PROY
            fila += 1
        ws.cell(fila, 1, "Memo: IPC Modelo A (bloques, referencia)").font = Font(italic=True)
        for p in meses_res:
            v = R[memo]["IPC"].get(p)
            if v is not None and np.isfinite(v):
                ws.cell(fila, rcol[p], round(float(v), 3)).number_format = "0.00"
        fila += 1
        if hoja_var == "Var_mm":
            ws.cell(fila, 1, "Memo: EEE, inflación esperada del mes (mediana)").font = Font(italic=True)
            for p in meses_res:
                v = eee_mes.get(p)
                if v is not None and np.isfinite(v):
                    ws.cell(fila, rcol[p], float(v)).number_format = "0.00"
            fila += 1
        fila += 2
    # dic/dic y promedios anuales
    ws.cell(fila, 1, "Dic/dic y promedio anual").font = Font(bold=True, size=12)
    fila += 1
    cab = ["Clase", "Peso", "Dic-25", "Prom. 2025", "Dic-26", "Prom. 2026", "Dic-27", "Prom. 2027"]
    for j, h in enumerate(cab, start=1):
        c = ws.cell(fila, j, h); c.font, c.fill = B_, F_HEAD
    fila += 1
    rango = lambda y, r: (f"Agregados!{L_(col_mes[pd.Period(f'{y}-01', 'M')])}{r}:"
                          f"{L_(col_mes[pd.Period(f'{y}-12', 'M')])}{r}")
    for nombre, nivel in CLASES_RESUMEN:
        ra = r_ag[nombre]
        c = ws.cell(fila, 1, nombre); c.alignment = Alignment(indent=nivel); c.font = B_ if nivel <= 1 else Font()
        ws.cell(fila, 2, f"=Agregados!$B{ra}")
        for k, y in enumerate((2025, 2026, 2027)):
            ws.cell(fila, 3 + 2 * k, f"=Var_12m!{L_(col_mes[pd.Period(f'{y}-12', 'M')])}{ra}")
            ws.cell(fila, 4 + 2 * k, f"=(AVERAGE({rango(y, ra)})/AVERAGE({rango(y - 1, ra)})-1)*100")
        for j in range(2, 9):
            ws.cell(fila, j).number_format = "0.00"
        fila += 1
    ws.freeze_panes = "C5"

    # ---------------------------------------------------------------------- hojas de valores
    def valores(nombre, df, index=True, ancho=14):
        df = df.copy()
        ws = wb.create_sheet(nombre)
        cols = ([df.index.name or ""] if index else []) + list(df.columns)
        for j, h in enumerate(cols, start=1):
            if isinstance(h, pd.Period):
                c = celda_mes(ws, 1, j, h)
            else:
                c = ws.cell(1, j, str(h))
            c.font, c.fill = B_, F_HEAD
            ws.column_dimensions[L_(j)].width = ancho
        for i, (ix, row) in enumerate(df.iterrows(), start=2):
            if isinstance(ix, pd.Period) and ix.freqstr.startswith("M"):
                ix = mes_fecha(ix)
            elif isinstance(ix, pd.Timestamp):
                ix = ix.to_pydatetime()
            vals = ([ix if hasattr(ix, "year") else str(ix)] if index else []) + list(row.values)
            for j, v in enumerate(vals, start=1):
                if hasattr(v, "year") and not isinstance(v, (int, float)):
                    ws.cell(i, j, v).number_format = "mmm-yy" if index and j == 1 else "dd-mm-yyyy"
                    continue
                if isinstance(v, (float, np.floating)):
                    v = None if not np.isfinite(v) else round(float(v), 4)
                elif isinstance(v, (np.integer,)):
                    v = int(v)
                elif not isinstance(v, (int, str)) and v is not None:
                    v = str(v)
                ws.cell(i, j, v)
        ws.freeze_panes = "B2"
        return ws

    ma = pd.concat({"m/m Modelo C (central)": R["mm_C"].T, "12m Modelo C (central)": R["a12_C"].T,
                    "m/m Modelo A": R["mm_A"].T, "12m Modelo A": R["a12_A"].T,
                    "12m Modelo B": R["a12_B"].T}).loc[:, lambda d: d.columns >= base.T - 9]
    ma.index = [f"{a} | {b}" for a, b in ma.index]
    ma.index.name = "Medida | agregado"
    valores("Modelo_agregados", ma, ancho=12).column_dimensions["A"].width = 44
    valores("Incidencias_bloques_A", R["bloques_inc"].set_index("bloque"), ancho=16)
    ev = R["rmse"][R["rmse"].h.isin([1, 3, 6, 12])].set_index("agregado")
    valores("Evaluacion", ev, ancho=14)
    valores("Test_DM", R["dm"], index=False)
    sup = R["super"]
    if not sup["fotos"].empty:
        f = sup["fotos"]
        ult = f[f.fecha == f.fecha.max()]
        res = ult.groupby(["codigo_ipc", "tienda"]).precio.median().unstack("tienda")
        res.insert(0, "n_sku", ult.groupby("codigo_ipc").sku.nunique())
        res.insert(0, "glosa", base.prod_info.glosa.reindex(res.index))
        res.insert(1, "bloque", base.prod_info.bloque.reindex(res.index).map(lambda b: BLOQUES[b][0] if b in BLOQUES else b))
        for per in sup["mm"].columns:
            res[f"var_mm_{per}"] = sup["mm"][per]
        if sup["mes_arrastre"] is not None:
            res[f"arrastre_{sup['mes_arrastre']}"] = sup["arrastre"].iloc[:, 0]
        res.index.name = "codigo_ipc"
        ws_s = valores("Supermercados", res, ancho=14)
        ws_s.column_dimensions["B"].width = 34
        nota = (f"Fotos diarias: {sup['dias']} día(s), de {f.fecha.min()} a {f.fecha.max()}. Mediana del precio por tienda "
                "en la última foto. arrastre_*: variación del promedio del mes siguiente si los precios se quedan en la última "
                "foto (referencia: no entra en la proyección central). var_mm_*: índice Jevons mensual, cuando hay dos meses de fotos.")
        ws_s.cell(len(res) + 3, 1, nota)
    valores("Nowcast_backtest", R["enap_bt"], index=False)
    C = R.get("C")
    if C is not None and C.seleccion:
        filas_c = [{"Serie": j, "Horizonte (meses)": h, "N° regresores": len(v),
                    "Regresores seleccionados (además de la constante)": ", ".join(x for x in v if x != "c")}
                   for (j, h), v in sorted(C.seleccion.items(), key=lambda kv: (list(C.series).index(kv[0][0]), kv[0][1]))]
        ws_c = valores("Modelo_C_especificacion", pd.DataFrame(filas_c), index=False, ancho=16)
        ws_c.column_dimensions["A"].width = 36
        ws_c.column_dimensions["D"].width = 160
    # Resultados del Modelo B (subclases), como referencia: Proy_mm queda con la proyección central (Modelo C)
    desde_res = pd.Period("2025-01", "M")
    mb = pd.concat({"m/m Modelo B": R["mm_B"].T, "12m Modelo B": R["a12_B"].T,
                    "12m central (Modelo C)": R["a12_C"].T}).loc[:, lambda d: d.columns >= desde_res]
    scB = B.niveles(B.Lp_nc).pct_change() * 100
    scB = scB.loc[base.T + 1:].T
    scB.index = [f"m/m subclase Modelo B | {c} {base.sc_info.glosa[c].capitalize()}" for c in scB.index]
    mb.index = [f"{a} | {b}" for a, b in mb.index]
    mb = pd.concat([mb, scB.reindex(columns=mb.columns)])
    mb.index.name = "Medida | agregado o subclase"
    ws_b = valores("Resultados_Modelo_B", mb, ancho=10)
    ws_b.column_dimensions["A"].width = 60
    fila = len(mb) + 3
    ws_b.cell(fila, 1, "Resumen anual (%)").font = B_
    anual = pd.concat({"Modelo B": R["anual_B"], "Modelo A": R["anual_A"], "Central (Modelo C)": R["anual_C"]}, axis=1)
    for j, (mod, col) in enumerate(anual.columns, start=2):
        ws_b.cell(fila + 1, j, f"{col} {mod}").font = B_
    for i, (ag, row) in enumerate(anual.iterrows(), start=fila + 2):
        ws_b.cell(i, 1, ag)
        for j, v in enumerate(row.values, start=2):
            if np.isfinite(v):
                ws_b.cell(i, j, round(float(v), 3)).number_format = "0.00"
    ws_b.cell(i + 2, 1, f"Último IPC efectivo: {mes_txt(base.T)}. Modelo B: 172 subclases ancladas a expectativas, "
                        "con nowcast de combustibles. Es referencia: la proyección central (Proy_mm) es el Modelo C.")
    # Velocidad del IPC sin volátiles (como el BCCh): bienes y servicios SV desestacionalizados por separado
    vel = velocidad_sv(R["agr_C"], base)
    vel["Tipo"] = np.where(vel.index <= base.T, "Efectivo", "Proyección")
    vel.index.name = "periodo"
    ws_v = valores("Velocidad", vel, ancho=14)
    for k, x in enumerate("BCD"):         # velocidad y var. m/m como fórmulas sobre los índices sa (B-D)
        cv, cm = "EGI"[k], "FHJ"[k]
        for r_ in range(2, len(vel) + 2):
            ws_v[f"{cv}{r_}"] = (f"=((AVERAGE({x}{r_ - 2}:{x}{r_})/AVERAGE({x}{r_ - 5}:{x}{r_ - 3}))^4-1)*100"
                                 if r_ >= 7 else None)
            ws_v[f"{cm}{r_}"] = f"=({x}{r_}/{x}{r_ - 1}-1)*100" if r_ >= 3 else None
            ws_v[f"{cv}{r_}"].number_format = ws_v[f"{cm}{r_}"].number_format = "0.00"
    ws_v.cell(len(vel) + 3, 1, NOTA_VELOCIDAD)
    mac = base.macro.copy()
    mac.index.name = "periodo"
    valores("Macro_BDE", mac.loc["2015-01":])
    fuentes = pd.DataFrame({"Fuente": [
        "INE, IPC base anual 2023=100 (productos, subclases, analíticos): www.ine.gob.cl, cuadros estadísticos.",
        "INE, serie referencial 2023 (ene-dic 2023).",
        "Historia 2018-2022 de productos y 1998-2017 de bloques: IPC_2023_Automatizado_v2.xlsx.",
        "Banco Central de Chile, BDE (API SieteRestWS): macro, expectativas (EEE) y compensaciones.",
        "ENAP, informes semanales de precios (vía prensa; URL por fecha en hoja Nowcast_ENAP).",
        "Precios ancla de combustibles: CNE/Bencina en Línea vía agregadores (preciocombustible.cl).",
        "Clasificación sin volátiles / volátiles: matriz_productos.csv (BCCh, canasta 2023).",
    ]})
    valores("Fuentes", fuentes, index=False, ancho=120)
    orden = ["LEEME", "Resumen", "Resumen_Proyecciones", "Proy_mm", "Proy_mm Modelo", "Proy_mm Juicio", "Bloques",
             "Nowcast_ENAP", "Modelo_C_especificacion",
             "Resultados_Modelo_B", "Agregados",
             "Var_mm", "Var_12m", "Incidencias", "Difusion", "Velocidad", "Indices", "Productos", "Var_mm_subclases",
             "Subclases", "Matriz", "Modelo_agregados", "Incidencias_bloques_A", "Evaluacion", "Test_DM",
             "Nowcast_backtest", "Supermercados", "Macro_BDE", "Fuentes"]
    orden = [n for n in orden if n in wb.sheetnames]
    wb._sheets = [wb[n] for n in orden]
    formato_santander(wb)
    wb.save(destino)
    _recalcular(destino)
    # libro completo (con LEEME, evaluación y tests) para consulta; al libro de trabajo solo van las hojas pedidas
    if not base_ipc:
        shutil.copy2(destino, LIBRO_COMPLETO)
    hojas = hojas or HOJAS_BASE
    wb = openpyxl.load_workbook(destino)
    for n in [n for n in wb.sheetnames if n not in hojas]:
        del wb[n]
    wb._sheets = [wb[n] for n in hojas if n in wb.sheetnames]
    wb.save(destino)
    log(f"Excel: {destino} (hojas a pegar: {', '.join(wb.sheetnames)})"
        + ("" if base_ipc else f" y {LIBRO_COMPLETO} (libro completo)"))
    return destino


# Libro de trabajo compartido con la Minuta IPC: <carpeta de la minuta>\Outputs\Base_IPC.xlsx. La carpeta de la minuta
# (la que tiene Code\minuta_ipc.py) se busca, en orden: en la variable de entorno MINUTA_IPC_DIR; como carpeta hermana
# de esta (minuta_ipc, IPC u otro nombre); y subiendo desde esta carpeta, en <carpeta>\RUTA_MINUTA (en SharePoint:
# General\03_Personales\CV\Proyecciones IPC -> General\10_Bases y Analisis\Local\IPC). Rutas relativas, sin usuario.
# Si no se encuentra, se usa Outputs\Base_IPC.xlsx de este proyecto. La variable BASE_IPC permite fijar el libro.
# Nunca se reemplaza: se pegan solo las hojas de este script.
RUTA_MINUTA = Path("10_Bases y Analisis") / "Local" / "IPC"


def _carpeta_minuta():
    candidatas = [Path(os.environ["MINUTA_IPC_DIR"])] if os.environ.get("MINUTA_IPC_DIR") else []
    candidatas.append(PROYECTO.parent / "minuta_ipc")
    try:
        candidatas += sorted(d for d in PROYECTO.parent.iterdir() if d.is_dir())
    except OSError:
        pass
    candidatas += [anc / RUTA_MINUTA for anc in PROYECTO.parents]
    return next((d for d in candidatas if d != PROYECTO and (d / "Code" / "minuta_ipc.py").is_file()), None)


_MINUTA = _carpeta_minuta()
BASE_IPC = (Path(os.environ["BASE_IPC"]) if os.environ.get("BASE_IPC")
            else (_MINUTA or PROYECTO) / "Outputs" / "Base_IPC.xlsx")
# Libros de trabajo (nunca se reemplazan: se pegan solo las hojas del script):
#  - Base_Proyecciones_IPC.xlsx (Outputs de este proyecto): datos y fórmulas del IPC + proyección central (Modelo C,
#    Carlomagno y Torres 2020, con nowcast de combustibles), Velocidad y, copiada una vez desde Base_IPC,
#    Perfil_Agregados. Los modelos A y B (y la especificación del C) quedan en Proyeccion_IPC_completo.xlsx.
#  - Base_IPC.xlsx (de la minuta): solo datos publicados, sin proyecciones. Su estructura (hojas de datos con columnas
#    hasta H_FIN) la crea una vez este script con --crear-base-ipc; después la mantiene la Minuta IPC.
BASE_PROY = OUTPUTS / "Base_Proyecciones_IPC.xlsx"
LIBRO_NUEVO = OUTPUTS / "temporal" / "Base_Proyecciones_IPC_nuevo.xlsx"   # hojas de la corrida, para pegar
CELDAS_NUEVO = OUTPUTS / "temporal" / "Base_Proyecciones_IPC_indices.xlsx"  # meses publicados (Indices, Productos)
PERFIL_NUEVO = OUTPUTS / "temporal" / "Perfil_Agregados_desde_Base_IPC.xlsx"
BASE_IPC_NUEVA = OUTPUTS / "temporal" / "Base_IPC_estructura.xlsx"
LIBRO_COMPLETO = OUTPUTS / "Proyeccion_IPC_completo.xlsx"  # todas las hojas (LEEME, evaluación, tests); se reescribe
HOJAS_DATOS = ["Indices", "Productos", "Agregados", "Var_mm", "Var_12m", "Var_mm_subclases", "Incidencias", "Difusion",
               "Subclases", "Matriz"]                       # hojas de datos y fórmulas (también las de Base_IPC)
# Cada mes se pegan solo las hojas con datos y supuestos; las demás son fórmulas que se nutren de ellas (y de Indices y
# Productos, cuyos meses publicados se escriben celda a celda). Todas las HOJAS_BASE se pegan solo la primera vez, si
# cambia la estructura (p. ej. el horizonte H_FIN) o con --rehacer-base.
HOJAS_MENSUALES = ["Velocidad", "Resumen_Proyecciones", "Proy_mm", "Proy_mm Modelo", "Bloques", "Nowcast_ENAP",
                   "Supermercados", "Macro_BDE"]
# Proy_mm Juicio (ajustes por subclase del usuario) se pega solo si falta o no tiene la estructura vigente; después
# nunca se reemplaza, para no perder los ajustes.
HOJA_JUICIO = "Proy_mm Juicio"
# Hojas que el usuario modificó: se pegan solo si faltan en Base_Proyecciones_IPC.xlsx (nunca se reemplazan, ni con
# --rehacer-base).
HOJAS_USUARIO = [HOJA_JUICIO, "Incidencias"]
HOJAS_BASE = HOJAS_DATOS + HOJAS_MENSUALES + [HOJA_JUICIO]
# Celdas del libro de trabajo con fórmulas que apuntan a hojas del usuario (p. ej. gasolina y diésel de Proy_mm Modelo
# ligados a su hoja MEPCO): al pegar una hoja, esas celdas se conservan.
HOJAS_REF_USUARIO = ["MEPCO"]
SACAR_DE_BASE_PROY = ["Resultados_Modelo_B"]   # quedó en el libro completo (modelos alternativos)
HOJAS_PROPIAS_BASE_IPC = ["Perfil_Agregados"]               # se copian de Base_IPC si faltan en Base_Proyecciones
SACAR_DE_BASE_IPC = ["Resumen_Proyecciones", "Proy_mm", "Proy_mm Modelo", "Proy_mm Juicio", "Bloques", "Nowcast_ENAP", "Supermercados", "Macro_BDE",
                     "Nowcast_backtest", "Resultados_Modelo_B", "CBA"]
MESES_PUBLICADOS = 12          # meses publicados que se reescriben en Indices y Productos


def _estructura_ok(libro, hojas, con_proy=True, hojas_mes=None):
    """¿El libro tiene las hojas y los meses 2018-01 a H_FIN en las mismas columnas de Indices (y Proy_mm)?"""
    if not libro.exists():
        return False
    try:
        wb = openpyxl.load_workbook(libro, read_only=True)
        meses = [p.strftime("%Y-%m") for p in pd.period_range("2018-01", H_FIN, freq="M")]
        ok = all(n in wb.sheetnames for n in hojas if n != "Supermercados")
        for n in hojas_mes or (("Proy_mm", "Proy_mm Modelo", "Indices") if con_proy else ("Indices",)):
            if ok:
                cab = [v.strftime("%Y-%m") if hasattr(v, "strftime") else str(v)
                       for v in next(wb[n].iter_rows(min_row=1, max_row=1, values_only=True))[2:2 + len(meses)]]
                ok = cab == meses
        wb.close()
        return ok
    except Exception as e:  # noqa: BLE001
        log(f"  ⚠️ No pude revisar la estructura de {libro.name} ({str(e)[:80]}).")
        return False


def hojas_a_pegar(rehacer=False):
    """HOJAS_MENSUALES si Base_Proyecciones_IPC.xlsx ya tiene la estructura vigente; si no, todas las HOJAS_BASE.
    Proy_mm Juicio solo si falta o no tiene la estructura vigente (con --rehacer-base, también se conserva si está bien)."""
    juicio_ok = _estructura_ok(BASE_PROY, [HOJA_JUICIO], hojas_mes=(HOJA_JUICIO,))
    if not rehacer and _estructura_ok(BASE_PROY, [h for h in HOJAS_BASE if h != HOJA_JUICIO]):
        hojas = list(HOJAS_MENSUALES)
    else:
        if BASE_PROY.exists():
            log(f"{BASE_PROY.name} no tiene la estructura vigente (o --rehacer-base): se pegan todas las hojas.")
        hojas = [h for h in HOJAS_BASE if h != HOJA_JUICIO]
    if not juicio_ok:
        hojas.append(HOJA_JUICIO)
    elif BASE_PROY.exists():
        log(f"{HOJA_JUICIO}: se conservan los ajustes del libro.")
    if BASE_PROY.exists():                                # Incidencias (y otras del usuario): solo si faltan
        try:
            existentes = set(openpyxl.load_workbook(BASE_PROY, read_only=True).sheetnames)
        except Exception:  # noqa: BLE001
            existentes = set()
        for h in HOJAS_USUARIO:
            if h != HOJA_JUICIO and h in hojas and h in existentes:
                hojas.remove(h)
                log(f"{h}: no se toca (modificada por el usuario).")
    return hojas


def _ref_usuario(f):
    """¿La fórmula apunta a una hoja del usuario (HOJAS_REF_USUARIO, p. ej. MEPCO)?"""
    if not (isinstance(f, str) and f.startswith("=")):
        return False
    fu = f.upper()
    return any(re.search(rf"'?{re.escape(h.upper())}'?!", fu) for h in HOJAS_REF_USUARIO)


def preparar_celdas(base):
    """Libro con los índices publicados de los últimos meses (Indices: subclases; Productos), para escribirlos celda
    a celda en Base_Proyecciones_IPC.xlsx (mes en la fila 1, código en la columna A)."""
    meses = [p for p in base.sc_idx.index if p <= base.T][-MESES_PUBLICADOS:]
    CELDAS_NUEVO.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(CELDAS_NUEVO, engine="openpyxl") as xl:
        for hoja, tabla, cod in [("Indices", base.sc_idx.loc[meses], "Código subclase"),
                                 ("Productos", base.prod_idx.loc[meses], "Código producto")]:
            df = tabla.round(4).T
            df.columns = [p.strftime("%Y-%m") for p in df.columns]
            df.index = [str(c) if hoja == "Indices" else int(c) for c in df.index]
            df.rename_axis(cod).reset_index().to_excel(xl, sheet_name=hoja, index=False)
    return CELDAS_NUEVO


def preparar_hojas_propias():
    """Libro con las hojas propias de Base_IPC (Perfil_Agregados) que aún no están en Base_Proyecciones_IPC.xlsx, para
    pegarlas allí (fórmulas, valores y formatos). None si no hay nada que copiar."""
    if not BASE_IPC.exists():
        return None
    try:
        en_proy = (set(openpyxl.load_workbook(BASE_PROY, read_only=True).sheetnames) if BASE_PROY.exists() else set())
        wb = openpyxl.load_workbook(BASE_IPC)
    except Exception as e:  # noqa: BLE001
        log(f"  ⚠️ No pude leer {BASE_IPC.name} para copiar sus hojas propias ({str(e)[:80]}).")
        return None
    copiar = [h for h in HOJAS_PROPIAS_BASE_IPC if h in wb.sheetnames and h not in en_proy]
    if not copiar:
        return None
    for n in [n for n in wb.sheetnames if n not in copiar]:
        del wb[n]
    PERFIL_NUEVO.parent.mkdir(parents=True, exist_ok=True)
    wb.save(PERFIL_NUEVO)
    log(f"Se copian desde Base_IPC: {', '.join(copiar)}")
    return PERFIL_NUEVO


def actualizar_libro(nuevo=LIBRO_NUEVO, destino=BASE_PROY, borrar=()):
    """Pega las hojas de `nuevo` en el libro de trabajo, como las minutas: solo se escriben esas hojas (fórmulas,
    valores y formatos desde A1, y se vacían las filas que sobran en esas columnas). Las demás hojas, columnas,
    gráficos y fórmulas del libro se conservan; 'borrar' elimina las hojas indicadas. Con Excel (xlwings) si está
    disponible; si no, con openpyxl. Siempre con respaldo previo. Si el libro no existe, se copia el nuevo."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    if not destino.exists():
        shutil.copy2(nuevo, destino)
        log(f"Excel: {destino} (nuevo)")
        return destino
    respaldo = destino.parent / "respaldo" / f"{destino.stem}_{pd.Timestamp.today():%Y%m%d_%H%M}{destino.suffix}"
    respaldo.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(destino, respaldo)
    try:
        _pegar_con_excel(nuevo, destino, borrar)
        log(f"Excel: {destino} (actualizado con Excel; respaldo en {respaldo.parent})")
    except PermissionError as e:
        sys.exit(str(e))
    except Exception as e:  # noqa: BLE001 - sin xlwings / Excel: openpyxl
        if not isinstance(e, ImportError):
            log(f"  ⚠️ No pude usar Excel ({str(e)[:80]}); actualizo con openpyxl, que puede perder gráficos o "
                f"imágenes de otras hojas. Respaldo: {respaldo}")
        try:
            _pegar_con_openpyxl(nuevo, destino, borrar)
        except PermissionError:
            sys.exit(f"No pude guardar {destino}: está abierto. Ciérralo y vuelve a correr.")
        log(f"Excel: {destino} (actualizado; respaldo en {respaldo})")
    return destino


def _pegar_con_excel(nuevo, destino, borrar=()):
    import xlwings as xw
    abierto = next((b for a in xw.apps for b in a.books if b.fullname.lower() == str(destino).lower()), None)
    app = None if abierto else xw.App(visible=False, add_book=False)
    try:
        if app:
            app.display_alerts = False
        excel = abierto.app if abierto else app
        src = excel.books.open(str(nuevo), read_only=True)
        dst = abierto or excel.books.open(str(destino))
        if dst.api.ReadOnly:
            src.close()
            raise PermissionError(f"{destino} está abierto por otra persona o es de solo lectura; ciérralo y vuelve "
                                  "a correr.")
        nombres = [h.name for h in dst.sheets]
        for hs in src.sheets:                                   # primero las hojas que faltan: así las fórmulas que
            if hs.name not in nombres:                          # apuntan a ellas (p. ej. 'Proy_mm Juicio') no quedan
                dst.sheets.add(hs.name, after=dst.sheets[-1])   # como vínculos externos
        for hs in src.sheets:
            nueva = hs.name not in nombres
            hd = dst.sheets[hs.name]
            usado = hs.used_range
            filas, cols = usado.last_cell.row, usado.last_cell.column
            previo = hd.used_range.last_cell.row
            if previo > filas:
                hd.range((filas + 1, 1), (previo, cols)).clear_contents()
            rango = hs.range((1, 1), (filas, cols))
            f_nueva = _formulas_con_texto(rango)
            if not nueva:                                       # celdas ligadas a hojas del usuario (MEPCO): quedan
                prev = hd.range((1, 1), (filas, cols)).formula
                prev = ((prev,),) if isinstance(prev, str) else prev
                f_nueva = [[fp if _ref_usuario(fp) else fn for fn, fp in zip(ff, pp)] for ff, pp in zip(f_nueva, prev)]
            hd.range((1, 1), (filas, cols)).formula = f_nueva
            if nueva:                                           # hoja nueva: con el formato del script
                rango.api.Copy()
                hd.range((1, 1)).api.PasteSpecial(-4122)        # xlPasteFormats
                hd.range((1, 1)).api.PasteSpecial(8)            # xlPasteColumnWidths
            else:                                               # hoja existente: solo formato de número
                _formato_numero_excel(hs, hd, filas, cols)
        excel.api.CutCopyMode = False
        src.close()
        alertas = excel.display_alerts
        excel.display_alerts = False
        for n in borrar:
            if n in [h.name for h in dst.sheets]:
                dst.sheets[n].delete()
        excel.display_alerts = alertas
        dst.save()
        if not abierto:
            dst.close()
    finally:
        if app:
            app.quit()



def _formato_numero_excel(hs, hd, filas, cols):
    """Copia solo el formato de número (fechas mmm-yy, decimales) de cada columna; no toca colores, fuentes ni anchos."""
    for j in range(1, cols + 1):
        f1 = hs.range((1, j)).number_format
        if f1 != "General":
            hd.range((1, j)).number_format = f1
        if filas > 1:
            fd = hs.range((2, j)).number_format
            if fd != "General":
                hd.range((2, j), (filas, j)).number_format = fd


def _formulas_con_texto(rango):
    """Fórmulas de un rango de xlwings, con los textos marcados con ' para que Excel no los convierta al pegarlos
    (p. ej. el encabezado "2026-11" en una fecha)."""
    f = rango.formula
    f = ((f,),) if isinstance(f, str) else f
    v = rango.options(ndim=2).value
    return [["'" + fx if isinstance(vx, str) and fx and not fx.startswith("=") else fx for fx, vx in zip(ff, vv)]
            for ff, vv in zip(f, v)]

def _pegar_con_openpyxl(nuevo, destino, borrar=()):
    from copy import copy
    src = openpyxl.load_workbook(nuevo)
    dst = openpyxl.load_workbook(destino, keep_vba=destino.suffix.lower() == ".xlsm")
    for hs in src.worksheets:
        nueva = hs.title not in dst.sheetnames
        hd = dst.create_sheet(hs.title) if nueva else dst[hs.title]
        filas, cols = hs.max_row, hs.max_column
        propias = {(c.row, c.column): c.value for fila in hd.iter_rows(max_col=cols) for c in fila
                   if _ref_usuario(c.value)}                    # celdas ligadas a hojas del usuario (MEPCO)
        for fila in hd.iter_rows(min_row=1, max_row=max(hd.max_row, filas), max_col=cols):
            for c in fila:
                c.value = None
        for fila in hs.iter_rows(min_row=1, max_row=filas, max_col=cols):
            for c in fila:
                d = hd.cell(c.row, c.column)
                d.value = c.value
                if nueva and c.has_style:                       # hoja nueva: con el formato del script
                    d.font, d.fill, d.border = copy(c.font), copy(c.fill), copy(c.border)
                    d.alignment = copy(c.alignment)
                if c.number_format != "General":                # siempre: formato de número (fechas, decimales)
                    d.number_format = c.number_format
        for (r, j), v in propias.items():
            hd.cell(r, j).value = v
        if nueva:
            for letra, dim in hs.column_dimensions.items():
                hd.column_dimensions[letra].width = dim.width
            hd.freeze_panes = hs.freeze_panes
    for n in borrar:
        if n in dst.sheetnames:
            del dst[n]
    dst.calculation.fullCalcOnLoad = True
    dst.save(destino)


def _texto_celda(v):
    """Clave comparable de un código o mes (1111, "1111" y 1111.0 dan "1111"; fechas como AAAA-MM)."""
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m")
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v).strip()


def actualizar_celdas(nuevo=CELDAS_NUEVO, destino=BASE_PROY):
    """Escribe los meses publicados de Indices y Productos celda a celda (mes en la fila 1, código en la columna A),
    reemplazando la fórmula de proyección por el dato del INE. Solo valores: no toca formatos ni nada más."""
    if not destino.exists():
        return
    wbn = openpyxl.load_workbook(nuevo, read_only=True)
    tablas = {}
    for ws in wbn.worksheets:
        filas = list(ws.iter_rows(values_only=True))
        tablas[ws.title] = ([_texto_celda(v) for v in filas[0][1:]],
                            {_texto_celda(f[0]): f[1:] for f in filas[1:] if f[0] is not None})
    wbn.close()
    total = 0
    try:
        import xlwings as xw
        abierto = next((b for a in xw.apps for b in a.books if b.fullname.lower() == str(destino).lower()), None)
        app = None if abierto else xw.App(visible=False, add_book=False)
        try:
            dst = abierto or app.books.open(str(destino))
            for hoja, (meses, datos) in tablas.items():
                if hoja not in [h.name for h in dst.sheets]:
                    continue
                ws = dst.sheets[hoja]
                uc, uf = ws.used_range.last_cell.column, ws.used_range.last_cell.row
                cab = {_texto_celda(v): j for j, v in enumerate(ws.range((1, 1), (1, uc)).value, start=1)}
                cod = {_texto_celda(v): i for i, v in enumerate(ws.range((1, 1), (uf, 1)).value, start=1) if i > 1}
                for k, mes in enumerate(meses):
                    j = cab.get(mes)
                    if j is None or j < 3:
                        continue
                    for c, vals in datos.items():
                        if cod.get(c) and vals[k] is not None:
                            celda = ws.range((cod[c], j))
                            celda.value = vals[k]
                            total += 1
            dst.save()
            if not abierto:
                dst.close()
        finally:
            if app:
                app.quit()
    except ImportError:
        dst = openpyxl.load_workbook(destino)
        for hoja, (meses, datos) in tablas.items():
            if hoja not in dst.sheetnames:
                continue
            ws = dst[hoja]
            cab = {_texto_celda(c.value): c.column for c in ws[1]}
            cod = {_texto_celda(ws.cell(i, 1).value): i for i in range(2, ws.max_row + 1)}
            for k, mes in enumerate(meses):
                j = cab.get(mes)
                if j is None or j < 3:
                    continue
                for c, vals in datos.items():
                    if cod.get(c) and vals[k] is not None:
                        ws.cell(cod[c], j).value = vals[k]
                        total += 1
        dst.calculation.fullCalcOnLoad = True
        dst.save(destino)
    log(f"Excel: {destino.name} (Indices y Productos: {total} celdas con datos publicados)")


def _recalcular(xlsx):
    """Recalcula con LibreOffice (si está instalado) para que el archivo traiga los valores calculados.
    Excel recalcula igual al abrir; esto sirve para visores y para leer el libro desde Python."""
    import shutil
    import tempfile
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return
    with tempfile.TemporaryDirectory() as tmp:
        r = subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", tmp, str(xlsx)],
                           capture_output=True, timeout=600)
        out = Path(tmp) / Path(xlsx).name
        if r.returncode == 0 and out.exists():
            shutil.move(str(out), str(xlsx))


# =====================================================================================================
# ==== MAIN (al final del archivo)
# =====================================================================================================

# =====================================================================================================
# 9. REPORTE HTML (formato de Apuntes_IPC_Chile.html)
# =====================================================================================================
def _f(x, d=1):
    if x is None or (isinstance(x, (float, np.floating)) and not np.isfinite(x)):
        return "–"
    return f"{x:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _tabla_md(df):
    cols = list(df.columns)
    lin = ["| " + " | ".join(str(c) for c in cols) + " |", "|" + "|".join([":---"] + ["---:"] * (len(cols) - 1)) + "|"]
    lin += ["| " + " | ".join(str(v) for v in r) + " |" for r in df.values]
    return "\n".join(lin)


def _graficos(R):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    AZ, NA, AG, AM, VI, TI, T2, GR = "#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#6250d6", "#0b0b0b", "#52514e", "#e4e3df"
    plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 10, "axes.edgecolor": GR, "axes.labelcolor": T2,
                         "xtick.color": T2, "ytick.color": T2, "axes.spines.top": False, "axes.spines.right": False,
                         "axes.grid": True, "grid.color": GR, "grid.linewidth": 0.6, "axes.axisbelow": True,
                         "legend.frameon": False})
    base, T = R["base"], R["T"]
    figs = {}

    def png(fig):
        buf = io.BytesIO()
        fig.savefig(buf, format="png", bbox_inches="tight", dpi=150)
        plt.close(fig)
        return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()

    def xt(ax, idx):
        ticks = [p for p in idx if p.month in (1, 7)]
        ax.set_xticks([p.to_timestamp() for p in ticks], [mes_txt(p) for p in ticks], fontsize=8)

    # 1. RMSE por horizonte
    fig, axs = plt.subplots(1, 2, figsize=(9.6, 3.6), sharey=False)
    for ax, (tit, r) in zip(axs, [("Orígenes ene-21 a sep-26", R["rmse"]), ("Orígenes jul-23 a sep-26", R["rmse_pos23"])]):
        r = r[(r.agregado == "IPC") & (r.h <= 12)]
        for m, c, lab in [("C: Carlomagno-Torres", "#EC0000", "C: Carlomagno-Torres (central)"),
                          ("A: Combinado", AZ, "A: bloques combinado"), ("A: M3 ECM tc", VI, "A: M3 tendencia común"),
                          ("B: subclases", AG, "B: subclases"), ("AR estacional agregado", NA, "AR sobre el IPC"),
                          ("Paseo aleatorio 12m", AM, "Paseo aleatorio")]:
            x = r[r.modelo == m].set_index("h").rmse_12m
            ax.plot(x.index, x.values, color=c, lw=2, marker="o", ms=3.5, label=lab)
        ax.set_title(tit, loc="left", fontsize=10, color=TI)
        ax.set_xlabel("Horizonte (meses)")
        ax.set_xticks(range(1, 13))
    axs[0].set_ylabel("RMSE inflación 12m (pp)")
    axs[0].legend(fontsize=8, loc="upper left")
    figs["rmse"] = png(fig)

    # 2. IPC 12m: historia y proyecciones
    fig, ax = plt.subplots(figsize=(9.2, 4.0))
    a12 = {k: R[f"a12_{k}"]["IPC"] for k in ["C", "A", "B"]}
    h = base.agr_idx["IPC"].pct_change(12).loc["2023-01":T] * 100
    ax.axhspan(2, 4, color="#f1f0ec", zorder=0)
    ax.axhline(3, color=T2, lw=0.8, ls=(0, (4, 3)))
    ax.plot(h.index.to_timestamp(), h.values, color=TI, lw=2, label="IPC efectivo (INE)")
    for k, c, lab, ls in [("C", "#EC0000", "Central: Modelo C (Carlomagno-Torres) + nowcast de combustibles", "-"),
                          ("A", AZ, "Modelo A: bloques", (0, (3, 2))), ("B", AG, "Modelo B: subclases", (0, (1, 2)))]:
        x = a12[k].loc[T:]
        ax.plot(x.index.to_timestamp(), x.values, color=c, lw=2, ls=ls, label=lab)
    m = base.macro
    for col, fecha, lab in [("eee_dic26", "2026-12", "EEE dic-26"), ("eee_dic27", "2027-12", "EEE dic-27")]:
        v = m[col].dropna().iloc[-1]
        ax.plot(pd.Period(fecha, "M").to_timestamp(), v, "o", ms=8, color=NA, mec="white", mew=2, zorder=5)
        ax.annotate(f"{lab}: {_f(v)}%", (pd.Period(fecha, "M").to_timestamp(), v), xytext=(10, -26),
                    textcoords="offset points", fontsize=8, color=T2)
    ax.set_ylabel("Variación en 12 meses (%)")
    ax.set_xlim(pd.Timestamp("2023-01-01"), pd.Timestamp("2028-03-01"))
    ax.legend(fontsize=8.5, loc="upper right", ncol=2)
    ax.set_title("IPC: inflación en 12 meses, efectiva y proyectada (con nowcast de combustibles)", loc="left", fontsize=10.5, color=TI)
    figs["ipc"] = png(fig)

    # 3. agregados principales: A vs B
    fig, axs = plt.subplots(2, 3, figsize=(10.5, 5.6), sharex=True)
    for ax, ag in zip(axs.flat, ["IPC sin volátiles", "IPC volátiles", "Alimentos", "Volátiles excl. energía",
                                 "Energía volátil", "Servicios SV"]):
        hh = base.agr_idx[ag].pct_change(12).loc["2024-01":T] * 100
        ax.plot(hh.index.to_timestamp(), hh.values, color=TI, lw=1.8)
        for k, c, ls in [("C", "#EC0000", "-"), ("A", AZ, (0, (3, 2))), ("B", AG, (0, (1, 2)))]:
            x = R[f"a12_{k}"][ag].loc[T:]
            ax.plot(x.index.to_timestamp(), x.values, color=c, lw=1.8, ls=ls)
        ax.axhline(3, color=T2, lw=0.7, ls=(0, (4, 3)))
        ax.set_title(ag, loc="left", fontsize=9.5, color=TI)
        ax.xaxis.set_major_locator(matplotlib.dates.YearLocator())
        ax.xaxis.set_major_formatter(matplotlib.dates.DateFormatter("%Y"))
        ax.tick_params(labelsize=8)
    hs = [matplotlib.lines.Line2D([], [], color=c, lw=2, ls=ls) for c, ls in ((TI, "-"), ("#EC0000", "-"), (AZ, (0, (3, 2))),
                                                                             (AG, (0, (1, 2))))]
    fig.supylabel("Variación en 12 meses (%)", fontsize=9, color=T2)
    fig.tight_layout(rect=(0, 0, 1, 0.95))
    fig.legend(hs, ["Efectivo", "Central (Modelo C + nowcast)", "Modelo A", "Modelo B"], loc="upper center", ncol=4, fontsize=9)
    figs["agregados"] = png(fig)

    # 4. incidencias por bloque (modelo A)
    fig, ax = plt.subplots(figsize=(9.0, 4.2))
    ii = R["bloques_inc"].iloc[::-1]
    y = np.arange(len(ii))
    ax.barh(y + 0.19, ii.incid_dic26, height=0.36, color=AZ, label="Dic-26")
    ax.barh(y - 0.19, ii.incid_dic27, height=0.36, color=NA, label="Dic-27")
    ax.set_yticks(y, ii.bloque, fontsize=8.5)
    ax.axvline(0, color=T2, lw=0.8)
    ax.set_xlabel("Incidencia en la inflación de 12 meses (pp)")
    ax.legend(fontsize=8.5, loc="lower right")
    ax.set_title("Proyección central (Modelo C): aporte de cada bloque a la inflación de diciembre", loc="left", fontsize=10.5, color=TI)
    figs["incid"] = png(fig)

    # 5. ENAP: precio diario
    fig, ax = plt.subplots(figsize=(9.0, 3.7))
    hoy = pd.Timestamp.today().normalize()
    for prod, c, lab in [("gasolina", AZ, "Gasolina 93"), ("diesel", NA, "Diésel")]:
        sb = R["enap_diario"][ENAP_ESCENARIO_CENTRAL][prod]
        ax.plot(sb.loc[:hoy].index, sb.loc[:hoy], color=c, lw=2, label=lab)
        ax.plot(sb.loc[hoy:].index, sb.loc[hoy:], color=c, lw=2, ls=(0, (3, 2)))
    ax.axvline(hoy, color=T2, lw=0.8)
    mt = pd.date_range("2026-05-01", (ENAP_HASTA + 1).to_timestamp(), freq="MS")
    ax.set_xticks(mt, [MESES[d.month - 1] for d in mt])
    ax.set_ylabel("Pesos por litro")
    ax.legend(fontsize=8.5, loc="upper left")
    ax.set_title("Precio a público reconstruido con ENAP (discontinua: techo legal hasta el 7-abr-2027)",
                 loc="left", fontsize=10, color=TI)
    figs["enap"] = png(fig)

    # 6. difusión
    fig, ax = plt.subplots(figsize=(9.0, 3.4))
    dif = base.difusion.loc["2024-01":]
    x = dif.index.to_timestamp()
    ax.fill_between(x, dif.hist_min, dif.hist_max, color=AZ, alpha=0.15, lw=0, label="Rango histórico 2001-2023 (mín-máx)")
    ax.plot(x, dif.hist_prom, color=AZ, lw=1, ls=(0, (3, 2)), label="Promedio histórico")
    ax.plot(x, dif.difusion_productos, color=TI, lw=2, label="% de productos con alza")
    ax.set_ylabel("%")
    ax.xaxis.set_major_formatter(matplotlib.dates.DateFormatter("%b-%y"))
    ax.legend(fontsize=8, loc="lower left", ncol=3)
    ax.set_title("Difusión del IPC", loc="left", fontsize=10.5, color=TI)
    figs["difusion"] = png(fig)
    return figs


def construir_minuta_modelos(R, destino=None):
    """Minuta (PDF, formato Santander) que explica los modelos C (principal), A y B y compara sus proyecciones."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import (HRFlowable, Image, KeepTogether, ListFlowable, ListItem, PageBreak, Paragraph,
                                    SimpleDocTemplate, Spacer, Table, TableStyle)

    base, T, C = R["base"], R["T"], R.get("C")
    autor = "Gerencia de Estudios"
    rojo, gris = colors.HexColor("#EC0000"), colors.HexColor("#595959")
    hoy = pd.Timestamp.today()
    mes = f"{MESES_LARGOS[T.month - 1]} {T.year}"
    destino = destino or OUTPUTS / f"Minuta_Modelos_IPC_{mes_txt(T)}.pdf"
    E = {
        "titulo": ParagraphStyle("t", fontName="Helvetica-Bold", fontSize=15, leading=19, textColor=rojo),
        "fecha": ParagraphStyle("f", fontName="Helvetica-Bold", fontSize=10.5, leading=14, spaceBefore=8),
        "autor": ParagraphStyle("a", fontName="Helvetica-Oblique", fontSize=9, leading=12, textColor=gris),
        "h1": ParagraphStyle("h1", fontName="Helvetica-Bold", fontSize=13, leading=17, textColor=rojo, spaceBefore=8,
                             spaceAfter=4),
        "h2": ParagraphStyle("h2", fontName="Helvetica-Bold", fontSize=10.5, leading=14, spaceBefore=6, spaceAfter=2),
        "texto": ParagraphStyle("x", fontName="Helvetica", fontSize=9.3, leading=12.6, alignment=TA_JUSTIFY,
                                spaceAfter=4),
        "celda": ParagraphStyle("c", fontName="Helvetica", fontSize=7.8, leading=9.4),
        "celda_c": ParagraphStyle("cc", fontName="Helvetica-Bold", fontSize=7.8, leading=9.4, alignment=TA_CENTER,
                                  textColor=colors.white),
        "caption": ParagraphStyle("cap", fontName="Helvetica-Bold", fontSize=8.8, leading=11, spaceBefore=8, spaceAfter=3),
        "nota": ParagraphStyle("n", fontName="Helvetica", fontSize=7, leading=9, textColor=gris, alignment=TA_JUSTIFY),
    }
    P = lambda t, e="texto": Paragraph(t, E[e])  # noqa: E731
    an = {k: R[f"anual_{k}"] for k in ("C", "A", "B")}
    v = lambda k, ag, col: an[k].loc[ag, col] if ag in an[k].index else np.nan  # noqa: E731
    m = base.macro
    ult = lambda c: m[c].dropna().iloc[-1] if c in m and m[c].notna().any() else np.nan  # noqa: E731
    rr = R["rmse"]
    rm = lambda mod, ag, h, c: rr[(rr.modelo == mod) & (rr.agregado == ag) & (rr.h == h)][c].iloc[0] \
        if len(rr[(rr.modelo == mod) & (rr.agregado == ag) & (rr.h == h)]) else np.nan  # noqa: E731

    def tabla(filas, anchos, titulo, nota=None, texto=False):
        """texto=True: todas las celdas con salto de línea (cuadros de texto); si no, solo la primera columna."""
        datos = [[Paragraph(str(c), E["celda_c"]) for c in filas[0]]]
        datos += [[Paragraph(str(c), E["celda"]) if j == 0 or texto else c for j, c in enumerate(f)] for f in filas[1:]]
        t = Table(datos, colWidths=[a * cm for a in anchos], repeatRows=1)
        est = [("FONT", (0, 0), (-1, -1), "Helvetica", 7.8), ("ALIGN", (1, 1), (-1, -1), "CENTER"),
               ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("BACKGROUND", (0, 0), (-1, 0), rojo),
               ("LINEBELOW", (0, -1), (-1, -1), 0.8, rojo), ("TOPPADDING", (0, 0), (-1, -1), 2),
               ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]
        est += [("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F2F2F2")) for i in range(2, len(datos), 2)]
        t.setStyle(TableStyle(est))
        return KeepTogether([P(titulo, "caption"), t] + ([P(nota, "nota")] if nota else []))

    # ---- cuadros
    ags = ["IPC", "IPC sin volátiles", "IPC volátiles", "IPC SAE (INE)", "Bienes SV", "Servicios SV", "Alimentos",
           "Energía (INE)"]
    f1 = [["Agregado", f"{mes_txt(T)} efectivo", "Dic-26 C", "Dic-26 A", "Dic-26 B", "Dic-27 C", "Dic-27 A",
           "Dic-27 B", "Prom. 2027 C"]]
    for ag in ags:
        ef = base.agr_idx[ag].pct_change(12).loc[T] * 100 if ag in base.agr_idx else np.nan
        f1.append([ag, _f(ef)] + [_f(v(k, ag, "dic-26 (12m)")) for k in "CAB"]
                  + [_f(v(k, ag, "dic-27 (12m)")) for k in "CAB"] + [_f(v("C", ag, "promedio 2027"))])
    f1.append(["EEE: IPC", "", _f(ult("eee_dic26")), "", "", _f(ult("eee_dic27")), "", "", ""])
    f1.append(["EEE: IPC sin volátiles", "", _f(ult("eee_sv_dic26")), "", "", _f(ult("eee_sv_dic27")), "", "", ""])
    meses_p = [p_ for p_ in R["mm_C"].index if p_ > T][:6]
    f2 = [["Modelo"] + [mes_txt(p_) for p_ in meses_p]]
    for k, lab in (("C", "C: Carlomagno-Torres (central)"), ("A", "A: bloques"), ("B", "B: subclases")):
        f2.append([lab] + [_f(R[f"mm_{k}"]["IPC"].get(p_, np.nan), 2) for p_ in meses_p])
    f2.append(["EEE (mes siguiente al último dato)", _f(ult("eee_mm_mes"), 2)] + [""] * (len(meses_p) - 1))
    mods = [("C: Carlomagno-Torres", "C: Carlomagno-Torres"), ("A: Combinado", "A: bloques"),
            ("B: subclases", "B: subclases"), ("AR estacional agregado", "AR estacional sobre el IPC"),
            ("Paseo aleatorio 12m", "Paseo aleatorio")]
    f3 = [["Modelo", "IPC m/m h=1", "IPC 12m h=3", "IPC 12m h=6", "IPC 12m h=12", "SV m/m h=1", "SV 12m h=12"]]
    for mod, lab in mods:
        f3.append([lab, _f(rm(mod, "IPC", 1, "rmse_mm"), 2), _f(rm(mod, "IPC", 3, "rmse_12m"), 2),
                   _f(rm(mod, "IPC", 6, "rmse_12m"), 2), _f(rm(mod, "IPC", 12, "rmse_12m"), 2),
                   _f(rm(mod, "IPC sin volátiles", 1, "rmse_mm"), 2), _f(rm(mod, "IPC sin volátiles", 12, "rmse_12m"), 2)])
    f4 = [["", "Modelo C (principal)", "Modelo A", "Modelo B"],
          ["Base", "Minuta BCCh, Carlomagno y Torres (2020)", "Partición de Carlomagno, Fornero y Sansone; tendencias "
           "comunes de Carlomagno y Espasa", "Mismo enfoque del A aplicado a subclases"],
          ["Series", f"{len(C.series) if C else 54} series: 34 componentes, 17 agregados y 3 de interés", "11 bloques",
           "172 subclases"],
          ["Ecuación", "AR propio (1-5, 12, 13), estacionalidad, rezagos de componentes y macro",
           "4 versiones: estacional, AR(2), ARDL macro y ECM de tendencia común", "AR(1) acotado, estacionalidad y ECM "
           "frente a su bloque"],
          ["Especificación", "Selección general-a-específico al 1% (aprox. Autometrics) e impulsos (IIS)",
           "Fija; las 4 versiones se combinan por su error fuera de muestra", "Fija"],
          ["Horizontes", "Directo: un modelo por horizonte", "Iterado mes a mes", "Iterado mes a mes"],
          ["Ancla", "Ninguna: converge a la media de la muestra", "Expectativas EEE a 2 años", "Expectativas EEE a 2 años"],
          ["Agregados", "Directos; los componentes se cuadran con el IPC SAE y alimentos directos", "Suma de bloques",
           "Suma de subclases"]]

    # ---- gráficos
    def grafico(ag, archivo):
        fig, ax = plt.subplots(figsize=(6.6, 3.3))
        h = base.agr_idx[ag].pct_change(12).loc["2023-01":T] * 100
        ax.plot(h.index.to_timestamp(), h.values, color="#000000", lw=2, label="Efectivo")
        for k, c, ls, lab in (("C", "#EC0000", "-", "C (central)"), ("A", "#4DC4CA", "--", "A"), ("B", "#B2B2B2", ":", "B")):
            x = R[f"a12_{k}"][ag].loc[T:]
            ax.plot(x.index.to_timestamp(), x.values, color=c, lw=2, ls=ls, label=lab)
        ax.axhline(3, color="#595959", lw=0.8, ls=(0, (4, 3)))
        for lado in ("top", "right", "left"):
            ax.spines[lado].set_visible(False)
        ax.grid(axis="y", color="#E5E5E5")
        ax.tick_params(labelsize=8, length=0)
        ax.legend(fontsize=8, frameon=False, ncol=4, loc="upper center", bbox_to_anchor=(0.5, 1.12))
        fig.tight_layout()
        ruta = OUTPUTS / "temporal" / archivo
        ruta.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(ruta, dpi=200)
        plt.close(fig)
        return Image(str(ruta), width=16.5 * cm, height=8.25 * cm)

    c26, c27 = v("C", "IPC", "dic-26 (12m)"), v("C", "IPC", "dic-27 (12m)")
    bullets = [
        f"<b>Proyección central (Modelo C): IPC de {_f(c26)}% a dic-26 y {_f(c27)}% a dic-27</b>; IPC sin volátiles "
        f"{_f(v('C', 'IPC sin volátiles', 'dic-26 (12m)'))}% y {_f(v('C', 'IPC sin volátiles', 'dic-27 (12m)'))}%. "
        f"Incluye el IPC de {mes_txt(T)} y el nowcast de combustibles hasta {mes_txt(ENAP_HASTA)}.",
        f"<b>Los modelos alternativos</b> dan para dic-27 {_f(v('A', 'IPC', 'dic-27 (12m)'))}% (A, bloques anclados a "
        f"expectativas) y {_f(v('B', 'IPC', 'dic-27 (12m)'))}% (B, subclases). La EEE espera {_f(ult('eee_dic26'))}% "
        f"para dic-26 y {_f(ult('eee_dic27'))}% para dic-27.",
        f"<b>Error fuera de muestra (orígenes ene-21 a {mes_txt(T - 1)}):</b> a un mes, el C tiene un error de "
        f"{_f(rm('C: Carlomagno-Torres', 'IPC', 1, 'rmse_mm'), 2)} pp en la variación mensual del IPC, frente a "
        f"{_f(rm('A: Combinado', 'IPC', 1, 'rmse_mm'), 2)} del A y {_f(rm('B: subclases', 'IPC', 1, 'rmse_mm'), 2)} del "
        f"B; a doce meses, {_f(rm('C: Carlomagno-Torres', 'IPC', 12, 'rmse_12m'), 2)}, "
        f"{_f(rm('A: Combinado', 'IPC', 12, 'rmse_12m'), 2)} y {_f(rm('B: subclases', 'IPC', 12, 'rmse_12m'), 2)} pp en "
        "la inflación a 12 meses.",
        "<b>El Modelo C no tiene ancla de expectativas:</b> a horizontes largos converge a la media de la muestra (desde "
        "2005), como advierte la minuta del BCCh; conviene contrastarlo con la EEE y con el Modelo A.",
    ]
    sel = C.seleccion if C else {}
    n_reg = np.mean([len(x) for x in sel.values()]) if sel else np.nan
    ejemplo = ", ".join(x for x in sel.get(("IPC", 1), []) if x != "c")[:600]

    h = [
        P("Modelos de proyección del IPC: Modelo C (principal), A y B", "titulo"),
        P(f"{hoy.day} de {MESES_LARGOS[hoy.month - 1]} de {hoy.year} "
          f"· datos a {mes_txt(T)}", "fecha"),
        P(f"Autor: {autor}", "autor"), Spacer(1, 4), HRFlowable(width="100%", thickness=1.2, color=rojo, spaceAfter=6),
        P("Principales resultados", "h1"),
        ListFlowable([ListItem(P(b), value="■", bulletColor=rojo, bulletFontSize=7) for b in bullets],
                     bulletType="bullet", start="■", leftIndent=14),
        tabla(f1, [4.0, 1.7, 1.45, 1.45, 1.45, 1.45, 1.45, 1.45, 1.7],
              "Cuadro 1: Inflación en 12 meses proyectada por modelo (%)",
              "C = Modelo C (Carlomagno y Torres, 2020), central; A = bloques; B = subclases. Prom. 2027: variación del "
              "promedio anual. EEE: última Encuesta de Expectativas Económicas."),
        tabla(f2, [5.2] + [1.9] * len(meses_p), "Cuadro 2: IPC, variación mensual proyectada (%)"),
        KeepTogether([P("Gráfico 1: IPC, inflación en 12 meses efectiva y proyectada (%)", "caption"),
                      grafico("IPC", "minuta_g1.png")]),
        KeepTogether([P("Gráfico 2: IPC sin volátiles, inflación en 12 meses (%)", "caption"),
                      grafico("IPC sin volátiles", "minuta_g2.png")]),
        PageBreak(),
        P("1. Modelo C (principal): la metodología del Banco Central", "h1"),
        P("Replica, con los datos disponibles, la minuta <i>Uso de modelos econométricos para la proyección de "
          "inflación en el Banco Central de Chile</i> (Carlomagno y Torres, 2020). La minuta distingue procedimientos "
          "<b>directos</b> (se proyecta el agregado con su propia ecuación) e <b>indirectos</b> (se proyectan los "
          "componentes y se agregan). La práctica del Banco es obtener la proyección puntual por el método directo, con "
          "los rezagos de los componentes y de variables macro como regresores (Hendry y Hubrich), y usar los "
          "indirectos para los intervalos."),
        P("Qué se hace en cada serie", "h2"),
        P("Para cada serie y cada horizonte h se estima una ecuación única (ecuación 1 de la minuta, estrategia c): la "
          "variación mensual se explica con sus propios rezagos (1 a 5, 12 y 13; un AR de orden 13 con los rezagos 6 a "
          "11 en cero), dummies estacionales centradas, rezagos de los demás componentes y rezagos de variables "
          "macroeconómicas. La predicción es <b>directa multi-período</b>: hay un modelo distinto para cada horizonte, "
          "con todos los rezagos de al menos h meses, de modo que no hace falta proyectar las variables macro. La "
          "especificación se elige partiendo del modelo general y eliminando lo que no es significativo; los datos "
          "atípicos se controlan con variables impulso."),
        P(f"En esta corrida, los modelos seleccionados tienen en promedio {_f(n_reg, 0)} regresores. Por ejemplo, el "
          f"del IPC a un mes retiene: {ejemplo}.") if sel else Spacer(1, 1),
        P("Adaptaciones respecto de la minuta", "h2"),
        P("<b>(i) Series:</b> las 54 series de la tabla 1 de la minuta (canasta 2018) llevadas a la canasta 2023: 34 "
          "componentes (cada subclase pertenece a uno), 17 agregados y los 3 de interés (IPC, IPC SAE e IPC sin "
          "volátiles). Las que tienen historia desde antes de 2005 (agregados SV/volátiles, alimentos, energía, "
          "electricidad, combustibles, frutas y verduras) usan la ecuación completa; las que parten en 2018 usan un "
          "modelo general más chico (rezagos propios, estacionalidad, IPC SV y volátiles y macro con 2 rezagos). Las "
          "definiciones 2023 de 'Elasticidad salario alta' y 'Servicios correlacionados con salarios' son aproximadas. "
          "<b>(ii) Macro:</b> 7 de las 11 variables de la "
          "tabla 2 (Imacec, desempleo, remuneraciones en lugar del CMO, dólar, WTI, Brent y FAO); faltan TPM, Fed Funds, "
          "precios externos y producción industrial global. <b>(iii) Selección:</b> Autometrics (OxMetrics) no existe en "
          "Python; se aproxima con eliminación hacia atrás por |t| al 1% y saturación de impulsos simplificada (no se "
          "implementan SIS ni la predicción robustificada). Para suplir el juicio que en el BCCh acompaña a la "
          "selección, los candidatos se restringen por grupo económico (GRUPOS_C): los alimentos solo usan bloques de "
          "alimentos, FAO, dólar, petróleo, Imacec y desempleo; la energía, electricidad, combustibles, petróleo, dólar "
          "y FAO; los bienes, sus bloques, dólar, Imacec, desempleo y WTI; los servicios, sus bloques, remuneraciones, "
          "Imacec, desempleo y el IPC rezagado (indexación). Los agregados amplios no se restringen. Fuera de muestra "
          "(2022-2026) esto reduce el error del IPC central en todos los horizontes (h=12: 1,88 a 1,77 pp). "
          "<b>(iv) Agregación:</b> los componentes se cuadran con las "
          "proyecciones directas del IPC SAE y de los alimentos (la energía queda con sus propios modelos y el nowcast "
          "de ENAP); cada subclase toma la variación de su componente (hojas Bloques y Proy_mm Modelo del Excel) y "
          "Proy_mm Juicio permite ajustes por subclase."),
        P("2. Modelo A: bloques à la Carlomagno", "h1"),
        P("Los 11 bloques de la partición sin volátiles / volátiles (Carlomagno, Fornero y Sansone, 2021). Cada bloque "
          "tiene cuatro ecuaciones de una sola ecuación, ancladas a la expectativa de inflación a 2 años de la EEE más la "
          "deriva relativa del bloque: M0 estacional, M1 AR(2), M2 con impulsores macro (dólar, petróleo, FAO, salarios, "
          "brecha e indexación) y M3 con la corrección de error frente a las tendencias comunes detectadas por pares "
          "(Carlomagno y Espasa). Se combinan por el inverso de su error fuera de muestra y se proyecta iterando mes a "
          "mes; la electricidad sigue una regla de indexación semestral. El IPC es la suma ponderada de los bloques."),
        P("3. Modelo B: subclases", "h1"),
        P("Una ecuación por cada una de las 172 subclases: variación mensual anclada a expectativas (con la deriva "
          "relativa reducida a la mitad), estacionalidad, un AR(1) acotado a ±0,8 y, cuando el test lo acepta, la "
          "corrección de error frente a su bloque. Los agregados son la suma ponderada de las subclases. En el sistema "
          "también aporta la dinámica relativa con que se reparten los bloques del modelo central entre sus subclases."),
        tabla(f4, [2.4, 5.2, 5.2, 4.2], "Cuadro 3: Diferencias entre los modelos", texto=True),
        tabla(f3, [4.6, 2.0, 2.0, 2.0, 2.0, 2.0, 2.0],
              "Cuadro 4: Error de proyección fuera de muestra (raíz del error cuadrático medio, pp)",
              f"Evaluación recursiva: en cada mes entre ene-21 y {mes_txt(T - 1)} se reestiman los modelos con la "
              "información disponible y se proyecta hasta 12 meses; h = horizonte en meses. Menor es mejor."),
        P("Dónde está cada modelo", "h2"),
        P("<b>Base_Proyecciones_IPC.xlsx</b> (libro de trabajo) tiene la proyección central (Modelo C) por subclase en "
          "<i>Proy_mm</i>, y los índices, agregados, incidencias y difusión que se calculan con fórmulas. "
          "<b>Proyeccion_IPC_completo.xlsx</b> agrega los modelos alternativos (A en <i>Modelo_agregados</i> e "
          "<i>Incidencias_bloques_A</i>; B en <i>Resultados_Modelo_B</i>), la especificación elegida del C en "
          "<i>Modelo_C_especificacion</i> y la evaluación (<i>Evaluacion</i>, <i>Test_DM</i>)."),
    ]

    def pagina(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(rojo)
        canvas.setLineWidth(2)
        canvas.line(2 * cm, letter[1] - 1.4 * cm, letter[0] - 2 * cm, letter[1] - 1.4 * cm)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(gris)
        canvas.drawString(2 * cm, 1.3 * cm, f"Modelos de proyección del IPC, {mes} | {autor}")
        canvas.setFillColor(colors.black)
        canvas.drawCentredString(letter[0] / 2, 1.3 * cm, str(doc.page))
        canvas.restoreState()

    doc = SimpleDocTemplate(str(destino), pagesize=letter, leftMargin=2 * cm, rightMargin=2 * cm, topMargin=2.2 * cm,
                            bottomMargin=2.2 * cm, title="Modelos de proyección del IPC", author=autor)
    try:
        doc.build(h, onFirstPage=pagina, onLaterPages=pagina)
    except PermissionError:
        log(f"  ⚠️ No pude guardar {destino}: está abierto.")
        return None
    log(f"Minuta de modelos: {destino}")
    return destino


def buscar_pandoc():
    """Ruta de pandoc. Además del PATH (que puede no incluirlo si el script lo corre la macro de Excel), busca en la
    variable PANDOC, en las carpetas de instalación de Windows (usuario y Program Files), en Anaconda y en el pandoc
    que trae el paquete pypandoc_binary. Si no está, FileNotFoundError."""
    candidatos = [os.environ.get("PANDOC", ""), shutil.which("pandoc") or ""]
    if os.name == "nt":
        for var in ("LOCALAPPDATA", "ProgramFiles", "ProgramFiles(x86)", "APPDATA"):
            if os.environ.get(var):
                candidatos.append(str(Path(os.environ[var]) / "Pandoc" / "pandoc.exe"))
        candidatos += [str(Path(sys.prefix) / "Library" / "bin" / "pandoc.exe"),
                       str(Path(sys.prefix) / "Scripts" / "pandoc.exe")]
    else:
        candidatos += [str(Path(sys.prefix) / "bin" / "pandoc"), "/usr/local/bin/pandoc", "/usr/bin/pandoc",
                       "/opt/homebrew/bin/pandoc"]
    try:
        import pypandoc
        candidatos.append(pypandoc.get_pandoc_path())
    except Exception:  # noqa: BLE001 - pypandoc no instalado o sin pandoc
        pass
    for c in candidatos:
        if c and Path(c).is_file():
            return c
    raise FileNotFoundError("no encontré pandoc (instálalo desde pandoc.org o con: python -m pip install "
                            "pypandoc_binary; o define la variable PANDOC con la ruta de pandoc.exe)")


def construir_reporte(R, destino=None):
    base, A, B, T = R["base"], R["A"], R["B"], R["T"]
    figs = _graficos(R)
    destino = destino or OUTPUTS / "Proyeccion_IPC_Chile_modelos.html"
    m = base.macro
    ultimo = lambda c: (m[c].dropna().iloc[-1], m[c].dropna().index[-1])
    eee26, eee26_m = ultimo("eee_dic26")
    eee27, eee27_m = ultimo("eee_dic27")
    swap1 = base.diario["bei_swap_1a"].dropna().iloc[-1]
    swap1_f = pd.Timestamp(base.diario["bei_swap_1a"].dropna().index[-1]).strftime("%d-%m-%Y")
    oct_ef = R["oct_efectivo"]
    an = {k: R[f"anual_{k}"] for k in ["A", "B", "AB", "A_sin_nc", "B_sin_nc", "C", "C_sin_nc"]}
    g = lambda k, ag, col: an[k].loc[ag, col] if ag in an[k].index else np.nan

    # ---- tablas de evaluación
    def tab_rmse(r):
        filas = []
        for mod, lab in [("C: Carlomagno-Torres", "**C: Carlomagno-Torres (central)**"),
                         ("A: Combinado", "A: bloques, combinado"), ("A: M3 ECM tc", "A: M3 tendencia común"),
                         ("A: M1 AR est", "A: M1 AR estacional"), ("B: subclases", "B: subclases"),
                         ("Combinación A+B", "Combinación A+B"), ("AR estacional agregado", "AR estacional sobre el IPC"),
                         ("Paseo aleatorio 12m", "Paseo aleatorio (12m constante)"), ("EEE (mediana)", "EEE (mediana)")]:
            x = r[(r.agregado == "IPC") & (r.modelo == mod)].set_index("h")
            fila = {"Modelo": lab}
            for h, c, nom in [(1, "rmse_mm", "m/m h=1"), (3, "rmse_12m", "12m h=3"), (6, "rmse_12m", "12m h=6"),
                              (12, "rmse_12m", "12m h=12")]:
                fila[nom] = _f(x[c].get(h, np.nan), 2) if h in x.index else "–"
            filas.append(fila)
        return _tabla_md(pd.DataFrame(filas))

    def tab_rmse_ag(r):
        filas = []
        for ag in ["IPC sin volátiles", "IPC volátiles"]:
            for mod in ["C: Carlomagno-Torres", "A: Combinado", "A: M3 ECM tc", "B: subclases", "Combinación A+B"]:
                x = r[(r.agregado == ag) & (r.modelo == mod)].set_index("h")
                filas.append({"Agregado": ag, "Modelo": mod, "12m h=3": _f(x.rmse_12m[3], 2), "12m h=6": _f(x.rmse_12m[6], 2),
                              "12m h=12": _f(x.rmse_12m[12], 2)})
        return _tabla_md(pd.DataFrame(filas))

    dm = R["dm"].copy()
    t_dm = _tabla_md(pd.DataFrame({"Muestra": dm.muestra, "Modelo": dm.modelo, "vs.": dm.rival, "h": dm.h,
                                   "Variable": dm.variable, "DM": dm.DM.map(lambda v: _f(v, 2)),
                                   "p-valor": dm.p_valor.map(lambda v: _f(v, 3))}))
    rp = R["rmse_pos23"]
    rr = R["rmse"]
    val = lambda r, mod, h, c: r[(r.agregado == "IPC") & (r.modelo == mod) & (r.h == h)][c].iloc[0]

    # ---- tablas de proyección
    def tab_anual(k, ags):
        filas = []
        for ag in ags:
            if ag not in an[k].index:
                continue
            ef = base.agr_idx[ag].pct_change(12).loc[T] * 100
            filas.append({"Agregado": ag, f"{mes_txt(T)} efectivo": _f(ef), "Dic-26": _f(g(k, ag, "dic-26 (12m)")),
                          "Promedio 2026": _f(g(k, ag, "promedio 2026")), "Dic-27": _f(g(k, ag, "dic-27 (12m)")),
                          "Promedio 2027": _f(g(k, ag, "promedio 2027"))})
        return _tabla_md(pd.DataFrame(filas))

    def tab_mm(k, ags):
        mm = R[f"mm_{k}"].loc[T + 1:]
        filas = []
        for p in mm.index:
            fila = {"Mes": mes_txt(p)}
            for ag in ags:
                fila[ag] = _f(mm.loc[p, ag], 2)
            filas.append(fila)
        return _tabla_md(pd.DataFrame(filas))

    sc = R["sc_inc"].copy()
    sc["bloque"] = sc.bloque.map(lambda b: BLOQUES[b][0])
    top = sc.sort_values("incid_dic26", ascending=False).head(12)
    t_top = _tabla_md(pd.DataFrame({"Subclase": top.glosa.str.capitalize(), "Bloque": top.bloque, "Peso": top.peso.map(lambda v: _f(v, 2)),
                                    "Var. 12m dic-26": top.var_12m_dic26.map(_f), "Incid. dic-26 (pp)": top.incid_dic26.map(lambda v: _f(v, 2)),
                                    "Var. 12m dic-27": top.var_12m_dic27.map(_f), "Incid. dic-27 (pp)": top.incid_dic27.map(lambda v: _f(v, 2))}))
    bot = sc.sort_values("incid_dic26").head(6)
    t_bot = _tabla_md(pd.DataFrame({"Subclase": bot.glosa.str.capitalize(), "Bloque": bot.bloque,
                                    "Var. 12m dic-26": bot.var_12m_dic26.map(_f), "Incid. dic-26 (pp)": bot.incid_dic26.map(lambda v: _f(v, 2))}))
    bi = R["bloques_inc"]
    t_binc = _tabla_md(pd.DataFrame({"Bloque": bi.bloque, "Peso 2023": bi.peso_2023.map(lambda v: _f(v, 2)),
                                     "Var. 12m dic-26": bi.var_12m_dic26.map(_f), "Incid. dic-26": bi.incid_dic26.map(lambda v: _f(v, 2)),
                                     "Var. 12m dic-27": bi.var_12m_dic27.map(_f), "Incid. dic-27": bi.incid_dic27.map(lambda v: _f(v, 2))}))
    esc = []
    for mod in A.MODELOS:
        ag = R["agr_A_mod"][mod]
        y = ag["IPC"]
        esc.append({"Modelo A": mod.replace("_", " "), "Dic-26": _f((y["2026-12"] / y["2025-12"] - 1) * 100),
                    "Dic-27": _f((y["2027-12"] / y["2026-12"] - 1) * 100),
                    "IPC SV dic-27": _f((ag["IPC sin volátiles"]["2027-12"] / ag["IPC sin volátiles"]["2026-12"] - 1) * 100)})
    t_esc = _tabla_md(pd.DataFrame(esc))
    comp = []
    for ag in ["IPC", "IPC sin volátiles"]:
        comp.append({"Indicador": f"{ag} dic-26 (12m)", "Central (Modelo C)": _f(g("C", ag, "dic-26 (12m)")),
                     "Modelo A": _f(g("A", ag, "dic-26 (12m)")), "Modelo B": _f(g("B", ag, "dic-26 (12m)")),
                     "EEE": _f(eee26 if ag == "IPC" else m["eee_sv_dic26"].dropna().iloc[-1])})
        comp.append({"Indicador": f"{ag} dic-27 (12m)", "Central (Modelo C)": _f(g("C", ag, "dic-27 (12m)")),
                     "Modelo A": _f(g("A", ag, "dic-27 (12m)")), "Modelo B": _f(g("B", ag, "dic-27 (12m)")),
                     "EEE": _f(eee27 if ag == "IPC" else m["eee_sv_dic27"].dropna().iloc[-1])})
    mmA, mmB, mmC = R["mm_A"]["IPC"], R["mm_B"]["IPC"], R["mm_C"]["IPC"]
    comp.append({"Indicador": f"IPC {mes_txt(T + 1)} (m/m)", "Central (Modelo C)": _f(mmC[T + 1], 2),
                 "Modelo A": _f(mmA[T + 1], 2), "Modelo B": _f(mmB[T + 1], 2),
                 "EEE": _f(m["eee_mm_mes"].dropna().iloc[-1], 2)})
    t_comp = _tabla_md(pd.DataFrame(comp))
    # nowcast
    bt = R["enap_bt"]
    t_bt = _tabla_md(pd.DataFrame({"Producto": bt.producto.map({"gasolina": "Gasolina", "diesel": "Diésel"}),
                                   "Mes": bt.periodo.map(mes_txt), "Nowcast ENAP": bt.nowcast_enap.map(lambda v: _f(v, 2)),
                                   "INE efectivo": bt.ine_efectivo.map(lambda v: _f(v, 2)), "Error (pp)": bt.error_pp.map(lambda v: _f(v, 2))}))
    nc_rows = []
    for e, (mm_, var_) in R["enap_mensual"].items():
        for p in pd.period_range(T + 1, ENAP_HASTA, freq="M"):
            nc_rows.append({"Escenario": e, "Mes": mes_txt(p), "Gasolina (pesos/l)": _f(mm_.loc[p, "gasolina"], 0),
                            "Gasolina m/m": _f(var_.loc[p, "gasolina"], 2), "Diésel (pesos/l)": _f(mm_.loc[p, "diesel"], 0),
                            "Diésel m/m": _f(var_.loc[p, "diesel"], 2)})
    t_nc = _tabla_md(pd.DataFrame(nc_rows))
    imp = []
    for k, lab in [("C", "Central (Modelo C)")]:
        for p in pd.period_range(T + 1, ENAP_HASTA, freq="M"):
            imp.append({"Modelo": lab, "Mes": mes_txt(p), "IPC m/m sin nowcast": _f(R[f"mm_{k}_sin_nc"]["IPC"][p], 2),
                        "IPC m/m con nowcast": _f(R[f"mm_{k}"]["IPC"][p], 2)})
        imp.append({"Modelo": lab, "Mes": "**Dic-26 (12m)**", "IPC m/m sin nowcast": _f(g(f"{k}_sin_nc", "IPC", "dic-26 (12m)")),
                    "IPC m/m con nowcast": _f(g(k, "IPC", "dic-26 (12m)"))})
    t_imp = _tabla_md(pd.DataFrame(imp))
    pesos_A = A.tabla_pesos.copy()
    pesos_A["bloque"] = pesos_A.bloque.map(lambda b: BLOQUES[b][0])
    pv = pesos_A.pivot(index="bloque", columns="modelo", values="peso").reindex([BLOQUES[b][0] for b in HOJAS])
    pv.columns = [{"M0_estacional": "M0 estacional", "M1_AR_est": "M1 AR", "M2_ARDL_macro": "M2 macro",
                   "M3_ECM_tc": "M3 tendencia común"}[c] for c in pv.columns]
    t_pesosA = _tabla_md(pd.DataFrame({"Bloque": pv.index, **{c: pv[c].map(lambda v: "–" if not np.isfinite(v) else _f(100 * v, 0) + "%")
                                                                for c in pv.columns}}))
    grupos = A.grupos
    t_tc = _tabla_md(pd.DataFrame({"Bloque": [BLOQUES[b][0] for b in HOJAS],
                                   "Comparte tendencia con (ADF por pares, 5%)": [", ".join(BLOQUES[x][0] for x in grupos[b]) or "—" for b in HOJAS]}))
    v = base.validacion
    t_val = _tabla_md(pd.DataFrame({"Serie": v.serie, "Dif. máx. var. m/m (pp)": v.dif_max_var_mm_pp.map(lambda x: _f(x, 3)),
                                    "Dif. máx. nivel (%)": v.dif_max_nivel_pct.map(lambda x: _f(x, 3)) if "dif_max_nivel_pct" in v
                                    else v["dif_max_nivel_%"].map(lambda x: _f(x, 3))}))
    ecm_b = int(B.ecm.sum())
    principales = ["IPC", "IPC sin volátiles", "Bienes SV", "Servicios SV", "IPC volátiles", "Alimentos volátiles",
                   "Energía volátil", "Resto volátiles", "Volátiles excl. energía", "Alimentos", "Energía (INE)", "IPC SAE (INE)"]
    a_mm_cols = ["IPC", "IPC sin volátiles", "IPC volátiles", "Energía volátil", "Alimentos"]
    hoja_excel = [
        ("Perfil_Agregados", "Hoja propia (se copia una vez desde Base_IPC.xlsx): el script no la modifica.", "—"),
        ("Velocidad", "Bienes SV, servicios SV e IPC SV desestacionalizados; velocidad (promedio de 3 meses vs. los 3 anteriores, anualizado) y var. m/m como fórmulas; efectiva y proyectada.", "Valores + fórmulas"),

        ("Resumen_Proyecciones", "Var. mensual y en 12 meses 2025-2027 de las 20 clases del BCCh (formato del Excel automatizado), memo con Modelo B y EEE, y dic/dic y promedios anuales.", "Fórmulas"),
        ("Proy_mm", "Variación mensual por subclase = Proy_mm Modelo + Proy_mm Juicio.", "Fórmulas"),
        ("Bloques", "**Supuestos**: proyección m/m del Modelo C (Carlomagno y Torres, 2020) de los 34 componentes (editables) y, como referencia, de los 20 agregados (directa).", "Entradas (amarillo)"),
        ("Proy_mm Modelo", "Cada subclase = su componente en Bloques; gasolina y diésel enlazados al nowcast, parafina con la regla del INE.", "Fórmulas"),
        ("Proy_mm Juicio", "**Ajustes por subclase** (pp de variación m/m); no se reemplaza en la actualización mensual.", "Entradas (amarillo)"),
        ("Nowcast_ENAP", "Informes de ENAP, escenario de próximos ajustes, ancla CNE, precio diario (SUMIFS) y promedio mensual (AVERAGEIFS).", "Entradas + fórmulas"),
        ("Agregados", "Índices de los agregados (IPC, SV, volátiles, alimentos, energía, SAE…) con SUMPRODUCT sobre subclases.", "Fórmulas"),
        ("Var_mm / Var_12m", "Variaciones mensuales y en 12 meses de los agregados.", "Fórmulas"),
        ("Incidencias", "Aporte m/m y 12m de bienes SV, servicios SV, energía, alimentos volátiles y resto volátiles (suman el IPC).", "Fórmulas"),
        ("Difusion", "% de subclases con alza cada mes contra el mínimo, promedio y máximo histórico del mes.", "Fórmulas"),
        ("Indices", "172 subclases, 2018-01 a 2027-12: historia (valores) y proyección = índice(t−1)×(1+Proy_mm). La minuta reemplaza el mes publicado el día 8.", "Valores + fórmulas"),
        ("Productos", "283 productos: historia y proyección = índice del último mes × variación de su subclase; fila de control con el IPC.", "Valores + fórmulas"),
        ("Var_mm_subclases", "Variación mensual de cada subclase (insumo de la difusión).", "Fórmulas"),
        ("Subclases", "Peso (SUMIF) y participación en cada agregado (SUMIFS) desde la matriz.", "Fórmulas"),
        ("Matriz", "283 productos: subclase, división, peso, bloque y pertenencia 0/1 a cada agregado.", "Valores (maestro)"),
        ("Supermercados", "Precios online de supermercados (referencia; no entran en la proyección central).", "Valores"),
        ("Macro_BDE", "Variables macro y expectativas de la BDE (2015 en adelante).", "Valores"),
    ]
    t_excel = _tabla_md(pd.DataFrame(hoja_excel, columns=["Hoja", "Contenido", "Tipo"]))

    md = f"""
# IPC Chile: modelos de proyección, proyecciones 2026-2027 y herramientas

> **Datos**: INE, IPC base anual 2023=100 por producto y subclase, descargado de www.ine.gob.cl, con el último dato de
> **{mes_txt(T)}** (IPC {_f(base.agr_idx['IPC'].pct_change().loc[T] * 100, 2)}% m/m y {_f(base.agr_idx['IPC'].pct_change(12).loc[T] * 100)}% a/a).
> BDE del Banco Central (API) para macro y expectativas, e informes semanales de ENAP para combustibles. La historia
> 2018-2022 de productos y 1998-2017 de bloques viene del Excel `IPC_2023_Automatizado_v2.xlsx`.
>
> **Validación**: los agregados reconstruidos desde los productos replican los publicados por el INE con un error máximo
> de {_f(v.dif_max_var_mm_pp.max(), 3)} pp en la variación mensual.

------------------------------------------------------------------------

## Resumen

| Pregunta | Respuesta corta |
|:---|:---|
| ¿Qué modelo conviene para Chile? | Un **sistema en capas**. Para 0-2 meses, nowcast con alta frecuencia (ENAP/CNE, supermercados) contrastado con la EEE. Para 1-12 meses, el **modelo de bloques à la Carlomagno** (partición SV/volátiles, ecuaciones únicas con tendencias comunes y combinación). Para más de 12 meses, anclaje a expectativas y meta. |
| ¿Qué evidencia lo respalda? | En 2021-2026, el modelo de bloques le gana al AR sobre el IPC y al paseo aleatorio (Diebold-Mariano, p < 0,05 a 1 mes). Su versión con tendencias comunes (M3) es la mejor en el período de shocks. Desde jul-23, el combinado tiene el menor error a 12 meses ({_f(val(rp, 'A: Combinado', 12, 'rmse_12m'), 2)} pp contra {_f(val(rp, 'Paseo aleatorio 12m', 12, 'rmse_12m'), 2)} pp del paseo aleatorio). |
| ¿Y el modelo por subclases? | Es peor a 1-3 meses: 172 ecuaciones con ~8 años de datos acumulan ruido. Se usa para repartir la proyección del Modelo A entre las subclases (el detalle del Excel) y como referencia. |
| **Proyección central** | **Modelo C: la metodología de la minuta del BCCh (Carlomagno y Torres, 2020)**, con nowcast de combustibles. Ecuaciones únicas por serie, predicción directa por horizonte y proyección directa del IPC SV y volátiles; se lleva a las 172 subclases sin cambiar sus agregados. Los modelos A y B quedan como referencia. |
| IPC dic-26 | **{_f(g('C', 'IPC', 'dic-26 (12m)'))}%** (A: {_f(g('A', 'IPC', 'dic-26 (12m)'))}%, B: {_f(g('B', 'IPC', 'dic-26 (12m)'))}%). EEE ({mes_txt(eee26_m)}): {_f(eee26)}%. |
| IPC dic-27 | **{_f(g('C', 'IPC', 'dic-27 (12m)'))}%** (A: {_f(g('A', 'IPC', 'dic-27 (12m)'))}%, B: {_f(g('B', 'IPC', 'dic-27 (12m)'))}%). EEE ({mes_txt(eee27_m)}): {_f(eee27)}%. Swap a 1 año: {_f(swap1, 2)}%. |
| IPC sin volátiles | Dic-26 **{_f(g('C', 'IPC sin volátiles', 'dic-26 (12m)'))}%**; dic-27 **{_f(g('C', 'IPC sin volátiles', 'dic-27 (12m)'))}%** (A: {_f(g('A', 'IPC sin volátiles', 'dic-26 (12m)'))}% y {_f(g('A', 'IPC sin volátiles', 'dic-27 (12m)'))}%). |
| Nowcast | Solo **combustibles**: precios de ENAP hasta {mes_txt(ENAP_HASTA)}, con el techo legal de la Ley 21.857 (hasta el 7-abr-2027) y la regla del INE para la parafina. Con la información de septiembre, el nowcast de ENAP acertó la gasolina de octubre (4,4% vs 4,5% del INE). Los precios de supermercados se registran como referencia, pero no entran en la proyección. |
| Herramientas | `proyeccion_ipc.py`: un solo script que descarga, modela, evalúa y genera el Excel y este reporte. `Base_Proyecciones_IPC.xlsx`: libro con fórmulas donde se editan los supuestos por subclase y por informe de ENAP, y todo se recalcula. |

------------------------------------------------------------------------

## 1. Análisis de los modelos de proyección del IPC

### 1.1 Familias de modelos

| Familia | Idea | Fortalezas | Debilidades | Evidencia / uso en Chile |
|:---|:---|:---|:---|:---|
| Paseo aleatorio o meta | La inflación futura es la actual, o el 3% | Difícil de batir a 12-24 meses; base de comparación | No ve estacionalidad, shocks ni el calendario de precios | Benchmark estándar en el BCCh y en la literatura |
| ARIMA/SARIMA agregado | Dinámica propia del IPC | Simple; capta estacionalidad | Mezcla componentes con dinámicas distintas | En nuestra evaluación pierde contra los bloques a 1-3 meses |
| Curva de Phillips | Holguras, expectativas y tipo de cambio | Interpretación económica; escenarios | Relación inestable; holguras inobservables | Pincheira y Rubio (DT BCCh 559) encuentran poca capacidad predictiva en versiones simples |
| VAR / BVAR | Sistema con dólar, petróleo, TPM y actividad | Interacciones; escenarios condicionados | Muchos parámetros; sensible a quiebres | Herramienta habitual en bancos centrales para el mediano plazo |
| DSGE / semiestructurales | Modelos de equilibrio con política monetaria | Coherencia y narrativa para el IPoM | Débiles en el corto plazo mensual | Uso institucional en el BCCh |
| Desagregados (bottom-up) | Proyectar componentes y agregar con pesos | Cada componente tiene sus impulsores; calendario | Errores que se acumulan si los componentes son ruidosos | Cobb (DT BCCh 545): la desagregación ayuda cuando la inflación no es baja y estable |
| **Carlomagno-Espasa** | Desagregados con **tendencias comunes por pares** como restricciones en ecuaciones únicas | Disciplina el bottom-up: cada componente "vuelve" a su grupo; escala a cientos de series | Tests de cointegración con poca potencia en muestras cortas | Probado en el CPI de EE.UU.; aquí, sobre la partición de Carlomagno, Fornero y Sansone (DT BCCh 913) |
| Nowcasting | Precios de alta frecuencia: ENAP/CNE, scraping, ODEPA | Domina en el mes en curso | Solo cubre parte de la canasta; hay que mantenerlo | La EEE le gana a todos los modelos en h=1 porque incorpora esta información |
| Encuestas y mercado | EEE, EOF, compensaciones | Rápidas; información de muchos agentes | Sesgos de anclaje; primas | Referencia obligada para comparar |
| Combinación | Promediar modelos por desempeño | Robustez frente a cambios de régimen | Puede diluir al mejor modelo | Se usa aquí dentro de cada bloque |

### 1.2 El enfoque de Carlomagno, como se implementa aquí

**Partición (Carlomagno, Fornero y Sansone, 2021).** La canasta se divide en 11 bloques: alimentos, bienes y servicios sin
volátiles (con administrados e indexados por separado), y energía, alimentos y resto de volátiles. Son los bloques que usa el
BCCh tras minimizar su función de pérdida.

**Tendencias comunes por pares (Carlomagno y Espasa).** Para cada par de bloques se testea si el precio relativo es
estacionario: es un ADF con tendencia, 55 pares. Si un bloque comparte tendencia con otros, su ecuación incluye la corrección
de error frente a ese subconjunto.

{t_tc}

**Cuatro ecuaciones por bloque**, todas ancladas a la expectativa de inflación a 2 años de la EEE más la deriva relativa del
bloque:

- **M0**: estacionalidad.
- **M1**: AR(2).
- **M2**: impulsores macro (dólar, petróleo en pesos, FAO, salarios, brecha e indexación).
- **M3**: M2 más la corrección de error de tendencia común.

Se combinan por el inverso del error fuera de muestra. La electricidad sigue una regla de indexación semestral.

{t_pesosA}

**Modelo B (subclases).** Es la misma lógica aplicada a las 172 subclases:

- una ecuación por subclase anclada a expectativas, con deriva relativa contraída a la mitad, estacionalidad centrada y AR(1);
- corrección de error frente a su bloque cuando el ADF lo acepta y el coeficiente corrige. Eso ocurre en **{ecm_b}** subclases.

Los productos heredan la variación de su subclase. Los agregados (SAE, alimentos y energía del INE incluidos) se arman con la
matriz de productos.

### 1.3 Carrera de modelos (evaluación recursiva fuera de muestra)

Cada mes entre ene-21 y sep-26 se reestiman todos los modelos con la información disponible y se proyectan 1-12 meses. Las
variables exógenas quedan planas, sin información futura. El error se mide contra el IPC efectivo.

![]({figs['rmse']})

**IPC, orígenes ene-21 a sep-26** (RMSE en pp):

{tab_rmse(rr)}

**IPC, orígenes jul-23 a sep-26** (régimen post-shock):

{tab_rmse(rp)}

**Sin volátiles y volátiles** (12m, orígenes ene-21 a sep-26):

{tab_rmse_ag(rr)}

**Diebold-Mariano** (un valor negativo indica que el primer modelo es mejor):

<details><summary>Ver todos los tests</summary>

{t_dm}

</details>

**Lectura.**

1. **Los bloques à la Carlomagno le ganan a los modelos agregados.** Contra el AR estacional sobre el IPC el resultado es
   significativo a 1 y 3 meses en ambas muestras; contra el paseo aleatorio, a 1 mes en ambas y a 3 y 12 meses desde jul-23.
2. **La restricción de tendencia común (M3) paga en los shocks.** En 2021-2026 es la mejor ecuación a todos los horizontes
   (DM vs. combinado, p = {_f(dm[(dm.muestra == '2021-2026') & (dm.modelo == 'A: M3 ECM tc') & (dm.h == 1)].p_valor.iloc[0], 3)} a 1 mes).
   Desde jul-23 la combinación iguala a M3 a corto plazo y la supera a 12 meses: diversificar ayuda en tiempos normales.
3. **Más desagregación no es mejor.** El modelo de 172 subclases y la combinación A+B pierden contra el de bloques
   (significativo a 1-3 meses en 2021-26). Es el *trade-off* de Cobb y de Carlomagno-Espasa: desagregar ayuda si se imponen
   restricciones comunes; si no, se suma ruido.
4. **La EEE gana a 1 mes.** Incorpora información de alta frecuencia y el nowcast debe cerrar esa brecha (§2.4).

### 1.4 Propuesta: el mejor modelo para proyectar el IPC en Chile

**Sistema de tres capas, con el modelo de bloques de Carlomagno como núcleo:**

| Horizonte | Herramienta | Por qué |
|:---|:---|:---|
| Mes en curso y siguiente | **Nowcast**: ENAP semanal y CNE (combustibles), scraping de supermercados (alimentos), ODEPA (frutas y verduras), calendario de regulados (electricidad, educación, transporte). Se compara contra EEE/EOF. | La información de precios ya ocurrida domina (backtest de combustibles: error de 0,1-1,3 pp vs {_f(R['rmse_comb_h1'], 1)} pp de RMSE del modelo de bloques a un mes). |
| 1 a 12 meses | **Modelo A**: 11 bloques SV/volátiles, ecuaciones ancladas con impulsores macro y tendencias comunes, combinadas por desempeño. En episodios de shock conviene cargar más peso a M3. | Es el mejor fuera de muestra y significativamente mejor que los agregados. |
| Más de 12 meses | Anclaje a la expectativa a 2 años y meta; contraste con el IPoM y con un modelo semiestructural o BVAR para escenarios. | Los errores de todos los modelos crecen con el horizonte y sus proyecciones convergen al ancla de expectativas; ahí pesan más el juicio y los escenarios. |
| Detalle y juicio | El Modelo A repartido en las 172 subclases con la dinámica relativa del **Modelo B**, en el Excel: incidencias, difusión y ajustes por producto (decretos, impuestos, separatas del INE). | Hace transparente qué hay detrás del número sin cambiar la proyección central. |

Recomendaciones prácticas:

- Reevaluar los pesos cada mes con los errores nuevos.
- Reportar el rango entre M1 (escenario bajo) y M3 (escenario alto).
- Aplicar ajustes discretos (tarifas, IVA, subsidios) en el mes en que rigen.

------------------------------------------------------------------------

## 2. Proyecciones de inflación 2026-2027

### 2.0 ¿Qué tipo de modelo son el A y el B?

**Ambos son modelos de corrección de error de ecuación única (ECM) con base autorregresiva y sin componente de media
móvil.** En la familia ARIMA, la ecuación más completa equivale a un ARIMAX(2,1,0): autorregresivo de orden 2, sobre la
variación mensual (una diferencia del log del índice) y con variables explicativas externas, más un término de corrección
de error.

**Modelo A (11 bloques).** Para cada bloque se modela su variación mensual $\\pi_t$ como desvío de un ancla $a_t$: la
expectativa de inflación a 2 años de la EEE, en términos mensuales, más la deriva histórica del bloque frente al IPC.

$$\\pi_t - a_t = \\underbrace{{\\sum_m s_m D_m}}_{{\\text{{estacionalidad}}}} + \\underbrace{{\\phi_1 y_{{t-1}} + \\phi_2 y_{{t-2}}}}_{{\\text{{AR(2)}}}} + \\underbrace{{\\beta' x_t}}_{{\\text{{rezagos de dólar, petróleo, FAO, salarios…}}}} + \\underbrace{{\\gamma\\,(\\ln I_i - \\ln T_{{-i}})_{{t-1}}}}_{{\\text{{corrección de error}}}} + \\varepsilon_t$$

donde $y_t = \\pi_t - a_t$. Se estiman cuatro versiones, de menos a más completas, y se combinan por su error fuera de
muestra:

| Versión | Qué incluye | Tipo de modelo |
|:---|:---|:---|
| M0 | Ancla más estacionalidad determinística | Sin dinámica (benchmark "meta + estacionalidad") |
| M1 | M0 más dos rezagos propios | AR(2) estacional, equivalente a un ARIMA(2,1,0) sobre el log del índice |
| M2 | M1 más rezagos de variables macro | ARDL (un ARX) |
| M3 | M2 más el término de corrección de error | ECM de ecuación única (Carlomagno-Espasa) |

**El aporte de Carlomagno-Espasa es el término de corrección de error, no la parte AR.**

1. Para cada par de bloques se testea (ADF) si su precio relativo es estacionario, es decir, si comparten tendencia.
2. Si un bloque la comparte, su ecuación incluye el desvío de su índice frente a esa tendencia común, $T_{{-i}}$, en el
   mes anterior.
3. Con $\\hat\\gamma<0$ el término corrige: si el precio relativo se aleja, lo empuja de vuelta. Si la estimación da
   $\\hat\\gamma \\geq 0$, el término no se usa.

En sus trabajos, cada desagregado se modela con una ecuación univariada en diferencias (tipo ARIMA) más esa restricción.
Las variables macro de M2/M3 y el anclaje a expectativas son agregados de este ejercicio. La electricidad no se estima: sigue
una regla de indexación semestral de las tarifas reguladas.

**Modelo B (172 subclases).** Es la versión más simple de la misma ecuación, sin variables macro:

$$\\pi_{{s,t}} - a_{{s,t}} = \\sum_m s_m D_m + \\phi\\,(\\pi_{{s,t-1}} - a_{{s,t-1}}) + \\gamma\\, z_{{s,t-1}} + \\varepsilon_{{s,t}}$$

- **Ancla:** la deriva de cada subclase se reduce a la mitad para no extrapolar movimientos puntuales.
- **Parte AR:** es un AR(1), con $\\phi$ acotado a ±0,8 para que la proyección no explote.
- **Corrección de error:** $z_s$ es el desvío de la subclase frente a su bloque. Se incluye solo cuando el ADF acepta que
  comparten tendencia y $\\hat\\gamma<0$, lo que ocurre en **{ecm_b}** de las 172 subclases.

**¿Por qué no hay parte MA?**

- Todo se estima por mínimos cuadrados ecuación por ecuación, lo que es rápido y estable para cientos de series. Un término
  MA obligaría a estimar por máxima verosimilitud.
- Con uno o dos rezagos AR la dinámica de corto plazo queda bien capturada.
- La mejora de precisión no vino de la dinámica ARMA sino de la corrección de error. En la evaluación fuera de muestra de
  2021-2026, M3 tuvo un error a 3 meses de {_f(val(rr, 'A: M3 ECM tc', 3, 'rmse_12m'), 2)} pp en la inflación a 12 meses,
  contra {_f(val(rr, 'A: M1 AR est', 3, 'rmse_12m'), 2)} pp del AR puro (M1). Ver §1.3.

### 2.1 Proyección central: Modelo C (Carlomagno y Torres, 2020) con nowcast de combustibles

La proyección central replica, con los datos disponibles, la metodología de la minuta del Banco Central **"Uso de modelos
econométricos para la proyección de inflación en el Banco Central de Chile"** (Carlomagno y Torres, 2020):

1. **Ecuación única por serie** (ecuación 1 de la minuta, estrategia c) para las 54 series de su tabla 1 llevadas a la
   canasta 2023 (34 componentes, 17 agregados y 3 de interés): rezagos propios (1-5, 12 y 13), dummies estacionales
   centradas, rezagos de los demás componentes (los 11 bloques; en las series que parten en 2018, solo IPC SV y
   volátiles) y de variables macro (Imacec, desempleo, remuneraciones, dólar, WTI, Brent y FAO).
2. **Predicción directa multi-período:** un modelo distinto para cada horizonte, con todos los rezagos de al menos h
   meses; así no hay que proyectar las variables macro.
3. **Selección de lo general a lo específico** (aproximación de Autometrics, al 1%) y **saturación de impulsos**
   simplificada para los datos atípicos.
4. **Proyección directa de los agregados** (Hendry y Hubrich): cada agregado tiene su propia ecuación con los rezagos de
   los componentes; los componentes se cuadran con el IPC SAE y los alimentos directos (la energía no se cuadra).
5. **Nowcast de combustibles** de {mes_txt(T + 1)} a {mes_txt(ENAP_HASTA)} (ENAP y techo legal; parafina con la regla del
   INE): gasolina, diésel y parafina quedan en el nowcast.

**Paso a subclases (Excel).** Cada subclase toma la variación de su componente: hoja `Bloques` (componentes, editables)
→ `Proy_mm Modelo` (fórmulas) + `Proy_mm Juicio` (ajustes por subclase) = `Proy_mm`. Con el juicio en cero, `Proy_mm`,
`Indices` y `Agregados` de `Base_Proyecciones_IPC.xlsx` muestran los mismos números que este reporte.

![]({figs['ipc']})

{tab_anual('C', principales)}

<details><summary>Variación mensual proyectada</summary>

{tab_mm('C', a_mm_cols + ['IPC SAE (INE)'])}

</details>

![]({figs['agregados']})

**Aporte de cada bloque:**

![]({figs['incid']})

{t_binc}

**Modelo A (referencia), escenarios por ecuación** (sin combinar):

{t_esc}

**Subclases que más aportan a la inflación de diciembre de 2026:**

{t_top}

**Las que más restan:**

{t_bot}

![]({figs['difusion']})

### 2.2 Comparación con los modelos A y B y con el mercado

{t_comp}

**Lectura.**

- **Central contra los modelos alternativos.** Para dic-27, el Modelo C da {_f(g('C', 'IPC', 'dic-27 (12m)'))}%, el A
  {_f(g('A', 'IPC', 'dic-27 (12m)'))}% y el B {_f(g('B', 'IPC', 'dic-27 (12m)'))}%. El C no tiene ancla de expectativas: sus
  proyecciones convergen a la media de la muestra (desde 2005), como advierte la minuta; el A traspasa más el dólar y el
  petróleo con anclaje a expectativas; el B converge más rápido al ancla.
- **Contra el mercado.** EEE para dic-27: {_f(eee27)}%. La compensación swap a 1 año ({_f(swap1, 2)}% al {swap1_f}) se
  compara con la inflación a 12 meses de {mes_txt(T + 13)}: C {_f(R['a12_C']['IPC'][T + 13]) if T + 13 in R['a12_C'].index else '–'}%,
  A {_f(R['a12_A']['IPC'][T + 13]) if T + 13 in R['a12_A'].index else '–'}%.

### 2.3 Nowcast de combustibles

**Validación con el IPC de octubre** (pronóstico hecho con la información a septiembre):

| | Proyección para oct-26 (m/m) |
|:---|---:|
| Modelo A (bloques) | {_f(R['oct_modelo_A'], 2)}% |
| Modelo B (subclases) | {_f(R['oct_modelo_B'], 2)}% |
| EEE de octubre | {_f(m.loc['2026-10', 'eee_mm_mes'], 2)}% |
| **INE efectivo** | **{_f(oct_ef, 2)}%** |

En octubre el Modelo A subestimó los combustibles (2,0% vs 4,3%), que el nowcast de ENAP sí capturaba. Por eso la
proyección central los toma del nowcast. Además, el INE no movió la parafina pese al alza de ENAP, porque fuera de la
temporada de calefacción queda sin variación; esa regla ya está incorporada.

{t_bt}

**Combustibles, {mes_txt(T + 1)} a {mes_txt(ENAP_HASTA)}.** El precio diario a público se reconstruye con los informes
de ENAP (ancla CNE) y se promedia por mes. Los informes de noviembre fueron:

- **12-nov:** +38,7 pesos/l en bencinas y +41,9 en diésel.
- **19-nov:** con la Ley 21.857, −38,7 en bencinas y −141,9 en diésel.
- **26-nov:** sin cambio.

La ley fija un techo hasta el 7-abr-2027: las bencinas no pueden superar su precio del 5-nov y el diésel, ese valor menos
100 pesos. Con el petróleo alto el techo es vinculante, así que los precios quedan planos hasta abril. Desde abril vuelve
el MEPCO y los combustibles se proyectan con el Modelo A.

![]({figs['enap']})

{t_nc}

**Efecto del nowcast en la proyección central:**

{t_imp}

Los precios de supermercados (hoja `Supermercados`) se siguen registrando como referencia, pero no entran en la
proyección central.

------------------------------------------------------------------------

## 3. Propuesta: Excel autocontenido

`proyeccion_ipc/Outputs/Base_Proyecciones_IPC.xlsx`. Tiene las hojas de datos de `Base_IPC.xlsx` (la base de la
Minuta IPC, que no lleva proyecciones) y las de la proyección central (Modelo C). Los modelos A y B, y la
especificación del C, están en `Proyeccion_IPC_completo.xlsx`. Contiene todos los datos y las fórmulas, de modo que no depende de
archivos externos ni de macros. Al editar un supuesto se recalculan los índices, los agregados, las incidencias, la difusión
y el resumen.

{t_excel}

**Flujo de cálculo:**

```
Matriz (283 productos, pesos, 0/1 por agregado)
   └─► Subclases: peso = SUMIF ; participación en agregado = SUMIFS / peso
Nowcast_ENAP: informes + escenario ─► precio diario (SUMIFS) ─► promedio mensual (AVERAGEIFS) ─► % m/m
   └─► Proy_mm Modelo (gasolina y diésel hasta mar-27) ; resto = componente del Modelo C (hoja Bloques)
Proy_mm = Proy_mm Modelo + Proy_mm Juicio (ajustes por subclase)
Indices: historia INE │ proyección = índice(t−1) × (1 + Proy_mm/100)
   ├─► Var_mm_subclases ─► Difusion (COUNTIF > 0) vs rango histórico
   └─► Agregados (SUMPRODUCT peso × participación × índice) ─► Var_mm, Var_12m, Incidencias ─► Resumen
```

**Convenciones:** amarillo = supuesto editable; verde = celda enlazada al nowcast; gris = mes proyectado; azul =
encabezado.

**Verificación:** el libro se recalculó con LibreOffice sin errores de fórmula. Los agregados coinciden con la proyección
central de Python (Modelo C), y las incidencias suman exactamente la inflación del IPC.

**Para actualizar:** correr `python proyeccion_ipc.py`. Cada mes pega en `Base_Proyecciones_IPC.xlsx` solo `Velocidad`,
`Resumen_Proyecciones`, `Proy_mm`, `Proy_mm Modelo`, `Bloques`, `Nowcast_ENAP`, `Supermercados` y `Macro_BDE`, y escribe
los meses publicados de `Indices` y `Productos`; `Proy_mm Juicio` no se reemplaza (se conservan los ajustes). Para un
escenario propio, editar un componente en `Bloques`, una subclase en `Proy_mm Juicio` (por ejemplo, un alza de tarifas
eléctricas en enero) o las filas de escenario de Nowcast_ENAP.

------------------------------------------------------------------------

## 4. Propuesta: script Python autocontenido

`proyeccion_ipc/Code/proyeccion_ipc.py` es un solo archivo, con la misma estructura de carpetas que las minutas
(rutas relativas al script, sirve en cualquier computador y con F5 en Spyder):

| Carpeta | Contenido |
|:---|:---|
| `Code/` | `proyeccion_ipc.py` |
| `Inputs/` | Insumos fijos: `IPC_2023_Automatizado_v2.xlsx`, `matriz_productos.csv`, `difusion_historica.csv` y `Apuntes_IPC_Chile.html` (plantilla del reporte). |
| `Inputs/INE/`, `Inputs/BDE/` | Descargas del INE y de la BDE; se reemplazan en cada corrida. |
| `Outputs/` | Este HTML, `Proyeccion_IPC_completo.xlsx` (libro completo con evaluación y tests) y `tablas/` (CSV). |

| Sección del script | Qué hace |
|:---|:---|
| 0. Parámetros | Series BDE, archivos INE, informes de ENAP con sus fuentes, anclas, escenarios, bloques y agregados. Todo está en el propio archivo. |
| 1. Descargas | BDE con el token del BCCh (`BDE_TOKEN` o `BCCH_API_token`, o llavero `estudios_santander`; si no, usuario y clave en `BCCH_USER`/`BCCH_PASS`) y API de archivos del INE (IPC por producto, serie referencial 2023, analíticos). |
| 2. Base | Panel de productos y subclases 2018-2026, bloques 1998-2026, agregados, macro y difusión. Valida contra el INE. |
| 3. Nowcast | Precio diario de combustibles desde ENAP, backtest, escenarios y regla de la parafina. |
| 4. Modelo A | Bloques Carlomagno: tendencias comunes, M0-M3, combinación y evaluación recursiva. |
| 5. Modelo B | 172 subclases con anclaje, AR acotado y ECM de tendencia común. |
| 6. Evaluación | RMSE por horizonte y Diebold-Mariano en orígenes comunes, con benchmarks y EEE. |
| 7-9. Salidas | CSV, Excel con fórmulas y este reporte HTML. |

```bash
cd proyeccion_ipc/Code
python proyeccion_ipc.py                 # descarga + modelos + Excel + reporte (~2 min con descargas)
python proyeccion_ipc.py --sin-descarga  # reusa Inputs/INE e Inputs/BDE (~30 s)
```

La credencial del BCCh se guarda una vez por computador y nunca se escribe en el script. En Mac, desde la consola de
Spyder: `import keyring, getpass; keyring.set_password('estudios_santander', 'BDE_TOKEN', getpass.getpass('Token BCCh: '))`.
En Windows: `setx BDE_TOKEN "tu_token"`.

------------------------------------------------------------------------

## Anexo: validación de la base

{t_val}

------------------------------------------------------------------------

## Bibliografía y fuentes

- Carlomagno, G., Fornero, J. y Sansone, A. (2021). *Toward a general framework for constructing and evaluating core
  inflation measures*. Documento de Trabajo BCCh N°913.
- Carlomagno, G. y Espasa, A. (2015). *Forecasting a large set of disaggregates with common trends and outliers*. UC3M.
  (<a href="https://e-archivo.uc3m.es/entities/publication/18b7092c-659f-4284-8f86-6e40c06e70e4/full">e-Archivo</a>)
- Carlomagno, G. y Espasa, A. (2021). *Discovering specific common trends in a large set of disaggregates*.
  (<a href="https://cinve.org.uy/discovering-specific-common-trends-in-a-large-set-of-disaggregates-statistical-procedures-their-properties-and-an-empirical-application">CINVE</a>)
- Cobb, M. (2009). *Forecasting Chilean Inflation From Disaggregate Components*. Documento de Trabajo BCCh N°545.
  (<a href="https://www.bcentral.cl/en/content/-/detalle/documento-de-trabajo-n-545">BCCh</a>)
- Pincheira, P. y Rubio, H. *The low predictive power of simple Phillips curves in Chile*. Documento de Trabajo BCCh N°559.
- Diebold, F. y Mariano, R. (1995). Comparing Predictive Accuracy. *JBES*, 13(3).
- INE. IPC base anual 2023=100, cuadros estadísticos (www.ine.gob.cl). Banco Central de Chile, BDE y EEE.
- ENAP, informes semanales de precios (vía prensa, una URL por fecha en el script). Ley 21.857 (techo a los combustibles
  hasta abril de 2027): <a href="{ENAP_FUENTES_ESCENARIO[0]}">Diario Concepción</a> y
  <a href="{ENAP_FUENTES_ESCENARIO[1]}">La Tercera</a>.
"""
    cuerpo = subprocess.run([buscar_pandoc(), "-f", "markdown+tex_math_dollars", "-t", "html", "--mathjax", "--section-divs"],
                            input=md, capture_output=True, text=True, check=True).stdout
    plantilla = (INPUTS / "Apuntes_IPC_Chile.html").read_text(encoding="utf-8")
    ini = plantilla.find('<div class="container-fluid main-container">')
    fin = plantilla.find("\n<script>\n\n// add bootstrap table styles")
    cab = plantilla[:ini].replace("<title>Apuntes_IPC_Chile</title>", "<title>IPC Chile modelos</title>")
    cab = cab.replace("</head>", "<style>details{margin:0 0 1em} summary{cursor:pointer;color:#2a78d6} table{font-size:13px}"
                                 " .main-container{max-width:1080px} img{display:block;margin:.5em auto 1.2em}</style></head>", 1)
    html = cab + '<div class="container-fluid main-container">\n<div id="header"></div>\n' + cuerpo + "\n</div>\n" + plantilla[fin:]
    open(destino, "w", encoding="utf-8").write(html)
    log(f"Reporte: {destino}")
    return destino


# ----------------------------------------------------------------------------------------------------
# Correr todo a través de Excel (cortafuego): Python abre el lanzador .xlsm oculto y corre su macro
# ----------------------------------------------------------------------------------------------------
NOMBRE_LANZADOR = "Lanzador_IPC.xlsm"      # libro con la macro minuta_ipc\Code\LanzadorIPC.bas (común con la minuta)


def _hay_internet():
    """¿Python puede descargar del INE? (si el cortafuego lo bloquea, se usa Excel)."""
    try:
        req = urllib.request.Request(INE_URLS["ipc_base2023.xlsx"], headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=20) as r:
            return r.read(2) == b"PK"
    except Exception:  # noqa: BLE001
        return False


RUTA_LANZADOR = Path("10_Bases y Analisis") / "Local"   # Lanzador_IPC.xlsm, común a todas las minutas


def _lanzador():
    """Lanzador_IPC.xlsm (común a todas las minutas; va en ...\\General\\10_Bases y Analisis\\Local): en la carpeta
    del proyecto o en cualquiera de sus carpetas superiores, en una carpeta hermana o, si no, en esa ruta dentro de
    la carpeta sincronizada de OneDrive/SharePoint (Santander Office 365)."""
    for c in (PROYECTO, *([_MINUTA] if _MINUTA else []), *PROYECTO.parents):
        if (c / NOMBRE_LANZADOR).is_file():
            return c / NOMBRE_LANZADOR
    hermano = next(iter(sorted(PROYECTO.parent.glob(f"*/{NOMBRE_LANZADOR}"))), None)
    if hermano is not None:
        return hermano
    casa = Path.home()
    for base in (casa, casa / "Library" / "CloudStorage"):
        if not base.is_dir():
            continue
        for raiz in sorted(base.iterdir()):
            if raiz.is_dir() and re.search(r"santander|onedrive|sharepoint", raiz.name, re.I):
                for c in (raiz / "Estudios - Documentos" / "General" / RUTA_LANZADOR, raiz / "General" / RUTA_LANZADOR,
                          raiz / RUTA_LANZADOR):
                    if (c / NOMBRE_LANZADOR).is_file():
                        return c / NOMBRE_LANZADOR
    return None


def correr_via_excel(argumentos=()):
    """Abre Lanzador_IPC.xlsm en un Excel oculto y corre su función EjecutarDesdePython: Excel descarga (INE, BDE y
    supermercados), llama a este script con --desde-macro y pega los resultados en Base_Proyecciones_IPC.xlsx.
    Requiere Windows, Excel y pywin32 (viene con Anaconda)."""
    lanz = _lanzador()
    if lanz is None:
        sys.exit(f"No encuentro {NOMBRE_LANZADOR}. "
                 "Debe estar en ...\\General\\10_Bases y Analisis\\Local (común a todas las minutas). Si no existe: libro "
                 "en blanco, importa minuta_ipc\\Code\\LanzadorIPC.bas (Alt+F11 > Archivo > Importar) y guárdalo ahí "
                 f"como {NOMBRE_LANZADOR}.")
    try:
        import win32com.client
    except ImportError:
        sys.exit("Falta pywin32 para manejar Excel desde Python (viene con Anaconda): pip install pywin32")
    log(f"Excel (oculto) con {lanz.name}: descargas, modelo y pegado en Base_Proyecciones_IPC.xlsx; tarda unos minutos…")
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    wb, res = None, ""
    try:
        wb = xl.Workbooks.Open(str(lanz), 0, True)          # sin actualizar vínculos, solo lectura
        res = xl.Run(f"'{lanz.name}'!EjecutarDesdePython", str(PROYECTO), sys.executable, Path(__file__).name,
                     " ".join(argumentos)) or ""
    finally:
        if wb is not None:
            wb.Close(False)
        xl.Quit()
    for linea in str(res).replace("\r", "").split("\n"):
        if linea.strip():
            log(f"  {linea}")
    log(f"Detalle de la corrida en {OUTPUTS / 'temporal' / 'log_macro.txt'}")
    if "Actualización terminada" not in str(res):
        sys.exit("La actualización a través de Excel no terminó bien (ver mensajes arriba).")


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0], formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--sin-descarga", action="store_true", help="usa los datos ya descargados")
    ap.add_argument("--sin-reporte", action="store_true", help="no genera el HTML")
    ap.add_argument("--solo-scraping", action="store_true",
                    help="solo toma la foto diaria de precios de supermercados (para correr todos los días)")
    ap.add_argument("--rehacer-base", action="store_true",
                    help="pega en Base_Proyecciones_IPC.xlsx todas las hojas (no solo las mensuales)")
    ap.add_argument("--crear-base-ipc", action="store_true",
                    help="una vez: deja Base_IPC.xlsx (minuta) sin proyecciones, con las hojas de datos y fórmulas "
                         "hasta 2027 (usa los datos ya descargados)")
    ap.add_argument("--via-excel", action="store_true",
                    help="cortafuego: Excel (oculto) descarga los datos y corre todo; ver Lanzador_IPC.xlsm")
    ap.add_argument("--desde-macro", action="store_true",
                    help="sin red: usa lo que descargó la macro de Excel y deja el libro de resultados en "
                         "Outputs\\temporal para que la macro lo pegue")
    args = ap.parse_args()
    if args.crear_base_ipc:
        args.sin_descarga = True
    OUTPUTS.mkdir(parents=True, exist_ok=True)
    if _MINUTA is None and not os.environ.get("BASE_IPC"):
        log(f"⚠️ No encontré la carpeta de la Minuta IPC (ni junto a esta ni en ...\\{RUTA_MINUTA}); se usa {BASE_IPC}. "
            "Define MINUTA_IPC_DIR con la ruta de la carpeta de la minuta si está en otro lugar.")
    else:
        log(f"Libro de trabajo: {BASE_PROY}; Base_IPC (minuta): {BASE_IPC}")
    escribir_manifiesto()
    if args.solo_scraping:
        scraping_supermercados()
        return
    if not (args.desde_macro or args.sin_descarga):
        if args.via_excel or (sys.platform == "win32" and _lanzador() and not _hay_internet()):
            if not args.via_excel:
                log("Python no tiene acceso a internet (cortafuego): se descarga a través de Excel.")
            return correr_via_excel((["--sin-reporte"] if args.sin_reporte else [])
                                    + (["--rehacer-base"] if args.rehacer_base else []))
    if args.desde_macro:
        if (D_BDE / "json").exists():
            descargar_bde(desde_json=True)
        supermercados_desde_html()
    elif not args.sin_descarga:
        descargar_bde()
        descargar_ine()
        scraping_supermercados()
    log("Construyendo la base…")
    base = Base()
    log(f"Último IPC: {base.T}; {base.prod_idx.shape[1]} productos, {base.sc_idx.shape[1]} subclases")
    fijos = nowcast_fijos_productos(base, ENAP_ESCENARIO_CENTRAL)
    A = ModeloBloques(base).correr(fijos)
    B = ModeloSubclases(base).correr(fijos)
    C = ModeloC(base).correr()                 # modelo principal (Carlomagno y Torres, 2020)
    R = resultados(base, A, B, C)
    guardar_csv(R)
    if args.crear_base_ipc:                    # una vez: Base_IPC sin proyecciones, con columnas hasta H_FIN
        construir_excel(R, destino=BASE_IPC_NUEVA, hojas=HOJAS_DATOS, base_ipc=True)
        actualizar_libro(BASE_IPC_NUEVA, BASE_IPC, borrar=SACAR_DE_BASE_IPC)
    hojas = hojas_a_pegar(args.rehacer_base)
    construir_excel(R, hojas=hojas)
    pegar = [(LIBRO_NUEVO, "hojas")]
    mensual = "Indices" not in hojas           # solo hojas mensuales: Indices y Productos se actualizan celda a celda
    if mensual:                                # meses publicados en Indices y Productos (celda a celda)
        pegar.append((preparar_celdas(base), "celdas"))
    propias = preparar_hojas_propias()
    if propias:
        pegar.append((propias, "hojas"))
    if args.desde_macro:                       # la macro de Excel pega en Base_Proyecciones_IPC.xlsx
        (OUTPUTS / "temporal" / "pegar.txt").write_text(
            "\n".join(f"{n.resolve()};{BASE_PROY.resolve()};{modo}" for n, modo in pegar), encoding="utf-8")
        log(f"Resultados en {LIBRO_NUEVO.parent}; la macro los pega en {BASE_PROY}")
    else:
        actualizar_libro(borrar=SACAR_DE_BASE_PROY)
        if mensual:
            actualizar_celdas()
        if propias:
            actualizar_libro(propias, BASE_PROY)
    try:
        construir_minuta_modelos(R)
    except Exception as e:  # noqa: BLE001 - la minuta no debe impedir el resto
        log(f"  ⚠️ No se generó la minuta de modelos ({type(e).__name__}: {e}).")
    if not args.sin_reporte:
        try:
            construir_reporte(R)
        except FileNotFoundError as e:
            log(f"  ⚠️ No se generó el reporte HTML ({e}). Usa --sin-reporte para omitirlo.")
    log("Listo.")

if __name__ == "__main__":
    main()
