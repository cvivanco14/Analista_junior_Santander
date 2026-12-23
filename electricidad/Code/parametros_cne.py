# -*- coding: utf-8 -*-
"""Parámetros oficiales del sistema de tarificación eléctrica (CNE), con su fuente.

Todo lo de este archivo es dato publicado, salvo lo que dice "supuesto" o "implícito". Se edita cuando la CNE publica
una nueva fijación (enero y julio); el Excel se regenera con proyeccion_electricidad.py.
"""
B = "https://www.cne.cl/wp-content/uploads/"
FUENTES = {
    "ITD27-1": ("Informe Técnico Definitivo PNP enero 2027, rectificado (Res. Ex. CNE 711, 10-dic-2026)",
                B + "2026/12/ITD-Precio-Nudo-Promedio-enero-2027-rectificado.pdf"),
    "ITD26-2": ("Informe Técnico Definitivo PNP julio 2026", B + "2026/06/2026.06-ITD-PNP-julio-2026.pdf"),
    "ITD26-1": ("Informe Técnico Definitivo PNP enero 2026", B + "2025/11/2025.11.21-ITD-PNP-enero-2026.pdf"),
    "ITD25-2": ("Informe Técnico Definitivo PNP julio 2025", B + "2025/05/Rex.-CNE-N234-2025-aprueba-ITD-PNP-2025-2.pdf"),
    "DS8T": ("Decreto 8T de 2026 (PNP vigente en el segundo semestre de 2026)", B + "2026/09/DS-8T-de-2026-PNP-2026-2.pdf"),
    "DS5T": ("Decreto 5T de 2024: fórmulas tarifarias de distribución (VAD 2020-2024)",
             B + "2025/08/Decreto-5T-2024-Toma-de-razon.pdf"),
    "RE737": ("Res. Ex. CNE 737-2026: índices para las tarifas de distribución de enero de 2027",
              B + "2026/12/Resolucion-Exenta-737-2026.pdf"),
    "RE719": ("Res. Ex. CNE 719-2026: cargos de transmisión, enero de 2027", B + "2026/12/Resolucion-Exenta-719-2026.pdf"),
    "RE662": ("Res. Ex. CNE 662-2026: cargo por servicio público 2027", B + "2026/11/REX-662-2026.pdf"),
    "LIC25": ("Informe Final de Licitaciones 2025: energía contratada por contrato y demanda (Excel de respaldo)",
              B + "2025/10/Informe-Final-de-Licitaciones-2025.zip"),
    "BASES2501": ("Bases definitivas licitación 2025/01 (Res. Ex. 221-2025): reparto por zona y distribuidora",
                  B + "2025/04/RE-N221_Aprueba-Bases-Definitivas-2025-01.pdf"),
    "ADJ2501": ("Revista Electricidad: adjudicación 2025/01 (US$ 64,499/MWh)",
                "https://www.revistaei.cl/cne-adjudica-licitacion-de-suministro-2025-01/"),
    "MOD2019": ("Modelo oficial de cálculo PNP de la CNE (julio 2019): ponderadores y bases por contrato",
                B + "2019/07/PARTE-3.zip"),
    "IDX": ("Índices de precios de combustibles de la CNE, noviembre 2026", B + "2026/12/2026_11-indices_web_cne.xlsx"),
    "BLS": ("CPI-U EE.UU. sin desestacionalizar, noviembre 2026", "https://www.bls.gov/news.release/cpi.t01.htm"),
    "STEO": ("EIA, Short-Term Energy Outlook de diciembre 2026 (según prensa)",
             "https://gsmglobalnews.com/article/d20261209-gap0442-eiasteo1.html"),
    "AGA": ("Henry Hub 2027 del STEO de diciembre 2026, según AGA",
            "https://www.aga.org/research-policy/resource-library/natural-gas-market-indicators-december-17-2026/"),
    "BDE": ("Base de Datos Estadísticos del Banco Central (dólar observado, IPC, EEE de diciembre 2026)",
            "https://si3.bcentral.cl/siete"),
    "REI": ("Revista Electricidad: efecto de la fijación de enero 2027 en las cuentas",
            "https://www.revistaei.cl/cuentas-de-electricidad-registraran-una-disminucion-promedio-de-44-en-13-regiones-a-"
            "partir-de-enero-de-2027/"),
}

# --- Fijación enero 2027 (ITD27-1) ---------------------------------------------------------------------------------
PUB = dict(cpi6=332.169, carbon6=133.41, brent6=95.61, hh6=3.07, tc=916.21, prom=97.958, tope=0.05, cue=-6.154,
           mpc=24.568, ar_resto=-4.721)
INDICES_PUB = {   # índices de 6 meses publicados por fijación: CPI, carbón, Brent, Henry Hub
    "2025-2": (315.755, 127.37, 76.26, 2.67), "2026-1": (321.125, 117.72, 70.30, 3.52),
    "2026-2": (324.50, 110.42, 65.61, 4.03), "2027-1": (332.169, 133.41, 95.61, 3.07)}

# --- Contratos (US$/MWh): P0, ponderadores (CPI, carbón, Brent, HH), bases (idem), costo sistémico fijo --------------
CONTRATOS = {
    "ENDESA": ("CHL 2010/01 Endesa (Enel Generación)", 90.95, (.70, .15, .15, 0), (218.576, 121.076, 81.68, 1), 0,
               127.752, "Único contrato vigente con Brent. Abastece solo a Enel Distribución y termina en dic-2027"),
    "ECL": ("SIC 2013/03_2 E-CL (Engie)", 109.48, (.665, .22, 0, .115), (237.908, 111.047, 1, 4.264), 0,
            139.651, "Hasta 2032 aprox."),
    "CAMP": ("SIC 2013/03_2 El Campesino", 110.985, (.62, 0, 0, .38), (237.908, 1, 1, 4.26), 0,
             126.467, "Hasta 2032 aprox."),
    "L2501": ("Licitación 2025/01 Enel Generación", 64.499, (.30, 0, 0, .70), (321.941, 1, 1, 3.295), 10.340,
              72.371, "2027-2030. 70% Henry Hub y 30% CPI; costo sistémico de 10,34 US$/MWh (se mantiene fijo)"),
    "L2301": ("Licitación 2023/01 Enel Generación", 56.679, (1, 0, 0, 0), (307.45, 1, 1, 1), 10.340,
              71.576, "1.500 GWh en 2027 y 3.600 GWh desde 2028. 100% CPI"),
}
# Energía contratada (GWh): fila = distribuidora, columna = contrato (y resto indexado 100% a CPI). LIC25, BASES2501
GRUPOS = ["ENDESA", "ECL", "CAMP", "L2501", "L2301", "CPI"]
VOL = {
    2026: {"ENEL": (1485, 1743.4, 1383.4, 0, 0, 5910.2)},
    2027: {}, 2028: {}}     # 2027 y 2028 se cargan desde Inputs/volumenes_contratos.csv

POOLS = ["ENEL", "CGE", "CHILQUINTA", "SAESA", "FRONTEL", "RESTO", "SSMM"]
NOMBRE_POOL = {"ENEL": "Enel Distribución", "CGE": "CGE (incl. ex Conafe, Elecda, Eliqsa, Emelari, Emelat)",
               "CHILQUINTA": "Chilquinta", "SAESA": "Saesa", "FRONTEL": "Frontel",
               "RESTO": "Otras distribuidoras del SEN", "SSMM": "Sistemas medianos con precio sobre el tope (Aysén)"}
PNEP_PUB = {"ENEL": 105.342, "CGE": 94.938, "CHILQUINTA": 92.456, "SAESA": 101.082, "FRONTEL": 84.656,
            "RESTO": 88.509, "SSMM": 180.649}
AR_PUB = {"ENEL": -9.203, "CGE": -4.721, "CHILQUINTA": -4.721, "SAESA": -4.943, "FRONTEL": -4.721}
DEMANDA = {2027: {"ENEL": 9941.2, "CGE": 14006.1, "CHILQUINTA": 2527.8, "SAESA": 2094.8, "FRONTEL": 1370.8,
                  "RESTO": 2058.9, "SSMM": 169.0},
           2028: {"ENEL": 9887.1, "CGE": 14254.7, "CHILQUINTA": 2542.2, "SAESA": 2169.4, "FRONTEL": 1384.4,
                  "RESTO": 2118.0, "SSMM": 169.0}}

# --- Transmisión (RE719), $/kWh, Tx<25 kV; el cargo común suma nacional, dedicado, exenciones y SSCC ------------------
CTX_ZONAL = {"A": 8.315, "B": 20.569, "C": 22.571, "D": 6.104, "E": 15.988, "F": 20.699}
CTX_COMUN = 10.076

# --- Servicio público (RE662), $/kWh por tramo (desde kWh) ------------------------------------------------------------
CSP = [(0, 0.911), (350.0001, 1.875), (500.0001, 3.081), (1000.0001, 3.924), (5000.0001, 4.286)]
APORTE_FETR = [(0, 0), (200.0001, .2), (210.0001, .4), (220.0001, .6), (230.0001, .8), (240.0001, 1)]

# --- Distribución (DS5T, valores del año 2024; índices RE737) ---------------------------------------------------------
VAD = dict(ipc0=103.470, cpi0=257.346, d0=721.030, t0=.27, ipc_nov26_ine=152.32)
AREAS = {  # área típica: CDBT0, CFE0, IB1, OB1, AB1, IB2, OB2, AB2, PPAT, PEAT, PPBT, PEBT
    1: (6201.5, 435.6, .2022, .3497, .0355, .3058, .0635, .0433, 1.0164, 1.0161, 1.0503, 1.0563),
    3: (11803.6, 759.6, .1289, .4814, .0218, .2865, .0403, .0411, 1.0297, 1.0306, 1.1231, 1.1306),
    4: (10617.4, 643.3, .1203, .4497, .0207, .3063, .0585, .0445, 1.0267, 1.0274, 1.0821, 1.0897),
    5: (16827.1, 774.7, .1018, .4512, .0171, .2863, .1012, .0424, 1.0180, 1.0201, 1.0588, 1.0681),
    6: (34464.0, 817.3, .0905, .4179, .0147, .3229, .1087, .0453, 1.0317, 1.0362, 1.0905, 1.1004)}
DX = {     # distribuidora: área típica, beta, FACD (CDBT), FACP, FACF (CFE), NHUDB, NHUNB
    "ENEL": (1, .976, .994051, 1.019637, .972681, 418, 480),
    "CGE": (4, .986, 1.014287, 1.057370, .964091, 535, 435),
    "CHILQUINTA": (3, .987, 1.021688, 1.026783, .954581, 499, 457),
    "SAESA": (5, .995, .944683, .972358, .927972, 468, 407),
    "FRONTEL": (6, .997, .978166, 1.019953, .930870, 464, 462)}

# --- Comunas (ITD27-1, tablas 31 y 35; DS5T 7.7) ----------------------------------------------------------------------
# comuna, distribuidora, zona Tx, precio nudo $/kWh, AR $/kWh, RGL $/kWh, 7° trans. $/kWh, Pe con MPC $/kWh, Pp $/kW-mes,
# FETR residencial, FSTCD (CDBT)
COMUNAS = [
    ("Arica", "CGE", "A", 86.685, -4.325, 1.971, .672, 110.465, 10187.44, .1926, .9277),
    ("Iquique", "CGE", "A", 86.685, -4.325, 1.971, .672, 110.465, 10187.44, .1953, .9277),
    ("Antofagasta", "CGE", "A", 86.685, -4.325, -3.647, .628, 104.803, 10187.44, .1970, .9277),
    ("Copiapó", "CGE", "B", 86.685, -4.325, -7.376, .607, 102.098, 10315.35, .2029, .9277),
    ("La Serena", "CGE", "B", 87.031, -4.325, 2.004, .684, 111.910, 10356.14, .1941, .9277),
    ("Valparaíso", "CHILQUINTA", "C", 84.709, -4.325, 1.930, .658, 108.653, 10061.41, 0, 1.0),
    ("Santiago", "ENEL", "D", 96.515, -8.432, 2.109, .719, 116.451, 11402.05, .3016, .9863),
    ("Puente Alto", "CGE", "D", 90.031, -4.325, 2.052, .700, 113.971, 10586.95, .2286, .7978),
    ("Rancagua", "CGE", "E", 86.246, -4.325, 1.989, .679, 111.257, 10275.75, .1976, .9277),
    ("Talca", "CGE", "E", 86.246, -4.325, 1.989, .679, 111.257, 10275.75, .1976, .9277),
    ("Chillán", "CGE", "E", 86.246, -4.325, 1.989, .679, 111.257, 10275.75, 0, 1.4958),
    ("Concepción", "CGE", "E", 86.246, -4.325, 1.989, .679, 111.257, 10275.75, .1976, .9277),
    ("Angol", "FRONTEL", "E", 77.563, -4.325, 1.779, .607, 102.070, 9069.74, -.3498, .9522),
    ("Temuco", "CGE", "E", 86.246, -4.325, 1.989, .679, 111.257, 10275.75, 0, 1.4958),
    ("Valdivia", "SAESA", "F", 92.612, -4.529, 2.124, .724, 117.123, 9930.01, 0, .9220),
    ("Osorno", "SAESA", "F", 92.612, -4.529, 2.124, .724, 117.123, 9930.01, 0, .9898),
    ("Puerto Montt", "SAESA", "F", 92.612, -4.529, -3.929, .677, 111.023, 9930.01, 0, .9898),
]

# --- Tarifa de diciembre de 2026 en Santiago, para validar (DS8T; Res. Ex. 312-2026) ----------------------------------
DIC26 = dict(pe=126.869, pp=11059.00, fetr=.2431, ctx=7.242 + 9.976, t=.27)

# --- CPI-U EE.UU. mensual (BLS). Desde ago-2026; antes se usan los promedios publicados por la CNE --------------------
CPI_US = {"2026-08": 334.980, "2026-09": 336.940, "2026-10": 337.511, "2026-11": 336.040}
PESO_IPC_ELECTRICIDAD = .0220959      # canasta 2023, INE
INDICE_IPC_ELEC = 176.31              # suministro de electricidad, octubre 2026 (INE, 2023=100; Base_IPC.xlsx de la minuta)
VAR_ENE27 = -.044                     # cambio de las cuentas en enero de 2027, promedio de 13 regiones (Revista Electricidad)
