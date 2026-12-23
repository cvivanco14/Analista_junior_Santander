# -*- coding: utf-8 -*-
"""Arma Proyeccion_Tarifas_Electricas.xlsx: todo el sistema tarifario con fórmulas vivas (lo llama proyeccion_electricidad.py)."""
import csv
import datetime as dt
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

import parametros_cne as P

FUENTE = "Arial"
ROJO, GRIS, AZUL, VERDE = "EC0000", "595959", "0000FF", "008000"
AMARILLO = PatternFill("solid", fgColor="FFFF00")
CAB = PatternFill("solid", fgColor=ROJO)
SUB = PatternFill("solid", fgColor="F2F2F2")
LINEA = Border(bottom=Side(style="thin", color="BFBFBF"))
MESES = [dt.date(2026 + k // 12, k % 12 + 1, 1) for k in range(36)]        # ene-26 a dic-28
C0 = 4                                                                      # columna D = ene-26
COL = {m: L(C0 + k) for k, m in enumerate(MESES)}
ULT = L(C0 + 35)
P0 = 16                                                                     # columna P = ene-27
ABR = "ene feb mar abr may jun jul ago sep oct nov dic".split()
FIJ = ["Ene-Jun 2027", "Jul-Dic 2027", "Ene-Jun 2028", "Jul-Dic 2028"]
VENTANA = ["abr-26 a sep-26", "oct-26 a mar-27", "abr-27 a sep-27", "oct-27 a mar-28"]     # dólar que promedia cada fijación
FIJV = [f"{f}\n(TC {v})" for f, v in zip(FIJ, VENTANA)]
CORTAS = ["ENEL", "CGE", "CHILQUINTA", "SAESA", "FRONTEL"]


def pon(ws, celda, v, tipo="calc", fmt=None, negrita=False):
    c = ws[celda]
    c.value = v
    color = {"dato": AZUL, "supuesto": AZUL, "calc": "000000", "link": VERDE, "txt": "000000", "nota": GRIS,
             "blanco": "FFFFFF"}[tipo]
    c.font = Font(name=FUENTE, size=9 if tipo == "nota" else 10, color=color, bold=negrita, italic=tipo == "nota")
    if tipo == "supuesto":
        c.fill = AMARILLO
    if fmt:
        c.number_format = fmt
    return c


def titulo(ws, texto, sub=None):
    ws.sheet_view.showGridLines = False
    ws["A1"].value = texto
    ws["A1"].font = Font(name=FUENTE, size=14, bold=True, color=ROJO)
    if sub:
        pon(ws, "A2", sub, "nota")


def cabecera(ws, fila, textos, col=1, ancho_fijo=True):
    for k, t in enumerate(textos):
        c = ws.cell(fila, col + k, t)
        c.font = Font(name=FUENTE, size=10, bold=True, color="FFFFFF")
        c.fill = CAB
        c.alignment = Alignment(horizontal="left" if k == 0 and col == 1 else "center", vertical="center", wrap_text=True)


def seccion(ws, fila, texto, hasta=None):
    for j in range(1, (hasta or 8) + 1):
        ws.cell(fila, j).fill = SUB
    pon(ws, f"A{fila}", texto, "txt", negrita=True)


def anchos(ws, d):
    for k, v in d.items():
        ws.column_dimensions[k].width = v


def fuente(ws, celda, *claves):
    t = "Fuente: " + "; ".join(P.FUENTES[k][0] for k in claves)
    pon(ws, celda, t, "nota")
    if len(claves) == 1:
        ws[celda].hyperlink = P.FUENTES[claves[0]][1]


# ---------------------------------------------------------------------------------------------------------------------
def hoja_indices(wb, idx, tc_m, ipc_m):
    """Datos mensuales: índices CNE desde 2005 y sus promedios de 6 meses; elasticidades históricas al Brent."""
    ws = wb.create_sheet("Datos")
    titulo(ws, "Datos observados mensuales", "Índices de combustibles de la CNE; dólar observado e IPC del Banco Central. "
           "Los actualiza el script. El promedio de 6 meses es el que usan los contratos.")
    cabecera(ws, 4, ["Mes", "Diésel US$/m3", "Carbón US$/t", "Henry Hub US$/MMBtu", "Brent US$/bbl", "Dólar observado $",
                     "IPC 2023=100", "Carbón 6m", "Henry Hub 6m", "Brent 6m", "Δ12m ln carbón", "Δ12m ln Henry Hub",
                     "Δ12m ln Brent"])
    ws.row_dimensions[4].height = 42
    meses = sorted(idx)
    f0 = 5
    for k, m in enumerate(meses):
        r = f0 + k
        pon(ws, f"A{r}", m, "txt", "mmm-yy")
        for c, v in zip("BCDEFG", (*idx[m], tc_m.get(m), ipc_m.get(m))):
            if v is not None:
                pon(ws, f"{c}{r}", v, "dato", "#,##0.00")
        if k >= 5:
            for c, o in zip("HIJ", "CDE"):
                pon(ws, f"{c}{r}", f"=AVERAGE({o}{r-5}:{o}{r})", "calc", "#,##0.00")
        if k >= 17:
            for c, o in zip("KLM", "HIJ"):
                pon(ws, f"{c}{r}", f"=LN({o}{r}/{o}{r-12})", "calc", "0.000")
    ws.freeze_panes = "B5"
    anchos(ws, {"A": 10, **{c: 13 for c in "BCDEFGHIJKLM"}})
    return f0, f0 + len(meses) - 1, {m: f0 + k for k, m in enumerate(meses)}


def hoja_supuestos(wb, ini_e, fin_e, base):
    ws = wb.create_sheet("Supuestos")
    titulo(ws, "Supuestos del escenario base y traspasos", "Amarillo con letra azul = se puede editar. Lo demás son fórmulas o datos.")
    anchos(ws, {"A": 58, "B": 13, "C": 13, "D": 13, "E": 13, "F": 90})
    n = {}

    def fila(r, clave, texto, v, fmt, nota, tipo="supuesto"):
        pon(ws, f"A{r}", texto, "txt")
        pon(ws, f"B{r}", v, tipo, fmt)
        pon(ws, f"F{r}", nota, "nota")
        n[clave] = f"Supuestos!$B${r}"
    seccion(ws, 4, "1. Dólar (promedio mensual, $)", 6)
    fila(5, "tc_dic", "Diciembre 2026", base["tc_dic"], "#,##0.0", f"Promedio del dólar observado del 1 al {base['tc_dia']} de diciembre (BDE)")
    fila(6, "tc_2m", "Febrero 2027", base["tc_2m"], "#,##0", "Mediana EEE de diciembre 2026, dentro de 2 meses")
    fila(7, "tc_11m", "Noviembre 2027", base["tc_11m"], "#,##0", "Mediana EEE, dentro de 11 meses")
    fila(8, "tc_23m", "Noviembre 2028", base["tc_23m"], "#,##0", "Mediana EEE, dentro de 23 meses. Entre fechas se interpola en línea recta")
    seccion(ws, 10, "2. Brent (US$/bbl)", 6)
    fila(11, "br_1", "Primer trimestre 2027", 91.95, "0.00", "EIA, STEO de diciembre 2026")
    fila(12, "br_2", "Segundo trimestre 2027", 88.0, "0.00", "Interpolado: la EIA da 85 de promedio anual, 91,95 en el 1T y 76,94 en el 4T")
    fila(13, "br_3", "Tercer trimestre 2027", 83.1, "0.00", "Interpolado, igual que el anterior")
    fila(14, "br_4", "Cuarto trimestre 2027", 76.94, "0.00", "EIA, STEO de diciembre 2026")
    fila(15, "br_28", "Año 2028", 76.94, "0.00", "Supuesto propio: se mantiene el cuarto trimestre de 2027")
    seccion(ws, 17, "3. Otros índices de los contratos", 6)
    fila(18, "hh", "Henry Hub 2027-2028 (US$/MMBtu)", 2.91, "0.00", "STEO de diciembre 2026 para 2027, según AGA; 2028 se mantiene")
    fila(19, "carb", "Carbón térmico 7.000 kcal (US$/t)", f"=Datos!C{fin_e}", "0.00", "Supuesto propio: se mantiene el último dato de la CNE")
    fila(20, "cpi", "Inflación de EE.UU. (CPI), % anual", .025, "0.0%", "Supuesto propio")
    fila(21, "ipc27", "Inflación de Chile, dic-2027 a/a", .032, "0.0%", "Mediana EEE de diciembre 2026")
    fila(22, "ipc28", "Inflación de Chile, dic-2028 a/a", .03, "0.0%", "Mediana EEE a 23 meses")
    fila(23, "ipc_dic", "IPC de diciembre 2026, % m/m", 0, "0.0%", "Mediana EEE de diciembre 2026")
    seccion(ws, 25, "4. Traspaso indirecto de un shock (elasticidades)", 6)
    cabecera(ws, 26, ["Elasticidad", "Se usa", "Histórica", "R²", "", "Criterio"])
    pon(ws, "A27", "Carbón ante el Brent", "txt"); pon(ws, "A28", "Henry Hub ante el Brent", "txt")
    pon(ws, "A29", "CPI de EE.UU. ante el Brent", "txt"); pon(ws, "A30", "IPC de Chile ante el Brent", "txt")
    pon(ws, "A31", "IPC de Chile ante el dólar", "txt")
    for r, c, v, t in ((27, "K", .5, "La regresión da más, pero en el alza de 2026 (Brent 6m +46%, carbón +21%) la elasticidad fue 0,5"),
                       (28, "L", 0, "Cero: la relación histórica se rompió; en 2026 el Brent 6m subió 46% y Henry Hub bajó 24%. Para probar otra relación, cambia este valor"),
                       (29, None, .03, "Regresión propia 2005-2019 con la serie de CPI del modelo de la CNE: 0,030 (R² 0,70)"),
                       (30, None, .02, "Supuesto propio, sin estimar. Afecta la distribución y el cargo MPC"),
                       (31, None, .10, "Supuesto propio, sin estimar. Afecta la distribución y el cargo MPC")):
        pon(ws, f"B{r}", v, "supuesto", "0.00")
        if c:
            pon(ws, f"C{r}", f"=SLOPE(Datos!{c}{ini_e+17}:{c}{fin_e},Datos!M{ini_e+17}:M{fin_e})", "calc", "0.00")
            pon(ws, f"D{r}", f"=RSQ(Datos!{c}{ini_e+17}:{c}{fin_e},Datos!M{ini_e+17}:M{fin_e})", "calc", "0.00")
        elif r == 29:
            pon(ws, "C29", .030, "dato", "0.00"); pon(ws, "D29", .70, "dato", "0.00")
        pon(ws, f"F{r}", t, "nota")
    for k, r in zip(("e_carb", "e_hh", "e_cpi", "e_ipcb", "e_ipct"), range(27, 32)):
        n[k] = f"Supuestos!$B${r}"
    seccion(ws, 33, "5. Cargos que fija la autoridad en cada decreto", 6)
    cabecera(ws, 34, ["Cargo", *FIJ, "Criterio"])
    pon(ws, "A35", "Diferencias de facturación y otros ajustes (CUE), $/kWh", "txt")
    pon(ws, "B35", P.PUB["cue"], "dato", "0.000")
    for c in "CDE":
        pon(ws, f"{c}35", 0, "supuesto", "0.000")
    pon(ws, "F35", "Ene-27 publicado. Devuelve cobros en exceso; en las tres fijaciones anteriores fue positivo (hasta cerca de 5,5). Se supone cero: termina la devolución", "nota")
    pon(ws, "A36", "Cargo MPC fijado a mano, $/kWh (vacío = regla de la ley)", "txt")
    for c in "CDE":
        pon(ws, f"{c}36", None, "supuesto", "0.000")
    pon(ws, "F36", "Regla: 22 $/kWh de ene-2024 con IPC hasta 2027; desde 2028, 9 $/kWh más 5 $/kWh por nueva tecnología, con IPC", "nota")
    seccion(ws, 38, "6. Otros", 6)
    fila(39, "s_ctx", "Parte de la transmisión que se mueve con dólar y CPI", .30, "0%", "Supuesto propio: el informe no publica el ponderador agregado. El resto va con IPC")
    fila(40, "tax27", "Impuesto de primera categoría 2027 (fórmula del VAD)", .255, "0.0%", "Res. Ex. CNE 737-2026 (Ley 21.850)", "dato")
    fila(41, "tax28", "Impuesto de primera categoría 2028", .255, "0.0%", "Supuesto propio: se mantiene el de 2027; revisar cuando la CNE publique los índices de 2028")
    fila(42, "elec0", "Índice IPC de suministro de electricidad, último dato", P.INDICE_IPC_ELEC, "0.00", "INE, octubre 2026 (2023=100). Se supone igual hasta diciembre. Con él se calcula el peso actual del componente")
    fila(43, "ene27", "Cambio del componente en enero 2027", P.VAR_ENE27, "0.0%", "Baja promedio de las cuentas en 13 regiones, según Revista Electricidad. Igual en todos los escenarios")
    n["cue"] = 35; n["mpc"] = 36
    return n


def hoja_sendas(wb, n, filas_dato, tc_m, ipc_m, idx):
    ws = wb.create_sheet("Sendas")
    titulo(ws, "Sendas del escenario base", "Para usar tu propia senda, escribe en las filas amarillas: reemplazan al mes. "
           "Azul = dato observado; negro = proyección con los supuestos.")
    cabecera(ws, 4, ["Variable", "Unidad", "Fila"])
    for m, c in COL.items():
        x = ws[f"{c}4"]
        x.value = m; x.number_format = "mmm-yy"; x.fill = CAB
        x.font = Font(name=FUENTE, size=10, bold=True, color="FFFFFF"); x.alignment = Alignment(horizontal="center")
    R = {}
    ult_idx = max(idx)
    variables = [("tc", "Dólar observado", "$ por US$", "#,##0.0"), ("brent", "Brent", "US$/bbl", "0.00"),
                 ("carb", "Carbón térmico", "US$/t", "0.00"), ("hh", "Henry Hub", "US$/MMBtu", "0.00"),
                 ("cpi", "CPI EE.UU.", "1982-84=100", "0.00"), ("ipc", "IPC Chile", "2023=100", "0.00")]
    for k, (v, nom, uni, fmt) in enumerate(variables):
        r = 5 + 4 * k
        pon(ws, f"A{r}", nom, "txt", negrita=True)
        for i, t in enumerate(("Base", "Tu senda (opcional)", "Se usa")):
            pon(ws, f"B{r+i}", uni, "nota"); pon(ws, f"C{r+i}", t, "txt")
        R[v] = r + 2
        for j, m in enumerate(MESES):
            c, prev = COL[m], L(C0 + j - 1)
            obs = filas_dato.get(m)
            f, tipo = None, "calc"
            if v == "tc":
                if obs and tc_m.get(m): f, tipo = f"=Datos!F{obs}", "link"
                elif m == dt.date(2026, 12, 1): f, tipo = f"={n['tc_dic']}", "link"
                elif m <= dt.date(2027, 2, 1): f = f"={n['tc_dic']}+({n['tc_2m']}-{n['tc_dic']})*{j-11}/2"
                elif m <= dt.date(2027, 11, 1): f = f"={n['tc_2m']}+({n['tc_11m']}-{n['tc_2m']})*{j-13}/9"
                elif m <= dt.date(2028, 11, 1): f = f"={n['tc_11m']}+({n['tc_23m']}-{n['tc_11m']})*{j-22}/12"
                else: f = f"={prev}{r}"
            elif v in ("brent", "carb", "hh"):
                if obs: f, tipo = f"=Datos!{dict(brent='E', carb='C', hh='D')[v]}{obs}", "link"
                elif v == "brent":
                    f, tipo = (f"=AVERAGE({prev}{r},{n['br_1']})", "calc") if m.year == 2026 else \
                        (f"={n['br_28'] if m.year == 2028 else n['br_%d' % ((m.month - 1) // 3 + 1)]}", "link")
                else: f, tipo = f"={n[v]}", "link"
            elif v == "cpi":
                k_ = m.strftime("%Y-%m")
                if k_ in P.CPI_US: f, tipo = P.CPI_US[k_], "dato"
                elif m > dt.date(2026, 11, 1): f = f"={prev}{r}*(1+{n['cpi']})^(1/12)"
            else:
                if obs and ipc_m.get(m): f, tipo = f"=Datos!G{obs}", "link"
                elif m == dt.date(2026, 12, 1): f = f"={prev}{r}*(1+{n['ipc_dic']})"
                else: f = f"={prev}{r}*(1+{n['ipc27'] if m.year == 2027 else n['ipc28']})^(1/12)"
            if f is not None:
                pon(ws, f"{c}{r}", f, tipo, fmt)
                pon(ws, f"{c}{r+2}", f'=IF({c}{r+1}="",{c}{r},{c}{r+1})', "calc", fmt, True)
            if m.year >= 2027 or (m == dt.date(2026, 12, 1)):
                pon(ws, f"{c}{r+1}", None, "supuesto", fmt)
    ws.freeze_panes = "D5"
    anchos(ws, {"A": 17, "B": 13, "C": 19, **{c: 9.5 for c in COL.values()}})
    pon(ws, "A30", "CPI: datos de la BLS desde agosto de 2026; los meses anteriores no se usan (la fijación de enero de 2027 toma el promedio publicado por la CNE).", "nota")
    return R


def hoja_contratos(wb, vol):
    ws = wb.create_sheet("Contratos")
    titulo(ws, "Generación: contratos de suministro de las distribuidoras",
           "Precio = precio base × Σ ponderador × (índice de 6 meses / índice base) + costo sistémico")
    cabecera(ws, 4, ["Contrato", "Precio base US$/MWh", "Pond. CPI", "Pond. carbón", "Pond. Brent", "Pond. Henry Hub",
                     "Base CPI", "Base carbón", "Base Brent", "Base Henry Hub", "Costo sistémico US$/MWh", "Suma ponderadores",
                     "Nota"])
    ws.row_dimensions[4].height = 42
    f = {}
    for k, g in enumerate(P.GRUPOS[:5]):
        r = 5 + k; f[g] = r
        nom, p0, w, b, cs, pub, nota = P.CONTRATOS[g]
        pon(ws, f"A{r}", nom, "txt"); pon(ws, f"B{r}", p0, "dato", "0.000")
        for c, x in zip("CDEF", w): pon(ws, f"{c}{r}", x, "dato", "0.0%;-0.0%;-")
        for c, x, u in zip("GHIJ", b, w): pon(ws, f"{c}{r}", x if u else 1, "dato", "0.000")
        pon(ws, f"K{r}", cs, "dato", "0.000;-0.000;-"); pon(ws, f"L{r}", f"=SUM(C{r}:F{r})", "calc", "0%")
        pon(ws, f"M{r}", nota, "nota")
    pon(ws, "A10", "Resto de los contratos (licitaciones 2013, 2015, 2017, 2021 y 2022)", "txt")
    pon(ws, "C10", 1, "dato", "0.0%"); pon(ws, "M10", "100% CPI. Su precio medio se deduce por distribuidora en la tabla de abajo", "nota")
    fuente(ws, "A11", "MOD2019", "BASES2501", "ADJ2501", "ITD27-1")
    pon(ws, "A12", "Bases de 2023/01 y 2025/01: promedios de 6 meses que reproducen el precio publicado; Henry Hub coincide con el promedio mar-ago 2025 de la CNE.", "nota")

    seccion(ws, 14, "Energía contratada por distribuidora (GWh)", 13)
    V, E, PUBF = {}, {}, {}
    for i, y in enumerate((2027, 2028)):
        r0 = 15 + i * 10
        cabecera(ws, r0, [f"Año {y}", "Endesa 2010", "E-CL", "El Campesino", "2025/01", "2023/01", "Resto CPI", "Total",
                          "Expuesto a Brent", "Expuesto a carbón", "Expuesto a Henry Hub", "Demanda GWh"])
        ws.row_dimensions[r0].height = 30
        for k, p in enumerate(P.POOLS):
            r = r0 + 1 + k
            V[y, p] = r
            pon(ws, f"A{r}", P.NOMBRE_POOL[p], "txt")
            if p != "SSMM":
                for c, x in zip("BCDEFG", vol[y, p]): pon(ws, f"{c}{r}", x, "dato", "#,##0;-#,##0;-")
                pon(ws, f"H{r}", f"=SUM(B{r}:G{r})", "calc", "#,##0")
                for c, w in zip("IJK", "EDF"):
                    pon(ws, f"{c}{r}", f"=(B{r}*{w}5+C{r}*{w}6+D{r}*{w}7+E{r}*{w}8+F{r}*{w}9)/H{r}", "calc", "0.0%;-0.0%;-")
            pon(ws, f"L{r}", P.DEMANDA[y][p], "dato", "#,##0")
    fuente(ws, "A33", "LIC25", "BASES2501")
    pon(ws, "A34", "La licitación 2025/01 (3.360 GWh al año) se reparte con los porcentajes de las bases; las bases licitaban 1.680 GWh y la adjudicación informada fue el doble. "
        "Aysén: 169 GWh deducidos del precio promedio publicado.", "nota")
    pon(ws, "A35", "Dentro de la licitación 2013/03-2, E-CL pesa 42,2% y El Campesino 33,5% (modelo CNE de 2019).", "nota")

    seccion(ws, 37, "Calibración a la fijación de enero de 2027 (US$/MWh)", 13)
    cabecera(ws, 38, ["Distribuidora", "Precio medio publicado", "Aporte contratos con fórmula", "Precio deducido del resto CPI"])
    ws.row_dimensions[38].height = 42
    CAL = {}
    for k, p in enumerate(P.POOLS):
        r = 39 + k; CAL[p] = r
        pon(ws, f"A{r}", P.NOMBRE_POOL[p], "txt"); pon(ws, f"B{r}", P.PNEP_PUB[p], "dato", "0.000")
        if p != "SSMM":
            v = V[2027, p]
            pon(ws, f"C{r}", f"=B{v}*Base!D33+C{v}*Base!D34+D{v}*Base!D35+E{v}*Base!D36+F{v}*Base!D37", "calc", "#,##0")
            pon(ws, f"D{r}", f"=(B{r}*H{v}-C{r})/G{v}", "calc", "0.000")
    fuente(ws, "A46", "ITD27-1")
    pon(ws, "A47", "'Otras distribuidoras': promedio ponderado por demanda de 17 empresas. Aysén se mantiene fijo en US$ (no se modela su costo de diésel).", "nota")
    anchos(ws, {"A": 60, **{c: 12.5 for c in "BCDEFGHIJKL"}, "M": 70})
    ws.freeze_panes = "B5"
    return f, V, CAL


def hoja_parametros(wb):
    ws = wb.create_sheet("Parametros")
    titulo(ws, "Parámetros oficiales de la tarifa", "Datos publicados. Se cambian en Code/parametros_cne.py con cada fijación.")
    anchos(ws, {"A": 36, **{L(j): 13 for j in range(2, 17)}})
    n = {}
    seccion(ws, 4, "Fijación de enero de 2027", 14)
    for k, (c, t, fmt) in enumerate((("cpi6", "CPI 6 meses", "0.000"), ("carbon6", "Carbón 6 meses", "0.00"),
                                     ("brent6", "Brent 6 meses", "0.00"), ("hh6", "Henry Hub 6 meses", "0.00"),
                                     ("tc", "Dólar de la fijación (abr-sep 2026)", "0.00"),
                                     ("prom", "Precio promedio del sistema, US$/MWh", "0.000"),
                                     ("tope", "Tope sobre el promedio (art. 157)", "0%"),
                                     ("mpc", "Cargo MPC (deuda por congelamiento), $/kWh", "0.000"))):
        pon(ws, f"A{5+k}", t, "txt"); pon(ws, f"B{5+k}", P.PUB[c], "dato", fmt); n[c] = f"Parametros!$B${5+k}"
    fuente(ws, "D5", "ITD27-1")
    seccion(ws, 14, "Transmisión y servicio público, $/kWh", 14)
    for k, (z, v) in enumerate(P.CTX_ZONAL.items()):
        pon(ws, f"A{15+k}", f"Transmisión zonal, sistema {z}", "txt"); pon(ws, f"B{15+k}", v, "dato", "0.000")
    pon(ws, "A21", "Nacional, dedicado, exenciones y servicios", "txt"); pon(ws, "B21", P.CTX_COMUN, "dato", "0.000")
    n["ctxcom"] = "Parametros!$B$21"
    fuente(ws, "D15", "RE719"); fuente(ws, "G22", "RE662")
    pon(ws, "D22", "Desde kWh", "txt", negrita=True); pon(ws, "E22", "$/kWh", "txt", negrita=True)
    for k, (a, b) in enumerate(P.CSP): pon(ws, f"D{23+k}", a, "dato", "#,##0"); pon(ws, f"E{23+k}", b, "dato", "0.000")
    pon(ws, "A22", "Aporte a equidad según consumo: desde kWh", "txt", negrita=True); pon(ws, "B22", "%", "txt", negrita=True)
    for k, (a, b) in enumerate(P.APORTE_FETR): pon(ws, f"A{23+k}", a, "dato", "#,##0"); pon(ws, f"B{23+k}", b, "dato", "0%")
    for r in range(23, 29): ws[f"A{r}"].alignment = Alignment(horizontal="right")
    seccion(ws, 30, "Distribución: índices base (octubre 2019)", 14)
    for k, (c, t, fmt) in enumerate((("ipc0", "IPC base (2018=100)", "0.000"), ("cpi0", "CPI base", "0.000"),
                                     ("d0", "Dólar base", "0.00"), ("t0", "Impuesto base", "0%"),
                                     ("ipc_nov26_ine", "IPC noviembre 2026 en base 2018 (CNE)", "0.00"))):
        pon(ws, f"A{31+k}", t, "txt"); pon(ws, f"B{31+k}", P.VAD[c], "dato", fmt); n[c] = f"Parametros!$B${31+k}"
    fuente(ws, "D31", "DS5T"); fuente(ws, "D35", "RE737")
    seccion(ws, 38, "Distribución por empresa (tarifa BT1a, valores 2024 del Decreto 5T)", 26)
    cab = ["Empresa", "Área típica", "Costo distr. CDBT0 $/kW-mes", "Cargo fijo base $", "IB1", "OB1", "AB1", "IB2", "OB2", "AB2",
           "PPAT", "PEAT", "PPBT", "PEBT", "β", "FACD", "FACP", "FACF", "NHUDB", "NHUNB"]
    cabecera(ws, 39, cab); ws.row_dimensions[39].height = 42
    DXF = {}
    for k, p in enumerate(CORTAS):
        r = 40 + k; DXF[p] = r
        at, *re = P.DX[p]; pon(ws, f"A{r}", P.NOMBRE_POOL[p].split(" (")[0], "txt"); pon(ws, f"B{r}", at, "dato", "0")
        for j, x in enumerate((*P.AREAS[at], *re)):
            pon(ws, f"{L(3+j)}{r}", x, "dato", "#,##0.0" if j < 2 else ("0" if j > 15 else "0.0000"))
    fuente(ws, "A45", "DS5T")
    pon(ws, "A46", "Los valores de distribución 2024-2028 siguen en trámite. Cuando salgan pueden cambiar el nivel y traer reliquidaciones.", "nota")
    seccion(ws, 48, "Comunas (fijación de enero de 2027)", 26)
    cabecera(ws, 49, ["Comuna", "Distribuidora", "Sistema Tx", "Precio nudo $/kWh", "Ajuste art. 157 y CUE $/kWh", "Reconoc. generación $/kWh",
                      "7° transitorio $/kWh", "Energía con MPC $/kWh", "Potencia $/kW-mes", "Equidad FETR", "Factor sectorial FSTCD",
                      "Factor de pérdidas Tx", "Peso en promedio"])
    ws.row_dimensions[49].height = 55
    CF = {}
    cuenta = {p: sum(1 for c in P.COMUNAS if c[1] == p) for p in CORTAS}
    for k, x in enumerate(P.COMUNAS):
        r = 50 + k; CF[x[0]] = r
        for j, v in enumerate(x):
            pon(ws, f"{L(1+j)}{r}", v, "txt" if j < 3 else "dato", {8: "#,##0.00", 9: "0.0000", 10: "0.0000"}.get(j, "0.000") if j > 2 else None)
        pon(ws, f"L{r}", f"=(H{r}-{n['mpc']}-F{r}-G{r})/(D{r}+E{r})", "calc", "0.0000")
        pon(ws, f"M{r}", f"=Contratos!L{16+P.POOLS.index(x[1])}/{cuenta[x[1]]}/SUM(Contratos!$L$16:$L$20)", "calc", "0.0%")
    fuente(ws, "A68", "ITD27-1", "DS5T")
    pon(ws, "A69", "Peso: demanda regulada 2027 de la distribuidora, repartida por igual entre sus comunas de la lista. Es una aproximación, no la ponderación del INE.", "nota")
    return n, DXF, CF


# ---------------------------------------------------------------------------------------------------------------------
def hoja_calculo(wb, nombre, titulo_, dB, dT, n, pn, R, CT, V, CAL, DXF, CF):
    """Una corrida completa del sistema tarifario con un shock de Brent (dB) y de dólar (dT)."""
    ws = wb.create_sheet(nombre)
    titulo(ws, titulo_, "Hoja de cálculo: no editar. Las palancas están en Panel, Supuestos y Sendas.")
    for r, t, v, fmt in ((3, "Shock al Brent", dB, "0.0%"), (4, "Shock al dólar promedio de cada fijación", dT, "0.0%"), (5, "Shock al Brent: desde", "=Panel!$C$7", "mmm-yy"),
                         (6, "Shock al Brent: hasta", "=Panel!$C$8", "mmm-yy")):
        pon(ws, f"A{r}", t, "txt"); pon(ws, f"D{r}", v, "link" if str(v).startswith("=") else "dato", fmt)
    cabecera(ws, 8, ["1. Índices mensuales", "", ""])
    for m, c in COL.items():
        x = ws[f"{c}8"]; x.value = m; x.number_format = "mmm-yy"; x.fill = CAB
        x.font = Font(name=FUENTE, size=10, bold=True, color="FFFFFF")
    for r, t in ((9, "Factor Brent"), (10, "Factor dólar"), (11, "Dólar, $"), (12, "Brent, US$/bbl"), (13, "Carbón, US$/t"),
                 (14, "Henry Hub, US$/MMBtu"), (15, "CPI EE.UU."), (16, "IPC Chile (2023=100)")):
        pon(ws, f"A{r}", t, "txt")
    ind = "Panel!$C$9"
    for m, c in COL.items():
        pon(ws, f"{c}9", f"=IF(AND({c}$8>=$D$5,{c}$8<=$D$6),1+$D$3,1)", "calc", "0.000")
        # El shock es sobre el promedio de la ventana: oct-dic 2026 ya pasó, así que ene-mar 2027 hace todo el ajuste
        a, l, z = (COL[dt.date(*x, 1)] for x in ((2026, 10), (2027, 1), (2027, 3)))
        f10 = 1 if m.year == 2026 else "=1+$D$4"
        if dt.date(2027, 1, 1) <= m <= dt.date(2027, 3, 1):
            f10 = f"=1+$D$4*SUM(Sendas!${a}${R['tc']}:${z}${R['tc']})/SUM(Sendas!${l}${R['tc']}:${z}${R['tc']})"
        pon(ws, f"{c}10", f10, "calc", "0.000")
        pon(ws, f"{c}11", f"=Sendas!{c}{R['tc']}*{c}10", "calc", "#,##0.0")
        pon(ws, f"{c}12", f"=Sendas!{c}{R['brent']}*{c}9", "calc", "0.00")
        pon(ws, f"{c}13", f"=Sendas!{c}{R['carb']}*{c}9^({n['e_carb']}*{ind})", "calc", "0.00")
        pon(ws, f"{c}14", f"=Sendas!{c}{R['hh']}*{c}9^({n['e_hh']}*{ind})", "calc", "0.00")
        if m >= dt.date(2026, 8, 1):
            pon(ws, f"{c}15", f"=Sendas!{c}{R['cpi']}*{c}9^({n['e_cpi']}*{ind})", "calc", "0.00")
        pon(ws, f"{c}16", f"=Sendas!{c}{R['ipc']}*{c}9^({n['e_ipcb']}*{ind})*{'1' if m.year == 2026 else '(1+$D$4)'}^({n['e_ipct']}*{ind})", "calc", "0.00")

    cabecera(ws, 20, ["2. Fijaciones semestrales", "", "", *FIJ])
    D = dt.date
    ven = [(D(2026, 2, 1), D(2026, 7, 1), D(2026, 4, 1), D(2026, 9, 1)), (D(2026, 8, 1), D(2027, 1, 1), D(2026, 10, 1), D(2027, 3, 1)),
           (D(2027, 2, 1), D(2027, 7, 1), D(2027, 4, 1), D(2027, 9, 1)), (D(2027, 8, 1), D(2028, 1, 1), D(2027, 10, 1), D(2028, 3, 1))]
    et = {21: "Vigencia desde", 22: "Índices: desde", 23: "Índices: hasta", 24: "Dólar: desde", 25: "Dólar: hasta", 26: "Año de contratos",
          27: "CPI 6 meses", 28: "Carbón 6 meses", 29: "Brent 6 meses", 30: "Henry Hub 6 meses", 31: "Dólar de la fijación, $",
          32: "Índice CPI (ene-27 = 1)", 33: "Precio Endesa 2010, US$/MWh", 34: "Precio E-CL", 35: "Precio El Campesino",
          36: "Precio 2025/01", 37: "Precio 2023/01", 45: "Precio promedio del sistema, US$/MWh", 46: "Tope (promedio + 5%)",
          47: "Recargo solidario, paso 1", 48: "Recargo solidario, paso 2", 54: "Ajustes CUE, $/kWh", 55: "Cargo MPC, $/kWh",
          56: "Servicio público, $/kWh", 63: "Factor potencia (ene-27 = 1)", 64: "Dólar promedio 12 meses, $ (gatillo MPC)",
          65: "Umbral del gatillo, $"}
    for r, t in et.items(): pon(ws, f"A{r}", t, "txt")
    for k, p in enumerate(P.POOLS): pon(ws, f"A{38+k}", f"Precio nudo {P.NOMBRE_POOL[p].split(' (')[0]}, US$/MWh", "txt")
    for k, p in enumerate(CORTAS): pon(ws, f"A{49+k}", f"Ajuste neto art. 157 {P.NOMBRE_POOL[p].split(' (')[0]}, US$/MWh", "txt")
    for k, z in enumerate("ABCDEF"): pon(ws, f"A{57+k}", f"Transmisión sistema {z}, $/kWh", "txt")
    M8 = f"$D$8:${ULT}$8"
    prom = lambda fila, a, b: f"AVERAGEIFS($D${fila}:${ULT}${fila},{M8},\">=\"&{a},{M8},\"<=\"&{b})"  # noqa: E731
    mes = lambda fila, f: f"SUMIFS($D${fila}:${ULT}${fila},{M8},{f})"                                # noqa: E731
    for j, c in enumerate("DEFG"):
        y = 2027 + j // 2
        pon(ws, f"{c}21", D(y, 1 + 6 * (j % 2), 1), "dato", "mmm-yy")
        for i, r in enumerate((22, 23, 24, 25)): pon(ws, f"{c}{r}", ven[j][i], "dato", "mmm-yy")
        pon(ws, f"{c}26", str(y), "txt"); ws[f"{c}26"].alignment = Alignment(horizontal="right")
        for r, fila, pub in ((27, 15, "cpi6"), (28, 13, "carbon6"), (29, 12, "brent6"), (30, 14, "hh6"), (31, 11, "tc")):
            ab = (f"{c}$22", f"{c}$23") if r < 31 else (f"{c}$24", f"{c}$25")
            if j == 0: pon(ws, f"{c}{r}", f"={pn[pub]}", "link", "#,##0.00")
            else: pon(ws, f"{c}{r}", "=" + prom(fila, *ab), "calc", "#,##0.00")
        pon(ws, f"{c}32", f"={c}27/$D$27", "calc", "0.0000")
        for g, r in zip(P.GRUPOS, range(33, 38)):
            q = CT[g]
            pon(ws, f"{c}{r}", f"=Contratos!$B${q}*(Contratos!$C${q}*{c}$27/Contratos!$G${q}+Contratos!$D${q}*{c}$28/Contratos!$H${q}"
                f"+Contratos!$E${q}*{c}$29/Contratos!$I${q}+Contratos!$F${q}*{c}$30/Contratos!$J${q})+Contratos!$K${q}", "calc", "0.000")
        for k, p in enumerate(P.POOLS):
            r, v = 38 + k, V[y, p]
            if p == "SSMM": pon(ws, f"{c}{r}", f"=Contratos!$B${CAL[p]}", "link", "0.000")
            else:
                pon(ws, f"{c}{r}", f"=(Contratos!$B${v}*{c}$33+Contratos!$C${v}*{c}$34+Contratos!$D${v}*{c}$35+Contratos!$E${v}*{c}$36"
                    f"+Contratos!$F${v}*{c}$37+Contratos!$G${v}*Contratos!$D${CAL[p]}*{c}$32)/Contratos!$H${v}", "calc", "0.000")
        e = f"Contratos!$L${V[y,'ENEL']}:$L${V[y,'SSMM']}"
        pp = f"{c}$38:{c}$44"
        pon(ws, f"{c}45", f"=SUMPRODUCT({pp},{e})/SUM({e})", "calc", "0.000")
        pon(ws, f"{c}46", f"={c}45*(1+{pn['tope']})", "calc", "0.000")
        pon(ws, f"{c}47", f"=SUMPRODUCT(({pp}>{c}46)*({pp}-{c}46)*{e})/SUMPRODUCT(({pp}<={c}46)*{e})", "calc", "0.000")
        pon(ws, f"{c}48", f"=SUMPRODUCT(({pp}+{c}47>{c}46)*({pp}-{c}46)*{e})/SUMPRODUCT(({pp}+{c}47<={c}46)*{e})", "calc", "0.000")
        for k, p in enumerate(CORTAS):
            pon(ws, f"{c}{49+k}", f"=MIN({c}{38+k}+{c}$48,{c}$46)-{c}{38+k}", "calc", "0.000;-0.000;-")
        cs = "BCDE"[j]
        pon(ws, f"{c}54", f"=Supuestos!${cs}$35", "link", "0.000;-0.000;-")
        if j == 0: pon(ws, f"{c}55", f"={pn['mpc']}", "link", "0.000")
        else:
            man = f"Supuestos!${cs}$36"
            if j == 1: regla = f"{pn['mpc']}*{mes(16, 'DATE(2027,3,1)')}/{mes(16, 'DATE(2026,9,1)')}"
            elif j == 2: regla = f"9+5*{mes(16, 'DATE(2027,9,1)')}/{mes(16, 'DATE(2026,7,1)')}"
            else: regla = f"9*{mes(16, 'DATE(2028,3,1)')}/{mes(16, 'DATE(2028,1,1)')}+5*{mes(16, 'DATE(2028,3,1)')}/{mes(16, 'DATE(2026,7,1)')}"
            pon(ws, f"{c}55", f'=IF({man}="",{regla},{man})', "calc", "0.000")
        ipc_r = "1" if j == 0 else f"{mes(16, c + '$23')}/{mes(16, 'DATE(2026,7,1)')}"
        pon(ws, f"{c}56", f"=VLOOKUP(Panel!$C$12,Parametros!$D$23:$E$27,2,TRUE)" + ("" if j < 2 else f"*{mes(16, 'DATE(2027,9,1)')}/{mes(16, 'DATE(2026,9,1)')}"),
            "calc", "0.000")
        for k in range(6):
            pon(ws, f"{c}{57+k}", f"=(Parametros!$B${15+k}+{pn['ctxcom']})*((1-{n['s_ctx']})*{ipc_r}+{n['s_ctx']}*{c}$32*{c}$31/$D$31)", "calc", "0.000")
        pon(ws, f"{c}63", f"={c}32*{c}31/$D$31", "calc", "0.0000")
        a = [(D(2025, 10, 1), None), (D(2026, 4, 1), D(2027, 3, 1)), (D(2026, 10, 1), D(2027, 9, 1)), (D(2027, 4, 1), D(2028, 3, 1))][j]
        if j == 0: pon(ws, f"{c}64", 914.41, "dato", "#,##0.0")
        else: pon(ws, f"{c}64", "=" + prom(11, *(f"DATE({x.year},{x.month},1)" for x in a)), "calc", "#,##0.0")
        pon(ws, f"{c}65", "=874.67*1.1", "calc", "#,##0.0")

    cabecera(ws, 70, ["3. Cuenta mensual", "", ""])
    for m, c in COL.items():
        if m.year >= 2027:
            x = ws[f"{c}70"]; x.value = f"={c}8"; x.number_format = "mmm-yy"; x.fill = CAB
            x.font = Font(name=FUENTE, size=10, bold=True, color="FFFFFF")
    for r, t in ((71, "Fijación vigente (1 a 4)"), (72, "IPC / base (rezago 2 meses)"), (73, "CPI × dólar / base (rezago 2 meses)"),
                 (74, "Factor de impuesto")): pon(ws, f"A{r}", t, "txt")
    NC = len(P.COMUNAS)
    b = dict(pe=80, pot=100, dis=120, cf=140, cta=160)
    for k_, t in (("pe", "Energía al cliente antes de pérdidas de distribución, $/kWh"), ("pot", "Potencia, $/kWh"),
                  ("dis", "Distribución, $/kWh"), ("cf", "Cargo fijo, $/mes"), ("cta", "Cuenta mensual, $")):
        seccion(ws, b[k_] - 1, t, 39)
        for i, x in enumerate(P.COMUNAS): pon(ws, f"A{b[k_]+i}", x[0], "txt")
    et = {178: "Promedio aproximado del SEN", 181: "Energía de generación", 182: "Deuda por congelamiento (MPC)", 183: "Potencia",
          184: "Distribución", 185: "Transmisión", 186: "Servicio público", 187: "Cargo fijo", 188: "IVA", 189: "Cuenta total"}
    seccion(ws, 180, "Comuna elegida en Panel: componentes de la cuenta, $", 39)
    for r, t in et.items(): pon(ws, f"A{r}", t, "txt", negrita=r in (178, 189))
    kwh, iva = "Panel!$C$12", "(1+Panel!$C$14)"
    q = lambda fila, c: f"INDEX($D${fila}:$G${fila},{c}$71)"  # noqa: E731
    ipcfac = f"({pn['ipc_nov26_ine']}/Sendas!${COL[D(2026,11,1)]}${R['ipc']})"
    sel = "Panel!$C$11"
    for m, c in COL.items():
        if m.year < 2027: continue
        lag = L(C0 + MESES.index(m) - 2)
        pon(ws, f"{c}71", f"=(YEAR({c}8)-2027)*2+IF(MONTH({c}8)>=7,2,1)", "calc", "0")
        pon(ws, f"{c}72", f"={lag}16*{ipcfac}/{pn['ipc0']}", "calc", "0.0000")
        pon(ws, f"{c}73", f"={lag}15*{lag}11/({pn['cpi0']}*{pn['d0']})", "calc", "0.0000")
        tx = n["tax27"] if m.year == 2027 else n["tax28"]
        pon(ws, f"{c}74", f"=({tx}/{pn['t0']})*(1-{pn['t0']})/(1-{tx})", "calc", "0.0000")
        for i, x in enumerate(P.COMUNAS):
            u, d = CF[x[0]], DXF[x[1]]
            k = CORTAS.index(x[1])
            A = lambda col: f"Parametros!${col}${u}"  # noqa: E731
            X = lambda col: f"Parametros!${col}${d}"  # noqa: E731
            net = f"({A('D')}*{q(38+k, c)}/$D${38+k}*{q(31, c)}/$D$31+({A('E')}-$D$54-$D${49+k}*$D$31/1000)*{q(31, c)}/$D$31+{q(49+k, c)}*{q(31, c)}/1000+{q(54, c)})"
            pon(ws, f"{c}{b['pe']+i}", f"={net}*{A('L')}+{A('F')}+{A('G')}+{q(55, c)}", "calc", "0.000")
            pon(ws, f"{c}{b['pot']+i}", f"={A('I')}*{q(63, c)}*{X('Q')}*{X('K')}*{X('M')}/{X('T')}", "calc", "0.000")
            cd = (f"{X('C')}*(({X('E')}*{X('O')}+{X('F')}+{X('G')}*{c}$74)*{c}$72+({X('H')}*{X('O')}+{X('I')}+{X('J')}*{c}$74)*{c}$73)")
            ap = f"IF({A('J')}>0,{A('J')}*VLOOKUP({kwh},Parametros!$A$23:$B$28,2,TRUE),{A('J')})"
            pon(ws, f"{c}{b['dis']+i}", f"={cd}*{A('K')}*{X('P')}*(1+{ap})/{X('S')}", "calc", "0.000")
            pon(ws, f"{c}{b['cf']+i}", f"={X('D')}*{X('R')}*{c}$72", "calc", "#,##0")
            tzr = 57 + "ABCDEF".index(x[2])
            pon(ws, f"{c}{b['cta']+i}", f"=({c}{b['cf']+i}+{kwh}*({c}{b['pe']+i}*{X('L')}*{X('N')}+{c}{b['pot']+i}+{c}{b['dis']+i}+{q(tzr, c)}+{q(56, c)}))*{iva}", "calc", "#,##0")
        pon(ws, f"{c}178", f"=SUMPRODUCT({c}{b['cta']}:{c}{b['cta']+NC-1},Parametros!$M$50:$M${49+NC})", "calc", "#,##0", True)
        ix = lambda k_: f"INDEX({c}{b[k_]}:{c}{b[k_]+NC-1},{sel})"  # noqa: E731
        perd = f"INDEX(Parametros!$L$40:$L$44,Panel!$C$13)*INDEX(Parametros!$N$40:$N$44,Panel!$C$13)"
        pon(ws, f"{c}182", f"={kwh}*{q(55, c)}*{perd}", "calc", "#,##0")
        pon(ws, f"{c}181", f"={kwh}*{ix('pe')}*{perd}-{c}182", "calc", "#,##0")
        pon(ws, f"{c}183", f"={kwh}*{ix('pot')}", "calc", "#,##0"); pon(ws, f"{c}184", f"={kwh}*{ix('dis')}", "calc", "#,##0")
        pon(ws, f"{c}185", f"={kwh}*INDEX($D$57:$G$62,MATCH(INDEX(Parametros!$C$50:$C${49+NC},{sel}),{{\"A\";\"B\";\"C\";\"D\";\"E\";\"F\"}},0),{c}$71)", "calc", "#,##0")
        pon(ws, f"{c}186", f"={kwh}*{q(56, c)}", "calc", "#,##0"); pon(ws, f"{c}187", f"={ix('cf')}", "calc", "#,##0")
        pon(ws, f"{c}188", f"=SUM({c}181:{c}187)*Panel!$C$14", "calc", "#,##0;-#,##0;-")
        pon(ws, f"{c}189", f"=SUM({c}181:{c}188)", "calc", "#,##0", True)
    seccion(ws, 191, "Componente suministro de electricidad del IPC", 39)
    for r, t in ((192, "Índice (2023=100)"), (193, "Variación mensual, %"), (194, "Incidencia en el IPC, puntos porcentuales")): pon(ws, f"A{r}", t, "txt")
    ene, dic = COL[D(2027, 1, 1)], COL[D(2026, 12, 1)]
    pon(ws, f"{dic}192", f"={n['elec0']}", "link", "0.00")
    for m, c in COL.items():
        if m.year < 2027: continue
        pr = L(C0 + MESES.index(m) - 1)
        pon(ws, f"{c}192", f"={dic}192*(1+{n['ene27']})" if c == ene else f"=${ene}192*{c}178/${ene}178", "calc", "0.00")
        pon(ws, f"{c}193", f"={c}192/{pr}192-1", "calc", "0.0%;-0.0%;0.0%")
        pon(ws, f"{c}194", f"=100*{P.PESO_IPC_ELECTRICIDAD}*({c}192-{pr}192)/{pr}16", "calc", "0.000;-0.000;0.000")
    anchos(ws, {"A": 46, "B": 2, "C": 2, **{c: 11 for c in COL.values()}})
    ws.freeze_panes = "D9"
    ws.sheet_properties.tabColor = "BFBFBF"
    return b


def sem(hoja, fila, j, exp=None):
    """Promedio del semestre j (0 a 3) de una fila mensual."""
    a, z = L(P0 + 6 * j), L(P0 + 6 * j + 5)
    return f"AVERAGE({hoja}!${a}${fila}:${z}${fila})"


ESC = ["Esc_1", "Esc_2", "Esc_3"]                                           # una corrida completa por escenario
SHOCKS_TC = [-.05, .05, .10]
COLOR_ESC = ["2E75B6", "F4A6A6", ROJO]


def hoja_panel(ws, prev):
    """Resumen de los tres escenarios de dólar. Las celdas C7, C8, C9, C10, C12 y C14 las usan las hojas de cálculo."""
    titulo(ws, "Proyección de tarifas eléctricas: tres escenarios de dólar",
           "Cuenta residencial BT1a. Cambia las celdas amarillas; todo lo demás se recalcula.")
    anchos(ws, {"A": 3, "B": 58, **{c: 23 for c in "CDEF"}, "G": 16, "H": 16, "I": 4})
    v = {"C7": dt.date(2027, 1, 1), "C8": dt.date(2028, 12, 1), "C9": 1, "C10": "Santiago", "C12": 180, "C14": .19}
    v.update({f"{c}5": 0 for c in "CDE"}); v.update(dict(zip(("C6", "D6", "E6"), SHOCKS_TC)))
    if "D6" not in prev:                                                    # libro anterior, de un solo escenario
        prev = {k: x for k, x in prev.items() if k not in ("C5", "C6")}
    v.update({k: x for k, x in prev.items() if k in v and x is not None})
    n = len(P.COMUNAS)
    cabecera(ws, 4, ["Escenarios (shock respecto de la base)", "Escenario 1", "Escenario 2", "Escenario 3"], 2)
    pon(ws, "B5", "Brent", "txt"); pon(ws, "B6", "Dólar promedio de cada cambio de tarifa", "txt", negrita=True)
    for c in "CDE":
        pon(ws, f"{c}5", v[f"{c}5"], "supuesto", "+0.0%;-0.0%;0.0%"); pon(ws, f"{c}6", v[f"{c}6"], "supuesto", "+0.0%;-0.0%;0.0%", True)
    for r, t, tipo, f in ((7, "Shock al Brent: mes de inicio (día 1)", "txt", "mmm-yy"), (8, "Shock al Brent: último mes (día 1)", "txt", "mmm-yy"),
                          (9, "Traspaso indirecto a carbón, CPI e IPC (1 = sí, 0 = no)", "txt", "0"), (10, "Comuna", "txt", None),
                          (12, "Consumo mensual, kWh", "txt", "#,##0"), (14, "IVA (0% para ver la cuenta neta)", "txt", "0%")):
        pon(ws, f"B{r}", t, tipo); pon(ws, f"C{r}", v[f"C{r}"], "supuesto", f)
    ws["C10"].alignment = Alignment(horizontal="right")
    pon(ws, "B11", "Posición de la comuna (cálculo)", "nota"); pon(ws, "C11", f"=MATCH(C10,Parametros!$A$50:$A${49+n},0)", "calc", "0")
    pon(ws, "B13", "Distribuidora (cálculo)", "nota")
    pon(ws, "C13", f'=MATCH(INDEX(Parametros!$B$50:$B${49+n},C11),{{"ENEL";"CGE";"CHILQUINTA";"SAESA";"FRONTEL"}},0)', "calc", "0")
    dv = DataValidation(type="list", formula1=f"=Parametros!$A$50:$A${49+n}", allow_blank=False); ws.add_data_validation(dv); dv.add("C10")
    dv = DataValidation(type="list", formula1='"0,1"', allow_blank=False); ws.add_data_validation(dv); dv.add("C9")
    for r, t in ((7, "• El shock de dólar es sobre el promedio de los 6 meses que usa cada cambio de tarifa, comparado con ese mismo promedio en la base."),
                 (8, "• El período está entre paréntesis en cada columna. La tarifa de enero 2027 ya está fijada: no cambia de dólar."),
                 (9, "• El shock se aplica a las tres fijaciones siguientes: julio 2027, enero 2028 y julio 2028."),
                 (10, "• La base usa el dólar de la EEE. Se cambia en Supuestos o, mes a mes, en Sendas.")):
        pon(ws, f"D{r}", t, "nota").alignment = Alignment(indent=1)
    TODOS = ["Base", *ESC]

    def tabla(fila, texto, primera="Escenario", extra=("Promedio 2027", "Promedio 2028")):
        seccion(ws, fila, "", 8); pon(ws, f"B{fila}", texto, "txt", negrita=True)
        cabecera(ws, fila + 1, [primera, *FIJV, *extra], 2); ws.row_dimensions[fila + 1].height = 30

    # nombre de cada escenario, según las celdas amarillas
    nombre = {h: f'="Dólar "&TEXT({c}$6,"+0.0%;-0.0%;0%")&IF({c}$5=0,"",", Brent "&TEXT({c}$5,"+0.0%;-0.0%"))' for h, c in zip(ESC, "CDE")}
    pct = "+0.0%;-0.0%;0.0%"

    tabla(16, "Dólar promedio del período que toma cada cambio de tarifa, $", extra=())
    tabla(23, "Depreciación (+) o apreciación (-) del peso respecto del período anterior, %", extra=())
    for k, h in enumerate(TODOS):
        r = 18 + k; pon(ws, f"B{r}", "Base" if h == "Base" else nombre[h], "txt", negrita=h == "Base")
        for c, d in zip("CDEF", "DEFG"): pon(ws, f"{c}{r}", f"={h}!{d}31", "link", "#,##0", h == "Base")
        q = 25 + k; pon(ws, f"B{q}", f"=B{r}", "calc")
        pon(ws, f"C{q}", f"=C{r}/AVERAGEIFS(Datos!$F$5:$F$400,Datos!$A$5:$A$400,\">=\"&DATE(2025,10,1),Datos!$A$5:$A$400,\"<=\"&DATE(2026,3,1))-1", "calc", pct)
        for c, a in zip("DEF", "CDE"): pon(ws, f"{c}{q}", f"={c}{r}/{a}{r}-1", "calc", pct)
    l, z = COL[dt.date(2027, 1, 1)], COL[dt.date(2027, 3, 1)]
    en = [f'TEXT(AVERAGE({h}!{l}11:{z}11),"0")' for h in TODOS]
    pon(ws, "B29", f'="Octubre a diciembre de 2026 ya casi pasó: para llegar a esos promedios en julio 2027, el dólar de enero-marzo 2027 debería ser $"&{en[0]}&" (base), $"&{en[1]}&", $"&{en[2]}&" y $"&{en[3]}&"."', "nota")

    tabla(32, '="Cuenta mensual en "&C10&", "&TEXT(C12,"0")&" kWh, $"&IF(C14>0," (con IVA)"," (sin IVA)")')
    for k, h in enumerate(TODOS):
        r = 34 + k; neg = h == "Base"
        pon(ws, f"B{r}", f"=B{18+k}", "calc", negrita=neg)
        for j, c in enumerate("CDEF"): pon(ws, f"{c}{r}", "=" + sem(h, 189, j), "link", "#,##0", neg)
        pon(ws, f"G{r}", f"=AVERAGE(C{r}:D{r})", "calc", "#,##0", neg); pon(ws, f"H{r}", f"=AVERAGE(E{r}:F{r})", "calc", "#,##0", neg)
    for r0, t, f, fmt in ((39, "Diferencia de la cuenta con la base, %", "={c}{r}/{c}$34-1", pct),
                          (45, "Diferencia de la cuenta con la base, $ al mes", "={c}{r}-{c}$34", "+#,##0;-#,##0;0")):
        tabla(r0, t)
        for k in range(3):
            q = r0 + 2 + k
            pon(ws, f"B{q}", f"=B{19+k}", "calc")
            for c in "CDEFGH": pon(ws, f"{c}{q}", f.format(c=c, r=35 + k), "calc", fmt, r0 == 39)

    tabla(51, "Variación de la cuenta respecto del semestre anterior, %")
    for k in range(4):
        r, s = 53 + k, 34 + k
        pon(ws, f"B{r}", f"=B{s}", "calc")
        pon(ws, f"C{r}", f'=IF(AND($C$10="Santiago",$C$12=180),C{s}/(Validacion!$C$33*(1+$C$14))-1,"n.d.")', "calc", pct)
        ws[f"C{r}"].alignment = Alignment(horizontal="right")
        for c, a in zip("DEF", "CDE"): pon(ws, f"{c}{r}", f"={c}{s}/{a}{s}-1", "calc", pct)
        pon(ws, f"H{r}", f"=H{s}/G{s}-1", "calc", pct)
    pon(ws, "B57", "Ene-Jun 2027 se compara con la tarifa de dic-2026 (solo Santiago con 180 kWh). Promedio 2028 se compara con el promedio 2027.", "nota")

    # componente del IPC: salto del mes en que cambia la tarifa (enero o julio) respecto del mes anterior
    tabla(59, "IPC suministro de electricidad: aumento en el mes del cambio de tarifa, %", extra=())
    tabla(66, "IPC suministro de electricidad: incidencia en el IPC de ese mes, puntos porcentuales", extra=("Suma 2027", "Suma 2028"))
    for k, h in enumerate(TODOS):
        for r, fila, fmt in ((61 + k, 193, pct), (68 + k, 194, "+0.00;-0.00;0.00")):
            pon(ws, f"B{r}", f"=B{18+k}", "calc", negrita=k == 0)
            for j, c in enumerate("CDEF"): pon(ws, f"{c}{r}", f"={h}!{L(P0+6*j)}{fila}", "link", fmt, True)
        pon(ws, f"G{r}", f"=C{r}+D{r}", "calc", fmt); pon(ws, f"H{r}", f"=E{r}+F{r}", "calc", fmt)
    pon(ws, "B72", f'="Peso en la canasta 2023: "&TEXT({P.PESO_IPC_ELECTRICIDAD},"0.00%")&"; peso actual: "&TEXT({P.PESO_IPC_ELECTRICIDAD}*Base!{COL[dt.date(2026,12,1)]}192/Base!{COL[dt.date(2026,12,1)]}16,"0.00%")&", porque la electricidad subió más que el IPC. Enero 2027: baja informada por la prensa."', "nota")

    seccion(ws, 74, "", 8); pon(ws, "B74", "¿El dólar permitiría a la CNE ajustar el cargo por la deuda del congelamiento (MPC)?", "txt", negrita=True)
    cabecera(ws, 75, ["Escenario", *FIJ], 2)
    for k, h in enumerate(TODOS):
        r = 76 + k; pon(ws, f"B{r}", f"=B{18+k}", "calc")
        for c, d in zip("CDEF", "DEFG"):
            pon(ws, f"{c}{r}", f'=IF(OR({h}!{d}64>{h}!{d}65,{h}!{d}64<874.67*0.9),"SÍ","no")', "calc", None, True)
            ws[f"{c}{r}"].alignment = Alignment(horizontal="right")
    ws.conditional_formatting.add("C76:F79", CellIsRule(operator="equal", formula=['"SÍ"'], font=Font(color="FFFFFF", bold=True), fill=CAB))
    pon(ws, "B80", "Ley 21.667: se activa si el dólar promedio de 12 meses se aleja más de 10% de 874,67 (sobre 962 o bajo 787). El modelo avisa, pero no recalcula el cargo.", "nota")

    seccion(ws, 82, "", 8); pon(ws, "B82", "Componentes de la cuenta, promedio 2028, $", "txt", negrita=True)
    cabecera(ws, 83, ["Componente", "Base", None, None, None, "Peso en la base"], 2)
    for c, k in zip("DEF", range(3)):
        x = ws[f"{c}83"]; x.value = f"=B{19+k}"
    for k in range(9):
        r, s = 84 + k, 181 + k
        pon(ws, f"B{r}", f"=Base!A{s}", "calc", None, k == 8)
        for c, h in zip("CDEF", TODOS):
            pon(ws, f"{c}{r}", f"=AVERAGE({h}!${L(P0+12)}${s}:${L(P0+23)}${s})", "link", "#,##0", k == 8)
        pon(ws, f"G{r}", f"=C{r}/C$92", "calc", "0%")

    for ancla, r1, t, fmt in (("B95", 68, "Suministro de electricidad: aporte al IPC del mes del cambio de tarifa (pp)", "+0.00;-0.00;0.00"),
                              ("B115", 61, "Suministro de electricidad: aumento del componente del IPC (%)", pct)):
        bc = BarChart(); bc.type = "col"; bc.grouping = "clustered"; bc.title = t; bc.height, bc.width = 9.5, 29; bc.gapWidth = 60
        bc.add_data(Reference(ws, min_col=2, max_col=6, min_row=r1, max_row=r1 + 3), titles_from_data=True, from_rows=True)
        bc.set_categories(Reference(ws, min_col=3, max_col=6, min_row=r1 - 1))
        for x, col in zip(bc.series, ["7F7F7F", *COLOR_ESC]): x.graphicalProperties.solidFill = col; x.invertIfNegative = False
        bc.dataLabels = DataLabelList(); bc.dataLabels.showVal = True; bc.dataLabels.numFmt = fmt
        for a in ("showSerName", "showCatName", "showLegendKey", "showPercent"): setattr(bc.dataLabels, a, False)
        bc.x_axis.tickLblPos = "low"; bc.y_axis.number_format = "0.0" if r1 == 68 else "0%"; bc.y_axis.majorGridlines = None
        _ejes(bc); ws.add_chart(bc, ancla)
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = ROJO


def _ejes(ch):
    ch.roundedCorners = False
    ch.legend.position = "b"; ch.legend.overlay = False; ch.title.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False


def hoja_comunas(wb, b):
    ws = wb.create_sheet("Comunas")
    titulo(ws, "Resultados por comuna", "Cuenta mensual con el consumo e IVA elegidos en Panel. Diferencias respecto de la base.")
    cabecera(ws, 5, ["Comuna", "Distribuidora", "Base 2027, $", "Base 2028, $"] + [None] * 6)
    for c0, y in (("E", 2027), ("H", 2028)):
        pon(ws, f"{c0}4", f"Diferencia promedio {y}", "txt", negrita=True)
        for k in range(3): ws.cell(5, ord(c0) - 64 + k).value = f"=Panel!B{19+k}"
    ws.row_dimensions[5].height = 42
    for i, x in enumerate(P.COMUNAS):
        r, s = 6 + i, b["cta"] + i
        pon(ws, f"A{r}", x[0], "txt"); pon(ws, f"B{r}", P.NOMBRE_POOL[x[1]].split(" (")[0], "txt")
        an = lambda h, y: f"AVERAGE({h}!${L(P0+12*y)}${s}:${L(P0+12*y+11)}${s})"  # noqa: E731
        for c, y in (("C", 0), ("D", 1)): pon(ws, f"{c}{r}", "=" + an("Base", y), "link", "#,##0")
        for k, h in enumerate(ESC):
            for c0, y, d in (("E", 0, "C"), ("H", 1, "D")):
                pon(ws, f"{chr(ord(c0)+k)}{r}", f"={an(h, y)}/{d}{r}-1", "calc", "+0.0%;-0.0%;0.0%")
    pon(ws, f"A{7+len(P.COMUNAS)}", "No incluye Aysén ni Magallanes: son sistemas medianos con costos propios. El límite de invierno y otras opciones tarifarias tampoco están modelados.", "nota")
    anchos(ws, {"A": 16, "B": 20, **{c: 13 for c in "CDEFGHIJ"}}); ws.freeze_panes = "C6"


def hoja_sens(wb):
    ws = wb.create_sheet("Sensibilidad")
    titulo(ws, "Sensibilidad de la cuenta a Brent y dólar", "Cambio de la cuenta de la comuna elegida en Panel, respecto de la base, con el shock de dólar sobre el promedio de cada fijación.")
    anchos(ws, {"A": 26, **{c: 12 for c in "BCDEFGHI"}})
    pon(ws, "A4", "Regla rápida", "txt", negrita=True); cabecera(ws, 5, ["Cambio en la cuenta", *FIJ])
    for r, t, h in ((6, "Brent +10%", "S_Brent10"), (7, "Dólar +10%", "S_Dolar10"), (8, "Ambos +10%", "S_Ambos10")):
        pon(ws, f"A{r}", t, "txt")
        for j, c in enumerate("BCDE"): pon(ws, f"{c}{r}", f"={sem(h, 189, j)}/{sem('Base', 189, j)}-1", "calc", "0.00%;-0.00%;0.00%", True)
    ejes = [-.3, -.2, -.1, 0, .1, .2, .3]
    for q, (j, t) in enumerate(((1, FIJ[1]), (3, FIJ[3]))):
        r0 = 11 + 12 * q; col = "BCDE"[j]
        pon(ws, f"A{r0}", f"{t}: filas = Brent, columnas = dólar", "txt", negrita=True)
        cabecera(ws, r0 + 1, ["Brent \\ dólar"] + [None] * 7)
        for k, e in enumerate(ejes):
            c = L(2 + k); x = pon(ws, f"{c}{r0+1}", e, "blanco", "+0%;-0%;0%", True); x.alignment = Alignment(horizontal="center")
            pon(ws, f"A{r0+2+k}", e, "dato", "+0%;-0%;0%", True)
        for a in range(7):
            for k in range(7):
                c, r = L(2 + k), r0 + 2 + a
                pon(ws, f"{c}{r}", f"=${col}$6*$A{r}/10%+${col}$7*{c}${r0+1}/10%+(${col}$8-${col}$6-${col}$7)*$A{r}*{c}${r0+1}/1%", "calc", "0.0%;-0.0%;0.0%")
        ws.conditional_formatting.add(f"B{r0+2}:H{r0+8}", ColorScaleRule(start_type="min", start_color="9DC3E6", mid_type="num", mid_value=0, mid_color="FFFFFF", end_type="max", end_color="F4A6A6"))
    pon(ws, "A35", "Las tablas extienden en línea recta los tres casos de +10%. Para shocks grandes o que cambien el tope del 5%, usa los escenarios de Panel, que recalculan todo.", "nota")


def hoja_valida(wb, filas, R):
    ws = wb.create_sheet("Validacion")
    titulo(ws, "Validación contra valores publicados", "Qué tan bien reproduce el modelo lo que publicó la CNE.")
    anchos(ws, {"A": 52, **{c: 14 for c in "BCDEFGHI"}})
    seccion(ws, 4, "1. Precio de los contratos: fórmula contra informe técnico (US$/MWh)", 9)
    cabecera(ws, 5, ["Contrato y fijación", "CPI 6m", "Carbón 6m", "Brent 6m", "Henry Hub 6m", "Fórmula", "Publicado", "Diferencia"])
    casos = [("ENDESA", "2025-2", 119.059), ("CAMP", "2025-2", 117.760), ("ENDESA", "2026-1", None), ("CAMP", "2026-1", 127.728), ("ECL", "2026-2", 135.152),
             ("CAMP", "2026-2", 133.753), ("ENDESA", "2027-1", 127.752), ("ECL", "2027-1", 139.651), ("CAMP", "2027-1", 126.467), ("L2501", "2027-1", 72.371), ("L2301", "2027-1", 71.576)]
    casos = [c for c in casos if c[2]]
    r = 6
    for g, f, pub in casos:
        q = 5 + P.GRUPOS.index(g)
        pon(ws, f"A{r}", f"{P.CONTRATOS[g][0]}, fijación {f}", "txt")
        for c, x in zip("BCDE", P.INDICES_PUB[f]): pon(ws, f"{c}{r}", x, "dato", "0.00")
        pon(ws, f"F{r}", f"=Contratos!B{q}*(Contratos!C{q}*B{r}/Contratos!G{q}+Contratos!D{q}*C{r}/Contratos!H{q}+Contratos!E{q}*D{r}/Contratos!I{q}+Contratos!F{q}*E{r}/Contratos!J{q})+Contratos!K{q}", "calc", "0.000")
        pon(ws, f"G{r}", pub, "dato", "0.000"); pon(ws, f"H{r}", f"=F{r}/G{r}-1", "calc", "0.00%;-0.00%;0.00%")
        r += 1
    assert r == 16
    fuente(ws, "A16", "ITD25-2", "ITD26-1", "ITD26-2", "ITD27-1")
    seccion(ws, 18, "2. Ventanas de promedio y mecanismo del 5%", 9)
    cabecera(ws, 19, ["Concepto", "Modelo", "Publicado", "Diferencia"])
    a, z = filas[dt.date(2026, 2, 1)], filas[dt.date(2026, 7, 1)]
    t0, t1 = filas[dt.date(2026, 4, 1)], filas[dt.date(2026, 9, 1)]
    vol = P.VOL[2026]["ENEL"]
    enel = (f"=({vol[0]}*117.918+{vol[1]}*F9+{vol[2]}*F10+{vol[5]}*Contratos!D39*B9/Parametros!B5)/{sum(vol)}")
    for k, (t, f, p, fmt) in enumerate((("Brent 6 meses, feb-jul 2026", f"=AVERAGE(Datos!E{a}:E{z})", 95.61, "0.00"), ("Carbón 6 meses, feb-jul 2026", f"=AVERAGE(Datos!C{a}:C{z})", 133.41, "0.00"),
                                        ("Henry Hub 6 meses, feb-jul 2026", f"=AVERAGE(Datos!D{a}:D{z})", 3.07, "0.00"), ("Dólar abr-sep 2026 (promedio de meses)", f"=AVERAGE(Datos!F{t0}:F{t1})", 916.21, "0.00"),
                                        ("Precio promedio del sistema ene-27, US$/MWh", "=Base!D45", 97.958, "0.000"), ("Recargo solidario ene-27, US$/MWh", "=Base!D48", 1.996, "0.000"),
                                        ("Precio nudo Enel jul-26 (fuera de la calibración), US$/MWh", enel, 102.421, "0.000"))):
        q = 20 + k; pon(ws, f"A{q}", t, "txt"); pon(ws, f"B{q}", f, "calc", fmt); pon(ws, f"C{q}", p, "dato", fmt); pon(ws, f"D{q}", f"=B{q}/C{q}-1", "calc", "0.0%;-0.0%;0.0%")
    pon(ws, "A27", "El precio de Enel de julio de 2026 usa la composición de contratos de 2026 y la calibración de enero de 2027: es la única prueba fuera de muestra del precio por distribuidora.", "nota")
    pon(ws, "A28", "El recargo queda 0,28 US$/MWh bajo lo publicado porque las empresas chicas se agrupan. La base de 2027 usa el valor publicado; el modelo solo aporta el cambio posterior.", "nota")
    seccion(ws, 29, "3. Cuenta tipo de 180 kWh en Santiago, sin IVA", 9)
    cabecera(ws, 30, ["Componente", "$/kWh o $", "$ de la cuenta"])
    d = P.DIC26; x = "Parametros!{}$40".format
    c = COL[dt.date(2026, 10, 1)]
    ipcf = f"(Sendas!{c}{R['ipc']}*Parametros!$B$35/Sendas!{COL[dt.date(2026,11,1)]}{R['ipc']}/Parametros!$B$31)"
    usf = f"(Sendas!{c}{R['cpi']}*Sendas!{c}{R['tc']}/(Parametros!$B$32*Parametros!$B$33))"
    cd = f"{x('C')}*(({x('E')}*{x('O')}+{x('F')}+{x('G')})*{ipcf}+({x('H')}*{x('O')}+{x('I')}+{x('J')})*{usf})*Parametros!K56*{x('P')}/{x('S')}"
    pon(ws, "A31", "Energía dic-26 (Decreto 8T, con MPC)", "txt"); pon(ws, "B31", d["pe"], "dato", "0.000"); pon(ws, "C31", f"=180*B31*{x('L')}*{x('N')}", "calc", "#,##0")
    pon(ws, "A32", "Potencia, distribución, transmisión, servicio público y fijo", "txt")
    pon(ws, "C32", f"=180*({d['pp']}*{x('Q')}*{x('K')}*{x('M')}/{x('T')}+{cd}+{d['ctx']:.3f}+0.911)+{x('D')}*{x('R')}*{ipcf}", "calc", "#,##0")
    pon(ws, "A33", "Cuenta dic-26", "txt", negrita=True); pon(ws, "C33", "=C31+C32", "calc", "#,##0", True)
    s = 100 + [q[0] for q in P.COMUNAS].index("Santiago"); j = COL[dt.date(2027, 1, 1)]
    pon(ws, "A34", "Cuenta ene-27 (modelo)", "txt", negrita=True)
    pon(ws, "C34", f"=180*(Base!{j}{s-20}*{x('L')}*{x('N')}+Base!{j}{s}+Base!{j}{s+20}+Base!D60+0.911)+Base!{j}{s+40}", "calc", "#,##0", True)
    pon(ws, "A35", "Variación ene-27 / dic-26", "txt", negrita=True); pon(ws, "C35", "=C34/C33-1", "calc", "0.0%;-0.0%", True)
    pon(ws, "A36", "Variación informada por la prensa para la Región Metropolitana", "txt"); pon(ws, "C36", -.04, "dato", "0.0%;-0.0%")
    fuente(ws, "A37", "REI"); pon(ws, "A38", "La fila 34 toma la distribución con el consumo de Panel; coincide con 180 kWh mientras no se superen 200 kWh.", "nota")


def hoja_fuentes(wb):
    ws = wb.create_sheet("Leeme")
    titulo(ws, "Cómo funciona y de dónde sale cada dato")
    anchos(ws, {"A": 34, "B": 120})
    f = [("Colores", "Azul: dato o supuesto. Amarillo: editable. Negro: fórmula. Verde: vínculo a otra hoja."),
         ("Ejemplo", "Escenario 3 con dólar +15% y Brent +20%: en Panel, E6 = 15% y E5 = 20%. El dólar promedio de cada fijación sube 15% y el Brent sube 20% desde C7."),
         ("Hojas", "Panel (tres escenarios de dólar y resumen), Comunas, Sensibilidad, Supuestos, Sendas, Contratos, Parametros, Datos, Validacion. Las grises son el cálculo."),
         ("Cuenta BT1a", "Cargo fijo + kWh × (energía × pérdidas + potencia + distribución + transmisión + servicio público) + IVA."),
         ("Energía", "Los contratos están en US$ y se indexan con promedios de 6 meses. Enero usa índices de feb-jul y dólar de abr-sep; julio usa índices de ago-ene y dólar de oct-mar."),
         ("Tope del 5%", "Ninguna distribuidora puede superar en más de 5% el precio promedio del sistema; el resto financia la diferencia (art. 157). Está modelado."),
         ("Distribución", "Decreto 5T: una parte se mueve con IPC y otra con CPI × dólar, todos los meses y con dos meses de rezago."),
         ("MPC", "Cargo que paga la deuda por el congelamiento de tarifas. Baja de cerca de 25 a cerca de 14 $/kWh en enero de 2028, por ley."),
         ("Límites: decreto pendiente", "Enero de 2027 sale del informe técnico definitivo rectificado. No encontré el decreto publicado al 23-12-2026."),
         ("Límites: distribución", "El valor de distribución 2024-2028 sigue en trámite. No está en la proyección y puede cambiar el nivel de la cuenta."),
         ("Límites: supuestos propios", "CUE futuro en cero, parte de la transmisión en dólares, traspasos al carbón y al IPC, impuesto de 2028. Todos están en Supuestos."),
         ("Límites: volúmenes", "La energía por contrato es la contratada según el informe de licitaciones de 2025, no la facturada. El anexo de la fijación de 2027 no está enlazado en la web de la CNE."),
         ("Límites: reliquidaciones", "Si el dólar se mueve dentro del semestre, la diferencia se cobra o devuelve después, vía CUE. Ese efecto no está modelado."),
         ("Fecha", f"Armado el {dt.date.today():%d-%m-%Y}. Gerencia de Estudios.")]
    r = 3
    for a, b in f:
        pon(ws, f"A{r}", a, "txt", negrita=True); x = pon(ws, f"B{r}", b, "txt"); x.alignment = Alignment(wrap_text=True, vertical="top"); r += 1
    r += 1; seccion(ws, r, "Fuentes", 2); r += 1
    for t, u in P.FUENTES.values():
        pon(ws, f"A{r}", t, "txt").alignment = Alignment(wrap_text=True, vertical="top")
        x = pon(ws, f"B{r}", u, "link"); x.hyperlink = u; r += 1


# ---------------------------------------------------------------------------------------------------------------------
def entradas_previas(ruta):
    """Celdas amarillas que el usuario ya editó: se conservan al regenerar el libro."""
    if not Path(ruta).exists(): return {}
    wb = load_workbook(ruta)
    out = {}
    for h in ("Panel", "Supuestos", "Sendas"):
        if h in wb.sheetnames:
            out[h] = {c.coordinate: c.value for f in wb[h].iter_rows() for c in f if c.fill.fgColor.rgb in ("00FFFF00", "FFFFFF00") and c.fill.fill_type == "solid"}
    return out


def armar(ruta, idx, tc_m, ipc_m, base, conservar=True):
    prev = entradas_previas(ruta) if conservar else {}
    vol = {}
    with open(Path(__file__).resolve().parent.parent / "Inputs" / "volumenes_contratos.csv", encoding="utf-8") as f:
        for x in csv.DictReader(f, delimiter=";"): vol[int(x["anio"]), x["distribuidora"]] = [float(x[g]) for g in P.GRUPOS]
    wb = Workbook(); panel = wb.active; panel.title = "Panel"
    ini, fin, filas = hoja_indices(wb, idx, tc_m, ipc_m)
    n = hoja_supuestos(wb, ini, fin, base)
    R = hoja_sendas(wb, n, filas, tc_m, ipc_m, idx)
    CT, V, CAL = hoja_contratos(wb, vol)
    pn, DXF, CF = hoja_parametros(wb)
    b = None
    for h, t, dB, dT in (("Base", "Escenario base (sin shock)", 0, 0),
                         *((e, f"Escenario {k+1} de Panel", f"=Panel!${c}$5", f"=Panel!${c}$6") for k, (e, c) in enumerate(zip(ESC, "CDE"))),
                         ("S_Brent10", "Sensibilidad: Brent +10%", .1, 0), ("S_Dolar10", "Sensibilidad: dólar +10%", 0, .1), ("S_Ambos10", "Sensibilidad: ambos +10%", .1, .1)):
        b = hoja_calculo(wb, h, t, dB, dT, n, pn, R, CT, V, CAL, DXF, CF)
    hoja_comunas(wb, b); hoja_sens(wb); hoja_valida(wb, filas, R); hoja_fuentes(wb)
    hoja_panel(panel, prev.get("Panel", {}))
    for celda, v in prev.get("Sendas", {}).items():
        if v is not None: wb["Sendas"][celda].value = v
    cambios = prev.get("Supuestos", {})
    defecto = {c.coordinate: c.value for f in wb["Supuestos"].iter_rows() for c in f if c.fill.fgColor.rgb == "00FFFF00"}
    for celda in ("B18", "B20", "B27", "B28", "B29", "B30", "B31", "C35", "D35", "E35", "C36", "D36", "E36", "B15", "B39", "B41", "B42", "B43"):
        if celda in cambios and cambios[celda] != defecto.get(celda): wb["Supuestos"][celda].value = cambios[celda]
    orden = ["Leeme", "Panel", "Comunas", "Sensibilidad", "Supuestos", "Sendas", "Contratos", "Parametros", "Datos", "Validacion", "Base", *ESC,
             "S_Brent10", "S_Dolar10", "S_Ambos10"]
    wb._sheets = [wb[h] for h in orden]; wb.active = 1
    for ws in wb:
        ws.sheet_view.tabSelected = ws.title == "Panel"; ws.sheet_view.zoomScale = 90
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
    Path(ruta).parent.mkdir(parents=True, exist_ok=True); wb.save(ruta)
