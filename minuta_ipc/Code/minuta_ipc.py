"""Minuta IPC (formato Santander): descarga los índices del INE, calcula los agregados con la matriz de volátiles
y genera la minuta en PDF, la presentación en PowerPoint y actualiza Base_IPC.xlsx.

Uso (desde minuta_ipc/Code, o con F5 en Spyder / VS Code):
    python minuta_ipc.py                    # descarga del INE y genera la minuta del último mes
    python minuta_ipc.py --sin-descarga     # usa los Excel ya guardados en Inputs/INE/
    python minuta_ipc.py --mes 2026-07      # genera la minuta de un mes anterior
    python minuta_ipc.py --sin-anexo        # omite el anexo de 172 subclases del PDF (más rápido)
    python minuta_ipc.py --via-excel        # cortafuego: Excel oculto descarga (automático si no hay internet)

Salidas en Outputs/ (la minuta y la presentación anteriores pasan a Outputs/<año>/ con la fecha al inicio del nombre,
como en la Minuta IMCE; en Outputs queda solo la del mes):
    Minuta_IPC_<mes>_<año>.pdf          documento (Gerencia de Estudios): principales resultados, Cuadros 1 y 2,
                                        gráficos y, opcional, anexo de subclases
    Presentación_IPC_<mes>_<año>.pptx   presentación con formato_graficos.py (Manual de Estilo): resultados,
                                        Cuadros 1 y 2 y los gráficos (sin anexo); también en PDF si se puede
    Base_IPC.xlsx                       base de datos del IPC (sin proyecciones). La minuta pega las hojas
                                        Cuadro 1, Cuadro 2 y Velocidad, y escribe los meses publicados en Indices y
                                        Productos; el resto del libro (fórmulas, hojas propias) no se toca
    IPC_Base_Subclases.xlsx             datos del anexo de subclases

Cortafuego: si Python no tiene internet y existe Lanzador_IPC.xlsm (macro Code/LanzadorIPC.bas), el script abre
Excel oculto, que descarga los datos del INE, vuelve a correr este script con --desde-macro y pega en Base_IPC.xlsx.

Antes de cada minuta, completar EXPECTATIVAS (y VISION / COMENTARIO si corresponde).
"""

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (Image, KeepTogether, ListFlowable, ListItem, PageBreak, Paragraph,
                                SimpleDocTemplate, Table, TableStyle)
from reportlab.platypus.flowables import HRFlowable

# Carpetas del proyecto: Code/ (este archivo), Inputs/ y Outputs/
CODE = Path(__file__).resolve().parent
PROYECTO = CODE.parent
INPUTS = PROYECTO / "Inputs"
OUTPUTS = PROYECTO / "Outputs"
INSUMOS = INPUTS                 # insumos fijos (CSV)
DATOS = INPUTS / "INE"           # Excel descargados del INE
FIGURAS = OUTPUTS / "figuras"    # PNG intermedios
SALIDA = OUTPUTS                 # PDF de la minuta
BASE_XLSX = OUTPUTS / "Base_IPC.xlsx"  # base de datos del IPC (se pega, no se reemplaza)
BASE_NUEVA = OUTPUTS / "temporal" / "Base_IPC_minuta.xlsx"  # Cuadro 1, Cuadro 2 y Velocidad, para pegar como hojas
BASE_CELDAS = OUTPUTS / "temporal" / "Base_IPC_minuta_indices.xlsx"  # meses publicados para Indices y Productos
MESES_INDICES = 12             # meses publicados que se escriben en Indices y Productos de Base_IPC.xlsx
MANIFIESTO = INPUTS / "descargas_macro.csv"  # lo que descarga la macro de Excel si hay cortafuego
SUBCLASES_XLSX = OUTPUTS / "IPC_Base_Subclases.xlsx"  # datos de los gráficos del anexo de subclases
sys.path.insert(0, str(CODE))    # para importar los módulos hermanos aunque se corra desde otra carpeta

import anexo_subclases  # noqa: E402
import cortafuego  # noqa: E402
import desestacionalizacion  # noqa: E402
import graficos_ipc as g  # noqa: E402
import ipc  # noqa: E402

# ------------------------------------------------------------------ configuración (cambiar cada mes)
AUTOR = "Gerencia de Estudios"   # documento, portada y pie de las láminas
# Expectativas de variación mensual del IPC para el mes del reporte, en % (ej. 0.3). None = sin dato.
EXPECTATIVAS = {
    "seguros": None,           # seguros de inflación (tarde del día anterior)
    "bloomberg": None,         # mediana encuesta Bloomberg
    "bloomberg_rango": None,   # (mín, máx) de la encuesta Bloomberg, ej. (0.1, 0.4)
    "eee": None,               # Encuesta de Expectativas Económicas (BCCh)
    "eof": None,               # Encuesta de Operadores Financieros (BCCh)
}
EXPECTATIVA_SV = None          # EEE para el IPC sin volátiles, en % m/m
VISION = ""                    # lectura de la Gerencia al cierre del 2° bullet (proyección de fin de año, TPM...)
COMENTARIO = ""                # párrafo libre al final de los resultados (opcional)
INICIO_GRAFICOS = "2019-01"

MESES_LARGOS = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
                "septiembre", "octubre", "noviembre", "diciembre"]
ROJO_SANTANDER = colors.HexColor("#EC0000")
GRIS_TEXTO = colors.HexColor("#595959")
META = 3.0                       # meta de inflación del Banco Central
MANUAL_ESTILO = ("00_Administrativos", "Administrativos")   # carpeta del Manual de Estilo (formato_graficos.py)


# ------------------------------------------------------------------ formato
def num(x, d=1):
    s = f"{x:,.{d}f}"
    if float(s.replace(",", "")) == 0:
        s = s.lstrip("-")  # evita "-0,0"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def pct(x, d=1):
    return f"{num(x, d)}%"


def mes_largo(p):
    return MESES_LARGOS[p.month - 1]


def mes_corto(p):
    return f"{MESES_LARGOS[p.month - 1][:3]}-{str(p.year)[2:]}"


def verbo(x, sube, baja, igual, d=1):
    x = round(x, d)
    return sube if x > 0 else baja if x < 0 else igual


def comparar(real, esperado):
    dif = round(real, 1) - esperado
    if dif >= 0.1 - 1e-9:
        return "por sobre"
    if dif >= 0.05 - 1e-9:
        return "levemente por sobre"
    if dif <= -0.1 + 1e-9:
        return "por debajo de"
    if dif <= -0.05 + 1e-9:
        return "levemente por debajo de"
    return "en línea con"


def lista(partes):
    return partes[0] if len(partes) == 1 else ", ".join(partes[:-1]) + " y " + partes[-1]


def comillas(glosa):
    return f"“{glosa.strip().lower()}”"


# ------------------------------------------------------------------ cálculos del mes
class Mes:
    def __init__(self, d, p):
        self.d, self.p = d, p
        self.mm = {a: ipc.variacion(d, a, 1) for a in ipc.AGREGADOS}
        self.aa = {a: ipc.variacion(d, a, 12) for a in ipc.AGREGADOS}
        gen = d["general_ine"]
        # IPC total: variaciones oficiales del INE. En 2024 la a/a se calcula contra la serie
        # referencial 2023 (misma canasta), igual que los agregados; desde 2025 coincide con la oficial.
        hist = lambda s: s[s.index <= ipc.CAMBIO_CANASTA]  # noqa: E731
        mm_of = gen["var_mm"].dropna()
        self.mm["IPC"] = pd.concat([hist(self.mm["IPC"]), mm_of[mm_of.index > ipc.CAMBIO_CANASTA]])
        aa_ref = (gen["indice"] / gen["indice"].shift(12, freq="M") - 1) * 100
        aa_ref = aa_ref[(aa_ref.index > ipc.CAMBIO_CANASTA) & (aa_ref.index.year == 2024)].dropna()
        aa_of = gen["var_aa"].dropna()
        self.aa["IPC"] = pd.concat([hist(self.aa["IPC"]), aa_ref, aa_of[aa_of.index.year >= 2025]])
        self.inc = {a: ipc.incidencia(d, a, 1) for a in ipc.AGREGADOS}
        self.prod = ipc.productos(d, p)
        self.vel = ipc.velocidad_sv(d).loc[:p]

    def acumulado(self, a):
        if a == "IPC":
            return self.d["general_ine"]["var_acum"][self.p]
        I = self.d["agregados"][a]
        return (I[self.p] / I[pd.Period(f"{self.p.year - 1}-12", "M")] - 1) * 100


# ------------------------------------------------------------------ texto
def expectativas_texto(real):
    e = {k: v for k, v in EXPECTATIVAS.items() if v is not None and k != "bloomberg_rango"}
    if not e:
        return None, None
    valores = list(e.values())
    lo, hi = min(valores), max(valores)
    rango = pct(lo) if round(lo, 1) == round(hi, 1) else f"{pct(lo)}-{pct(hi)}"
    comp = comparar(real, lo) if round(real, 1) <= lo else comparar(real, hi) if round(real, 1) >= hi else "en línea con"
    partes = []
    if "seguros" in e:
        partes.append(f"los seguros de inflación la situaban en {pct(e['seguros'], 2)}")
    if "bloomberg" in e:
        r = EXPECTATIVAS.get("bloomberg_rango")
        partes.append(f"la encuesta Bloomberg en {pct(e['bloomberg'])}"
                      + (f" (rango {pct(r[0])}-{pct(r[1])})" if r else ""))
    if "eee" in e:
        partes.append(f"la EEE en {pct(e['eee'])}")
    if "eof" in e:
        partes.append(f"la EOF en {pct(e['eof'])}")
    return f"{comp} las expectativas de mercado ({rango})", (
        f"La cifra se ubicó {comp} las expectativas: {lista(partes)} m/m.")


def titulo(m: Mes):
    p = m.p
    v, v_sv = m.mm["IPC"][p], m.mm["IPC sin volátiles"][p]
    comp, _ = expectativas_texto(v)
    t = (f"IPC {mes_largo(p)} {p.year} | El IPC "
         + verbo(v, f"aumentó {pct(abs(v))}", f"cayó {pct(abs(v))}", "no varió") + " mensual"
         + (f", {comp}" if comp else "") + ", mientras que, al descontarle los componentes volátiles, "
         + verbo(v_sv, f"creció {pct(abs(v_sv))}", f"cayó {pct(abs(v_sv))}", "no varió") + " m/m")
    if EXPECTATIVA_SV is not None:
        t += f", {comparar(v_sv, EXPECTATIVA_SV)} lo esperado por la EEE ({pct(EXPECTATIVA_SV)})"
    return t + "."


COMPONENTES_INC = {"Bienes SV": "Bienes sin volátiles", "Servicios SV": "Servicios sin volátiles",
                   "Energía volátil": "Energía Volátiles", "Alimentos volátiles": "Alim. Volát.",
                   "Resto volátiles": "Resto volátiles"}


def frente_meta(v):
    d = round(v, 1) - META
    return "por sobre" if d >= 0.3 else "por debajo de" if d <= -0.3 else "en torno a"


def bullets_flash(m: Mes):
    """Dos bullets iniciales al estilo de un flash: el dato frente a lo esperado y su efecto en la inflación anual,
    y la tendencia (velocidad del IPC sin volátiles desestacionalizado) frente a la meta."""
    p, pa = m.p, m.p - 1
    v, aa, aa_a = m.mm["IPC"][p], m.aa["IPC"][p], m.aa["IPC"][pa]
    comp, _ = expectativas_texto(v)
    inc = pd.Series({k: m.inc[a][p] for k, a in COMPONENTES_INC.items()})
    mayor = inc.abs().idxmax()
    b1 = (f"<b>El IPC de {mes_largo(p)} "
          + verbo(v, f"subió {pct(abs(v))}", f"cayó {pct(abs(v))}", "no varió") + " m/m"
          + (f", {comp}" if comp else "") + "</b>, con lo que la inflación anual "
          + verbo(aa - aa_a, f"subió a {pct(aa)}", f"bajó a {pct(aa)}", f"se mantuvo en {pct(aa)}")
          + f" ({pct(aa_a)} en {mes_largo(pa)}). El IPC sin volátiles varió {pct(m.mm['IPC sin volátiles'][p])} m/m y "
          f"se ubicó en {pct(m.aa['IPC sin volátiles'][p])} a/a. La mayor incidencia del mes provino de "
          f"{mayor.lower() if not mayor.startswith(('Bienes SV', 'Servicios SV')) else 'los ' + mayor.replace('SV', 'sin volátiles').lower()}"
          f" ({num(inc[mayor], 2)} pp.).")
    _, frase_exp = expectativas_texto(v)
    if frase_exp:                     # detalle de las expectativas, sin repetir la comparación
        detalle = frase_exp.split(": ", 1)[-1]
        b1 += f" {detalle[0].upper()}{detalle[1:]}"
    vel = m.vel
    col = lambda a: f"Velocidad {a}"  # noqa: E731
    vs, vs_a = vel[col("IPC sin volátiles")][p], vel[col("IPC sin volátiles")][pa]
    b2 = (f"<b>La velocidad del IPC sin volátiles se ubicó en {pct(vs)} anualizado</b> (promedio de los últimos tres "
          f"meses respecto de los tres anteriores, serie desestacionalizada), {frente_meta(vs)} la meta de {pct(META, 0)} y "
          + verbo(vs - vs_a, "por sobre", "por debajo de", "similar a") + f" la de {mes_largo(pa)} ({pct(vs_a)}). "
          f"Por componentes, la velocidad de los servicios sin volátiles fue {pct(vel[col('Servicios sin volátiles')][p])} "
          f"y la de los bienes sin volátiles, {pct(vel[col('Bienes sin volátiles')][p])}.")
    if VISION:
        b2 += f" {VISION}"
    return [b1, b2]


def destacados(m: Mes):
    p, pa = m.p, m.p - 1
    mm = lambda a, q=p: m.mm[a][q]  # noqa: E731
    aa = lambda a, q=p: m.aa[a][q]  # noqa: E731

    def mov(a, plural=False, q=p):  # "creció 0,5% m/m (2,3% a/a)"
        sube, baja, igual = ("crecieron", "cayeron", "no variaron") if plural else ("creció", "cayó", "no varió")
        return (verbo(mm(a, q), f"{sube} {pct(abs(mm(a, q)))}", f"{baja} {pct(abs(mm(a, q)))}", igual)
                + f" m/m ({pct(aa(a, q))} a/a)")

    b = bullets_flash(m)   # dato del mes, inflación anual y expectativas; tendencia (velocidad)

    t = (f"<b>El IPC sin volátiles registró una variación de {pct(mm('IPC sin volátiles'))} m/m y "
         f"{pct(aa('IPC sin volátiles'))} a/a</b> ({pct(aa('IPC sin volátiles', pa))} en {mes_largo(pa)})")
    if EXPECTATIVA_SV is not None:
        t += f", {comparar(mm('IPC sin volátiles'), EXPECTATIVA_SV)} lo esperado por la EEE ({pct(EXPECTATIVA_SV)} m/m)"
    b.append(t + f". Entre sus componentes, los bienes sin volátiles {mov('Bienes sin volátiles', True)} y los "
             f"servicios sin volátiles {mov('Servicios sin volátiles', True)}. Los servicios sin volátiles excluyendo "
             f"administrados e indexados {mov('Servicios_ Resto_sv', True)}.")

    v_vol = mm("IPC volátiles")
    b.append(f"<b>El IPC volátiles "
             + verbo(v_vol, f"creció {pct(abs(v_vol))}", f"cayó {pct(abs(v_vol))}", "no varió")
             + f" m/m y registró {pct(aa('IPC volátiles'))} a/a</b> ({pct(aa('IPC volátiles', pa))} en "
             f"{mes_largo(pa)}). Entre sus componentes, los alimentos volátiles {mov('Alim. Volát.', True)}, "
             f"la energía volátil {mov('Energía Volátiles')} y el resto de volátiles {mov('Resto volátiles')}.")

    b.append(f"Los alimentos no volátiles registraron una variación de {pct(aa('Alimentos no volátiles'))} a/a "
             f"y {pct(mm('Alimentos no volátiles'))} m/m, mientras que los alimentos volátiles variaron "
             f"{pct(aa('Alim. Volát.'))} a/a y {pct(mm('Alim. Volát.'))} m/m.")

    pr = m.prod
    alim = pr[pr.subsubcategoria.isin(["Alimentos no volátiles", "Alim. Resto_v", "FyV (proxy)_v"])]
    suben = alim[alim.var_mm.round(1) > 0].sort_values("var_mm", ascending=False).head(5)
    bajan = alim[alim.var_mm.round(1) < 0].sort_values("var_mm").head(4)
    fr = lambda df: lista([f"{comillas(r.glosa)} ({pct(r.var_mm)} m/m)" for r in df.itertuples()])  # noqa: E731
    t = ""
    if len(suben):
        t += f"Los alimentos que más aumentaron de precio en {mes_largo(p)} fueron {fr(suben)}. "
    if len(bajan):
        t += f"Por su parte, los que más disminuyeron fueron {fr(bajan)}."
    if t:
        b.append(t.strip())

    en = pr[pr.subcategoria == "Energía volátiles"].copy()
    en = en.reindex(en.var_aa.abs().sort_values(ascending=False).index).head(4)
    b.append(f"La energía volátil registró una variación de {pct(aa('Energía Volátiles'))} a/a y "
             f"{pct(mm('Energía Volátiles'))} m/m. Entre sus productos, "
             + lista([f"{comillas(r.glosa)} varió {pct(r.var_aa)} a/a ({pct(r.var_mm)} m/m)" for r in en.itertuples()])
             + ".")

    alza = pr[pr.inc_mm > 0].sort_values("inc_mm", ascending=False).head(3)
    baja = pr[pr.inc_mm < 0].sort_values("inc_mm").head(3)
    fi = lambda df: lista([f"{comillas(r.glosa)} ({pct(r.var_mm)} m/m; {num(r.inc_mm, 3)} pp.)"  # noqa: E731
                           for r in df.itertuples()])
    b.append(f"Los productos que más contribuyeron al alza fueron {fi(alza)}. Por su parte, los que más "
             f"contribuyeron a la baja fueron {fi(baja)}.")

    dif = ipc.difusion(m.d, "IPC")
    b.append(f"En términos de difusión, el {pct(dif[p])} de los productos registró una variación mensual "
             f"positiva en {mes_largo(p)}, versus {pct(dif[pa])} en {mes_largo(pa)}.")

    if COMENTARIO:
        b.append(COMENTARIO)
    return b


# ------------------------------------------------------------------ cuadros
FILAS_CUADRO = [  # (etiqueta, agregado, sangría)
    ("<b>IPC</b>", "IPC", 0), ("<b>IPC sin volátiles</b>", "IPC sin volátiles", 0),
    ("Bienes sin volátiles", "Bienes sin volátiles", 1), ("Alimentos no volátiles", "Alimentos no volátiles", 2),
    ("Bienes SV exc. alimentos", "Bienes sv. ex. alim.", 2), ("Servicios sin volátiles", "Servicios sin volátiles", 1),
    ("Administrados e indexados", "Servicios_A&I_sv", 2), ("Resto (exc. A&I)", "Servicios_ Resto_sv", 2),
    ("<b>IPC volátiles</b>", "IPC volátiles", 0), ("Energía volátiles", "Energía Volátiles", 1),
    ("Electricidad", "Electricidad_v", 2), ("Combustibles", "Combustible_v", 2),
    ("Alimentos volátiles", "Alim. Volát.", 1), ("Alimentos exc. FyV", "Alim. Resto_v", 2),
    ("Frutas y verduras", "FyV (proxy)_v", 2), ("Resto volátiles", "Resto volátiles", 1),
    ("Bienes volátiles", "Bienes volát.", 2), ("Servicios volátiles", "Servicios volát.", 2),
    ("Administrados e indexados", "Servicios_A&I_v", 3), ("Resto (exc. A&I)", "Servicios_Resto_v", 3),
]


def cuadro_agregados(m: Mes):
    p, pa = m.p, m.p - 1
    enc = ["", "Peso", f"m/m\n{mes_corto(pa)}", f"m/m\n{mes_corto(p)}", f"Incid. m/m\n{mes_corto(p)}",
           f"a/a\n{mes_corto(pa)}", f"a/a\n{mes_corto(p)}", f"Acum.\n{p.year}"]
    filas = [enc]
    for etq, a, s in FILAS_CUADRO:
        inc = sum(m.inc[x][p] for x in ("IPC sin volátiles", "IPC volátiles")) if a == "IPC" else m.inc[a][p]
        filas.append(["&nbsp;" * 4 * s + etq, num(m.d["pesos"][a]), pct(m.mm[a][pa]), pct(m.mm[a][p]),
                       num(inc, 2), pct(m.aa[a][pa]), pct(m.aa[a][p]), pct(m.acumulado(a))])
    titulo = "Cuadro 1: Inflación mensual, anual e incidencias (%, pp.)"
    nota = ("Nota: agregados calculados con los índices por producto del INE (canasta 2023=100) y la clasificación "
            "de productos volátiles del Banco Central; A&I = administrados e indexados. Las cifras del IPC total "
            "corresponden a las publicadas por el INE. Fuente: INE y Banco Central de Chile.")
    return titulo, filas, nota


def cuadro_productos(m: Mes):
    pr = m.prod
    top = pr.reindex(pr.inc_mm.abs().sort_values(ascending=False).index).head(15).sort_values("inc_mm", ascending=False)
    filas = [["Categoría", "Producto", "Pond.", "var. m/m", "inc. m/m"]]
    for r in top.itertuples():
        filas.append([r.subcategoria, r.glosa.capitalize(), num(r.ponderacion, 2), pct(r.var_mm), num(r.inc_mm, 3)])
    titulo = (f"Cuadro 2: 15 productos con mayor incidencia absoluta en la variación mensual del IPC, "
              f"{mes_largo(m.p)} {m.p.year} (%, pp.)")
    return titulo, filas, "Fuente: INE."


# ------------------------------------------------------------------ figuras
class Figura:
    """Gráfico de la minuta: número, título, unidad, fuente (y nota), imagen y datos."""
    def __init__(self, num, titulo, unidad, png, datos, fuente="INE y Banco Central de Chile", nota=None):
        self.num, self.titulo, self.unidad, self.png, self.datos = num, titulo, unidad, png, datos
        self.fuente, self.nota = fuente, nota


NOTA_CANASTA = ("Hasta dic-2023, agregados empalmados del Banco Central (canasta 2018); desde ene-2024, canasta "
                "2023=100 del INE (línea punteada).")
NOTA_VELOCIDAD = ("Velocidad: variación del promedio de los últimos 3 meses respecto de los 3 meses anteriores, "
                  "anualizada, ((PROMEDIO(I_t-2..I_t) / PROMEDIO(I_t-5..I_t-3))^4 − 1) × 100, de los índices "
                  "desestacionalizados (STL). El IPC sin volátiles agrega bienes y servicios sin volátiles, "
                  "desestacionalizados por separado, con sus ponderaciones de la canasta 2023.")


def generar_figuras(m: Mes):
    FIGURAS.mkdir(parents=True, exist_ok=True)
    for f in FIGURAS.glob("fig*.png"):
        f.unlink()
    p, ini = m.p, pd.Period(INICIO_GRAFICOS, "M")
    rng = lambda s: s.loc[ini:p]  # noqa: E731
    figs = []
    nueva = lambda: FIGURAS / f"fig{len(figs) + 1:02d}.png"  # noqa: E731
    cc = ipc.CAMBIO_CANASTA

    def agregar(titulo, unidad, png, datos, **kw):
        figs.append(Figura(len(figs) + 1, titulo, unidad, png, pd.DataFrame(datos), **kw))

    d1 = {"Var. % a/a": rng(m.aa["IPC"]), "Var. % m/m (der.)": rng(m.mm["IPC"])}
    agregar("Inflación total", "(var. % a/a y m/m)",
            g.lineas_barras(nueva(), {"Var. % a/a": d1["Var. % a/a"]}, d1["Var. % m/m (der.)"], cc), d1,
            nota=NOTA_CANASTA)

    cats = {"IPC total": "IPC", "Alim. volátiles": "Alim. Volát.", "Bienes SV": "Bienes sin volátiles",
            "Energía volátil": "Energía Volátiles", "Resto volátiles": "Resto volátiles",
            "Servicios SV": "Servicios sin volátiles"}
    var = pd.Series({k: m.mm[a][p] for k, a in cats.items()})
    inc = pd.Series({k: (var["IPC total"] if a == "IPC" else m.inc[a][p]) for k, a in cats.items()})
    agregar("IPC y agregados con y sin volátiles", f"(var. % m/m e incidencias en pp., {mes_largo(p)} {p.year})",
            g.barras_mes(nueva(), var, inc), {"Var. % m/m": var, "Incidencia (pp.)": inc}, fuente="INE")

    comp = {"Bienes SV": "Bienes sin volátiles", "Servicios SV": "Servicios sin volátiles",
            "Energía volátil": "Energía Volátiles", "Alim. volátiles": "Alim. Volát.",
            "Resto volátiles": "Resto volátiles"}
    incs = {k: rng(ipc.incidencia(m.d, a, 12)) for k, a in comp.items()}
    agregar("Incidencias en la inflación anual", "(var. % a/a e incidencias en pp.)",
            g.incidencias_apiladas(nueva(), rng(m.aa["IPC"]), incs, linea_canasta=cc),
            {"IPC total": rng(m.aa["IPC"]), **incs}, nota=NOTA_CANASTA)

    d4 = {"IPC total": rng(m.aa["IPC"]), "IPC sin volátiles": rng(m.aa["IPC sin volátiles"])}
    agregar("IPC total e IPC sin volátiles", "(var. % a/a)",
            g.lineas_barras(nueva(), d4, linea_canasta=cc, meta=META), d4, nota=NOTA_CANASTA)

    d5 = {"Servicios SV": rng(m.aa["Servicios sin volátiles"]),
          "Administrados e indexados": rng(m.aa["Servicios_A&I_sv"]),
          "Resto (exc. A&I)": rng(m.aa["Servicios_ Resto_sv"])}
    agregar("IPC servicios sin volátiles", "(var. % a/a)", g.lineas_barras(nueva(), d5, linea_canasta=cc), d5,
            nota=NOTA_CANASTA)

    v = m.vel
    d6 = {"IPC sin volátiles": rng(v["Velocidad IPC sin volátiles"]),
          "Bienes SV": rng(v["Velocidad Bienes sin volátiles"]),
          "Servicios SV": rng(v["Velocidad Servicios sin volátiles"])}
    agregar("Velocidad del IPC sin volátiles", "(var. anualizada del promedio móvil trimestral, %, series desestacionalizadas)",
            g.lineas_barras(nueva(), d6, meta=META), d6, fuente="Gerencia de Estudios en base a INE y Banco Central "
            "de Chile", nota=NOTA_VELOCIDAD)

    hist = m.d["dif_hist"]
    for a, nombre in [("IPC", "IPC total"), ("IPC sin volátiles", "IPC sin volátiles"),
                      ("Bienes sin volátiles", "IPC bienes sin volátiles"),
                      ("Servicios sin volátiles", "IPC servicios sin volátiles"),
                      ("Alimentos no volátiles", "IPC alimentos no volátiles"),
                      ("Bienes sv. ex. alim.", "IPC bienes sin volátiles exc. alimentos"),
                      ("Servicios_A&I_sv", "IPC servicios sin volátiles A&I"),
                      ("Servicios_ Resto_sv", "IPC servicios sin volátiles exc. A&I")]:
        h = hist[hist.agregado == a].pivot(index="mes", columns="estadistico", values="valor")
        dif = ipc.difusion(m.d, a).loc[:p]
        por_anio = lambda y: dif[dif.index.year == y].set_axis(dif[dif.index.year == y].index.month)  # noqa: E731
        agregar(f"Difusión: {nombre}", "(% de productos con var. mensual positiva)",
                g.difusion(nueva(), h, por_anio(p.year - 1), por_anio(p.year), p.year),
                {"Mín 2019-22": h["min"], "Máx 2019-22": h["max"], "Prom. 2019-22": h["prom"],
                 str(p.year - 1): por_anio(p.year - 1), str(p.year): por_anio(p.year)}, fuente="INE",
                nota="Banda y promedio 2019-2022: difusión de la canasta 2018 (subclases); líneas y puntos: productos "
                     "de la canasta 2023.")
    return figs


# ------------------------------------------------------------------ Base_IPC.xlsx
def _sin_html(x):
    return re.sub(r"<[^>]+>", "", str(x)).replace("&nbsp;", " ") if isinstance(x, str) else x


def formulas_velocidad(ws, n):
    """Hoja Velocidad (A: fecha; B-D: índices sa de bienes SV, servicios SV e IPC SV; E-J: velocidad y var. m/m de
    cada uno). La velocidad y la var. m/m quedan como fórmulas sobre las columnas B-D:
    velocidad = ((PROMEDIO(t-2..t) / PROMEDIO(t-5..t-3))^4 - 1) x 100 ; var. m/m = (I_t / I_t-1 - 1) x 100."""
    ultima = n + 1
    for k, x in enumerate("BCD"):
        cv, cm = "EGI"[k], "FHJ"[k]
        for r_ in range(2, ultima + 1):
            ws[f"{cv}{r_}"] = (f"=((AVERAGE({x}{r_ - 2}:{x}{r_})/AVERAGE({x}{r_ - 5}:{x}{r_ - 3}))^4-1)*100"
                               if r_ >= 7 else None)
            ws[f"{cm}{r_}"] = f"=({x}{r_}/{x}{r_ - 1}-1)*100" if r_ >= 3 else None
    for fila in ws.iter_rows(min_row=2, max_row=ultima):
        fila[0].number_format = "mmm-yy"
        for celda in fila[1:]:
            celda.number_format = "0.00"


def _leer_hoja(ws):
    """Encabezado (fila 1) y filas de una hoja de Base_IPC.xlsx (openpyxl)."""
    filas = list(ws.iter_rows())
    return filas[0], filas[1:]


def hojas_sa(m: Mes, sc_nuevos: pd.DataFrame, wb_destino, log=print):
    """Agrega al libro de resultados las hojas Indices_SA (índices por subclase desestacionalizados con X-13 y
    calendario chileno, mismo diseño que Indices) y Agregados_SA (las fórmulas de Agregados de Base_IPC.xlsx apuntando
    a Indices_SA, con los ponderadores de Subclases). Usa la historia de Indices de Base_IPC.xlsx (desde 2018) más
    los meses recién publicados."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    if not BASE_XLSX.exists():
        log("Aviso: no existe Base_IPC.xlsx; no se arman Indices_SA ni Agregados_SA.")
        return
    base = openpyxl.load_workbook(BASE_XLSX)
    if not {"Indices", "Agregados"} <= set(base.sheetnames):
        log("Aviso: Base_IPC.xlsx no tiene las hojas Indices y Agregados; no se arman Indices_SA ni Agregados_SA.")
        return
    cab, filas = _leer_hoja(base["Indices"])
    clave = lambda v: v.strftime("%Y-%m") if hasattr(v, "strftime") else str(v)  # noqa: E731
    meses = {j: pd.Period(clave(c.value), "M") for j, c in enumerate(cab) if j >= 2 and c.value is not None}
    datos = {}
    for f in filas:
        cod = f[0].value
        if cod is None or str(cod).strip() == "":
            continue
        datos[str(cod).strip()] = pd.Series({p: f[j].value for j, p in meses.items()
                                             if isinstance(f[j].value, (int, float))}, dtype=float)
    hist = pd.DataFrame(datos).sort_index()
    hist = hist.combine_first(sc_nuevos) if hist.empty else sc_nuevos.combine_first(hist)
    hist = hist.loc[:m.p].dropna(how="all")
    sa, metodo = desestacionalizacion.indices_sa(hist, INPUTS, log)
    if sa is None:
        return
    rojo, blanco = PatternFill("solid", fgColor="EC0000"), Font(bold=True, color="FFFFFF")

    ws = wb_destino.create_sheet("Indices_SA")
    for j, c in enumerate(cab, start=1):
        d = ws.cell(1, j, c.value)
        d.number_format, d.fill, d.font = c.number_format, rojo, blanco
    for i, f in enumerate(filas, start=2):
        cod = str(f[0].value).strip() if f[0].value is not None else ""
        if not cod:
            continue
        ws.cell(i, 1, f[0].value)
        ws.cell(i, 2, f[1].value)
        if cod in sa.columns:
            for j, p in meses.items():
                v = sa[cod].get(p)
                if v is not None and np.isfinite(v):
                    ws.cell(i, j + 1, round(float(v), 4))
    n = len(filas) + 3
    ws.cell(n, 1, "Desestacionalización: X-13ARIMA-SEATS por subclase (log, ARIMA automático, outliers) con "
                  "regresores de calendario chileno (días hábiles y Semana Santa). Método por subclase: "
                  + "; ".join(f"{k}: {v}" for k, v in metodo.value_counts().items()) + ".")
    ws.freeze_panes = "C2"

    wa = wb_destino.create_sheet("Agregados_SA")
    for fila in base["Agregados"].iter_rows():
        for c in fila:
            v = c.value
            if isinstance(v, str) and v.startswith("="):
                v = v.replace("Indices!", "Indices_SA!")
            d = wa.cell(c.row, c.column, v)
            d.number_format = c.number_format
            if c.row == 1:
                d.fill, d.font = rojo, blanco
    wa.freeze_panes = "C2"
    log(f"Indices_SA y Agregados_SA listos ({len(sa.columns)} subclases).")


def guardar_base(m: Mes, ruta=BASE_NUEVA, ruta_celdas=BASE_CELDAS, con_x13=True):
    """Lo que la minuta deja en Base_IPC.xlsx:
    * hojas Cuadro 1 y Cuadro 2 (como en el PDF) y Velocidad (desde ene-2014: índices desestacionalizados de bienes
      SV, servicios SV e IPC SV, y su velocidad y var. m/m como fórmulas), que se pegan desde A1 (libro `ruta`);
    * los índices publicados de los últimos MESES_INDICES meses en las hojas Indices (172 subclases) y Productos
      (283 productos): solo se reemplazan esas celdas, buscando el mes en la fila 1 y el código en la columna A
      (libro `ruta_celdas`).
    Las demás hojas del libro no se tocan."""
    from openpyxl.styles import Alignment, Font, PatternFill

    def encabezado(ws):
        for celda in ws[1]:
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", start_color="EC0000")
            celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    hojas = {}
    for nombre, (tit, filas, nota) in {"Cuadro 1": cuadro_agregados(m), "Cuadro 2": cuadro_productos(m)}.items():
        enc = [_sin_html(c).replace("\n", " ") for c in filas[0]]
        enc[0] = enc[0] or "Agregado"
        hojas[nombre] = pd.DataFrame([[_sin_html(c) for c in f] for f in filas[1:]], columns=enc)
    vel = m.vel.copy()
    vel.index = vel.index.to_timestamp()
    hojas["Velocidad"] = vel.rename_axis("Fecha").reset_index()

    ruta.parent.mkdir(parents=True, exist_ok=True)
    try:
        with pd.ExcelWriter(ruta, engine="openpyxl") as xl:
            for hoja, df in hojas.items():
                df.to_excel(xl, sheet_name=hoja, index=False)
                ws = xl.sheets[hoja]
                encabezado(ws)
                ws.freeze_panes = "B2"
                ws.column_dimensions["A"].width = 12 if hoja == "Velocidad" else 32
                for col in ws.iter_cols(min_col=2, max_col=ws.max_column):
                    ws.column_dimensions[col[0].column_letter].width = 16
                if hoja == "Velocidad":
                    formulas_velocidad(ws, len(df))
                    ws.cell(len(df) + 3, 1, NOTA_VELOCIDAD)

        # Indices (subclases) y Productos: índice 2023=100 de los últimos meses publicados
        I, sub = m.d["indices"], m.d["subclase_de"]
        meses = [q for q in I.index if q <= m.p][-MESES_INDICES:]
        w = m.d["matriz"]["ponderacion"]
        sc = pd.DataFrame({cod: (I.loc[meses, g_.index] * w[g_.index]).sum(axis=1) / w[g_.index].sum()
                           for cod, g_ in sub.reindex(I.columns).groupby(sub.reindex(I.columns))})
        with pd.ExcelWriter(ruta_celdas, engine="openpyxl") as xl:
            for hoja, tabla, cod in [("Indices", sc, "Código subclase"), ("Productos", I.loc[meses], "Código producto")]:
                df = tabla.round(4).T
                df.columns = [q.strftime("%Y-%m") for q in df.columns]
                df.rename_axis(cod).reset_index().to_excel(xl, sheet_name=hoja, index=False)
        if con_x13:                       # Indices_SA y Agregados_SA (X-13 con calendario chileno)
            import openpyxl
            wb = openpyxl.load_workbook(ruta)
            hojas_sa(m, sc, wb)
            wb.save(ruta)
    except PermissionError:
        print(f"Aviso: no pude guardar {ruta}. Ciérralo y vuelve a correr.")
        return None
    return ruta


# ------------------------------------------------------------------ documento PDF (formato Santander)
E = {
    "titulo": ParagraphStyle("titulo", fontName="Helvetica-Bold", fontSize=15, leading=19, textColor=ROJO_SANTANDER),
    "fecha": ParagraphStyle("fecha", fontName="Helvetica-Bold", fontSize=10.5, leading=14, spaceBefore=8),
    "autor": ParagraphStyle("autor", fontName="Helvetica-Oblique", fontSize=9, leading=12, textColor=GRIS_TEXTO),
    "h1": ParagraphStyle("h1", fontName="Helvetica-Bold", fontSize=14, leading=18, textColor=ROJO_SANTANDER,
                         spaceBefore=6, spaceAfter=6),
    "cuerpo": ParagraphStyle("cuerpo", fontName="Helvetica", fontSize=9.5, leading=13, alignment=TA_JUSTIFY),
    "celda": ParagraphStyle("celda", fontName="Helvetica", fontSize=7.8, leading=9.2),
    "celda_c": ParagraphStyle("celda_c", fontName="Helvetica-Bold", fontSize=7.8, leading=9.2, alignment=TA_CENTER,
                              textColor=colors.white),
    "caption": ParagraphStyle("caption", fontName="Helvetica", fontSize=9, leading=11, alignment=TA_CENTER,
                              spaceBefore=10, spaceAfter=4),
    "nota": ParagraphStyle("nota", fontName="Helvetica", fontSize=7.3, leading=9, spaceBefore=3,
                           alignment=TA_JUSTIFY, textColor=GRIS_TEXTO),
    "fig": ParagraphStyle("fig", fontName="Helvetica-Bold", fontSize=8.5, leading=10.5),
    "unidad": ParagraphStyle("unidad", fontName="Helvetica", fontSize=7, leading=9, textColor=GRIS_TEXTO),
    "fuente": ParagraphStyle("fuente", fontName="Helvetica", fontSize=6.5, leading=8, textColor=GRIS_TEXTO),
}


def esc(texto):
    """Escapa '&' para reportlab (A&I), respetando entidades ya escritas."""
    return re.sub(r"&(?!(amp|nbsp|lt|gt);)", "&amp;", str(texto))


def tabla_pdf(titulo, filas, nota, ancho, anchos):
    datos = [[Paragraph(esc(c).replace("\n", "<br/>"), E["celda_c"]) for c in filas[0]]]
    datos += [[Paragraph(esc(c), E["celda"]) if j < 2 and not str(c)[:1].isdigit() and not str(c).startswith("$")
               else c for j, c in enumerate(f)] for f in filas[1:]]
    t = Table(datos, colWidths=[ancho * a for a in anchos], repeatRows=1)
    estilo = [("FONT", (0, 0), (-1, -1), "Helvetica", 7.8), ("ALIGN", (1, 1), (-1, -1), "CENTER"),
              ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("BACKGROUND", (0, 0), (-1, 0), ROJO_SANTANDER),
              ("LINEBELOW", (0, -1), (-1, -1), 0.8, ROJO_SANTANDER),
              ("TOPPADDING", (0, 0), (-1, -1), 1.8), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.8)]
    estilo += [("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F2F2F2")) for i in range(2, len(datos), 2)]
    t.setStyle(TableStyle(estilo))
    return KeepTogether([Paragraph(f"<b>{esc(titulo)}</b>", E["caption"]), t, Paragraph(esc(nota), E["nota"])])


def grilla(figs, ancho):
    """Dos gráficos por fila: 'Gráfico N: título', unidad, imagen y fuente (como la Minuta de Remuneraciones)."""
    w = ancho / 2 - 0.3 * cm

    def bloque(f):
        fuente = f"Fuente: {f.fuente}." + (f" {f.nota}" if f.nota else "")
        return [Paragraph(esc(f"Gráfico {f.num}: {f.titulo}"), E["fig"]), Paragraph(esc(f.unidad), E["unidad"]),
                Image(str(f.png), width=w, height=w * g.TAM[1] / g.TAM[0]), Paragraph(esc(fuente), E["fuente"])]

    celdas = [bloque(f) for f in figs]
    filas = [celdas[i:i + 2] for i in range(0, len(celdas), 2)]
    if len(filas[-1]) == 1:
        filas[-1].append("")
    t = Table(filas, colWidths=[ancho / 2] * 2)
    t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                           ("RIGHTPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 10)]))
    return t


def anexo(figs_sub, ancho):
    nota = ("Cada página muestra dos subclases de la canasta 2023, en el orden de la estructura del IPC. "
            "Perfil: variación mensual por mes calendario, con el promedio 2013-2019 y una banda de ±1 desviación "
            "estándar (solo subclases con al menos cuatro años de datos en ese período). Incidencia en pp. de la "
            "variación mensual del IPC. Clasificación analítica según la matriz de volátiles del Banco Central, por "
            "mayoría de ponderación de los productos de la subclase. Series: empalme de subclases del Banco "
            "Central (1989-2023) y, desde enero de 2024, índices por subclase del INE base 2023. "
            "Fuente: INE y Banco Central de Chile.")
    w = ancho * 0.86
    h = [PageBreak(), Paragraph("Anexo: gráficos por subclase", E["h1"]), Paragraph(esc(nota), E["nota"])]
    h += [Image(str(r), width=w, height=w * 6.4 / 10, hAlign="CENTER") for r in figs_sub]
    return h


def armar_pdf(m: Mes, figs, ruta, figs_sub=()):
    from reportlab.platypus import Spacer
    izq = der = 2 * cm
    ancho = letter[0] - izq - der

    def pagina(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(ROJO_SANTANDER)
        canvas.setLineWidth(2)
        canvas.line(izq, letter[1] - 1.4 * cm, letter[0] - der, letter[1] - 1.4 * cm)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(GRIS_TEXTO)
        canvas.drawString(izq, 1.3 * cm, f"Minuta IPC {mes_largo(m.p)} {m.p.year} | {AUTOR}")
        canvas.setFillColor(colors.black)
        canvas.drawCentredString(letter[0] / 2, 1.3 * cm, str(doc.page))
        canvas.restoreState()

    doc = SimpleDocTemplate(str(ruta), pagesize=letter, leftMargin=izq, rightMargin=der, topMargin=2.2 * cm,
                            bottomMargin=2.2 * cm, title=f"Minuta IPC {mes_largo(m.p)} {m.p.year}", author=AUTOR)
    hoy = dt.date.today()
    resultados = destacados(m)
    h = [
        Paragraph(esc(titulo(m)), E["titulo"]),
        Paragraph(f"{hoy.day} de {MESES_LARGOS[hoy.month - 1]} de {hoy.year}", E["fecha"]),
        Paragraph(f"Autor: {AUTOR}", E["autor"]), Spacer(1, 4),
        HRFlowable(width="100%", thickness=1.2, color=ROJO_SANTANDER, spaceAfter=8),
        Paragraph("Principales resultados", E["h1"]),
        ListFlowable([ListItem(Paragraph(esc(x), E["cuerpo"]), value="■", bulletColor=ROJO_SANTANDER,
                               bulletFontSize=7) for x in resultados],
                     bulletType="bullet", start="■", leftIndent=14, bulletOffsetY=-1),
        PageBreak(),
        Paragraph("Cuadros", E["h1"]),
        tabla_pdf(*cuadro_agregados(m), ancho, [0.27, 0.09, 0.09, 0.09, 0.1, 0.09, 0.09, 0.09]),
        tabla_pdf(*cuadro_productos(m), ancho, [0.22, 0.48, 0.1, 0.1, 0.1]),
        PageBreak(),
        Paragraph("Gráficos", E["h1"]), grilla(figs[:6], ancho),
        PageBreak(),
        Paragraph("Difusión inflacionaria", E["h1"]), grilla(figs[6:], ancho),
    ]
    if figs_sub:
        h += anexo(figs_sub, ancho)
    try:
        doc.build(h, onFirstPage=pagina, onLaterPages=pagina)
    except PermissionError:
        sys.exit(f"No pude guardar {ruta}: está abierto. Ciérralo y vuelve a correr.")
    return ruta


# ------------------------------------------------------------------ presentación (formato_graficos.py)
def _importar_formato():
    """formato_graficos.py: variable FORMATO_GRAFICOS_DIR, carpeta formato/ del repositorio o el Manual de Estilo
    de SharePoint (<...>\\General\\00_Administrativos\\Manual de Estilo), subiendo desde esta carpeta."""
    import os
    candidatos = [Path(os.environ["FORMATO_GRAFICOS_DIR"])] if os.environ.get("FORMATO_GRAFICOS_DIR") else []
    for p in [CODE, *CODE.parents]:
        candidatos += [p / "formato"] + [p / adm / "Manual de Estilo" for adm in MANUAL_ESTILO]
    carpeta = next((c for c in candidatos if (c / "formato_graficos.py").is_file()), None)
    if carpeta is None:
        return None
    sys.path.insert(0, str(carpeta))
    import formato_graficos
    print(f"  Formato: {carpeta / 'formato_graficos.py'}")
    return formato_graficos


def _partes_negrita(texto):
    """'<b>a</b> b' -> [('a', True), (' b', False)] (sin otras marcas HTML)."""
    texto = texto.replace("&nbsp;", " ")
    return [(t, i % 2 == 1) for i, t in enumerate(re.split(r"</?b>", texto)) if t]


def presentacion(m: Mes, figs):
    """Portada, principales resultados, Cuadros 1 y 2 (tablas nativas) y los gráficos de la minuta, dos por lámina
    (sin anexo), con la plantilla de formato_graficos.py."""
    fg = _importar_formato()
    if fg is None:
        print("  Aviso: no encontré formato_graficos.py (formato/ o Manual de Estilo): no se genera la presentación.\n"
              "     Para indicar la carpeta: variable FORMATO_GRAFICOS_DIR.")
        return None
    from pptx.dml.color import RGBColor
    from pptx.oxml.ns import qn
    from pptx.util import Cm, Pt

    p = m.p
    prs = fg.nueva_presentacion()
    n = [1]
    pie_texto = f"Minuta IPC {mes_largo(p)} {p.year}  |  {AUTOR}"
    gris = getattr(fg, "GRIS_TEXTO", (89, 89, 89))
    letra = fg.tipografia("fuente")

    def lamina(titulo_lam):
        n[0] += 1
        return fg.lamina(prs, titulo_lam, n[0], pie_texto=pie_texto)

    hoy = dt.date.today()
    fg.portada(prs, "Inflación (IPC)", f"{mes_largo(p).capitalize()} {p.year}", autor=AUTOR,
               fecha=f"{hoy.day:02d} de {MESES_LARGOS[hoy.month - 1]} de {hoy.year}")

    # principales resultados: tantas láminas como haga falta (~1.300 caracteres por lámina)
    grupos, actual, largo = [], [], 0
    for b in destacados(m):
        n_car = len(re.sub(r"<[^>]+>", "", b))
        if actual and largo + n_car > 1300:
            grupos.append(actual)
            actual, largo = [], 0
        actual.append(b)
        largo += n_car
    grupos.append(actual)
    for k, grupo in enumerate(grupos):
        lam = lamina("Principales resultados" + (" (cont.)" if k else ""))
        tf = lam.shapes.add_textbox(Cm(1.5), Cm(2.6), Cm(30.8), Cm(15)).text_frame
        tf.word_wrap = True
        for i, texto in enumerate(grupo):
            par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            par.space_after = Pt(8)
            pPr = par._p.get_or_add_pPr()
            pPr.set("marL", str(Cm(0.6)))
            pPr.set("indent", str(-Cm(0.6)))
            clr = pPr.makeelement(qn("a:buClr"), {})
            clr.append(clr.makeelement(qn("a:srgbClr"), {"val": "EC0000"}))
            pPr.append(clr)
            pPr.append(pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"}))
            pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "■"}))
            for parte, negrita in _partes_negrita(texto):
                run = par.add_run()
                run.text = parte
                run.font.bold = negrita
                run.font.name = letra
                run.font.size = Pt(13)
                run.font.color.rgb = RGBColor(*gris)

    # cuadros (tablas nativas)
    for (tit, filas, nota), anchos in [(cuadro_agregados(m), [7.0] + [3.4] * 7),
                                       (cuadro_productos(m), [7.0, 13.6, 3.4, 3.4, 3.4])]:
        lam = lamina(re.sub(r"^Cuadro \d+: ", "", tit).rstrip(".") if len(filas) > 17
                     else "15 productos con mayor incidencia en el IPC del mes")
        alto_fila = min(0.66, 13.2 / len(filas))
        tabla = lam.shapes.add_table(len(filas), len(filas[0]), Cm(1.5), Cm(2.7), Cm(sum(anchos)),
                                     Cm(alto_fila) * len(filas)).table
        for j, a in enumerate(anchos):
            tabla.columns[j].width = Cm(a)
        for i, fila in enumerate(filas):
            negrita_fila = "<b>" in str(fila[0])
            for j, texto in enumerate(fila):
                celda = tabla.cell(i, j)
                celda.text = _sin_html(str(texto)).replace("\n", " ") if i == 0 else _sin_html(str(texto))
                celda.margin_top = celda.margin_bottom = 0
                celda.fill.solid()
                celda.fill.fore_color.rgb = (RGBColor(0xEC, 0, 0) if i == 0 else
                                             RGBColor(0xF2, 0xF2, 0xF2) if i % 2 == 0 else RGBColor(255, 255, 255))
                for par in celda.text_frame.paragraphs:
                    par.alignment = 1 if (j == 0 or (j == 1 and len(anchos) == 5)) and i else 2
                    for run in par.runs:
                        run.font.size = Pt(10 if i == 0 else 9)
                        run.font.bold = i == 0 or negrita_fila
                        run.font.name = letra
                        run.font.color.rgb = RGBColor(255, 255, 255) if i == 0 else RGBColor(0, 0, 0)
            tabla.rows[i].height = Cm(alto_fila)
        nota_txt = re.sub(r"^Nota: |\s*Fuente: .*$", "", nota)
        fuente = re.search(r"Fuente: (.*?)\.?$", nota)
        fg.pie(lam, Cm(1.5), Cm(2.8) + Cm(alto_fila) * len(filas), Cm(30.8),
               fuente.group(1) if fuente else "INE", nota_txt or None, h=Cm(1.4))

    # gráficos: dos por lámina
    titulos = {1: "Inflación total y agregados", 3: "Incidencias e IPC sin volátiles",
               5: "Servicios sin volátiles y velocidad"}
    for k in range(0, len(figs), 2):
        par_f = figs[k:k + 2]
        lam = lamina(titulos.get(par_f[0].num, "Difusión inflacionaria"))
        for f, x in zip(par_f, (Cm(1.5), Cm(17.6))):
            fg._caja_texto(lam, f"Gráfico {f.num}: {f.titulo}", x, Cm(2.5), Cm(15), Cm(0.9),
                           fg.tipografia("titulo"), 13, negrita=True)
            fg._caja_texto(lam, f.unidad, x, Cm(3.3), Cm(15), Cm(0.7), letra, 10, color=gris)
            lam.shapes.add_picture(str(f.png), x, Cm(4.1), width=Cm(15))
            fg.pie(lam, x, Cm(4.1) + Cm(15 * g.TAM[1] / g.TAM[0]) + Cm(0.1), Cm(15), f.fuente, f.nota, h=Cm(1.6))

    ruta = SALIDA / f"Presentación_IPC_{mes_largo(p)}_{p.year}.pptx"
    try:
        prs.save(ruta)
    except PermissionError:
        sys.exit(f"No pude guardar {ruta}: está abierta. Ciérrala y vuelve a correr.")
    print(f"Presentación: {ruta} ({n[0]} láminas)")
    try:
        pdf = fg.exportar_pdf(ruta)
        if pdf:
            print(f"PDF de la presentación: {pdf}")
    except Exception as e:  # noqa: BLE001
        print(f"Aviso: no pude exportar el PDF de la presentación ({e}); el PPTX quedó listo.")
    return ruta


def archivar_anteriores():
    """Como la Minuta IMCE: mueve las minutas y presentaciones anteriores (PDF y PPTX sueltos en Outputs) a
    Outputs/<año>/, con la fecha al inicio del nombre (AAAAMMDD_<nombre>): la que el nombre ya traiga o, si no
    tiene, la de su última modificación. Así en Outputs queda solo la del mes; Base_IPC.xlsx se queda en Outputs."""
    if not SALIDA.exists():
        return
    for archivo in sorted(SALIDA.iterdir()):
        if not archivo.is_file() or archivo.suffix.lower() not in (".pdf", ".pptx") or archivo.name.startswith("~$"):
            continue
        fecha_nombre = re.match(r"(\d{8})_", archivo.name)
        if fecha_nombre:
            fecha, nombre = pd.to_datetime(fecha_nombre.group(1), format="%Y%m%d", errors="coerce"), archivo.name
        else:
            fecha = pd.Timestamp(dt.datetime.fromtimestamp(archivo.stat().st_mtime))
            nombre = f"{fecha:%Y%m%d}_{archivo.name}"
        if pd.isna(fecha):
            continue
        destino = SALIDA / str(fecha.year) / nombre
        destino.parent.mkdir(parents=True, exist_ok=True)
        try:
            archivo.replace(destino)
            print(f"  {archivo.name} -> {destino.parent.name}/{destino.name}")
        except PermissionError:
            print(f"  Aviso: no pude mover {archivo.name}: está abierto. Ciérralo y vuelve a correr.")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--sin-descarga", action="store_true", help="usar los Excel ya guardados en Inputs/INE/")
    ap.add_argument("--mes", help="mes del reporte AAAA-MM (por defecto, el último publicado)")
    ap.add_argument("--sin-anexo", action="store_true", help="omitir el anexo de gráficos por subclase")
    ap.add_argument("--sin-presentacion", action="store_true", help="no generar la presentación")
    ap.add_argument("--sin-x13", action="store_true",
                    help="no actualizar Indices_SA ni Agregados_SA (desestacionalización X-13, ~2-3 minutos)")
    ap.add_argument("--via-excel", action="store_true",
                    help="cortafuego: Excel (oculto) descarga y corre todo (automático si Python no tiene internet "
                         "y existe Lanzador_IPC.xlsm)")
    ap.add_argument("--desde-macro", action="store_true",
                    help="sin red: usa lo que descargó la macro de Excel; la macro pega en Base_IPC.xlsx")
    args, _ = ap.parse_known_args()   # parse_known_args: Spyder agrega sus propios argumentos
    cortafuego.escribir_manifiesto(MANIFIESTO, [("INE", url, f"Inputs\\INE\\{nombre}")
                                                for nombre, url in ipc.ARCHIVOS.items()])
    requeridos = ["matriz_productos.csv", "historico_bcch_indices.csv", "pesos_canasta_2018.csv",
                  "difusion_historica.csv"] + ([] if args.sin_anexo else ["subclases_bcch_1989_2023.csv"])
    faltan = [f for f in requeridos if not (INSUMOS / f).is_file()]
    if faltan:
        sys.exit(f"Faltan insumos en {INSUMOS}:\n    " + "\n    ".join(faltan))
    if not (args.sin_descarga or args.desde_macro) and cortafuego.usar_excel(
            PROYECTO, next(iter(ipc.ARCHIVOS.values())), args.via_excel):
        extra = ((["--mes", args.mes] if args.mes else []) + (["--sin-anexo"] if args.sin_anexo else [])
                 + (["--sin-presentacion"] if args.sin_presentacion else [])
                 + (["--sin-x13"] if args.sin_x13 else []))
        cortafuego.correr_via_excel(PROYECTO, Path(__file__).name, extra)
        return
    if not (args.sin_descarga or args.desde_macro):
        print("Descargando índices del INE...")
        ipc.descargar(DATOS)
    d = ipc.cargar(DATOS, INSUMOS)
    p = pd.Period(args.mes, "M") if args.mes else d["agregados"].index[-1]
    print(f"Mes del reporte: {mes_largo(p)} {p.year}")
    if all(v is None for v in EXPECTATIVAS.values()):
        print("Aviso: EXPECTATIVAS está vacío; la minuta no compara con expectativas de mercado.")
    m = Mes(d, p)
    figs = generar_figuras(m)
    figs_sub = []
    if not args.sin_anexo:
        print("Generando anexo de subclases...")
        figs_sub = anexo_subclases.generar(FIGURAS / "subclases", DATOS, INSUMOS, d["general_ine"]["indice"], p,
                                           ruta_excel=SUBCLASES_XLSX)
    SALIDA.mkdir(parents=True, exist_ok=True)
    archivar_anteriores()
    print(f"Minuta: {armar_pdf(m, figs, SALIDA / f'Minuta_IPC_{mes_largo(p)}_{p.year}.pdf', figs_sub)}")
    if not args.sin_presentacion:
        presentacion(m, figs)
    if guardar_base(m, con_x13=not args.sin_x13):
        if args.desde_macro:                       # la macro de Excel pega en Base_IPC.xlsx
            cortafuego.dejar_para_la_macro(PROYECTO, [(BASE_NUEVA, BASE_XLSX, "hojas"),
                                                      (BASE_CELDAS, BASE_XLSX, "celdas")])
            print(f"Cuadros, velocidad e índices en {BASE_NUEVA.parent} (la macro los pega en {BASE_XLSX})")
        else:
            cortafuego.actualizar_libro(BASE_NUEVA, BASE_XLSX)
            cortafuego.actualizar_celdas(BASE_CELDAS, BASE_XLSX)


if __name__ == "__main__":
    main()
