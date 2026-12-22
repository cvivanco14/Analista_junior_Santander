# -*- coding: utf-8 -*-
r"""
Microdatos de la Encuesta de Expectativas Económicas (EEE) del Banco Central de Chile
====================================================================================
Fuente única de la minuta: la planilla "BASE EEE <MMAAAA>.xlsx" que el BCCh publica en
https://www.bcentral.cl/areas/encuestas-economicas ("Descarga de microdatos"). Trae TODAS las respuestas
individuales (anónimas) desde 2001, así que con ella se recrea todo lo que antes salía de las planillas
"Datos mensuales" y de los gráficos del BCCh:

- resumen(per): mediana, decil 1, decil 9 y N de cada pregunta, con las mismas etiquetas del BCCh.
  Se calculan como el BCCh (percentil SAS 5 = promedio en empates, redondeado a 0,1; TPM a 0,25 pb y
  tipo de cambio sin redondear): calzan con lo publicado en las 484 cifras de los últimos 12 meses.
- distribucion(per, col): % de encuestados en cada valor respondido (exacto, sin OCR).
- evolucion(): medianas de todas las preguntas, todos los meses desde 2001.
- umbrales(col): % de encuestados sobre/bajo umbrales (por ejemplo, inflación a 23 meses > 3%).
- tpm_efectiva(): TPM diaria del BDE (web pública), guardada en Inputs/tpm_efectiva.csv.

Uso:
    import microdatos_eee as M
    base = M.Microdatos()            # lee la BASE más nueva de Inputs/raw (la baja minuta_eee.py)
    base.resumen(base.ultimo)        # DataFrame como la hoja Resumen del BCCh
"""
import re
import time
import urllib.parse
import warnings
from pathlib import Path

import numpy as np
import pandas as pd

import datos_eee as D

URL_ENCUESTAS = "https://www.bcentral.cl/areas/encuestas-economicas"
ARCHIVO_TPM = D.INPUTS / "tpm_efectiva.csv"
PATRON_BASE = re.compile(r"base[ _+-]*eee[ _+-]*(\d{2})(\d{4})", re.I)
MES_EN = {m: i + 1 for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep",
                                          "oct", "nov", "dec"])}

SECCIONES = {1: "Inflación (variaciones IPC en %)",
             2: "Inflación sin volátiles (variaciones IPC en %) (**)",
             3: "Tasa de Política Monetaria (*)",
             4: "Tipo de Cambio ($ por US$1) (*)",
             5: "IMACEC (variaciones 12 meses)",
             6: "IMACEC No Minero (variaciones 12 meses)",
             7: "PIB (variaciones 12 meses)",
             8: "PIB No Minero (variaciones 12 meses)",
             9: "Consumo de los Hogares e IPSFL (variaciones 12 meses)",
             10: "Formación Bruta de Capital Fijo (variaciones 12 meses)",
             11: "Parámetros Estructurales - promedio a largo plazo"}

# (columna, sección, etiqueta). {A}: año de las preguntas de inflación y TPM a diciembre (cambian de año en
# noviembre); {Y}: año de la encuesta (PIB, consumo, inversión).
PREGUNTAS = [
    ("inf_t", 1, "En el mes"), ("inf_t1", 1, "El próximo mes"),
    ("inf_t12", 1, "En 11 meses (var. 12 meses)"), ("inf_t24", 1, "En 23 meses (var. 12 meses)"),
    ("inf_t36", 1, "En 35 meses (var. 12 meses)"), ("inf_fijo1", 1, "Diciembre {A}"),
    ("inf_fijo2", 1, "Diciembre {A1}"),
    ("isv_t", 2, "En el mes"), ("isv_t1", 2, "El próximo mes"),
    ("isv_t12", 2, "En 11 meses (var. 12 meses)"), ("isv_t24", 2, "En 23 meses (var. 12 meses)"),
    ("isv_t36", 2, "En 35 meses (var. 12 meses)"), ("isv_fijo1", 2, "Diciembre {A}"),
    ("isv_fijo2", 2, "Diciembre {A1}"),
    ("tpm_t", 3, "En la siguiente reunión"), ("tpm_t1", 3, "En la subsiguiente reunión"),
    ("tpm_t6", 3, "En 5 meses"), ("tpm_fijo1", 3, "Diciembre {A}"), ("tpm_t12", 3, "Dentro de 11 meses"),
    ("tpm_t18", 3, "Dentro de 17 meses"), ("tpm_t24", 3, "Dentro de 23 meses"),
    ("tpm_t36", 3, "Dentro de 35 meses"),
    ("tc_t3", 4, "Dentro de 2 meses"), ("tc_t12", 4, "Dentro de 11 meses"), ("tc_t24", 4, "Dentro de 23 meses"),
    ("imacec_t_1", 5, "Un mes atrás"), ("imacec_t_1_nm", 6, "Un mes atrás"),
    ("pib_trim", 7, "En el trimestre calendario de la encuesta"), ("pib_fijo", 7, "Diciembre {Y}"),
    ("pib_fijo1", 7, "Diciembre {Y1}"), ("pib_fijo2", 7, "Diciembre {Y2}"),
    ("pib_trim_nm", 8, "En el trimestre calendario de la encuesta"), ("pib_fijo_nm", 8, "Diciembre {Y}"),
    ("pib_fijo1_nm", 8, "Diciembre {Y1}"), ("pib_fijo2_nm", 8, "Diciembre {Y2}"),
    ("CH_IPSFL_fijo", 9, "Diciembre {Y}"), ("CH_IPSFL_fijo1", 9, "Diciembre {Y1}"),
    ("FBK_fijo", 10, "Diciembre {Y}"), ("FBK_fijo1", 10, "Diciembre {Y1}"),
    ("inf_est", 11, "Inflación (variación 12 meses)"), ("tpm_est", 11, "Tasa de Política Monetaria"),
    ("vtc_est", 11, "Tipo de cambio (variación 12 meses)"), ("pib_est", 11, "PIB (variación 12 meses)"),
]
COLUMNAS = [c for c, _, _ in PREGUNTAS]


def etiqueta(col, per):
    """Etiqueta de la pregunta en la encuesta de ese mes (las de diciembre llevan el año que corresponde)."""
    _, _, e = next(p for p in PREGUNTAS if p[0] == col)
    a = per.year + (1 if per.month >= 11 else 0)
    return e.format(A=a, A1=a + 1, Y=per.year, Y1=per.year + 1, Y2=per.year + 2)


def paso(col):
    """Unidad en que se redondean las medianas y deciles publicados (y en que se responde)."""
    if col.startswith("tc_"):
        return None
    if col == "tpm_est":
        return 0.05
    if col.startswith("tpm"):
        return 0.25
    return 0.1


def redondear(v, col):
    s = paso(col)
    if s is None or v is None or np.isnan(v):
        return v
    return round(float(np.sign(v) * np.floor(abs(v) / s + 0.5 + 1e-9) * s), 6)


def cuantil(x, q, col):
    """Percentil como el BCCh (SAS 5: promedio cuando cae justo entre dos respuestas), redondeado."""
    x = np.asarray(x, float)
    x = x[~np.isnan(x)]
    if not len(x):
        return np.nan
    return redondear(float(np.percentile(x, q, method="averaged_inverted_cdf")), col)


# ─────────────────────────────────────────────────────────────────────────────
# ARCHIVO BASE EEE: buscar y leer (la baja descarga_bcch.py)
# ─────────────────────────────────────────────────────────────────────────────

def nombre_base(per):
    return f"BASE EEE {per.month:02d}{per.year}.xlsx"


def periodo_de(nombre):
    m = PATRON_BASE.search(D._sin_tildes(str(nombre)))
    return pd.Period(year=int(m.group(2)), month=int(m.group(1)), freq="M") if m else None


def bases_locales():
    """{Period: ruta} de las BASE EEE que hay en Inputs/raw."""
    out = {}
    for f in D.RAW.glob("*.xls*"):
        per = periodo_de(f.name)
        if per is not None and f.stat().st_size > 100_000:
            out[per] = f
    return dict(sorted(out.items()))


def por_bajar(enlaces):
    """[(enlace, destino)] de la BASE EEE más nueva publicada, si falta en Inputs/raw (trae todos los meses anteriores)."""
    bases = {}
    for h in enlaces:
        per = periodo_de(urllib.parse.unquote_plus(h))
        if per is not None:
            bases.setdefault(per, h)
    if not bases:
        print("  aviso: la página del BCCh no trae el enlace de la BASE EEE.")
        return []
    ult = max(bases)
    print(f"  Última BASE EEE publicada: {ult.month:02d}-{ult.year}")
    return [] if ult in bases_locales() else [(bases[ult], D.RAW / nombre_base(ult))]


def _fecha(s):
    """'Nov.26' -> Period('2026-11')."""
    m = re.match(r"^([A-Za-z]{3})\.?(\d{2})$", str(s).strip())
    if not m:
        return pd.NaT
    anio = int(m.group(2))
    return pd.Period(year=(2000 if anio < 90 else 1900) + anio, month=MES_EN[m.group(1).lower()], freq="M")


def leer_base(path):
    """DataFrame una fila por respuesta: per (Period), id y las 49 preguntas (NaN = no respondió)."""
    cache = path.with_suffix(".pkl")
    if cache.exists() and cache.stat().st_mtime >= path.stat().st_mtime:
        try:
            return pd.read_pickle(cache)
        except Exception:  # noqa: BLE001 - pickle de otra versión de pandas: se vuelve a leer el Excel
            pass
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        b = pd.read_excel(path, sheet_name="BASE", na_values=[".", " ", ""], engine="openpyxl")
    b.columns = [str(c).strip() for c in b.columns]
    cols = {c.lower(): c for c in b.columns}
    b = b.rename(columns={cols["fecha"]: "fecha", cols["id"]: "id"})
    b["per"] = b["fecha"].map(_fecha)
    for c in COLUMNAS:
        real = cols.get(c.lower())
        b[c] = pd.to_numeric(b[real], errors="coerce") if real else np.nan
    b = b[["per", "id"] + COLUMNAS].dropna(subset=["per"])
    try:
        b.to_pickle(cache)
    except OSError:
        pass
    return b


# ─────────────────────────────────────────────────────────────────────────────
# TPM EFECTIVA (BDE, web pública: no requiere usuario de la API)
# ─────────────────────────────────────────────────────────────────────────────

def _leer_cache_tpm():
    if ARCHIVO_TPM.exists():
        s = pd.read_csv(ARCHIVO_TPM, index_col=0, parse_dates=True).iloc[:, 0]
        return s.dropna().sort_index()
    return pd.Series(dtype=float)


def tpm_efectiva():
    """TPM diaria (%) de Inputs/tpm_efectiva.csv (la actualiza la descarga: descarga_bcch.py)."""
    return _leer_cache_tpm()


# ─────────────────────────────────────────────────────────────────────────────
# CÁLCULOS
# ─────────────────────────────────────────────────────────────────────────────

class Microdatos:
    def __init__(self, path=None, periodo=None):
        if path is None:
            locales = bases_locales()
            if not locales:
                raise FileNotFoundError("No hay ninguna 'BASE EEE <MMAAAA>.xlsx' en Inputs/raw (correr minuta_eee.py).")
            path = locales[periodo] if periodo in locales else list(locales.values())[-1]
        self.path = Path(path)
        self.b = leer_base(self.path)
        self.meses = sorted(self.b["per"].unique())
        self.ultimo = self.meses[-1]
        self._g = self.b.groupby("per")

    # ---- respuestas
    def valores(self, per, col):
        if per not in self._g.groups:
            return np.array([])
        v = self._g.get_group(per)[col].to_numpy(float)
        return v[~np.isnan(v)]

    def hay(self, per):
        return per in self._g.groups

    # ---- equivalente a la hoja Resumen del BCCh
    def resumen(self, per):
        if not self.hay(per):
            return None
        filas = []
        for col, num, _ in PREGUNTAS:
            v = self.valores(per, col)
            if not len(v):
                continue
            filas.append({"num": num, "seccion": SECCIONES[num], "variable": etiqueta(col, per),
                          "mediana": cuantil(v, 50, col), "d1": cuantil(v, 10, col), "d9": cuantil(v, 90, col),
                          "n": int(len(v)), "graf": col})
        res = pd.DataFrame(filas)
        res.attrs.update({"fuente": f"Microdatos {self.path.name}"})
        return res

    # ---- distribuciones (exactas): lista de tramos como las que se leían por OCR
    def distribucion(self, per, col):
        v = self.valores(per, col)
        if not len(v):
            return None
        vals, k = np.unique(np.round(v, 4), return_counts=True)
        dec = 0 if col.startswith("tc_") else 2 if col.startswith("tpm") else 1
        return [{"op": "=", "valor": float(x), "k": int(n), "pct": round(100 * n / len(v), 1),
                 "etiqueta": _fmt(x, dec), "col": col} for x, n in zip(vals, k)]

    def distribuciones(self, per):
        """{columna: distribución} de todas las preguntas del mes (clave = 'graf' del resumen)."""
        return {c: d for c in COLUMNAS if (d := self.distribucion(per, c))}

    # ---- evolución de medianas (todas las encuestas desde 2001)
    def evolucion(self):
        """DataFrame índice (sección, etiqueta) x columnas Period con las medianas, como la planilla de
        Evolución histórica del BCCh (las preguntas a diciembre quedan por año)."""
        filas = {}
        for per, g in self._g:
            for col, num, _ in PREGUNTAS:
                v = g[col].to_numpy(float)
                v = v[~np.isnan(v)]
                if len(v):
                    filas.setdefault((num, etiqueta(col, per)), {})[per] = cuantil(v, 50, col)
        evo = pd.DataFrame(filas).T
        orden = {(n, e): i for i, (_, n, e) in enumerate(PREGUNTAS)}
        clave = [(k[0], orden.get(k, 999), k[1]) for k in evo.index]
        evo = evo.iloc[sorted(range(len(clave)), key=lambda i: clave[i])]
        return evo[sorted(evo.columns)]

    def serie(self, col, q=50, desde=None):
        """Serie mensual (Period) de un cuantil de una pregunta."""
        out = {}
        for per, g in self._g:
            if desde is not None and per < pd.Period(desde, "M"):
                continue
            v = g[col].to_numpy(float)
            v = v[~np.isnan(v)]
            if len(v):
                out[per] = cuantil(v, q, col)
        return pd.Series(out, dtype=float).sort_index()

    def serie_anio(self, num, anio, q=50):
        """Mediana de las preguntas a diciembre de un año (p. ej. PIB 2027) en todas las encuestas."""
        cols = [c for c, n, e in PREGUNTAS if n == num and "{" in e]
        out = {}
        for per, g in self._g:
            for c in cols:
                if etiqueta(c, per) == f"Diciembre {anio}":
                    v = g[c].to_numpy(float)
                    v = v[~np.isnan(v)]
                    if len(v):
                        out[per] = cuantil(v, q, c)
        return pd.Series(out, dtype=float).sort_index()

    # ---- % de encuestados sobre/bajo umbrales
    def pct(self, per, col, op, t):
        v = self.valores(per, col)
        if not len(v):
            return np.nan
        f = {">": v > t + 1e-9, ">=": v >= t - 1e-9, "<": v < t - 1e-9, "<=": v <= t + 1e-9,
             "=": np.abs(v - t) < 1e-9}[op]
        return 100 * f.mean()

    def umbrales(self, col="inf_t24", umbrales=((">", 3.0, "> 3,0%"), (">=", 3.2, "≥ 3,2%"), ("<", 3.0, "< 3,0%")),
                 desde=None, hasta=None):
        filas = []
        for per in self.meses:
            if (desde is not None and per < pd.Period(desde, "M")) or (hasta is not None and per > hasta):
                continue
            v = self.valores(per, col)
            if not len(v):
                continue
            f = {"mes": per}
            for op, t, nombre in umbrales:
                f[nombre] = self.pct(per, col, op, t)
            f["mediana"] = cuantil(v, 50, col)
            f["n"] = len(v)
            filas.append(f)
        return pd.DataFrame(filas)

    def cambios_de_columna(self, per, pares=(("FBK_fijo", "FBK_fijo1"), ("CH_IPSFL_fijo", "CH_IPSFL_fijo1"),
                                            ("pib_fijo", "pib_fijo1"))):
        """Revisa, encuestado por encuestado, si las respuestas de un año aparecen en la columna del otro año
        respecto del mes anterior (señal de columnas intercambiadas en la BASE). Devuelve [(col_a, col_b)]."""
        if per.month == 1 or not self.hay(per - 1):     # en enero cambian los años: no se compara
            return []
        x = self._g.get_group(per).set_index("id")
        y = self._g.get_group(per - 1).set_index("id")
        malos = []
        for a, b in pares:
            j = x[[a, b]].join(y[[a, b]], rsuffix="_p", how="inner").dropna()
            if len(j) < 10:
                continue
            igual = (j[a] - j[a + "_p"]).abs().median() + (j[b] - j[b + "_p"]).abs().median()
            cruz = (j[a] - j[b + "_p"]).abs().median() + (j[b] - j[a + "_p"]).abs().median()
            if cruz < igual / 2 and igual > 1:
                malos.append((a, b))
        return malos

    def ultimo_con(self, col, hasta=None):
        """Último mes (<= hasta) en que se preguntó col (los parámetros estructurales son trimestrales)."""
        pers = [p for p in self.meses if (hasta is None or p <= hasta) and len(self.valores(p, col))]
        return pers[-1] if pers else None


def _fmt(x, dec):
    return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


# ─────────────────────────────────────────────────────────────────────────────
# Tramos comunes para graficar dos distribuciones (mes anterior vs actual)
# ─────────────────────────────────────────────────────────────────────────────

def agrupar(dists, col, max_tramos=11):
    """Agrupa una o más distribuciones exactas en los mismos tramos: valores frecuentes al centro y colas
    abiertas (≤ / ≥), como los gráficos del BCCh. Devuelve una lista de distribuciones (mismo orden)."""
    todos = [d for ds in dists if ds for d in ds]
    if not todos:
        return [None for _ in dists]
    distintos = sorted({round(d["valor"], 6) for d in todos if d["op"] == "="})
    if len(distintos) <= max_tramos and all(d["op"] == "=" for d in todos):   # pocos valores: exactos
        out = []
        for ds in dists:
            if not ds:
                out.append(None)
                continue
            por_valor = {round(d["valor"], 6): d for d in ds}
            et = {round(d["valor"], 6): d["etiqueta"] for d in todos}
            out.append([{"op": "=", "valor": v, "k": por_valor[v]["k"] if v in por_valor else 0,
                         "pct": por_valor[v]["pct"] if v in por_valor else 0.0, "etiqueta": et[v], "col": col}
                        for v in distintos])
        return out
    unidad = 5.0 if col.startswith("tc_") else 0.25 if (col.startswith("tpm") and col != "tpm_est") else \
        0.05 if col == "tpm_est" else 0.1
    vals = np.repeat([d["valor"] for d in todos], [d["k"] for d in todos])
    p05, p95 = np.percentile(vals, 5), np.percentile(vals, 95)
    for mult in (1, 2, 2.5, 5, 10, 20, 25, 50, 100):
        step = unidad * mult
        lo, hi = np.floor(p05 / step + 1e-9) * step, np.ceil(p95 / step - 1e-9) * step
        if (hi - lo) / step + 1 <= max_tramos - 2 or mult == 100:
            break
    centros = np.round(np.arange(lo, hi + step / 2, step), 6)
    dec = 0 if col.startswith("tc_") else 2 if any(abs(c * 10 - round(c * 10)) > 1e-6 for c in centros) else 1
    out = []
    for ds in dists:
        if not ds:
            out.append(None)
            continue
        n = sum(d["k"] for d in ds)
        k = np.zeros(len(centros) + 2)
        for d in ds:
            v = d["valor"]
            if v < lo - step / 2 + 1e-9:
                k[0] += d["k"]
            elif v > hi + step / 2 - 1e-9:
                k[-1] += d["k"]
            else:
                k[1 + int(np.clip(np.floor((v - lo) / step + 0.5 + 1e-9), 0, len(centros) - 1))] += d["k"]
        out.append(k / n * 100)
    hay_bajo = any(o is not None and o[0] > 0 for o in out)
    hay_alto = any(o is not None and o[-1] > 0 for o in out)
    # las colas se suman al tramo extremo y se rotulan como abiertas
    etiquetas = [_fmt(c, dec) for c in centros]
    res = []
    for o in out:
        if o is None:
            res.append(None)
            continue
        pct = o[1:-1].copy()
        pct[0] += o[0]
        pct[-1] += o[-1]
        tramos = []
        for i, (c, e) in enumerate(zip(centros, etiquetas)):
            op = "<=" if (i == 0 and hay_bajo) else ">=" if (i == len(centros) - 1 and hay_alto) else "="
            et = ("≤" if op == "<=" else "≥" if op == ">=" else "") + e
            tramos.append({"op": op, "valor": float(c), "k": None, "pct": round(float(pct[i]), 1), "etiqueta": et,
                           "ancho": step, "col": col})
        res.append(tramos)
    return res


if __name__ == "__main__":
    t0 = time.time()
    m = Microdatos()
    print(m.path.name, m.ultimo, f"{len(m.b)} respuestas", f"{time.time() - t0:.1f}s")
    print(m.resumen(m.ultimo).to_string())
