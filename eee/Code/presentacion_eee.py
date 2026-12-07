# -*- coding: utf-8 -*-
r"""
Presentación de la Minuta EEE en formato Santander (PPTX con gráficos nativos editables + PDF)
=============================================================================================
Mismo formato que las minutas IMCE e IPEC (formato_graficos.py de 00_Administrativos\Manual de
Estilo): portada roja, visión de Estudios, principales resultados, inflación esperada (historia desde 2010),
distribución de respuestas a 11 y 23 meses, % de encuestados sobre/bajo la meta (historia), TPM efectiva vs
esperada por la encuesta, tipo de cambio, actividad, consumo e inversión (año en curso y siguiente),
parámetros estructurales y anexo con todas las preguntas. Todo calculado desde los microdatos (BASE EEE).

La corre minuta_eee.py (no hay que llamarla aparte). Deja en Outputs/:
    Presentación_EEE_<mes>_<año>.pptx, .pdf y _datos.xlsx (datos de cada gráfico)
"""
import datetime as dt
import os
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd

import datos_eee as D
import microdatos_eee as M

CODE = Path(__file__).resolve().parent
OUT = D.BASE / "Outputs"
MANUAL_ESTILO = Path("00_Administrativos") / "Manual de Estilo"
MANUAL_ESTILO_ANTERIOR = Path("Administrativos") / "Manual de Estilo"
BIBLIOTECA = Path("Estudios - Documentos") / "General"
ICLOUD = Path.home() / "Library" / "Mobile Documents" / "com~apple~CloudDocs"

TITULO = "EEE"
AUTOR = "Gerencia de Estudios"      # portada y pie de cada lámina
FUENTE = "Encuesta de Expectativas Económicas, Banco Central de Chile"
NOTA_DIST = "Respuestas individuales (microdatos BASE EEE); tramos extremos abiertos (≤ / ≥)."
DESDE_HISTORIA = "2010-01"          # inicio de los gráficos con historia larga
DESDE_TPM = "2019-01"               # inicio del gráfico de TPM efectiva vs esperada
GRIS_OSC, AZUL = (90, 90, 90), (0, 90, 160)
GRIS_ANT = (178, 178, 178)          # mes anterior
ROJO = (236, 0, 0)                  # mes actual


# ─────────────────────────────────────────────────────────────────────────────
# formato_graficos.py (misma búsqueda que IMCE/IPEC: Manual de Estilo o carpeta formato/ del repositorio)
# ─────────────────────────────────────────────────────────────────────────────

def _carpeta_formato():
    candidatos = [Path(os.environ["FORMATO_GRAFICOS_DIR"])] if os.environ.get("FORMATO_GRAFICOS_DIR") else []
    for p in [CODE, *CODE.parents]:
        candidatos += [p / MANUAL_ESTILO, p / MANUAL_ESTILO_ANTERIOR, p / "formato"]
    casa = Path.home()
    for base in (casa, casa / "Library" / "CloudStorage", ICLOUD):
        if base.is_dir():
            for raiz in sorted(base.iterdir()):
                if raiz.is_dir() and re.search(r"santander|onedrive|sharepoint", raiz.name, re.I):
                    for me in (MANUAL_ESTILO, MANUAL_ESTILO_ANTERIOR):
                        candidatos += [raiz / BIBLIOTECA / me, raiz / "General" / me, raiz / me]
                        for sub in sorted(q for q in raiz.iterdir() if q.is_dir() and not q.name.startswith(".")):
                            candidatos += [sub / BIBLIOTECA / me, sub / "General" / me, sub / me]
    for c in candidatos:
        if (c / "formato_graficos.py").is_file():
            return c
    sys.exit("No encuentro formato_graficos.py (00_Administrativos\\Manual de Estilo). "
             "Para indicar otra carpeta: variable FORMATO_GRAFICOS_DIR.")


sys.path.insert(0, str(_carpeta_formato()))
import formato_graficos as fg  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.text import PP_ALIGN  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402
from pptx.util import Cm, Pt  # noqa: E402

MESES = fg.MESES_LARGOS
DOS, ANCHO_DOS = [Cm(1.3), Cm(17.5)], Cm(fg.ANCHO_CM)
X_UNO, ANCHO_UNO = Cm(1.3), Cm(31.2)


# ─────────────────────────────────────────────────────────────────────────────
# utilidades
# ─────────────────────────────────────────────────────────────────────────────

def num(x, dec=1):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "–"
    return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def valor(x, n_sec, dec=1):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "–"
    return f"${num(x, 0)}" if n_sec == 4 else f"{num(x, dec)}%"


def dif(d, n_sec, dec=2):
    if d is None or (isinstance(d, float) and np.isnan(d)):
        return "–"
    if abs(d) < 1e-9:
        return "="
    return (f"{'+' if d > 0 else '–'}${num(abs(d), 0)}" if n_sec == 4
            else f"{'+' if d > 0 else '–'}{num(abs(d), dec)}")


def fila(res, n_sec, patron):
    if res is None:
        return None
    f = res[(res["num"] == n_sec) & res["variable"].str.contains(patron, case=False, regex=True)]
    return f.iloc[0] if len(f) else None


def mes_cap(p):
    return f"{MESES[p.month - 1].capitalize()} {p.year}"


def _clave_tramo(d):
    return (d["valor"] if d["valor"] is not None else 0) + {"<=": -1e-3, ">=": 1e-3}.get(d["op"], 0)


def df_distribuciones(dist_ant, dist, col_ant, col_act):
    """DataFrame tramo x (mes anterior, mes actual) con el % de respuestas."""
    tramos = {}
    for col, ds in ((col_ant, dist_ant or []), (col_act, dist or [])):
        for d in ds:
            tramos.setdefault(d["etiqueta"], {"k": _clave_tramo(d)})[col] = d["pct"]
    orden = sorted(tramos.items(), key=lambda x: x[1]["k"])
    return pd.DataFrame([{col_ant: t.get(col_ant, np.nan), col_act: t.get(col_act, np.nan)} for _, t in orden],
                        index=[e for e, _ in orden])


# ─────────────────────────────────────────────────────────────────────────────
# Presentación
# ─────────────────────────────────────────────────────────────────────────────

def _marco(series):
    """DataFrame de series de fechas sin las que faltan (None o vacías); vacío si no queda ninguna."""
    series = {k: v for k, v in series.items() if v is not None and len(v.dropna())}
    if not series:
        return pd.DataFrame(index=pd.DatetimeIndex([]))
    return pd.DataFrame(series)


class Presentacion:
    def __init__(self, periodo, cur, prev, comp, dist, dist_ant, evo, hist, vision, hoy=None, micro=None,
                 tpm=None):
        self.micro, self.tpm_ef = micro, tpm
        self.p, self.cur, self.prev, self.comp = periodo, cur, prev, comp
        self.dist, self.dist_ant, self.evo, self.hist, self.vision = dist, dist_ant, evo, hist, vision
        self.mes, self.mes_ant = MESES[periodo.month - 1], MESES[(periodo - 1).month - 1]
        self.col_act, self.col_ant = mes_cap(periodo), mes_cap(periodo - 1)
        self.hoy = pd.Timestamp(hoy or dt.date.today())
        self.prs = fg.nueva_presentacion()
        self.n = 1
        self.pie = f"Encuesta de Expectativas Económicas {self.mes} {periodo.year}  |  {AUTOR}"
        self.datos = {}

    # ---- series
    def evo_serie(self, n_sec, etiqueta, meses=36, desde=None):
        if self.evo is None:
            return None
        k = next((i for i in self.evo.index if i[0] == n_sec and i[1].startswith(etiqueta)), None)
        if k is None:
            return None
        s = self.evo.loc[k].astype(float)
        s = s[s.index <= self.p]
        s = s[s.index >= pd.Period(desde, "M")] if desde else s.tail(meses)
        s.index = s.index.to_timestamp()
        return s

    # ---- maqueta
    def lamina(self, titulo):
        self.n += 1
        return fg.lamina(self.prs, titulo, self.n, pie_texto=self.pie)

    def vinetas(self, lam, items, x, y, w, h, tam=13):
        """Viñetas con cuadrado rojo Santander; item = texto o (título en negrita, texto)."""
        caja = lam.shapes.add_textbox(x, y, w, h)
        tf = caja.text_frame
        tf.word_wrap = True
        for i, item in enumerate(items):
            titulo, texto = item if isinstance(item, tuple) else ("", item)
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_after = Pt(tam * 0.8)
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(Cm(0.6)))
            pPr.set("indent", str(-Cm(0.6)))
            clr = pPr.makeelement(qn("a:buClr"), {})
            clr.append(clr.makeelement(qn("a:srgbClr"), {"val": "EC0000"}))
            pPr.append(clr)
            pPr.append(pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"}))
            pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "■"}))
            for txt, negrita in ((f"{titulo}. " if titulo else "", True), (texto, False)):
                if not txt:
                    continue
                r = p.add_run()
                r.text = txt
                r.font.name = fg.tipografia("titulo" if negrita else "fuente")
                r.font.size = Pt(tam)
                r.font.bold = negrita
                r.font.color.rgb = RGBColor(*(ROJO if negrita else fg.GRIS_TEXTO))
        return caja

    def lineas(self, lam, df, x, w, hoja, y, alto, nota=None, **kw):
        kw.setdefault("etiqueta_ultimo", True)
        kw.setdefault("meses_entre_etiquetas", 6)
        fg.agregar_grafico(lam, df, x, y, w, alto, **kw)
        fg.pie(lam, x, y + alto + Cm(0.15), w, FUENTE, nota, h=Cm(1.4))
        self.datos[f"{self.n:02d} {hoja}"] = df

    def barras(self, lam, df, x, w, hoja, y, alto, nota=None, colores=(GRIS_ANT, ROJO), **kw):
        fg.agregar_barras(lam, df, x, y, w, alto, colores=list(colores)[:df.shape[1]], **kw)
        fg.pie(lam, x, y + alto + Cm(0.15), w, FUENTE, nota, h=Cm(1.4))
        self.datos[f"{self.n:02d} {hoja}"] = df

    def lamina_dos(self, titulo, vinetas, izq, der):
        """Viñetas arriba y dos gráficos debajo. izq/der: (función, df, hoja, kwargs)."""
        lam = self.lamina(titulo)
        alto_v = sum(0.6 * -(-len(t if isinstance(t, str) else t[1]) // 140) + 0.35 for t in vinetas)
        self.vinetas(lam, vinetas, Cm(1.3), Cm(2.4), Cm(31), Cm(alto_v + 0.3), tam=12)
        y = 2.4 + alto_v + 1.5
        alto = Cm(15.3 - y)
        for (x, w), (fn, df, hoja, kw) in zip(zip(DOS, [ANCHO_DOS] * 2), (izq, der)):
            if df is None or df.empty:
                continue
            fn(lam, df, x, w, hoja, Cm(y), alto, **kw)
        return lam

    def frase(self, n_sec, patron, nombre, dec=1):
        f, fa = fila(self.cur, n_sec, patron), fila(self.prev, n_sec, patron)
        if f is None:
            return ""
        if fa is None:
            return f"{nombre}: {valor(f['mediana'], n_sec, dec)}"
        d = f["mediana"] - fa["mediana"]
        verbo = "se mantiene en" if abs(d) < 1e-9 else "sube a" if d > 0 else "baja a"
        txt = f"{nombre} {verbo} {valor(f['mediana'], n_sec, dec)}"
        return txt + ("" if abs(d) < 1e-9 else f" ({valor(fa['mediana'], n_sec, dec)} en {self.mes_ant})")

    def dist_df(self, n_sec, patron):
        f, fa = fila(self.cur, n_sec, patron), fila(self.prev, n_sec, patron)
        if f is None or not self.dist.get(f["graf"]):
            return None, f
        da = self.dist_ant.get(fa["graf"]) if fa is not None else None
        da, d = M.agrupar([da, self.dist[f["graf"]]], f["graf"])
        return df_distribuciones(da, d, self.col_ant, self.col_act), f

    def uno(self, titulo, vinetas):
        """Lámina con viñetas arriba y espacio para un gráfico a todo el ancho. Devuelve (lámina, y, alto)."""
        lam = self.lamina(titulo)
        alto_v = sum(0.6 * -(-len(t if isinstance(t, str) else t[1]) // 140) + 0.35 for t in vinetas)
        self.vinetas(lam, vinetas, Cm(1.3), Cm(2.4), Cm(31), Cm(alto_v + 0.3), tam=12)
        y = 2.4 + alto_v + 1.5
        return lam, Cm(y), Cm(15.3 - y)

    # ================================================================ láminas
    def portada(self):
        fecha = f"{self.hoy.day:02d} de {MESES[self.hoy.month - 1]} de {self.hoy.year}"
        fg.portada(self.prs, "Encuesta de Expectativas\nEconómicas (EEE)", mes_cap(self.p), autor=AUTOR, fecha=fecha)

    def lamina_vision(self):
        lam = self.lamina(f"Visión: EEE de {self.mes} de {self.p.year}")
        largo = sum(len(b) for _, b in self.vision)
        tam = 14 if largo < 2000 else 13 if largo < 2700 else 12 if largo < 3200 else 11
        self.vinetas(lam, self.vision, Cm(1.3), Cm(2.8), Cm(31.2), Cm(13.6), tam=tam)
        fg.pie(lam, Cm(1.3), Cm(16.9), Cm(31), FUENTE + "; Gerencia de Estudios",
               f"Medianas de la encuesta de {self.mes} y comparación con {self.mes_ant}.")

    def tabla(self, titulo, filas, nota, tam=11, y0=2.7, alto_fila=0.78):
        """Tabla Santander: encabezado rojo, filas de sección en gris claro."""
        lam = self.lamina(titulo)
        cols = ["Variable", f"Mediana {self.mes_ant[:3]}.", f"Mediana {self.mes[:3]}.", "Cambio",
                f"D1 – D9 {self.mes[:3]}.", f"N {self.mes[:3]}."]
        anchos = [11.5, 3.6, 3.6, 3.0, 6.0, 2.5]
        x, y, w = Cm(1.3), Cm(y0), Cm(31.2)
        forma = lam.shapes.add_table(len(filas) + 1, len(cols), x, y, w, Cm(alto_fila * (len(filas) + 1)))
        tb = forma.table
        tbl_pr = forma._element.graphic.graphicData.tbl.tblPr
        for attr in ("bandRow", "firstRow"):
            tbl_pr.set(attr, "0")
        estilo = tbl_pr.find(qn("a:tableStyleId"))
        if estilo is not None:
            estilo.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"
        for j, a in enumerate(anchos):
            tb.columns[j].width = Cm(a * 31.2 / sum(anchos))
        for i in range(len(filas) + 1):
            tb.rows[i].height = Cm(alto_fila)
        rojo, gris = RGBColor(*ROJO), RGBColor(*fg.GRIS_TEXTO)

        def celda(i, j, texto, negrita=False, color=gris, fondo=None, izq=False):
            c = tb.cell(i, j)
            c.text = texto
            c.margin_left = c.margin_right = Cm(0.15)
            c.margin_top = c.margin_bottom = Cm(0.03)
            c.vertical_anchor = 3
            if fondo is not None:
                c.fill.solid()
                c.fill.fore_color.rgb = fondo
            else:
                c.fill.background()
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if izq else PP_ALIGN.CENTER
            p.font.size = Pt(tam)   # también en celdas vacías (si no, quedan con 18 pt y la fila crece)
            for r in p.runs:
                r.font.size = Pt(tam)
                r.font.bold = negrita
                r.font.name = fg.tipografia("fuente")
                r.font.color.rgb = color

        for j, c in enumerate(cols):
            celda(0, j, c, negrita=True, color=RGBColor(255, 255, 255), fondo=rojo, izq=j == 0)
        registro = []
        for i, f in enumerate(filas, start=1):
            if isinstance(f, str):   # fila de sección
                for j in range(len(cols)):
                    celda(i, j, f if j == 0 else "", negrita=True, color=rojo, fondo=RGBColor(0xF2, 0xF2, 0xF2), izq=True)
                continue
            nombre, r = f
            n_sec = int(r["num"])
            dec = 0 if n_sec == 4 else 2
            d = r.get("d_mediana", np.nan)
            color_d = gris if pd.isna(d) or abs(d) < 1e-9 else RGBColor(0, 0x80, 0) if d > 0 else rojo
            celda(i, 0, nombre, izq=True)
            celda(i, 1, valor(r.get("mediana_ant"), n_sec, dec))
            celda(i, 2, valor(r["mediana"], n_sec, dec), negrita=True)
            celda(i, 3, dif(d, n_sec), negrita=True, color=color_d)
            celda(i, 4, f"{valor(r['d1'], n_sec, dec)} – {valor(r['d9'], n_sec, dec)}")
            celda(i, 5, str(int(r["n"])))
            registro.append({"Variable": nombre, cols[1]: r.get("mediana_ant"), cols[2]: r["mediana"],
                             "Cambio": d, "D1": r["d1"], "D9": r["d9"], "N": r["n"]})
        fg.pie(lam, Cm(1.3), Cm(y0 + alto_fila * (len(filas) + 1) + 0.3), Cm(31), FUENTE, nota)
        self.datos[f"{self.n:02d} Tabla"] = pd.DataFrame(registro).set_index("Variable")

    def principales(self):
        p = self.p
        claves = [(1, "11 meses", "Inflación a 11 meses (var. 12 meses)"),
                  (1, "23 meses", "Inflación a 23 meses (var. 12 meses)"),
                  (1, f"Diciembre {p.year + 1}", f"Inflación diciembre {p.year + 1}"),
                  (2, "23 meses", "Inflación sin volátiles a 23 meses"),
                  (3, "siguiente reunión", "TPM próxima reunión"),
                  (3, "Dentro de 11 meses", "TPM en 11 meses"),
                  (3, "Dentro de 23 meses", "TPM en 23 meses"),
                  (4, "2 meses", "Tipo de cambio en 2 meses ($/US$)"),
                  (4, "Dentro de 11 meses", "Tipo de cambio en 11 meses ($/US$)"),
                  (7, f"Diciembre {p.year}$", f"PIB {p.year}"),
                  (7, f"Diciembre {p.year + 1}", f"PIB {p.year + 1}"),
                  (9, f"Diciembre {p.year}$", f"Consumo privado {p.year}"),
                  (9, f"Diciembre {p.year + 1}", f"Consumo privado {p.year + 1}"),
                  (10, f"Diciembre {p.year}$", f"Inversión (FBCF) {p.year}"),
                  (10, f"Diciembre {p.year + 1}", f"Inversión (FBCF) {p.year + 1}")]
        filas = []
        for n_sec, pat, nombre in claves:
            r = fila(self.comp, n_sec, pat)
            if r is not None:
                filas.append((nombre, r))
        self.tabla("Principales resultados", filas,
                   "Medianas. Cambio en puntos porcentuales (pesos en el tipo de cambio). TPM y tipo de cambio a fines "
                   "de mes; inflación y PIB en variación anual.")

    def inflacion(self):
        """Inflación esperada a 11 y 23 meses con historia larga, sola a todo el ancho."""
        s11 = self.evo_serie(1, "En 11 meses", desde=DESDE_HISTORIA)
        s23 = self.evo_serie(1, "En 23 meses", desde=DESDE_HISTORIA)
        df = _marco({"A 11 meses": s11, "A 23 meses": s23}).dropna(how="all")
        df["Meta (3%)"] = 3.0
        v = [self.frase(1, "En el mes", "La inflación esperada para el mes", 1) + "; " +
             self.frase(1, "próximo mes", "para el próximo mes", 1) + ".",
             self.frase(1, "11 meses", "A 11 meses la mediana", 1) + "; " +
             self.frase(1, "23 meses", "a 23 meses", 1) + "; " + self.frase(1, "35 meses", "a 35 meses", 1) + "."]
        if s11 is not None and len(s11.dropna()) > 12:
            u = s11.dropna()
            mayor = u[u >= u.iloc[-1] - 1e-9]
            mayor = mayor[mayor.index < u.index[-1]]
            if len(mayor) and (u.index[-1] - mayor.index[-1]).days > 400:
                v.append(f"La mediana a 11 meses ({num(u.iloc[-1])}%) es la más alta desde "
                         f"{MESES[mayor.index[-1].month - 1]} de {mayor.index[-1].year}.")
        lam, y, alto = self.uno("Inflación: expectativas a 11 y 23 meses", v)
        self.lineas(lam, df, X_UNO, ANCHO_UNO, "IPC medianas", y, alto,
                    titulo=f"Inflación esperada (mediana), desde {DESDE_HISTORIA[:4]}", unidad="(Var. 12 meses, %)",
                    proyecciones=["Meta (3%)"], etiqueta_ultimo=["A 11 meses", "A 23 meses"], decimales=1,
                    meses_entre_etiquetas=12, y_min=2,
                    nota="Mediana de cada encuesta mensual, calculada con los microdatos.")

    def distribuciones_ipc(self):
        """Distribución de respuestas a 11 y 23 meses: mes anterior vs actual."""
        d11, f11 = self.dist_df(1, "11 meses")
        d23, f23 = self.dist_df(1, "23 meses")
        v = []
        for f, h in ((f11, "11"), (f23, "23")):
            if f is None or self.micro is None:
                continue
            p3 = self.micro.pct(self.p, f["graf"], ">", 3.0)
            p3a = self.micro.pct(self.p - 1, f["graf"], ">", 3.0)
            p32 = self.micro.pct(self.p, f["graf"], ">=", 3.2)
            v.append(f"A {h} meses: mediana {num(f['mediana'])}% (deciles {num(f['d1'])}%–{num(f['d9'])}%); "
                     f"{num(p3)}% de los encuestados espera más de 3% ({num(p3a)}% en {self.mes_ant}) y "
                     f"{num(p32)}% espera 3,2% o más.")
        self.lamina_dos("Inflación: distribución de respuestas a 11 y 23 meses", v,
                        (self.barras, d11, "IPC 11m distribucion",
                         dict(titulo="Inflación a 11 meses", unidad="(% de respuestas)", decimales=1, nota=NOTA_DIST)),
                        (self.barras, d23, "IPC 23m distribucion",
                         dict(titulo="Inflación a 23 meses", unidad="(% de respuestas)", decimales=1, nota=NOTA_DIST)))

    def umbrales(self):
        """Inflación a 23 meses: % del total de respuestas de cada encuesta en 3,2% o más, en 3,0% y en 2,8% o
        menos, cada mes desde 2010. Tres gráficos."""
        if self.micro is None:
            return
        grupos = [(">=", 3.2, "3,2% o más"), ("=", 3.0, "Igual a 3,0%"), ("<=", 2.8, "2,8% o menos")]
        meses = [m for m in self.micro.meses if pd.Period(DESDE_HISTORIA, "M") <= m <= self.p
                 and len(self.micro.valores(m, "inf_t24"))]
        h = pd.DataFrame({nombre: [self.micro.pct(m, "inf_t24", op, t) for m in meses] for op, t, nombre in grupos},
                         index=pd.PeriodIndex(meses, freq="M").to_timestamp())
        v = []
        if len(h) >= 2:
            u, a = h.iloc[-1], h.iloc[-2]
            hace = h[h.index == (self.p - 12).to_timestamp()]
            partes = []
            for _, _, nombre in grupos:
                txt = f"{nombre.lower()}: {num(u[nombre])}% ({num(a[nombre])}% en {self.mes_ant}"
                txt += f"; {num(hace[nombre].iloc[0])}% hace un año)" if len(hace) else ")"
                partes.append(txt)
            v.append("Inflación esperada a 23 meses, % del total de respuestas: " + "; ".join(partes) + ".")
            v.append(f"Desde {DESDE_HISTORIA[:4]}, el máximo de respuestas en 3,2% o más fue {num(h['3,2% o más'].max())}% "
                     f"({MESES[h['3,2% o más'].idxmax().month - 1]} de {h['3,2% o más'].idxmax().year}) y el mínimo "
                     f"de respuestas en 3,0% fue {num(h['Igual a 3,0%'].min())}% "
                     f"({MESES[h['Igual a 3,0%'].idxmin().month - 1]} de {h['Igual a 3,0%'].idxmin().year}).")
        lam, y, alto = self.uno("Inflación a dos años: distribución de respuestas en el tiempo", v)
        ancho, sep = Cm(9.9), Cm(0.75)
        for k, (_, _, nombre) in enumerate(grupos):
            x = X_UNO + k * (ancho + sep)
            fg.agregar_grafico(lam, h[[nombre]], x, y, ancho, alto, titulo=f"{nombre} (% del total)", unidad=None,
                               decimales=0, meses_entre_etiquetas=36, posicion_unidad="arriba",
                               etiqueta_ultimo=True, leyenda=None, y_min=0)
            fg.pie(lam, x, y + alto + Cm(0.15), ancho, FUENTE,
                   "Inflación a 23 meses; % del total de respuestas de cada encuesta (microdatos)." if k == 0 else None,
                   h=Cm(1.4))
        self.datos[f"{self.n:02d} Distribucion IPC 23m"] = h

    def tpm_esperada_vs_efectiva(self):
        """TPM efectiva (fin de mes) vs lo que esperaba la encuesta: la del mes anterior para la siguiente
        reunión y la de 11 meses antes; más la trayectoria que espera la encuesta actual."""
        if self.micro is None:
            return None
        ini = pd.Period(DESDE_TPM, "M")
        fin = self.p + 23
        meses = pd.period_range(ini, fin, freq="M")
        efectiva = pd.Series(dtype=float)
        if self.tpm_ef is not None and len(self.tpm_ef):
            efectiva = self.tpm_ef.groupby(self.tpm_ef.index.to_period("M")).last()
        sig = self.micro.serie("tpm_t", desde=ini - 1)
        a11 = self.micro.serie("tpm_t12", desde=ini - 11)
        df = pd.DataFrame(index=meses)
        df["TPM efectiva"] = efectiva.reindex(meses)
        df.loc[df.index > self.p + 1, "TPM efectiva"] = np.nan
        df["Esperada el mes anterior (próx. reunión)"] = sig.reindex(meses - 1).to_numpy()
        df["Esperada 11 meses antes"] = a11.reindex(meses - 11).to_numpy()
        # trayectoria de la encuesta actual: horizontes en meses desde la encuesta
        r = self.micro.resumen(self.p).set_index("graf")["mediana"]
        nodos = {1: r.get("tpm_t"), 5: r.get("tpm_t6"), 11: r.get("tpm_t12"), 17: r.get("tpm_t18"),
                 23: r.get("tpm_t24")}
        nodos = {k: v for k, v in nodos.items() if v is not None and not np.isnan(v)}
        ult = efectiva[efectiva.index <= self.p]
        if len(ult):
            nodos = {0: float(ult.iloc[-1]), **nodos}
        tray = pd.Series(nodos, dtype=float).reindex(range(0, 24)).interpolate(limit_area="inside")
        df[f"Trayectoria EEE {self.mes[:3]}.{str(self.p.year)[2:]}"] = np.nan
        col_t = df.columns[-1]
        for h, v in tray.dropna().items():
            df.loc[self.p + int(h), col_t] = v
        df.index = df.index.to_timestamp()
        return df.dropna(how="all")

    def tpm(self):
        """TPM efectiva vs lo que esperaba la encuesta (a todo el ancho)."""
        df = self.tpm_esperada_vs_efectiva()
        sig = fila(self.cur, 3, "siguiente reunión")
        v = [self.frase(3, "siguiente reunión", "La TPM esperada para la próxima reunión", 2) + "; " +
             self.frase(3, "Dentro de 11", "en 11 meses", 2) + "; " + self.frase(3, "Dentro de 23", "en 23 meses", 2) + "."]
        if sig is not None and self.dist.get(sig["graf"]):
            partes = [f"{num(d['pct'])}% en {num(d['valor'], 2)}%" for d in self.dist[sig["graf"]]]
            v[0] += " Respuestas para la próxima reunión: " + ", ".join(partes) + "."
        if df is not None:
            ef = df["TPM efectiva"].dropna()
            ef = ef[ef.index <= self.p.to_timestamp()]
            esp = df["Esperada el mes anterior (próx. reunión)"].reindex(ef.index).dropna()
            e11 = (ef - df["Esperada 11 meses antes"].reindex(ef.index)).dropna()
            if len(esp):
                acierto = 100 * ((ef.reindex(esp.index) - esp).abs() < 1e-9).mean()
                v.append(f"Desde {DESDE_TPM[:4]}, la encuesta de cada mes acertó la TPM de fin del mes siguiente en el "
                         f"{num(acierto, 0)}% de los casos; la expectativa a 11 meses se equivocó en "
                         f"{num(e11.abs().mean(), 2)} pp en promedio (sesgo: {num(e11.mean(), 2)} pp; positivo = la "
                         f"TPM terminó más alta que lo esperado).")
        lam, y, alto = self.uno("Política monetaria: TPM efectiva vs esperada por la encuesta", v)
        if df is not None:
            self.lineas(lam, df, X_UNO, ANCHO_UNO, "TPM efectiva vs esperada", y, alto,
                        titulo=f"TPM efectiva y esperada por la EEE, desde {DESDE_TPM[:4]}", unidad="(%)", decimales=2,
                        meses_entre_etiquetas=6, proyecciones=[df.columns[-1]], posicion_unidad="arriba",
                        etiqueta_ultimo=["TPM efectiva", df.columns[-1]],
                        nota="Efectiva: TPM a fin de mes (BDE). Esperada el mes anterior: mediana para la próxima reunión "
                             "en la encuesta del mes previo. Esperada 11 meses antes: mediana a 11 meses. Trayectoria: "
                             "medianas de la encuesta actual (próx. reunión, 5, 11, 17 y 23 meses).")
        tray = []
        for _, r in self.comp[self.comp["num"] == 3].iterrows():
            tray.append({"": r["variable"], self.col_ant: r.get("mediana_ant"), self.col_act: r["mediana"]})
        self.datos[f"{self.n:02d} TPM trayectoria"] = pd.DataFrame(tray).set_index("")

    def tipo_cambio(self):
        df = _marco({"En 2 meses": self.evo_serie(4, "Dentro de 2"),
                     "En 11 meses": self.evo_serie(4, "Dentro de 11")}).dropna(how="all")
        dd, _ = self.dist_df(4, "2 meses")
        v = [self.frase(4, "2 meses", "El tipo de cambio esperado en 2 meses", 0) + "; " +
             self.frase(4, "Dentro de 11", "en 11 meses", 0) + "; " + self.frase(4, "Dentro de 23", "en 23 meses", 0) + "."]
        self.lamina_dos("Tipo de cambio", v,
                        (self.lineas, df, "TC medianas", dict(titulo="Tipo de cambio esperado (mediana)",
                                                             unidad="($ por US$, fin de mes)", decimales=0)),
                        (self.barras, dd, "TC 2m distribucion",
                         dict(titulo="Tipo de cambio en 2 meses: distribución de respuestas",
                              unidad="(% de respuestas)", decimales=1, nota=NOTA_DIST)))

    def actividad(self):
        p = self.p
        s0 = self.evo_serie(7, f"Diciembre {p.year}", meses=36)
        s1 = self.evo_serie(7, f"Diciembre {p.year + 1}", meses=36)
        df = _marco({f"PIB {p.year}": s0, f"PIB {p.year + 1}": s1}).dropna(how="all")
        df = df[df.index >= pd.Timestamp(p.year - 1, 1, 1)]
        dd, _ = self.dist_df(7, f"Diciembre {p.year}$")
        v = [self.frase(7, f"Diciembre {p.year}$", f"El crecimiento esperado para {p.year}", 1) + "; " +
             self.frase(7, f"Diciembre {p.year + 1}", f"para {p.year + 1}", 1) + "; " +
             self.frase(7, "trimestre", "en el trimestre en curso", 1) + ".",
             self.frase(5, "mes atrás", "El Imacec esperado para el mes pasado", 1) + "; " +
             self.frase(6, "mes atrás", "el no minero", 1) + "."]
        self.lamina_dos("Actividad: expectativas de crecimiento", v,
                        (self.lineas, df, "PIB por año", dict(titulo="Crecimiento esperado del PIB por año (mediana)",
                                                             unidad="(Var. anual, %)", decimales=1,
                                                             meses_entre_etiquetas=3)),
                        (self.barras, dd, "PIB distribucion",
                         dict(titulo=f"PIB {p.year}: distribución de respuestas", unidad="(% de respuestas)",
                              decimales=1, nota=NOTA_DIST)))

    def demanda(self):
        """PIB, consumo e inversión del año en curso y del siguiente (barras) y evolución de las medianas."""
        p = self.p
        filas = []
        for n_sec, nombre in ((7, "PIB"), (9, "Consumo"), (10, "Inversión")):
            for anio in (p.year, p.year + 1):
                r = fila(self.comp, n_sec, f"Diciembre {anio}$")
                if r is not None:
                    filas.append({"": f"{nombre} {anio}", self.col_ant: r.get("mediana_ant"), self.col_act: r["mediana"]})
        df = pd.DataFrame(filas).set_index("")
        series = {}
        for n_sec, nombre in ((9, "Consumo"), (10, "Inversión")):
            for anio in (p.year, p.year + 1):
                s = self.micro.serie_anio(n_sec, anio) if self.micro is not None else None
                if s is not None and len(s):
                    s = s[(s.index <= p) & (s.index >= pd.Period(f"{p.year - 1}-01", "M"))]
                    s.index = s.index.to_timestamp()
                    series[f"{nombre} {anio}"] = s
        dl = _marco(series).dropna(how="all")
        v = [self.frase(9, f"Diciembre {p.year}$", f"El consumo privado esperado para {p.year}", 1) + "; " +
             self.frase(9, f"Diciembre {p.year + 1}", f"para {p.year + 1}", 1) + ".",
             self.frase(10, f"Diciembre {p.year}$", f"La inversión (FBCF) esperada para {p.year}", 1) + "; " +
             self.frase(10, f"Diciembre {p.year + 1}", f"para {p.year + 1}", 1) + "."]
        if self.micro is not None:
            nombres = {"FBK_fijo": "inversión", "CH_IPSFL_fijo": "consumo"}
            for per in pd.period_range(max(p - 11, pd.Period(f"{p.year}-02", "M")), p, freq="M"):
                for a, _ in self.micro.cambios_de_columna(per, (("FBK_fijo", "FBK_fijo1"),
                                                                 ("CH_IPSFL_fijo", "CH_IPSFL_fijo1"))):
                    m0, m1 = MESES[(per - 1).month - 1], MESES[per.month - 1]
                    v.append(f"Ojo: en {m1}, cada encuestado reporta para la {nombres[a]} {p.year} cifras cercanas a "
                             f"las que en {m0} daba para {p.year + 1}, y viceversa. Parece un intercambio de columnas "
                             f"en la base del BCCh, no un cambio de expectativas: el salto entre {m0} y {m1} hay "
                             f"que leerlo con cuidado.")
        self.lamina_dos(f"Demanda interna: consumo e inversión {p.year} y {p.year + 1}", v,
                        (self.barras, df, "PIB consumo inversion",
                         dict(titulo=f"PIB, consumo e inversión {p.year} y {p.year + 1} (mediana)",
                              unidad="(Var. anual, %)", decimales=1)),
                        (self.lineas, dl, "Consumo inversion",
                         dict(titulo=f"Consumo e inversión: evolución de la mediana",
                              unidad="(Var. anual, %)", decimales=1, meses_entre_etiquetas=3, leyenda="abajo",
                              posicion_unidad="arriba", proyecciones=[c for c in dl.columns if str(p.year + 1) in c])))

    def parametros(self):
        """Parámetros estructurales (promedio de largo plazo; se preguntan cada tres meses): última medición
        vs la anterior y su evolución."""
        if self.micro is None:
            return
        cols = [("inf_est", "Inflación"), ("tpm_est", "TPM neutral"), ("pib_est", "PIB tendencial"),
                ("vtc_est", "Var. tipo de cambio")]
        ult = self.micro.ultimo_con("tpm_est", self.p)
        if ult is None:
            return
        ant = self.micro.ultimo_con("tpm_est", ult - 1)
        r_u = self.micro.resumen(ult).set_index("graf")
        r_a = self.micro.resumen(ant).set_index("graf") if ant is not None else None
        c_u, c_a = mes_cap(ult), (mes_cap(ant) if ant is not None else "")
        barras, v = [], []
        for col, nombre in cols:
            if col not in r_u.index:
                continue
            m_u = r_u.loc[col]
            m_a = r_a.loc[col] if r_a is not None and col in r_a.index else None
            barras.append({"": nombre, c_a: m_a["mediana"] if m_a is not None else np.nan, c_u: m_u["mediana"]})
            dec = 2 if col == "tpm_est" else 1
            txt = (f"{num(m_u['mediana'], dec)}% (deciles {num(m_u['d1'], dec)}%–{num(m_u['d9'], dec)}%, "
                   f"{int(m_u['n'])} respuestas)")
            if m_a is not None:
                d = m_u["mediana"] - m_a["mediana"]
                txt += (", sin cambio" if abs(d) < 1e-9 else f", {'sube' if d > 0 else 'baja'} desde "
                        f"{num(m_a['mediana'], dec)}%")
            v.append((nombre, txt + "."))
        dfb = pd.DataFrame(barras).set_index("")
        series = {}
        for col, nombre in cols[:3]:
            s = self.micro.serie(col)
            s = s[s.index <= self.p]
            s.index = s.index.to_timestamp()
            series[nombre] = s
        dl = _marco(series).dropna(how="all")
        titulo = (f"Parámetros estructurales: {self.mes if ult == self.p else MESES[ult.month - 1]} vs "
                  f"{MESES[ant.month - 1] if ant is not None else '—'}")
        lam = self.lamina(titulo)
        self.vinetas(lam, v, Cm(1.3), Cm(2.4), Cm(31), Cm(3.2), tam=12)
        y, alto = Cm(7.6), Cm(7.7)
        self.barras(lam, dfb, DOS[0], ANCHO_DOS, "Parametros estructurales", y, alto,
                    titulo="Promedio esperado entre 3 y 7 años más (mediana)", unidad="(%)", decimales=2,
                    nota="Se preguntan cada tres meses (febrero, mayo, agosto y noviembre).")
        self.lineas(lam, dl, DOS[1], ANCHO_DOS, "Parametros evolucion", y, alto,
                    titulo="Evolución de la mediana", unidad="(%)", decimales=2, meses_entre_etiquetas=12,
                    leyenda="abajo", nota="Inflación y PIB en variación anual.")

    def anexo(self):
        filas, actual = [], None
        for _, r in self.comp.iterrows():
            if r["seccion"] != actual:
                actual = r["seccion"]
                filas.append(f"{int(r['num']):02d}. {re.sub(r'\s*\(\*+\)', '', actual)}")
            filas.append((r["variable"], r))
        secciones = []
        for f in filas:
            if isinstance(f, str):
                secciones.append([])
            secciones[-1].append(f)
        partes = [[]]
        for sec in secciones:   # hasta 20 filas por lámina, sin partir secciones
            if partes[-1] and len(partes[-1]) + len(sec) > 20:
                partes.append([])
            partes[-1] += sec
        for k, parte in enumerate(partes, start=1):
            self.tabla(f"Anexo: todas las preguntas ({k}/{len(partes)})", parte,
                       "Medianas; cambio en puntos porcentuales (pesos en el tipo de cambio).",
                       tam=10, y0=2.5, alto_fila=0.6)

    # ---- armar y guardar
    def construir(self):
        OUT.mkdir(exist_ok=True)
        self.portada()
        self.lamina_vision()
        self.principales()
        self.inflacion()
        self.distribuciones_ipc()
        self.umbrales()
        self.tpm()
        self.tipo_cambio()
        self.actividad()
        self.demanda()
        self.parametros()
        self.anexo()
        nombre = f"Presentación_{TITULO}_{self.mes}_{self.p.year}"
        pptx, datos = OUT / f"{nombre}.pptx", OUT / f"{nombre}_datos.xlsx"
        try:
            self.prs.save(pptx)
            with pd.ExcelWriter(datos) as xl:
                for hoja, df in self.datos.items():
                    df.rename_axis(df.index.name or "Fecha").to_excel(xl, sheet_name=hoja[:31])
        except PermissionError as e:
            sys.exit(f"No pude guardar {e.filename}: está abierto. Ciérralo y vuelve a correr.")
        print(f"  ✅ PPTX: {pptx} ({self.n} láminas)")
        pdf = fg.exportar_pdf(pptx)
        if pdf:
            print(f"  ✅ PDF:  {pdf}")
        return pptx
