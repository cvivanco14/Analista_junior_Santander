# -*- coding: utf-8 -*-
r"""
Presentación de la Minuta EEE en formato Santander (PPTX con gráficos nativos editables + PDF)
=============================================================================================
Mismo formato que las minutas IMCE e IPEC (formato_graficos.py de 00_Administrativos\Manual de
Estilo): portada roja, visión de Estudios, principales resultados, inflación, % de encuestados sobre la
meta, política monetaria, tipo de cambio, actividad, demanda interna y anexo con todas las preguntas.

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

CODE = Path(__file__).resolve().parent
OUT = D.BASE / "Outputs"
MANUAL_ESTILO = Path("00_Administrativos") / "Manual de Estilo"
MANUAL_ESTILO_ANTERIOR = Path("Administrativos") / "Manual de Estilo"
BIBLIOTECA = Path("Estudios - Documentos") / "General"
ICLOUD = Path.home() / "Library" / "Mobile Documents" / "com~apple~CloudDocs"

TITULO = "EEE"
AUTOR = "Gerencia de Estudios"      # portada y pie de cada lámina
FUENTE = "Encuesta de Expectativas Económicas, Banco Central de Chile"
NOTA_DIST = "Distribución de respuestas leída de los gráficos publicados por el BCCh; tramos extremos abiertos."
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
    def __init__(self, periodo, cur, prev, comp, dist, dist_ant, evo, hist, vision, hoy=None):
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
    def evo_serie(self, n_sec, etiqueta, meses=36):
        if self.evo is None:
            return None
        k = next((i for i in self.evo.index if i[0] == n_sec and i[1].startswith(etiqueta)), None)
        if k is None:
            return None
        s = self.evo.loc[k].astype(float)
        s = s[s.index <= self.p].tail(meses)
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
        return df_distribuciones(da, self.dist[f["graf"]], self.col_ant, self.col_act), f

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
                  (9, f"Diciembre {p.year}", f"Consumo privado {p.year}"),
                  (10, f"Diciembre {p.year}", f"Inversión (FBCF) {p.year}")]
        filas = []
        for n_sec, pat, nombre in claves:
            r = fila(self.comp, n_sec, pat)
            if r is not None:
                filas.append((nombre, r))
        self.tabla("Principales resultados", filas,
                   "Medianas. Cambio en puntos porcentuales (pesos en el tipo de cambio). TPM y tipo de cambio a fines "
                   "de mes; inflación y PIB en variación anual.")

    def inflacion(self):
        s11, s23 = self.evo_serie(1, "En 11 meses"), self.evo_serie(1, "En 23 meses")
        df = _marco({"A 11 meses": s11, "A 23 meses": s23}).dropna(how="all")
        df["Meta (3%)"] = 3.0
        dd, f23 = self.dist_df(1, "23 meses")
        v = [self.frase(1, "En el mes", "La inflación esperada para el mes", 1) + "; " +
             self.frase(1, "próximo mes", "para el próximo mes", 1)[0:] + ".",
             self.frase(1, "11 meses", "A 11 meses la mediana", 1) + "; " +
             self.frase(1, "23 meses", "a 23 meses", 1) + "."]
        self.lamina_dos("Inflación: expectativas a 11 y 23 meses", v,
                        (self.lineas, df, "IPC medianas", dict(titulo="Inflación esperada (mediana)",
                                                               unidad="(Var. 12 meses, %)", proyecciones=["Meta (3%)"],
                                                               etiqueta_ultimo=["A 11 meses", "A 23 meses"],
                                                               decimales=1)),
                        (self.barras, dd, "IPC 23m distribucion",
                         dict(titulo="Inflación a 23 meses: distribución de respuestas", unidad="(% de respuestas)",
                              decimales=1, nota=NOTA_DIST)))

    def umbrales(self):
        h = self.hist.copy() if self.hist is not None else pd.DataFrame()
        df = None
        if len(h):
            df = h.set_index(h["mes"].map(lambda p: p.to_timestamp()))[["> 3,0%", "≥ 3,2%"]]
            df.columns = ["Más de 3,0%", "3,2% o más"]
        dd, f11 = self.dist_df(1, "11 meses")
        v = []
        if len(h) >= 2:
            u, a = h.iloc[-1], h.iloc[-2]
            v.append(f"El {num(u['> 3,0%'])}% de los encuestados espera una inflación sobre 3% a dos años "
                     f"({num(a['> 3,0%'])}% en {self.mes_ant}) y el {num(u['≥ 3,2%'])}% espera 3,2% o más; hace "
                     f"{len(h) - 1} meses era {num(h.iloc[0]['> 3,0%'])}%.")
        if f11 is not None:
            v.append(f"A 11 meses, la mediana es {num(f11['mediana'])}% y el rango entre deciles va de "
                     f"{num(f11['d1'])}% a {num(f11['d9'])}%.")
        self.lamina_dos("Inflación a dos años: encuestados sobre la meta", v,
                        (self.lineas, df, "Sobre la meta 23m",
                         dict(titulo="Encuestados con inflación a 23 meses sobre la meta",
                              unidad="(% de respuestas)", decimales=0, meses_entre_etiquetas=2,
                              nota="Calculado desde la distribución de respuestas de cada encuesta.")),
                        (self.barras, dd, "IPC 11m distribucion",
                         dict(titulo="Inflación a 11 meses: distribución de respuestas", unidad="(% de respuestas)",
                              decimales=1, nota=NOTA_DIST)))

    def tpm(self):
        df = _marco({"Próxima reunión": self.evo_serie(3, "En la siguiente", 24),
                           "En 11 meses": self.evo_serie(3, "Dentro de 11", 24),
                           "En 23 meses": self.evo_serie(3, "Dentro de 23", 24)}).dropna(how="all")
        dd, _ = self.dist_df(3, "Dentro de 23")
        tray = []
        for _, r in self.comp[self.comp["num"] == 3].iterrows():
            if r["variable"].startswith("Diciembre"):
                continue
            etq = (r["variable"].replace("En la siguiente reunión", "Próx. reunión")
                   .replace("En la subsiguiente reunión", "Subsig.").replace("Dentro de ", "").replace("En ", ""))
            tray.append({"": etq, self.col_ant: r.get("mediana_ant"), self.col_act: r["mediana"]})
        dt_ = pd.DataFrame(tray).set_index("")
        sig = fila(self.cur, 3, "siguiente reunión")
        v = [self.frase(3, "siguiente reunión", "La TPM esperada para la próxima reunión", 2) + "; " +
             self.frase(3, "Dentro de 11", "en 11 meses", 2) + "; " + self.frase(3, "Dentro de 23", "en 23 meses", 2) + "."]
        if sig is not None and self.dist.get(sig["graf"]):
            partes = [f"{num(d['pct'])}% en {num(d['valor'], 2)}%" for d in self.dist[sig["graf"]]]
            v.append("Respuestas para la próxima reunión: " + ", ".join(partes) + ".")
        self.lamina_dos("Política monetaria: trayectoria esperada de la TPM", v,
                        (self.lineas, df, "TPM medianas", dict(titulo="TPM esperada (mediana)", unidad="(%)",
                                                               decimales=2, meses_entre_etiquetas=3, leyenda="abajo")),
                        (self.barras, dd, "TPM 23m distribucion",
                         dict(titulo="TPM en 23 meses: distribución de respuestas", unidad="(% de respuestas)",
                              decimales=1, nota=NOTA_DIST)))
        self.datos[f"{self.n:02d} TPM trayectoria"] = dt_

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
        s0 = self.evo_serie(7, f"Diciembre {p.year}", meses=24)
        s1 = self.evo_serie(7, f"Diciembre {p.year + 1}", meses=24)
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
        p = self.p
        filas = []
        for n_sec, nombre in ((7, "PIB"), (9, "Consumo"), (10, "Inversión")):
            for anio in (p.year, p.year + 1):
                r = fila(self.comp, n_sec, f"Diciembre {anio}$")
                if r is not None:
                    filas.append({"": f"{nombre} {anio}", self.col_ant: r.get("mediana_ant"), self.col_act: r["mediana"]})
        df = pd.DataFrame(filas).set_index("")
        s_inv = self.evo_serie(10, f"Diciembre {p.year}", meses=24)
        s_con = self.evo_serie(9, f"Diciembre {p.year}", meses=24)
        dl = _marco({f"Consumo {p.year}": s_con, f"Inversión {p.year}": s_inv}).dropna(how="all")
        dl = dl[dl.index >= pd.Timestamp(p.year - 1, 1, 1)]
        v = [self.frase(9, f"Diciembre {p.year}$", f"El consumo privado esperado para {p.year}", 1) + "; " +
             self.frase(9, f"Diciembre {p.year + 1}", f"para {p.year + 1}", 1) + ".",
             self.frase(10, f"Diciembre {p.year}$", f"La inversión (FBCF) esperada para {p.year}", 1) + "; " +
             self.frase(10, f"Diciembre {p.year + 1}", f"para {p.year + 1}", 1) + "."]
        self.lamina_dos("Demanda interna: consumo e inversión", v,
                        (self.barras, df, "PIB consumo inversion",
                         dict(titulo="PIB, consumo e inversión (mediana)", unidad="(Var. anual, %)", decimales=1)),
                        (self.lineas, dl, "Consumo inversion",
                         dict(titulo=f"Consumo e inversión {p.year}: evolución de la mediana",
                              unidad="(Var. anual, %)", decimales=1, meses_entre_etiquetas=3)))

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
        self.umbrales()
        self.tpm()
        self.tipo_cambio()
        self.actividad()
        self.demanda()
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
