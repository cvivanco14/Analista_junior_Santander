# -*- coding: utf-8 -*-
r"""Minuta mensual del IPEC (Índice de Percepción de la Economía, GfK Adimark).

Mismo formato que la Minuta IMCE: textos generados automáticamente a partir del último dato y
gráficos nativos (editables) de PowerPoint con el formato de formato_graficos.py
(00_Administrativos\Manual de Estilo).

Carpetas (relativas a este script; sirven para cualquier usuario):
    <IPEC>\Code\      datos_ipec.py y minuta_ipec.py
    <IPEC>\Inputs\    ipec.csv (lo deja datos_ipec.py)
    <IPEC>\Outputs\   Base_IPEC.xlsx (bases) y Presentación_IPEC_<mes>_<año>.pptx / .pdf / _datos.xlsx;
                      las presentaciones anteriores pasan a Outputs\<año>\ con la fecha al inicio
    <IPEC>\run_minuta_ipec.py   lanzador (F5 en Spyder)

Uso (no hay que editar nada): abrir run_minuta_ipec.py (carpeta IPEC) en Spyder y F5; o correr este
script, que primero ejecuta datos_ipec.py
    python minuta_ipec.py                 # descarga, actualiza Base_IPEC.xlsx y arma la minuta
    python minuta_ipec.py --sin-descarga  # lo mismo con el Inputs\ipec.csv que ya existe
"""
import datetime as dt
import math
import re
import sys

import numpy as np
import pandas as pd
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Cm, Pt

import datos_ipec as di

fg = di.fg
OUT = di.OUT

TITULO = "IPEC"
AUTOR = "Andrés Sansone"   # aparece en la portada y en el pie de cada lámina
FUENTE = "GfK Adimark, publicado por el Banco Central de Chile"
FUENTE_IMCE = "ICARE/UAI, publicado por el Banco Central de Chile"
NOTA_50 = "Sobre (bajo) 50 indica optimismo (pesimismo)."
MESES = fg.MESES_LARGOS
COMP = di.COMPONENTES
LARGO = {"ipec": "IPEC", "personal_actual": "situación económica personal actual",
         "pais_actual": "situación económica del país actual", "pais_12m": "situación del país a 12 meses",
         "pais_5a": "situación del país a 5 años", "consumo": "expectativas de consumo de artículos para el hogar"}
CORTO = di.CORTO
DESDE_HIST = "2008-01-01"   # desde 2008 el IPEC es el promedio de los componentes (metodología actual)

# posiciones de gráficos (cm), como en la Minuta IMCE
Y0, ALTO = Cm(fg.Y_CONTENIDO_CM), Cm(fg.ALTO_CM)
DOS, ANCHO_DOS = [Cm(1.3), Cm(17.5)], Cm(fg.ANCHO_CM)
TRES, ANCHO_TRES, TAM_TRES = [Cm(1.0), Cm(11.8), Cm(22.6)], Cm(10.2), 10
X_UNO, ANCHO_UNO = Cm(1.3), Cm(31.2)


# ─────────────────────────────────────────────────────────────────────────────
# utilidades de texto
# ─────────────────────────────────────────────────────────────────────────────

def num(x, dec=1):
    """1.234,5 (coma decimal, punto de miles)."""
    return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def signo(x):
    return f"{'+' if x > 0 else ''}{num(x)}"


def variacion(d, umbral=0.05):
    """'aumentó 1,2 p.' / 'cayó 0,4 p.' / 'se mantuvo sin variación'."""
    if pd.isna(d):
        return "sin dato"
    if abs(d) < umbral:
        return "se mantuvo sin variación"
    return f"{'aumentó' if d > 0 else 'cayó'} {num(abs(d))} p."


def zona(v):
    return "optimista" if v > 50 else "pesimista" if v < 50 else "neutral"


def lista(xs):
    return ", ".join(xs[:-1]) + (" y " if len(xs) > 1 else "") + xs[-1] if xs else ""


def mes_anio(t):
    return f"{MESES[t.month - 1]} de {t.year}"


# ─────────────────────────────────────────────────────────────────────────────
# Minuta
# ─────────────────────────────────────────────────────────────────────────────

class Minuta:
    def __init__(self, hoy=None):
        self.m = di.cargar()
        self.p = di.promedios(self.m)
        self.t = self.m["ipec"].dropna().index.max()
        self.mes = MESES[self.t.month - 1]
        self.mes_ant = MESES[(self.t - pd.DateOffset(months=1)).month - 1]
        self.hoy = pd.Timestamp(hoy or dt.date.today())
        self.prs = fg.nueva_presentacion()
        self.n = 1
        self.pie = f"{TITULO} {self.mes} {self.t.year}  |  {AUTOR}"   # pie de las láminas
        self.datos = {}   # hoja del Excel de respaldo -> DataFrame

    # ---- datos
    def s(self, k):
        return self.p[k] if k in self.p else self.m[k]

    def v(self, k, rez=0):
        return self.s(k).get(self.t - pd.DateOffset(months=rez), np.nan)

    def dm(self, k):
        return self.v(k) - self.v(k, 1)

    def da(self, k):
        return self.v(k) - self.v(k, 12)

    def mm(self, k):
        return f"{signo(self.dm(k))} p. m/m"

    def aa(self, k):
        return f"{signo(self.da(k))} p. a/a"

    def prom_hist(self, k):
        s = self.s(k)
        return s[s.index >= DESDE_HIST].mean()

    def desde_cuando(self, k):
        """'el menor (mayor) valor desde <mes de año>' si el dato es el más bajo (alto) en 12+ meses."""
        s = self.s(k).dropna()
        x, prev = s[self.t], s[s.index < self.t]
        for cmp, palabra in ((prev <= x, "menor"), (prev >= x, "mayor")):
            hits = prev[cmp]
            ultima = hits.index.max() if len(hits) else None
            meses = (self.t.year - ultima.year) * 12 + self.t.month - ultima.month if ultima is not None else None
            if ultima is None:
                return f"el {palabra} valor de la serie (desde {s.index.min().year})"
            if meses >= 12:
                return f"el {palabra} valor desde {mes_anio(ultima)}"
        return None

    # ---- maqueta
    def lamina(self, titulo):
        self.n += 1
        return fg.lamina(self.prs, titulo, self.n, pie_texto=self.pie)

    def vinetas(self, lam, items, x, y, w, h, tam=14):
        """Viñetas con cuadrado rojo Santander."""
        caja = lam.shapes.add_textbox(x, y, w, h)
        tf = caja.text_frame
        tf.word_wrap = True
        for i, texto in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_after = Pt(tam * 0.9)
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(Cm(0.6)))
            pPr.set("indent", str(-Cm(0.6)))
            clr = pPr.makeelement(qn("a:buClr"), {})
            clr.append(clr.makeelement(qn("a:srgbClr"), {"val": "EC0000"}))
            pPr.append(clr)
            pPr.append(pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"}))
            pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "■"}))
            run = p.add_run()
            run.text = texto
            run.font.name = fg.tipografia("fuente")
            run.font.size = Pt(tam)
            run.font.color.rgb = fg._rgb(*fg.GRIS_TEXTO)
        return caja

    def grafico(self, lam, df, x, w, hoja, y=Y0, alto=ALTO, nota=None, fuente=FUENTE, **kw):
        """Gráfico de formato_graficos (sin etiqueta del último dato) + pie; guarda los datos para el Excel."""
        kw.setdefault("etiqueta_ultimo", False)
        chart = fg.agregar_grafico(lam, df, x, y, w, alto, **kw)
        fg.pie(lam, x, y + alto + Cm(0.15), w, fuente, nota, h=Cm(1.6))
        self.datos[f"{self.n:02d} {hoja}"] = df
        return chart

    def serie(self, cols, desde="2008-01-01"):
        """DataFrame de las series [(clave, etiqueta)] desde 'desde'."""
        df = pd.DataFrame({lab: self.s(k) for k, lab in cols})
        return df[df.index >= desde].dropna(how="all")

    def vineta(self, nombre, df):
        """'Nombre en octubre: a 30,0 (-4,9 p.) y b 23,8 (-4,4 p.); ambos por debajo de septiembre.'"""
        datos = [(c, df[c].get(self.t, np.nan), df[c].get(self.t, np.nan) - df[c].get(self.t - pd.DateOffset(months=1), np.nan))
                 for c in df.columns if not str(c).startswith("Promedio")]
        datos = [(c, v, d) for c, v, d in datos if not pd.isna(v)]
        if not datos:
            return f"{nombre}: sin dato para {self.mes}."
        pos = lambda d: ("por sobre" if d > 0.05 else "por debajo de" if d < -0.05 else "igual a")  # noqa: E731
        if len(datos) == 1:
            _, v, d = datos[0]
            return f"{nombre}: {num(v)} puntos en {self.mes}, {pos(d)} {self.mes_ant} ({signo(d)} p.)."
        minus = lambda c: c if c[:2].isupper() else c[0].lower() + c[1:]  # noqa: E731 - "IPEC" no cambia
        partes = [f"{minus(c)} {num(v)} ({signo(d)} p.)" for c, v, d in datos]
        texto = f"{nombre} en {self.mes}: " + ", ".join(partes[:-1]) + " y " + partes[-1]
        grupos = {}
        for c, v, d in datos:
            grupos.setdefault(pos(d), []).append(minus(c))
        if len(grupos) == 1:
            p = next(iter(grupos))
            todos = "ambos" if len(datos) == 2 else "todos"
            return f"{texto}; {todos} {p} {self.mes_ant}."
        return f"{texto}; " + "; ".join(f"{lista(xs)} {p} {self.mes_ant}" for p, xs in grupos.items()) + "."

    def vineta_hist(self, k, etiqueta):
        """'Etiqueta: 30,0 puntos en octubre (-4,9 p. m/m; -9,7 p. a/a), 7,5 p. bajo su promedio desde 2008.'"""
        v, ph = self.v(k), self.prom_hist(k)
        dif = v - ph
        txt = (f"{etiqueta}: {num(v)} puntos en {self.mes} ({self.mm(k)}; {self.aa(k)}), "
               f"{num(abs(dif))} p. {'sobre' if dif > 0 else 'bajo'} su promedio desde 2008 ({num(ph)})")
        dc = self.desde_cuando(k)
        return txt + (f"; {dc}." if dc else ".")

    def lamina_graficos(self, titulo, graficos, tam_vineta=12):
        """Lámina con una viñeta por gráfico (el dato del mes) arriba y 1, 2 o 3 gráficos debajo.
        graficos: lista de dict(df, hoja, vineta, ...argumentos de grafico/agregar_grafico)."""
        lam = self.lamina(titulo)
        vinetas = [g.pop("vineta") for g in graficos]
        alto_v = sum(0.62 * math.ceil(len(t) / 135) + 0.3 for t in vinetas)
        self.vinetas(lam, vinetas, Cm(1.3), Cm(2.4), Cm(31), Cm(alto_v + 0.3), tam=tam_vineta)
        y = 2.4 + alto_v + 1.45
        alto = 15.2 - y
        n = len(graficos)
        pos = {1: [(X_UNO, ANCHO_UNO)], 2: list(zip(DOS, [ANCHO_DOS] * 2)), 3: list(zip(TRES, [ANCHO_TRES] * 3))}[n]
        for (x, w), g in zip(pos, graficos):
            df = g.pop("df")
            y_min, y_max = _limites(df)
            g = {"unidad": "(Índice de difusión, 0-100)", "posicion_unidad": "arriba", "y_min": y_min,
                 "y_max": y_max, "y_paso": 10, "linea_ref": 50, "meses_entre_etiquetas": 24,
                 "formato_fecha": "yyyy",
                 **({"tam": TAM_TRES} if n == 3 else {}), **g}
            self.grafico(lam, df, x, w, g.pop("hoja"), y=Cm(y), alto=Cm(alto), **g)
        return lam

    # ================================================================ láminas
    def portada(self):
        fecha = f"{self.hoy.day:02d} de {MESES[self.hoy.month - 1]} de {self.hoy.year}"
        fg.portada(self.prs, "Índice de Percepción\nde la Economía (IPEC)",
                   f"{self.mes.capitalize()} {self.t.year}", autor=AUTOR, fecha=fecha)

    def calendario(self, lam, clave, nombre):
        """Año en curso frente a años de referencia, por mes calendario."""
        s, t = self.s(clave), self.t
        anios = list(dict.fromkeys([t.year, t.year - 1, t.year - 2, 2019, 2010]))
        idx = pd.date_range("2000-01-01", periods=12, freq="MS")
        df = pd.DataFrame({str(a): pd.Series(s[s.index.year == a].dropna().values,
                                             index=idx[:s[s.index.year == a].notna().sum()])
                           for a in anios}, index=idx)
        y_min, y_max = _limites(df, paso=5)
        self.grafico(lam, df, DOS[1], ANCHO_DOS, f"{nombre} calendario",
                     titulo=f"{nombre}: comparación con años previos", unidad="(Índice por mes calendario)",
                     posicion_unidad="arriba", y_min=y_min, y_max=y_max, y_paso=5, linea_ref=50,
                     meses_entre_etiquetas=1, formato_fecha="mmm", etiqueta_ultimo=False,
                     nota=NOTA_50)
        self.datos[f"{self.n:02d} {nombre} calendario"] = df.set_index(pd.Index([x[:3] for x in MESES], name="Mes"))

    def resumen(self):
        t, m = self.t, self.m
        lam = self.lamina("Resumen")
        v, d1, d12 = self.v("ipec"), self.dm("ipec"), self.da("ipec")
        anio = m["ipec"][m.index.year == t.year].dropna()
        prev = m["ipec"][m.index.year == t.year - 1].dropna()
        mismo = prev[prev.index.month <= t.month]
        dc = self.desde_cuando("ipec")
        sube = [LARGO[k] for k in COMP if self.dm(k) > 0.05]
        baja = [LARGO[k] for k in COMP if self.dm(k) < -0.05]
        mayor = max(COMP, key=lambda k: abs(self.dm(k)))
        items = [
            f"El IPEC se ubicó en {num(v)} puntos en {self.mes}, en terreno {zona(v)}; {variacion(d1)} respecto "
            f"del mes anterior y {'subió' if d12 > 0 else 'bajó'} {num(abs(d12))} p. en doce meses"
            + (f". Es {dc}." if dc else "."),
            f"En lo que va de {t.year} promedia {num(anio.mean())} puntos, frente a {num(mismo.mean())} en igual "
            f"período de {t.year - 1} y {num(self.prom_hist('ipec'))} en promedio desde 2008. Su máximo del año fue "
            f"{num(anio.max())} ({MESES[anio.idxmax().month - 1]}) y su mínimo {num(anio.min())} "
            f"({MESES[anio.idxmin().month - 1]}).",
        ]
        if len(baja) == len(COMP):
            txt = "Por componentes, en el mes cayeron los cinco. "
        elif len(sube) == len(COMP):
            txt = "Por componentes, en el mes subieron los cinco. "
        else:
            partes = []
            if sube:
                partes.append(f"{'subió' if len(sube) == 1 else 'subieron'} {lista(sube)}")
            if baja:
                partes.append(f"{'cayó' if len(baja) == 1 else 'cayeron'} {lista(baja)}")
            txt = ("Por componentes, en el mes " + ", mientras que ".join(partes) + ". ") if partes else ""
        txt += (f"El mayor cambio fue el de {LARGO[mayor]} ({signo(self.dm(mayor))} p.). "
                f"Condiciones actuales: {num(self.v('Condiciones actuales'))} ({self.mm('Condiciones actuales')}); "
                f"expectativas: {num(self.v('Expectativas'))} ({self.mm('Expectativas')}).")
        items.append(txt)
        self.vinetas(lam, items, Cm(1.3), Cm(3.0), Cm(15.2), Cm(14))
        self.calendario(lam, "ipec", "IPEC")

    def resultados(self):
        lam = self.lamina("Principales resultados")
        items = [self.vineta_hist("ipec", "IPEC")]
        items += [self.vineta_hist(k, LARGO[k][0].upper() + LARGO[k][1:]) for k in COMP]
        items.append(f"Subíndices: condiciones actuales {num(self.v('Condiciones actuales'))} "
                     f"({self.mm('Condiciones actuales')}; {self.aa('Condiciones actuales')}) y expectativas "
                     f"{num(self.v('Expectativas'))} ({self.mm('Expectativas')}; {self.aa('Expectativas')}).")
        self.vinetas(lam, items, Cm(1.3), Cm(3.0), Cm(31), Cm(13.5), tam=13)
        fg.pie(lam, Cm(1.3), Cm(16.1), Cm(31), FUENTE,
               "Promedio desde 2008: desde ese año el IPEC es el promedio simple de sus cinco componentes. "
               + NOTA_50)

    def tabla(self):
        """Tabla con los últimos meses de cada serie, el cambio y el promedio histórico."""
        lam = self.lamina("Evolución reciente del IPEC y sus componentes")
        claves = ["ipec", *COMP, "Condiciones actuales", "Expectativas"]
        nombres = ["IPEC", "Personal actual", "País actual", "País a 12 meses", "País a 5 años",
                   "Consumo artículos hogar", "Condiciones actuales", "Expectativas"]
        meses = [self.t - pd.DateOffset(months=i) for i in (12, 5, 4, 3, 2, 1, 0)]
        cols = ["Serie"] + [f"{MESES[d.month - 1][:3]}-{str(d.year)[2:]}" for d in meses] + \
               ["Var. m/m", "Var. a/a", "Prom. desde 2008"]
        filas = []
        for k, nombre in zip(claves, nombres):
            filas.append([nombre] + [self.s(k).get(d, np.nan) for d in meses]
                         + [self.dm(k), self.da(k), self.prom_hist(k)])
        df = pd.DataFrame(filas, columns=cols).set_index("Serie")
        self.datos[f"{self.n:02d} Tabla"] = df

        x, y, w = Cm(1.3), Cm(3.0), Cm(31.2)
        anchos = [6.4] + [2.2] * 7 + [2.3, 2.3, 4.8]
        forma = lam.shapes.add_table(len(filas) + 1, len(cols), x, y, w, Cm(0.95 * (len(filas) + 1)))
        tb = forma.table
        tbl_pr = forma._element.graphic.graphicData.tbl.tblPr
        for attr in ("bandRow", "firstRow"):
            tbl_pr.set(attr, "0")
        estilo = tbl_pr.find(qn("a:tableStyleId"))
        if estilo is not None:
            estilo.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"   # sin estilo, con bordes finos
        for j, a in enumerate(anchos):
            tb.columns[j].width = Cm(a * 31.2 / sum(anchos))
        rojo, gris = RGBColor(0xEC, 0, 0), RGBColor(*fg.GRIS_TEXTO)

        def celda(i, j, texto, negrita=False, color=gris, fondo=None, izq=False):
            c = tb.cell(i, j)
            c.text = texto
            c.margin_left = c.margin_right = Cm(0.15)
            c.vertical_anchor = 3   # MSO_ANCHOR.MIDDLE
            if fondo is not None:
                c.fill.solid()
                c.fill.fore_color.rgb = fondo
            else:
                c.fill.background()
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if izq else PP_ALIGN.CENTER
            for r in p.runs:
                r.font.size = Pt(11)
                r.font.bold = negrita
                r.font.name = fg.tipografia("fuente")
                r.font.color.rgb = color

        for j, c in enumerate(cols):
            celda(0, j, c, negrita=True, color=RGBColor(255, 255, 255), fondo=rojo, izq=j == 0)
        for i, fila in enumerate(filas, start=1):
            fondo = RGBColor(0xF2, 0xF2, 0xF2) if i in (1, 7, 8) else None
            for j, val in enumerate(fila):
                if j == 0:
                    celda(i, j, val, negrita=i == 1, fondo=fondo, izq=True)
                elif pd.isna(val):
                    celda(i, j, "–", fondo=fondo)
                elif j in (8, 9):   # variaciones con signo y color
                    color = RGBColor(0, 0x80, 0) if val > 0.05 else rojo if val < -0.05 else gris
                    celda(i, j, signo(val), negrita=True, color=color, fondo=fondo)
                else:
                    celda(i, j, num(val), negrita=(j == 7), fondo=fondo)
        fg.pie(lam, Cm(1.3), Cm(3.0 + 0.95 * (len(filas) + 1) + 0.4), Cm(31),
               FUENTE, "Índices de difusión (0-100). Condiciones actuales: promedio simple de la situación personal "
                       "y del país actual; expectativas: promedio simple del país a 12 meses, a 5 años y del consumo "
                       "de artículos para el hogar. Var. en puntos. " + NOTA_50)

    def graficos(self):
        def g(nombre, df, **kw):
            return dict(df=df, vineta=self.vineta(nombre, df), **kw)

        def con_promedio(k, etiqueta, desde="2008-01-01"):
            df = self.serie([(k, etiqueta)], desde)
            df[f"Promedio desde 2008 ({num(self.prom_hist(k))})"] = self.prom_hist(k)
            return df

        def h(k, etiqueta, titulo, hoja, nota=NOTA_50, desde="2008-01-01"):
            """Gráfico de un componente con su promedio desde 2008 (línea discontinua)."""
            df = con_promedio(k, etiqueta, desde)
            return dict(df=df, vineta=self.vineta_hist(k, titulo), titulo=titulo, hoja=hoja, nota=nota,
                        proyecciones=[df.columns[1]])

        df = self.serie([("ipec", "IPEC")], desde="2002-01-01")
        self.lamina_graficos("IPEC: Índice de Percepción de la Economía", [
            g("IPEC", df, titulo="Índice de percepción de la economía (IPEC)", hoja="IPEC",
              meses_entre_etiquetas=24,
              nota=NOTA_50 + " Sep-08: crisis financiera; oct-19: estallido social; mar-20: Covid-19.")])

        df = self.serie([(k, CORTO[k]) for k in COMP], desde="2016-01-01")
        self.lamina_graficos("IPEC: componentes", [
            g("Componentes", df, titulo="Componentes del IPEC", hoja="Componentes", meses_entre_etiquetas=12,
              nota=NOTA_50)])

        self.lamina_graficos("Situación económica actual: personal y del país", [
            h("personal_actual", "Personal actual", "Situación económica personal actual", "Personal actual"),
            h("pais_actual", "País actual", "Situación económica del país actual", "Pais actual")])

        self.lamina_graficos("Expectativas sobre la economía del país", [
            h("pais_12m", "País a 12 meses", "Situación económica del país a 12 meses", "Pais 12 meses"),
            h("pais_5a", "País a 5 años", "Situación económica del país a 5 años", "Pais 5 anios")])

        self.lamina_graficos("Expectativas de consumo de artículos para el hogar", [
            h("consumo", "Consumo de artículos para el hogar", "Expectativas de consumo de artículos para el hogar",
              "Consumo hogar", "Momento para comprar artículos para el hogar. " + NOTA_50, desde="2004-01-01")])

        nota_p = ("Condiciones actuales: promedio simple de la situación económica personal y del país actual. "
                  "Expectativas: promedio simple de la situación del país a 12 meses, a 5 años y del consumo de "
                  "artículos para el hogar. " + NOTA_50)
        df = self.serie([("Condiciones actuales", "Condiciones actuales"), ("Expectativas", "Expectativas")],
                        desde="2008-01-01")
        self.lamina_graficos("Condiciones actuales y expectativas: promedio de los componentes", [
            g("Subíndices", df, titulo="IPEC: condiciones actuales y expectativas", hoja="Subindices",
              meses_entre_etiquetas=12, nota=nota_p)])

        self.desvios()

        df = self.serie([("ipec", "IPEC (consumidores)"), ("imce_sin_mineria", "IMCE sin minería (empresas)")],
                        desde="2004-01-01")
        r = df.dropna().corr().iloc[0, 1]
        brecha = self.v("imce_sin_mineria") - self.v("ipec")
        vin = self.vineta("Confianza", df)[:-1] + (f". El IMCE sin minería está {num(abs(brecha))} p. "
                                                   f"{'sobre' if brecha > 0 else 'bajo'} el IPEC.")
        self.lamina_graficos("Confianza de consumidores y de empresas", [
            dict(df=df, vineta=vin, titulo="IPEC e IMCE sin minería", hoja="IPEC vs IMCE",
                 fuente=[FUENTE, FUENTE_IMCE], meses_entre_etiquetas=24,
                 nota=f"Correlación desde 2004: {num(r, 2)}. " + NOTA_50)])

    def desvios(self):
        """Barras: diferencia de cada serie con su promedio desde 2008, en el mes y hace un año."""
        claves = ["ipec", *COMP]
        nombres = ["IPEC", "Personal actual", "País actual", "País 12 meses", "País 5 años", "Consumo hogar"]
        t1 = self.t - pd.DateOffset(months=12)
        df = pd.DataFrame({f"{self.mes.capitalize()} {self.t.year}": [self.v(k) - self.prom_hist(k) for k in claves],
                           f"{MESES[t1.month - 1].capitalize()} {t1.year}": [self.v(k, 12) - self.prom_hist(k)
                                                                             for k in claves]},
                          index=nombres)
        lam = self.lamina("Distancia con el promedio histórico")
        peor = min(COMP, key=lambda k: self.v(k) - self.prom_hist(k))
        mejor = max(COMP, key=lambda k: self.v(k) - self.prom_hist(k))
        bajo = [LARGO[k] for k in COMP if self.v(k) < self.prom_hist(k)]
        cuantos = {0: "ninguno de los cinco componentes se ubica", 1: "uno de los cinco componentes se ubica",
                   5: "los cinco componentes se ubican"}.get(len(bajo), f"{len(bajo)} de los cinco componentes se ubican")
        items = [
            f"En {self.mes}, {cuantos} bajo su promedio desde 2008. "
            f"El más bajo respecto de su promedio es {LARGO[peor]} ({signo(self.v(peor) - self.prom_hist(peor))} p.) "
            f"y el más alto, {LARGO[mejor]} ({signo(self.v(mejor) - self.prom_hist(mejor))} p.). El IPEC está "
            f"{signo(self.v('ipec') - self.prom_hist('ipec'))} p. respecto de su promedio (hace un año: "
            f"{signo(self.v('ipec', 12) - self.prom_hist('ipec'))} p.)."]
        self.vinetas(lam, items, Cm(1.3), Cm(2.4), Cm(31), Cm(2), tam=12)
        y, alto = Cm(5.6), Cm(9.4)
        fg.agregar_barras(lam, df, X_UNO, y, ANCHO_UNO, alto, titulo="Diferencia con el promedio desde 2008",
                          unidad="(Puntos)", decimales=1)
        fg.pie(lam, X_UNO, y + alto + Cm(0.15), ANCHO_UNO, FUENTE,
               "Nivel del índice menos su promedio desde enero de 2008.", h=Cm(1.6))
        self.datos[f"{self.n:02d} Distancia promedio"] = df

    # ---- armar y guardar
    def construir(self):
        OUT.mkdir(exist_ok=True)
        _archivar_anteriores()
        self.portada()
        self.resumen()
        self.resultados()
        self.tabla()
        self.graficos()
        nombre = f"Presentación_{TITULO}_{self.mes}_{self.t.year}"
        pptx = OUT / f"{nombre}.pptx"
        datos_xlsx = OUT / f"{nombre}_datos.xlsx"
        try:
            self.prs.save(pptx)
            with pd.ExcelWriter(datos_xlsx) as xl:
                for hoja, df in self.datos.items():
                    df.rename_axis(df.index.name or "Fecha").to_excel(xl, sheet_name=hoja[:31])
        except PermissionError as e:
            sys.exit(f"No pude guardar {e.filename}: está abierto. Ciérralo y vuelve a correr.")
        print(f"  ✅ PPTX: {pptx} ({self.n} láminas; datos a {self.mes} de {self.t.year})")
        print(f"  ✅ Datos de los gráficos: {datos_xlsx}")
        pdf = fg.exportar_pdf(pptx)
        if pdf:
            print(f"  ✅ PDF:  {pdf}")
        return pptx


# ─────────────────────────────────────────────────────────────────────────────
# archivo de presentaciones anteriores
# ─────────────────────────────────────────────────────────────────────────────

def _archivar_anteriores():
    """Mueve las presentaciones anteriores (PPTX, PDF y su _datos.xlsx sueltos en Outputs) a Outputs/<año>/, con
    la fecha al inicio del nombre (AAAAMMDD_<nombre>): la que el nombre ya traiga o, si no tiene, la de su
    última modificación. Base_IPEC.xlsx se queda en Outputs."""
    for archivo in sorted(OUT.iterdir()):
        if (not archivo.is_file() or archivo.name.startswith("~$") or archivo == di.EXCEL
                or not (archivo.suffix.lower() in (".pdf", ".pptx") or archivo.name.endswith("_datos.xlsx"))):
            continue
        fecha_nombre = re.match(r"(\d{8})_", archivo.name)
        if fecha_nombre:
            fecha, nombre = pd.to_datetime(fecha_nombre.group(1), format="%Y%m%d", errors="coerce"), archivo.name
        else:
            fecha = pd.Timestamp(dt.datetime.fromtimestamp(archivo.stat().st_mtime))
            nombre = f"{fecha:%Y%m%d}_{archivo.name}"
        if pd.isna(fecha):
            continue
        destino = OUT / str(fecha.year) / nombre
        destino.parent.mkdir(parents=True, exist_ok=True)
        try:
            archivo.replace(destino)
            print(f"  📁 {archivo.name} → {destino.parent.name}/{destino.name}")
        except PermissionError:
            print(f"  ⚠️ No pude mover {archivo.name}: está abierto. Ciérralo y vuelve a correr.")


# ─────────────────────────────────────────────────────────────────────────────
# auxiliares de gráficos
# ─────────────────────────────────────────────────────────────────────────────

def _limites(df, paso=10):
    """Eje Y en múltiplos de 'paso' que contiene las series y el 50."""
    y = df.to_numpy(dtype=float)
    y = y[np.isfinite(y)]
    lo, hi = min(y.min(), 50), max(y.max(), 50)
    return paso * math.floor(lo / paso), paso * math.ceil(hi / paso)


def main(argv=None):
    """Proceso completo: datos (descarga, Inputs/ipec.csv y Outputs/Base_IPEC.xlsx) y minuta."""
    import argparse
    ap = argparse.ArgumentParser(description="Minuta IPEC: descarga los datos, actualiza Base_IPEC.xlsx y "
                                             "arma la minuta (PPTX y PDF) en Outputs.")
    ap.add_argument("--sin-descarga", action="store_true",
                    help="no descarga: usa el Inputs/ipec.csv existente (igual actualiza Base_IPEC.xlsx)")
    a = ap.parse_args(argv)
    di.main(["--sin-descarga"] if a.sin_descarga else [])   # 1) datos
    print("\n" + "=" * 60 + "\n  Minuta IPEC\n" + "=" * 60)       # 2) minuta
    return Minuta().construir()


if __name__ == "__main__":
    main()
