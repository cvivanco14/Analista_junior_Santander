# -*- coding: utf-8 -*-
r"""
Presentación de la Minuta EOF en formato Santander (PPTX con gráficos nativos editables + PDF)
==============================================================================================
Mismo formato que las minutas EEE, IMCE e IPEC (formato_graficos.py de 00_Administrativos\Manual de Estilo).
Compara la encuesta previa y la posterior a una RPM: gris = Pre RPM, rojo = Post RPM.

La corre minuta_eof.py (no hay que llamarla aparte). Deja en Outputs/:
    Presentación_EOF_<mes>_<año>.pptx, .pdf y _datos.xlsx (datos de cada gráfico)
"""
import datetime as dt
import os
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd

import datos_eof as D
from datos_eof import cambio, num, valor
from vision_eof import SESGO, lectura_sesgo

CODE = Path(__file__).resolve().parent
OUT = D.BASE / "Outputs"
MANUAL_ESTILO = Path("00_Administrativos") / "Manual de Estilo"
MANUAL_ESTILO_ANTERIOR = Path("Administrativos") / "Manual de Estilo"
BIBLIOTECA = Path("Estudios - Documentos") / "General"
ICLOUD = Path.home() / "Library" / "Mobile Documents" / "com~apple~CloudDocs"

AUTOR = "Gerencia de Estudios"      # portada y pie de cada lámina
FUENTE = "Encuesta de Operadores Financieros, Banco Central de Chile"
NOTA_DIST = "Número de respuestas por nivel publicado por el BCCh; tramos extremos abiertos (≤ / ≥)."
DESDE_HISTORIA = "2010-01-01"       # inicio de los gráficos de medianas
DESDE_TPM = "2018-01"               # inicio del gráfico de TPM efectiva vs esperada (primera Pre RPM)
RPM_REACCION = 8                    # reuniones en la lámina de reacción a cada RPM
GRIS_ANT, ROJO, NEGRO = (178, 178, 178), (236, 0, 0), (0, 0, 0)


# ─────────────────────────────────────────────────────────────────────────────
# formato_graficos.py (misma búsqueda que EEE/IMCE/IPEC: Manual de Estilo o carpeta formato/ del repositorio)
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

DOS, ANCHO_DOS = [Cm(1.3), Cm(17.5)], Cm(fg.ANCHO_CM)
X_UNO, ANCHO_UNO = Cm(1.3), Cm(31.2)


class Presentacion:
    def __init__(self, m, vision, hoy=None):
        """m: Minuta (minuta_eof.py)."""
        self.m, self.E, self.vision = m, m.enc, vision
        self.pre, self.post, self.ult = m.pre, m.post, m.ult
        self.mes = D.MESES[m.per.month - 1]
        self.c_pre, self.c_post = f"Pre RPM {D.mes_corto(m.per)}", f"Post RPM {D.mes_corto(m.per)}"
        self.c_ult = f"{m.ult[1]} RPM {D.mes_corto(m.ult[0])}" if m.ult else None
        self.hoy = pd.Timestamp(hoy or dt.date.today())
        self.prs = fg.nueva_presentacion()
        self.n = 1
        self.pie = f"Encuesta de Operadores Financieros, RPM de {D.nombre_rpm(m.per)}  |  {AUTOR}"
        self.datos = {}

    # ---- maqueta
    def lamina(self, titulo):
        self.n += 1
        return fg.lamina(self.prs, titulo, self.n, pie_texto=self.pie)

    def vinetas(self, lam, items, x, y, w, h, tam=13):
        """Viñetas con cuadrado rojo Santander; item = texto o (título en negrita, texto)."""
        tf = lam.shapes.add_textbox(x, y, w, h).text_frame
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

    def con_vinetas(self, titulo, vinetas):
        """Lámina con viñetas arriba. Devuelve (lámina, y, alto) del espacio para gráficos."""
        lam = self.lamina(titulo)
        alto_v = sum(0.6 * -(-len(t if isinstance(t, str) else t[1]) // 140) + 0.35 for t in vinetas)
        self.vinetas(lam, vinetas, Cm(1.3), Cm(2.4), Cm(31), Cm(alto_v + 0.3), tam=12)
        y = 2.4 + alto_v + 1.5
        return lam, Cm(y), Cm(15.3 - y)

    def lineas(self, lam, df, x, w, hoja, y, alto, nota=None, **kw):
        kw.setdefault("etiqueta_ultimo", True)
        fg.agregar_grafico(lam, df, x, y, w, alto, **kw)
        fg.pie(lam, x, y + alto + Cm(0.15), w, FUENTE, nota, h=Cm(1.4))
        self.datos[f"{self.n:02d} {hoja}"] = df

    @staticmethod
    def holgura(chart, df, formato=None, factor=1.25):
        """Espacio sobre las barras (para que las etiquetas no choquen con la unidad) y formato de las etiquetas."""
        piso, techo = np.nanmin(df.to_numpy(dtype=float)), np.nanmax(df.to_numpy(dtype=float))
        if techo > 0:
            chart.value_axis.maximum_scale = float(techo * (factor if piso >= 0 else factor + 0.15))
        if piso >= 0:
            chart.value_axis.minimum_scale = 0
        chart.value_axis.has_major_gridlines = False
        if formato:
            for s in chart.plots[0].series:
                s.data_labels.number_format = fg.IDIOMA_FORMATO + formato

    def barras(self, lam, df, x, w, hoja, y, alto, nota=None, colores=(GRIS_ANT, ROJO, NEGRO), formato=None, **kw):
        chart = fg.agregar_barras(lam, df, x, y, w, alto, colores=list(colores)[:df.shape[1]], **kw)
        self.holgura(chart, df, formato)
        fg.pie(lam, x, y + alto + Cm(0.15), w, FUENTE, nota, h=Cm(1.4))
        self.datos[f"{self.n:02d} {hoja}"] = df

    def lamina_dos(self, titulo, vinetas, izq, der):
        """Viñetas arriba y dos gráficos debajo. izq/der: (función, df, hoja, kwargs)."""
        lam, y, alto = self.con_vinetas(titulo, vinetas)
        for x, (fn, df, hoja, kw) in zip(DOS, (izq, der)):
            if df is not None and not df.empty:
                fn(lam, df, x, ANCHO_DOS, hoja, y, alto, **kw)

    def tabla(self, titulo, cols, anchos, filas, nota, tam=11, y0=2.7, alto_fila=0.78, hoja="Tabla", vinetas=None):
        """Tabla Santander. filas: texto (sección) o lista de celdas; celda = texto o (texto, 'b'|'cambio')."""
        lam = self.lamina(titulo)
        if vinetas:
            self.vinetas(lam, vinetas, Cm(1.3), Cm(2.4), Cm(31), Cm(y0 - 2.5), tam=12)
        forma = lam.shapes.add_table(len(filas) + 1, len(cols), Cm(1.3), Cm(y0), Cm(31.2), Cm(alto_fila * (len(filas) + 1)))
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
            p.font.size = Pt(tam)
            for r in p.runs:
                r.font.size, r.font.bold = Pt(tam), negrita
                r.font.name = fg.tipografia("fuente")
                r.font.color.rgb = color

        for j, c in enumerate(cols):
            celda(0, j, c, negrita=True, color=RGBColor(255, 255, 255), fondo=rojo, izq=j == 0)
        registro = []
        for i, f in enumerate(filas, start=1):
            if isinstance(f, str):
                for j in range(len(cols)):
                    celda(i, j, f if j == 0 else "", negrita=True, color=rojo, fondo=RGBColor(0xF2, 0xF2, 0xF2), izq=True)
                continue
            for j, c in enumerate(f):
                txt, est = c if isinstance(c, tuple) else (c, "")
                color = gris
                if est == "cambio" and txt[:1] in "+–" and len(txt) > 1:
                    color = RGBColor(0, 0x80, 0) if txt[0] == "+" else rojo
                celda(i, j, txt, negrita=bool(est), color=color, izq=j == 0)
            registro.append([c[0] if isinstance(c, tuple) else c for c in f])
        fg.pie(lam, Cm(1.3), Cm(y0 + alto_fila * (len(filas) + 1) + 0.3), Cm(31), FUENTE, nota)
        self.datos[f"{self.n:02d} {hoja}"] = pd.DataFrame(registro, columns=cols).set_index(cols[0])

    # ---- datos
    def dist_df(self, cl_pre, cl_post, encs=None, nombres=None):
        """Distribuciones de las encuestas lado a lado, en los mismos tramos (% de respuestas)."""
        encs = encs or [self.pre, self.post]
        nombres = nombres or [self.c_pre, self.c_post]
        et, p = D.agrupar([self.E.dist(encs[0], cl_pre), self.E.dist(encs[1], cl_post)], cl_post)
        return pd.DataFrame({n: x for n, x in zip(nombres, p) if x is not None}, index=et)

    def frase(self, nombre, clave, clave_pre=None):
        a, b = self.E.valor(self.pre, clave_pre or clave), self.E.valor(self.post, clave)
        d = b - a
        verbo = "se mantiene en" if abs(d) < 1e-9 else "sube a" if d > 0 else "baja a"
        return f"{nombre} {verbo} {valor(b, clave)}" + ("" if abs(d) < 1e-9 else f" ({valor(a, clave)} en la Pre RPM)")

    def fila_tabla(self, f):
        c = f["clave_1"] if isinstance(f["clave_1"], str) else f["clave_0"] if isinstance(f["clave_0"], str) else f["clave_2"]
        fila = [f["nombre"], valor(f["med_0"], c), (valor(f["med_1"], c), "b"), (cambio(f["med_1"] - f["med_0"], c), "cambio"),
                "–" if pd.isna(f["d1_1"]) else f"{valor(f['d1_1'], c)} – {valor(f['d9_1'], c)}",
                "–" if pd.isna(f["n_1"]) else str(int(f["n_1"]))]
        return fila + ([valor(f["med_2"], c)] if self.ult else [])

    def cols_tabla(self):
        cols = ["Variable", self.c_pre, self.c_post, "Cambio", "D1 – D9 Post", "N Post"]
        anchos = [10.5, 3.8, 3.8, 2.8, 5.0, 2.0]
        return (cols + [self.c_ult], anchos + [3.8]) if self.ult else (cols, anchos)

    # ================================================================ láminas
    def portada(self):
        fecha = f"{self.hoy.day:02d} de {D.MESES[self.hoy.month - 1]} de {self.hoy.year}"
        fg.portada(self.prs, "Encuesta de Operadores\nFinancieros (EOF)",
                   f"Pre y Post RPM de {D.nombre_rpm(self.m.per)}", autor=AUTOR, fecha=fecha)

    def lamina_vision(self):
        lam = self.lamina(f"Visión: antes y después de la RPM de {self.mes} de {self.m.per.year}")
        largo = sum(len(b) for _, b in self.vision)
        tam = 14 if largo < 1900 else 13 if largo < 2500 else 12 if largo < 3100 else 11
        self.vinetas(lam, self.vision, Cm(1.3), Cm(2.5), Cm(31.2), Cm(14), tam=tam)
        fg.pie(lam, Cm(1.3), Cm(16.9), Cm(31), [FUENTE, "Base de Datos Estadísticos (TPM)", AUTOR],
               f"Medianas. Pre RPM cerrada el {self.m.fecha_txt(self.pre)}; Post RPM, el {self.m.fecha_txt(self.post)}.")

    def principales(self):
        c = self.m.comp
        sel = c[~((c["id"].str.startswith(("ipc_20", "tpm_20"))) & (c["med_0"].isna() | c["med_1"].isna()))]
        cols, anchos = self.cols_tabla()
        self.tabla("Principales resultados", cols, anchos, [self.fila_tabla(f) for _, f in sel.iterrows()],
                   "Medianas. Cambio Post menos Pre, en puntos porcentuales (pesos en el tipo de cambio). El IPC se "
                   "compara por mes y la TPM por fecha de reunión. Tasas de renta fija a 14 días. D1 – D9: deciles 1 y 9.",
                   alto_fila=0.7, tam=11)

    def inflacion(self):
        df = pd.DataFrame({"A 12 meses": self.E.serie("ipc_12", DESDE_HISTORIA, self.m.fecha_max),
                           "A 24 meses": self.E.serie("ipc_24", DESDE_HISTORIA, self.m.fecha_max)})
        df["Meta (3%)"] = 3.0
        v = [self.frase("La inflación esperada a 12 meses", "ipc_12") + "; " + self.frase("a 24 meses", "ipc_24") + "."]
        s = self.E.serie("ipc_24", hasta=self.E.fechas[self.post])
        racha = 0
        for x in s.to_numpy()[::-1]:
            if x <= 3.0 + 1e-9:
                break
            racha += 1
        if racha >= 2:
            v.append(f"A 24 meses la mediana lleva {racha} encuestas seguidas sobre 3%.")
        if self.ult:
            v.append(f"En la {self.c_ult} la mediana es {valor(self.E.valor(self.ult, 'ipc_12'), 'ipc_12')} a 12 meses y "
                     f"{valor(self.E.valor(self.ult, 'ipc_24'), 'ipc_24')} a 24 meses.")
        lam, y, alto = self.con_vinetas("Inflación: expectativas a 12 y 24 meses", v)
        self.lineas(lam, df, X_UNO, ANCHO_UNO, "IPC medianas", y, alto,
                    titulo=f"Inflación esperada (mediana), desde {DESDE_HISTORIA[:4]}", unidad="(Var. 12 meses, %)",
                    proyecciones=["Meta (3%)"], etiqueta_ultimo=["A 12 meses", "A 24 meses"], decimales=1,
                    meses_entre_etiquetas=12, y_min=1, y_paso=1,
                    nota="Todas las encuestas: quincenales hasta enero de 2018; Pre y Post RPM desde entonces. A 24 meses: "
                         "inflación de los meses 13 al 24.")

    def distribuciones_ipc(self):
        v = []
        for c, h in (("ipc_12", "12"), ("ipc_24", "24")):
            p = [self.E.pct(e, c, op, u) for e in (self.pre, self.post) for op, u in ((">", 3.0), (">=", 3.5))]
            v.append(f"A {h} meses: mediana {valor(self.E.valor(self.post, c), c)} (deciles "
                     f"{valor(self.E.valor(self.post, c, 'd1'), c)}–{valor(self.E.valor(self.post, c, 'd9'), c)}); "
                     f"{num(p[2])}% espera más de 3% ({num(p[0])}% en la Pre RPM) y {num(p[3])}% espera 3,5% o más "
                     f"({num(p[1])}%).")
        self.lamina_dos("Inflación: distribución de respuestas a 12 y 24 meses", v,
                        *[(self.barras, self.dist_df(c, c), f"IPC {h}m distribucion",
                           dict(titulo=f"Inflación a {h} meses", unidad="(% de respuestas)", decimales=0, nota=NOTA_DIST))
                          for c, h in (("ipc_12", "12"), ("ipc_24", "24"))])

    def umbrales(self):
        grupos = [(">=", 3.2, "3,2% o más"), ("=", 3.0, "Igual a 3,0%"), ("<=", 2.8, "2,8% o menos")]
        encs = [e for e in self.E.orden if self.E.fechas[e] <= self.m.fecha_max and self.E.dist(e, "ipc_24")]
        h = pd.DataFrame({n: [self.E.pct(e, "ipc_24", op, u) for e in encs] for op, u, n in grupos},
                         index=pd.DatetimeIndex([self.E.fechas[e] for e in encs]))
        a, b = h.loc[self.E.fechas[self.pre]], h.loc[self.E.fechas[self.post]]
        v = ["Inflación esperada a 24 meses, % del total de respuestas, Pre y Post RPM: " + "; ".join(
            f"{n.lower()}: {num(a[n])}% y {num(b[n])}%" for _, _, n in grupos) + "."]
        x = h["3,2% o más"]
        v.append(f"Desde 2018, el máximo de respuestas en 3,2% o más fue {num(x.max())}% (encuesta de "
                 f"{D.nombre_rpm(x.idxmax())}); el promedio del período es {num(x.mean())}%.")
        lam, y, alto = self.con_vinetas("Inflación a dos años: distribución de respuestas en el tiempo", v)
        ancho, sep = Cm(9.9), Cm(0.75)
        for k, (_, _, n) in enumerate(grupos):
            xk = X_UNO + k * (ancho + sep)
            fg.agregar_grafico(lam, h[[n]], xk, y, ancho, alto, titulo=f"{n} (% del total)", decimales=0,
                               meses_entre_etiquetas=24, etiqueta_ultimo=True, leyenda=None, y_min=0)
            fg.pie(lam, xk, y + alto + Cm(0.15), ancho, FUENTE,
                   "Inflación de los meses 13 al 24. Encuestas Pre y Post RPM en orden de cierre." if k == 0 else None,
                   h=Cm(1.4))
        self.datos[f"{self.n:02d} Distribucion IPC 24m"] = h

    def ipc_mensual(self):
        c = self.m.comp[self.m.comp["id"].str.startswith("ipc_20")]
        idx = [D.mes_corto(pd.Period(i[4:], "M")) for i in c["id"]]
        cols = {self.c_pre: c["med_0"].to_numpy(), self.c_post: c["med_1"].to_numpy()}
        if self.ult:
            cols[self.c_ult] = c["med_2"].to_numpy()
        df = pd.DataFrame(cols, index=idx)
        com = c[c["med_0"].notna() & c["med_1"].notna()]
        v = [f"IPC de {D.nombre_rpm(pd.Period(f['id'][4:], 'M'))}: "
             + ("se mantiene en " + valor(f["med_1"], "ipc_m0") if abs(f["med_1"] - f["med_0"]) < 1e-9 else
                f"{'sube' if f['med_1'] > f['med_0'] else 'baja'} a {valor(f['med_1'], 'ipc_m0')} "
                f"({valor(f['med_0'], 'ipc_m0')} en la Pre RPM)") + "." for _, f in com.iterrows()]
        v.append("Cada encuesta pregunta por tres meses distintos; se comparan solo los meses que están en ambas.")
        dd, nom = None, ""
        if len(com):
            f = com.iloc[0]
            dd, nom = self.dist_df(f["clave_0"], f["clave_1"]), D.nombre_rpm(pd.Period(f["id"][4:], "M"))
        self.lamina_dos("Inflación de corto plazo: IPC mensual esperado", v,
                        (self.barras, df, "IPC mensual", dict(titulo="IPC mensual esperado (mediana)",
                                                              unidad="(Var. mensual, %)", decimales=2, formato="0.0#")),
                        (self.barras, dd, "IPC mes distribucion",
                         dict(titulo=f"IPC de {nom}: distribución de respuestas", unidad="(% de respuestas)", decimales=0,
                              nota=NOTA_DIST)))

    def tpm(self):
        """Próximas reuniones: % que espera una TPM distinta de la vigente y distribución de la próxima reunión común."""
        m = self.m
        c = m.comp[m.comp["id"].str.startswith("tpm_20") & m.comp["med_1"].notna()]
        filas = []
        for _, f in c.iterrows():
            r = {"": D.mes_corto(pd.Period(f["id"][4:], "M"))}
            for i, (e, n) in enumerate(((self.pre, self.c_pre), (self.post, self.c_post), (self.ult, self.c_ult))):
                if e is not None:
                    r[n] = m.sobre_tpm(e, f[f"clave_{i}"]) if isinstance(f[f"clave_{i}"], str) else np.nan
            filas.append(r)
        df = pd.DataFrame(filas).set_index("")
        ca, cb = m.prox_claves
        mp = D.nombre_rpm(m.prox)
        q0, q1 = m.bajo_tpm(self.pre, ca), m.bajo_tpm(self.post, cb)
        v = [self.frase(f"Para la reunión de {mp}, la mediana", cb, ca) + f"; {num(m.sobre_tpm(self.post, cb))}% espera "
             f"una TPM sobre {num(m.tpm, 2)}% ({num(m.sobre_tpm(self.pre, ca))}% en la Pre RPM) y "
             + ("nadie, bajo ese nivel." if q0 == q1 == 0 else f"{num(q1)}%, bajo ese nivel ({num(q0)}%)."),
             "Medianas de la Post RPM por reunión: " + ", ".join(
                 f"{D.mes_corto(pd.Period(f['id'][4:], 'M'))} {valor(f['med_1'], 'tpm_r0')}" for _, f in c.iterrows()) + "."]
        self.lamina_dos("Política monetaria: próximas reuniones", v,
                        (self.barras, df, "TPM sobre actual",
                         dict(titulo=f"% que espera una TPM sobre {num(m.tpm, 2)}%, por reunión", unidad="(% de respuestas)",
                              decimales=0, nota=f"{num(m.tpm, 2)}% es la TPM tras la reunión de {D.nombre_rpm(m.per)}. "
                                                "La última reunión no se pregunta en la Pre RPM.")),
                        (self.barras, self.dist_df(ca, cb), "TPM prox distribucion",
                         dict(titulo=f"TPM en la reunión de {mp}", unidad="(% de respuestas)", decimales=0,
                              nota="Se compara la misma reunión en ambas encuestas.")))

    def tpm_largo(self):
        m = self.m
        v = []
        for c, h in (("tpm_12", "12"), ("tpm_24", "24")):
            v.append(self.frase(f"A {h} meses la mediana", c) + f"; {num(m.sobre_tpm(self.post, c))}% la ve sobre "
                     f"{num(m.tpm, 2)}% ({num(m.sobre_tpm(self.pre, c))}% en la Pre RPM) y {num(m.bajo_tpm(self.post, c))}%, "
                     f"bajo ese nivel ({num(m.bajo_tpm(self.pre, c))}%).")
        self.lamina_dos("Política monetaria: TPM a 12 y 24 meses", v,
                        *[(self.barras, self.dist_df(c, c), f"TPM {h}m distribucion",
                           dict(titulo=f"TPM en {h} meses: distribución de respuestas", unidad="(% de respuestas)",
                                decimales=0, nota=NOTA_DIST)) for c, h in (("tpm_12", "12"), ("tpm_24", "24"))])

    def tpm_historia(self):
        """TPM efectiva, la esperada 12 meses antes y la trayectoria de la última encuesta."""
        E, m = self.E, self.m
        if not len(m.tpm_ef):
            return
        ini = pd.Period(DESDE_TPM, "M")
        u = self.ult or self.post
        fin = E.fechas[u].to_period("M") + 24
        meses = pd.period_range(ini, fin, freq="M")
        ef = m.tpm_ef.groupby(m.tpm_ef.index.to_period("M")).last()
        s12 = E.serie("tpm_12", hasta=m.fecha_max)
        s12 = s12.groupby(s12.index.to_period("M")).last()
        s12.index = s12.index + 12
        df = pd.DataFrame(index=meses)
        df["TPM efectiva"] = ef.reindex(meses)
        df["Esperada 12 meses antes"] = s12.reindex(meses).interpolate(limit_area="inside")
        r = E.resumen(u)
        nodos = {f.to_period("M"): v for f, v in r.loc[r.index.str.startswith("tpm_r"), ["objetivo", "mediana"]].to_numpy()}
        base = E.fechas[u].to_period("M")
        nodos.update({base + 12: r.at["tpm_12", "mediana"], base + 24: r.at["tpm_24", "mediana"]})
        nom_u = f"Trayectoria {self.c_ult or self.c_post}"
        df[nom_u] = pd.Series(nodos).sort_index().reindex(meses).interpolate(limit_area="inside")
        df.index = df.index.to_timestamp()
        # aciertos de la encuesta previa
        filas = []
        for e in E.orden:
            if e[1] == "Pre" and E.fechas[e] <= m.fecha_max:
                dec = D.decision(m.tpm_ef, E.fecha_rpm(e[0]))
                if dec:
                    filas.append((e[0], dec[1], E.valor(e, "tpm_r0")))
        ok = [p for p, x, y in filas if abs(x - y) < 1e-6]
        mal = [(p, x, y) for p, x, y in filas if abs(x - y) >= 1e-6]
        v = [f"Desde marzo de 2018, la mediana de la Pre RPM anticipó la decisión en {len(ok)} de {len(filas)} reuniones."]
        if mal:
            v[0] += " Últimas diferencias: " + "; ".join(
                f"{D.nombre_rpm(p)} (esperaba {valor(y, 'tpm_r0')}, quedó en {num(x, 2)}%)" for p, x, y in mal[-3:]) + "."
        err = (df["TPM efectiva"] - df["Esperada 12 meses antes"]).dropna()
        v.append(f"A 12 meses el error absoluto promedio es {num(err.abs().mean(), 2)} pp y el sesgo, {num(err.mean(), 2)} pp "
                 "(positivo = la TPM terminó más alta que lo esperado).")
        lam, y, alto = self.con_vinetas("Política monetaria: TPM efectiva vs esperada por la encuesta", v)
        self.lineas(lam, df, X_UNO, ANCHO_UNO, "TPM efectiva vs esperada", y, alto,
                    titulo=f"TPM efectiva y esperada por la EOF, desde {DESDE_TPM[:4]}", unidad="(%)", decimales=2,
                    meses_entre_etiquetas=12, proyecciones=[nom_u], posicion_unidad="arriba",
                    etiqueta_ultimo=["TPM efectiva", nom_u],
                    nota="Efectiva: TPM a fin de mes (BDE). Esperada 12 meses antes: última encuesta de cada mes, "
                         "interpolada entre encuestas. Trayectoria: medianas por reunión, a 12 y a 24 meses.")
        self.datos[f"{self.n:02d} Pre RPM vs decision"] = pd.DataFrame(
            filas, columns=["RPM", "TPM decidida", "Mediana Pre RPM"]).astype({"RPM": str}).set_index("RPM")

    def renta_fija(self):
        E = self.E
        cl = ["btp5", "btp10", "btu5", "btu10"]
        if pd.isna(E.valor(self.post, "btp5")):
            return
        encs = [(self.pre, self.c_pre), (self.post, self.c_post)] + ([(self.ult, self.c_ult)] if self.ult else [])
        df = pd.DataFrame({n: [E.valor(e, c) for c in cl] for e, n in encs}, index=[D.NOMBRES[c] for c in cl])
        s = {c: E.serie(c, hasta=self.m.fecha_max) for c in cl}
        comp = pd.DataFrame({"A 5 años": s["btp5"] - s["btu5"], "A 10 años": s["btp10"] - s["btu10"]}).dropna(how="all")
        x = [(E.valor(e, "btp5") - E.valor(e, "btu5"), E.valor(e, "btp10") - E.valor(e, "btu10")) for e, _ in encs]
        v = [self.frase("El BTP a 5 años", "btp5") + "; " + self.frase("el BTP a 10 años", "btp10") + ".",
             self.frase("El BTU a 5 años", "btu5") + "; " + self.frase("el BTU a 10 años", "btu10") + ".",
             f"Compensación inflacionaria implícita, Pre y Post RPM: {num(x[0][0], 2)}% y {num(x[1][0], 2)}% a 5 años; "
             f"{num(x[0][1], 2)}% y {num(x[1][1], 2)}% a 10 años."]
        self.lamina_dos("Renta fija: tasas esperadas a 14 días", v,
                        (self.barras, df, "Tasas", dict(titulo="Tasas esperadas a 14 días (mediana)", unidad="(%)",
                                                        decimales=3, formato="0.00#")),
                        (self.lineas, comp, "Compensacion",
                         dict(titulo="Compensación inflacionaria implícita", unidad="(%)", decimales=2,
                              meses_entre_etiquetas=12,
                              nota="BTP menos BTU del mismo plazo, con las medianas de cada encuesta (aproximación).")))

    def tipo_cambio(self):
        E = self.E
        df = pd.DataFrame({"En 7 días": E.serie("tc_7", self.m.fecha_max - pd.DateOffset(years=5), self.m.fecha_max)})
        v = [self.frase("El tipo de cambio esperado en 7 días", "tc_7") + "; deciles 1 y 9 de la Post RPM: "
             f"{valor(E.valor(self.post, 'tc_7', 'd1'), 'tc_7')} y {valor(E.valor(self.post, 'tc_7', 'd9'), 'tc_7')}."]
        if self.m.tc_repetido:
            v.append("Ojo: en las planillas de " + " y ".join(f"{e[1]} RPM" for e in self.m.tc_repetido) +
                     f" de {D.nombre_rpm(self.m.per)} las respuestas a 28 días son idénticas a las de 7 días. No pasa en "
                     "ninguna otra encuesta desde 2018: parece una columna repetida por el BCCh.")
        else:
            v.append(self.frase("En 28 días", "tc_28") + ".")
        if self.ult:
            v.append(f"En la {self.c_ult} la mediana es {valor(E.valor(self.ult, 'tc_7'), 'tc_7')} a 7 días y "
                     f"{valor(E.valor(self.ult, 'tc_28'), 'tc_28')} a 28 días.")
        self.lamina_dos("Tipo de cambio", v,
                        (self.lineas, df, "TC mediana", dict(titulo="Tipo de cambio esperado en 7 días (mediana)",
                                                             unidad="($ por US$)", decimales=0, meses_entre_etiquetas=12,
                                                             y_min=float(df.min().iloc[0] // 100 * 100 - 100), y_paso=100)),
                        (self.barras, self.dist_df("tc_7", "tc_7"), "TC 7d distribucion",
                         dict(titulo="Tipo de cambio en 7 días: distribución", unidad="(% de respuestas)", decimales=0,
                              nota=NOTA_DIST)))

    def sesgo(self):
        E = self.E
        h = E.r[(E.r["clave"] == SESGO) & (E.r["rpm"] <= self.m.per)].sort_values("rpm")
        if not len(h) or h["rpm"].iloc[-1] != self.m.per:
            return
        ant = h["rpm"].iloc[-2]
        n_a, n_p = f"Post RPM {D.mes_corto(ant)}", self.c_post
        x = {n: {int(d["valor"]): d["pct"] for d in E.dist((p, "Post"), SESGO)} for n, p in ((n_a, ant), (n_p, self.m.per))}
        dd = pd.DataFrame({n: [y.get(i, 0.0) for i in range(11)] for n, y in x.items()}, index=[str(i) for i in range(11)])
        s = h.set_index(pd.PeriodIndex(h["rpm"], freq="M").to_timestamp())["mediana"]
        df = pd.DataFrame({"Sesgo (mediana)": s, "Neutral (5)": 5.0})
        med = E.valor(self.post, SESGO)
        v = [f"El comunicado de {self.mes} se leyó como {lectura_sesgo(med)}: mediana {num(med, 0)} (deciles "
             f"{num(E.valor(self.post, SESGO, 'd1'), 0)}–{num(E.valor(self.post, SESGO, 'd9'), 0)}), frente a "
             f"{num(E.valor((ant, 'Post'), SESGO), 0)} tras la RPM de {D.nombre_rpm(ant)}.",
             f"{num(E.pct(self.post, SESGO, '>', 5))}% lo ubica sobre 5 (hawkish) y {num(E.pct(self.post, SESGO, '<', 5))}% bajo 5 "
             f"(dovish); el promedio de las medianas desde {D.nombre_rpm(h['rpm'].iloc[0])} es {num(s.mean())}."]
        self.lamina_dos("Cómo leyó el mercado el comunicado", v,
                        (self.barras, dd, "Sesgo distribucion",
                         dict(titulo="Sesgo del comunicado: distribución", unidad="(% de respuestas)", decimales=0,
                              nota="0 = más dovish, 5 = neutral, 10 = más hawkish. Solo se pregunta en la Post RPM.")),
                        (self.lineas, df, "Sesgo mediana",
                         dict(titulo="Sesgo del comunicado: mediana por reunión", unidad="(0 a 10)", decimales=0, y_min=0,
                              y_max=10, y_paso=2, meses_entre_etiquetas=12, proyecciones=["Neutral (5)"],
                              etiqueta_ultimo=["Sesgo (mediana)"], leyenda="abajo")))

    def factores(self):
        """Factores de sensibilidad (solo Pre RPM): Pre de esta reunión vs la Pre más nueva o la anterior."""
        E = self.E
        otra = self.ult if self.ult and self.ult[1] == "Pre" else \
            next((e for e in reversed(E.orden) if e[1] == "Pre" and e[0] < self.m.per), None)
        if otra is None or pd.isna(E.valor(self.pre, "tpm|Inflación")):
            return
        a, b = sorted([otra, self.pre], key=lambda e: e[0])
        na, nb = (f"Pre RPM {D.mes_corto(e[0])}" for e in (a, b))
        x = {}
        for g in ("tpm", "inflacion", "renta fija", "tipo de cambio"):
            nom = [n for _, n in D.FACTORES[g]]
            x[g] = pd.DataFrame({na: [E.valor(a, f"{g}|{n}") for n in nom], nb: [E.valor(b, f"{g}|{n}") for n in nom]},
                                index=nom)
        etq = {"tpm": "la TPM", "inflacion": "la inflación", "renta fija": "la renta fija", "tipo de cambio": "el tipo de cambio"}
        v = [f"Lo más relevante en la {nb}: " + "; ".join(
            f"para {etq[g]}, {' y '.join(k.lower() for k in d.index[d[nb] >= d[nb].max() - 1e-9])} ({num(d[nb].max(), 1)})"
            for g, d in x.items()) + "."]
        lam, y, _ = self.con_vinetas("Qué factores mira el mercado", v)
        alto = Cm(4.6)
        for k, (g, d) in enumerate(x.items()):
            yk = y - Cm(0.2) + (k // 2) * Cm(6.0)
            graf = fg.agregar_barras(lam, d, DOS[k % 2], yk, ANCHO_DOS, alto, titulo=f"Factores para {etq[g]}", decimales=1,
                              colores=[GRIS_ANT, ROJO], tam=10)
            self.holgura(graf, d, "0.0", 1.2)
            self.datos[f"{self.n:02d} Factores {g}"] = d
        fg.pie(lam, Cm(1.3), Cm(16.6), Cm(31), FUENTE,
               "Mediana de la relevancia de cada factor (0 = lo menos relevante, 10 = lo más relevante). Solo se "
               "pregunta en la Pre RPM.")

    def reaccion(self):
        """Cambio Post menos Pre en las últimas reuniones."""
        E = self.E
        filas = []
        for p in [q for q in E.pares() if q <= self.m.per][-RPM_REACCION:]:
            a, b = (p, "Pre"), (p, "Post")
            dec = D.decision(self.m.tpm_ef, E.fecha_rpm(p))
            d = {c: E.valor(b, c) - E.valor(a, c) for c in ("ipc_12", "ipc_24", "tpm_12", "btp5", "btp10", "tc_7")}
            filas.append([D.nombre_rpm(p).capitalize(), valor(E.valor(a, "tpm_r0"), "tpm_r0"),
                          (f"{num(dec[1], 2)}%" if dec else "–", "b"), num(E.valor(b, SESGO), 0)]
                         + [(cambio(v, c), "cambio") for c, v in d.items()])
        self.tabla("Reacción a cada reunión: Post RPM menos Pre RPM",
                   ["RPM", "Esperada Pre", "TPM decidida", "Sesgo", "IPC 12m", "IPC 24m", "TPM 12m", "BTP 5", "BTP 10",
                    "Dólar 7 días"], [6, 3.4, 3.4, 2.4, 2.8, 2.8, 2.8, 2.8, 2.8, 3.2], filas,
                   "Cambio de la mediana entre la encuesta previa y la posterior a cada reunión, en puntos porcentuales "
                   "(pesos en el dólar). Sesgo: 0 = dovish, 5 = neutral, 10 = hawkish. El cambio recoge también los datos "
                   "conocidos entre ambas encuestas.", alto_fila=0.95, tam=12, hoja="Reaccion por RPM")

    def ultima(self):
        """Encuesta más nueva que la Post RPM analizada."""
        if not self.ult:
            return
        E, u = self.E, self.ult
        c = D.comparar(E, self.post, u)
        c = c[c["med_0"].notna() & c["med_1"].notna()]
        filas = []
        for _, f in c.iterrows():
            k = f["clave_1"]
            filas.append([f["nombre"], valor(f["med_0"], k), (valor(f["med_1"], k), "b"),
                          (cambio(f["med_1"] - f["med_0"], k), "cambio"), f"{valor(f['d1_1'], k)} – {valor(f['d9_1'], k)}",
                          str(int(f["n_1"]))])
        v = []
        if u[1] == "Pre":
            ref = self.m.tpm
            v.append(f"Antes de la reunión de {D.nombre_rpm(u[0])}, {num(self.m.sobre_tpm(u, 'tpm_r0'))}% de los operadores "
                     f"esperaba una TPM sobre {num(ref, 2)}% y la mediana era {valor(E.valor(u, 'tpm_r0'), 'tpm_r0')}.")
            if self.m.dec_ult:
                v[0] += f" La TPM quedó en {num(self.m.dec_ult[1], 2)}%."
            v.append(f"La Post RPM de {D.nombre_rpm(u[0])} aún no está publicada; al correr de nuevo la minuta se compara "
                     "sola cuando aparezca.")
        self.tabla(f"Lo más reciente: {self.c_ult} vs {self.c_post}",
                   ["Variable", self.c_post, self.c_ult, "Cambio", f"D1 – D9 {self.c_ult}", "N"],
                   [10.5, 4, 4, 3, 6, 2], filas,
                   f"Medianas. Cambio en puntos porcentuales (pesos en el tipo de cambio). {self.c_ult} cerrada el "
                   f"{self.m.fecha_txt(u)}.", tam=11, y0=4.7, alto_fila=0.62, hoja="Ultima encuesta", vinetas=v)

    def anexo(self):
        filas, actual = [], None
        for _, f in self.m.comp.iterrows():
            if f["num"] != actual:
                actual = f["num"]
                filas.append(D.SECCIONES[actual])
            filas.append(self.fila_tabla(f))
        corte = next((i for i, f in enumerate(filas) if f == D.SECCIONES[2]), len(filas))
        partes = [filas] if len(filas) <= 20 else [filas[:corte + 0], filas[corte:]]
        cols, anchos = self.cols_tabla()
        for k, parte in enumerate(partes, start=1):
            self.tabla(f"Anexo: todas las preguntas ({k}/{len(partes)})", cols, anchos, parte,
                       "Medianas; cambio en puntos porcentuales (pesos en el tipo de cambio). “–”: la encuesta no "
                       "pregunta por esa fecha.", tam=10, y0=2.5, alto_fila=0.62)

    # ---- armar y guardar
    def construir(self):
        OUT.mkdir(exist_ok=True)
        for paso in (self.portada, self.lamina_vision, self.principales, self.sesgo, self.tpm, self.tpm_largo,
                     self.tpm_historia, self.inflacion, self.distribuciones_ipc, self.umbrales, self.ipc_mensual,
                     self.renta_fija, self.tipo_cambio, self.factores, self.reaccion, self.ultima, self.anexo):
            paso()
        nombre = f"Presentación_EOF_{self.mes}_{self.m.per.year}"
        pptx, datos = OUT / f"{nombre}.pptx", OUT / f"{nombre}_datos.xlsx"
        try:
            self.prs.save(pptx)
            with pd.ExcelWriter(datos, datetime_format="dd-mm-yyyy") as xl:
                for hoja, df in self.datos.items():
                    df.rename_axis(df.index.name or "Fecha").to_excel(xl, sheet_name=hoja[:31])
        except PermissionError as e:
            sys.exit(f"No pude guardar {e.filename}: está abierto. Ciérralo y vuelve a correr.")
        print(f"  ✅ PPTX: {pptx} ({self.n} láminas)")
        pdf = fg.exportar_pdf(pptx)
        if pdf:
            print(f"  ✅ PDF:  {pdf}")
        return pptx
