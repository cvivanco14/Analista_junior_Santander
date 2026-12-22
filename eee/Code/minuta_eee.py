# -*- coding: utf-8 -*-
r"""
Minuta EEE (Encuesta de Expectativas Económicas, Banco Central de Chile)
=======================================================================
Genera Outputs/Minuta_EEE_<AAAA-MM>.html (mismo diseño de la minuta HTML de la EEE) con una
pestaña nueva "Vs. mes anterior": cambios de medianas y deciles, distribuciones de respuestas
lado a lado, % de encuestados sobre umbrales de inflación (la típica de "más de 3% a dos años")
y la evolución de los últimos 12 meses. También deja Outputs/Datos_EEE_<AAAA-MM>.xlsx.

Ejecutar (no hay que editar nada):
    python minuta_eee.py                    # última encuesta publicada vs la anterior
    python minuta_eee.py --mes 2026-10      # una encuesta en particular
    python minuta_eee.py --sin-descarga     # solo con las planillas que ya están en Inputs/raw

Requisitos (una vez):
    python -m pip install pandas openpyxl pillow numpy scipy lxml python-pptx
"""
import argparse
import html
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
import datos_eee as D  # noqa: E402
import microdatos_eee as M  # noqa: E402
import vision_eee as V  # noqa: E402

OUTPUTS = D.BASE / "Outputs"
MESES_HISTORIA = 24      # meses de la evolución de medianas en la pestaña "Vs. mes anterior"
DESDE_UMBRALES = "2010-01"   # inicio de la serie de % de encuestados sobre/bajo la meta (inflación a 23 meses)
UMBRALES_IPC = [(">", 3.0, "> 3,0%"), (">=", 3.2, "≥ 3,2%"), ("<", 3.0, "< 3,0%")]


# ─────────────────────────────────────────────────────────────────────────────
# FORMATO
# ─────────────────────────────────────────────────────────────────────────────

def mes_txt(p, mayus=True):
    t = f"{D.MESES[p.month - 1]} {p.year}"
    return t[0].upper() + t[1:] if mayus else t


def num(v, dec=2):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return "—"
    return f"{v:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def es_tc(num_sec):
    return num_sec == 4


def val(v, num_sec, dec=2):
    """Valor con su unidad: $ para el tipo de cambio, % para el resto."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return "—"
    return f"${num(v, 0)}" if es_tc(num_sec) else f"{num(v, dec)}%"


def delta(d, num_sec, dec=2):
    """Píldora con la diferencia vs el mes anterior."""
    if d is None or (isinstance(d, float) and np.isnan(d)):
        return '<span class="delta delta-eq">nuevo</span>'
    if abs(d) < 1e-9:
        return '<span class="delta delta-eq">=</span>'
    signo = "+" if d > 0 else "−"
    txt = f"{signo}${num(abs(d), 0)}" if es_tc(num_sec) else f"{signo}{num(abs(d), dec)} pp"
    return f'<span class="delta {"delta-up" if d > 0 else "delta-dn"}">{txt}</span>'


def verbo(d, tol=1e-9):
    return "se mantiene en" if abs(d) < tol else "sube a" if d > 0 else "baja a"


def esc(t):
    return html.escape(str(t))


# ─────────────────────────────────────────────────────────────────────────────
# DATOS
# ─────────────────────────────────────────────────────────────────────────────

def cargar(periodo, micro):
    """Todo desde los microdatos (BASE EEE): resumen del mes y del anterior, comparación, distribuciones
    exactas y evolución de las medianas desde 2001."""
    cur, prev = micro.resumen(periodo), micro.resumen(periodo - 1)
    comp = cur.copy()
    if prev is not None:
        p = prev.set_index(["num", "variable"])
        for c in ["mediana", "d1", "d9", "n", "graf"]:
            comp[c + "_ant"] = [p[c].get((a, b), np.nan) for a, b in zip(cur["num"], cur["variable"])]
        comp["d_mediana"] = comp["mediana"] - comp["mediana_ant"]
        comp["d_rango"] = (comp["d9"] - comp["d1"]) - (comp["d9_ant"] - comp["d1_ant"])
    dist = micro.distribuciones(periodo)
    dist_ant = micro.distribuciones(periodo - 1) if prev is not None else {}
    evo = micro.evolucion()
    return cur, prev, comp, dist, dist_ant, evo


def fila(res, num_sec, patron):
    if res is None:
        return None
    f = res[(res["num"] == num_sec) & res["variable"].str.contains(patron, case=False, regex=True)]
    return f.iloc[0] if len(f) else None


def historia_umbrales(micro, periodo, desde=DESDE_UMBRALES):
    """% de encuestados con inflación a 23 meses sobre/bajo los umbrales, cada mes desde `desde`."""
    return micro.umbrales("inf_t24", UMBRALES_IPC, desde=desde, hasta=periodo)


# ─────────────────────────────────────────────────────────────────────────────
# PIEZAS HTML
# ─────────────────────────────────────────────────────────────────────────────

def contiene_mediana(d, med):
    v, op = d["valor"], d["op"]
    if v is None:
        return False
    return (op == "=" and abs(v - med) <= d.get("ancho", 0) / 2 + 1e-9) or (op == "<=" and med <= v + 1e-9) or \
           (op == ">=" and med >= v - 1e-9)


def dist_chart(dist, med=None, alto=70):
    if not dist:
        return '<div class="nodata">Distribución no disponible</div>'
    dist = M.agrupar([dist], dist[0].get("col", ""))[0]
    mx = max(d["pct"] for d in dist) or 1
    cols = []
    for d in dist:
        h = max(2, round(alto * d["pct"] / mx))
        hi = " hi" if med is not None and contiene_mediana(d, med) else ""
        cols.append(f'<div class="dist-col"><div class="dist-pct">{num(d["pct"], 1)}%</div>'
                    f'<div class="dist-bar{hi}" style="height:{h}px;"></div>'
                    f'<div class="dist-lbl">{esc(d["etiqueta"])}</div></div>')
    return f'<div class="dist-chart" style="height:{alto + 30}px;">' + "".join(cols) + "</div>"


def _clave_tramo(d):
    return (d["valor"] if d["valor"] is not None else 0) + {"<=": -1e-3, ">=": 1e-3}.get(d["op"], 0)


def cmp_chart(dist_ant, dist, alto=90):
    """Barras agrupadas: mes anterior (gris) vs mes actual (dorado), por tramo."""
    if not dist:
        return '<div class="nodata">Distribución no disponible</div>'
    dist_ant, dist = M.agrupar([dist_ant, dist], dist[0].get("col", ""))
    tramos = {}
    for d in (dist_ant or []):
        tramos.setdefault(d["etiqueta"], {"k": _clave_tramo(d)})["ant"] = d["pct"]
    for d in dist:
        tramos.setdefault(d["etiqueta"], {"k": _clave_tramo(d)})["act"] = d["pct"]
    tramos = {e: t for e, t in tramos.items() if t.get("ant", 0) or t.get("act", 0)}
    orden = sorted(tramos.items(), key=lambda x: x[1]["k"])
    mx = max(max(t.get("ant", 0), t.get("act", 0)) for _, t in orden) or 1
    cols = []
    for etq, t in orden:
        ha = round(alto * t.get("ant", 0) / mx)
        hc = round(alto * t.get("act", 0) / mx)
        cols.append(
            f'<div class="cmp-col"><div class="cmp-pct">{num(t["act"], 1) + "%" if "act" in t else "—"}</div>'
            f'<div class="cmp-bars"><div class="cmp-bar ant" style="height:{max(ha, 1 if "ant" in t else 0)}px;"'
            f' title="Mes anterior: {num(t.get("ant"), 1)}%"></div>'
            f'<div class="cmp-bar act" style="height:{max(hc, 1 if "act" in t else 0)}px;"'
            f' title="Mes actual: {num(t.get("act"), 1)}%"></div></div>'
            f'<div class="dist-lbl">{esc(etq)}</div></div>')
    return f'<div class="cmp-chart" style="height:{alto + 34}px;">' + "".join(cols) + "</div>"


def tabla(res, num_sec, comp=None, col1="Horizonte", hl=()):
    filas = res[res["num"] == num_sec]
    th = f"<th>{col1}</th><th>Mediana</th><th>Decil 1</th><th>Decil 9</th><th>N° Resp.</th>"
    if comp is not None:
        th += "<th>Δ vs mes ant.</th>"
    trs = []
    for _, f in filas.iterrows():
        cls = ' class="hl"' if any(h in f["variable"] for h in hl) else ""
        tds = (f'<td>{esc(f["variable"])}</td><td class="v">{val(f["mediana"], num_sec)}</td>'
               f'<td class="d">{val(f["d1"], num_sec)}</td><td class="d">{val(f["d9"], num_sec)}</td>'
               f'<td class="v">{f["n"]}</td>')
        if comp is not None:
            c = comp[(comp["num"] == num_sec) & (comp["variable"] == f["variable"])]
            tds += f'<td>{delta(c["d_mediana"].iloc[0] if len(c) and "d_mediana" in c else None, num_sec)}</td>'
        trs.append(f"<tr{cls}>{tds}</tr>")
    return f'<table class="dt"><thead><tr>{th}</tr></thead><tbody>{"".join(trs)}</tbody></table>'


def card_kpi(titulo, f, num_sec, acento, f_ant=None, dec=2):
    if f is None:
        return ""
    unidad = "$" if es_tc(num_sec) else "%"
    grande = num(f["mediana"], 0 if es_tc(num_sec) else dec)
    tag = ""
    if f_ant is not None:
        d = f["mediana"] - f_ant["mediana"]
        ant = val(f_ant["mediana"], num_sec)
        flecha = "=" if abs(d) < 1e-9 else ("↑" if d > 0 else "↓")
        tag = f'<span class="tag tag-{acento}">{flecha} {"sin cambio" if abs(d) < 1e-9 else verbo(d).split()[0]} · mes ant.: {ant}</span>'
    return (f'<div class="card card-accent-{acento}"><div class="card-label">{esc(titulo)}</div>'
            f'<div class="big">{grande}<span class="big-unit">{unidad}</span></div>'
            f'<div class="big-sub">Mediana · {f["n"]} respuestas</div>{tag}'
            f'<div class="decil-row">D1: {val(f["d1"], num_sec)} &nbsp;·&nbsp; D9: {val(f["d9"], num_sec)}</div></div>')


def tpm_trayectoria(res):
    filas = res[res["num"] == 3]
    if filas.empty:
        return ""
    vals = filas["mediana"].tolist()
    lo, hi = min(vals + filas["d1"].tolist()) - 0.25, max(vals + filas["d9"].tolist())
    cols = []
    for i, (_, f) in enumerate(filas.iterrows()):
        h = round(20 + 70 * (f["mediana"] - lo) / max(hi - lo, 1e-9))
        color = "var(--red)" if i < 2 else "var(--gold-light)"
        op = 0.85 - 0.07 * i
        etq = (f["variable"].replace("En la siguiente reunión", "Sig.<br>reunión")
               .replace("En la subsiguiente reunión", "Sub-<br>sig.").replace("Dentro de ", "")
               .replace("En ", "").replace("Diciembre ", "Dic<br>").replace(" meses", "<br>meses"))
        cols.append(f'<div class="tpm-col"><div class="tpm-pct">{num(f["mediana"])}%</div>'
                    f'<div class="tpm-bar" style="height:{h}px;background:{color};opacity:{op:.2f};"></div>'
                    f'<div class="tpm-lbl">{etq}</div></div>')
    return '<div class="tpm-chart">' + "".join(cols) + "</div>"


def rango_ipc(res):
    filas = res[res["num"] == 1]
    out = []
    for _, f in filas.iterrows():
        doce = "12" in f["variable"] or "Diciembre" in f["variable"]
        lo, hi = (2.0, 5.0) if doce else (-0.6, 1.2)
        pos = lambda v: 100 * (min(max(v, lo), hi) - lo) / (hi - lo)  # noqa: E731
        color = "var(--green)" if doce else "var(--blue)"
        fondo = "rgba(26,92,58,0.22)" if doce else "rgba(27,58,107,0.22)"
        meta = (f'<div class="range-meta" style="left:{pos(3.0):.1f}%;" title="Meta 3%"></div>' if doce else "")
        out.append(
            f'<div class="range-item"><div class="range-head"><span>{esc(f["variable"])}</span>'
            f'<strong>{num(f["mediana"])}%</strong></div><div class="range-track">{meta}'
            f'<div class="range-fill" style="left:{pos(f["d1"]):.1f}%;width:{max(pos(f["d9"]) - pos(f["d1"]), 1.2):.1f}%;background:{fondo};"></div>'
            f'<div class="range-pin" style="left:{pos(f["mediana"]):.1f}%;background:{color};"></div></div>'
            f'<div class="range-feet"><span>D1: {num(f["d1"])}%</span><span>D9: {num(f["d9"])}%</span></div></div>')
    return '<div class="range-set">' + "".join(out) + "</div>"


def svg_lineas(series, titulo_y="", alto=170, ancho=560, meta=None, dec=1, sufijo="%"):
    """Gráfico de líneas simple en SVG. series: [(nombre, color, pd.Series indexada por Period)]."""
    series = [(n, c, s.dropna()) for n, c, s in series if s is not None and s.dropna().size]
    if not series:
        return '<div class="nodata">Sin datos</div>'
    x_all = sorted(set().union(*[set(s.index) for _, _, s in series]))
    vals = np.concatenate([s.values.astype(float) for _, _, s in series])
    lo, hi = float(vals.min()), float(vals.max())
    if meta is not None:
        lo, hi = min(lo, meta), max(hi, meta)
    pad = max((hi - lo) * 0.15, 0.05)
    lo, hi = lo - pad, hi + pad
    L, R, T, B = 34, 70, 10, 24
    X = lambda p: L + (ancho - L - R) * (x_all.index(p) / max(len(x_all) - 1, 1))  # noqa: E731
    Y = lambda v: T + (alto - T - B) * (1 - (v - lo) / (hi - lo))  # noqa: E731
    g = []
    for t in np.linspace(lo + pad, hi - pad, 4):
        g.append(f'<line x1="{L}" x2="{ancho - R}" y1="{Y(t):.1f}" y2="{Y(t):.1f}" class="grid"/>'
                 f'<text x="{L - 4}" y="{Y(t) + 3:.1f}" class="ax" text-anchor="end">{num(t, dec)}</text>')
    if meta is not None:
        g.append(f'<line x1="{L}" x2="{ancho - R}" y1="{Y(meta):.1f}" y2="{Y(meta):.1f}" class="meta"/>')
    cada = max(1, int(np.ceil(len(x_all) / 8)))
    for i, p in enumerate(x_all):
        if (i == len(x_all) - 1 or (i % cada == 0 and len(x_all) - 1 - i >= cada * 0.6)):
            g.append(f'<text x="{X(p):.1f}" y="{alto - 6}" class="ax" text-anchor="middle">'
                     f'{D.MESES[p.month - 1][:3]}-{str(p.year)[2:]}</text>')
    etiquetas = []
    for n, c, s in series:
        pts = " ".join(f"{X(p):.1f},{Y(v):.1f}" for p, v in s.items())
        g.append(f'<polyline points="{pts}" fill="none" stroke="{c}" stroke-width="2"/>')
        p, v = s.index[-1], float(s.iloc[-1])
        g.append(f'<circle cx="{X(p):.1f}" cy="{Y(v):.1f}" r="3" fill="{c}"/>')
        etiquetas.append([Y(v), c, f"{num(v, dec)}{sufijo} {n}", X(p)])
    etiquetas.sort()
    for i in range(1, len(etiquetas)):     # que las etiquetas finales no se monten
        etiquetas[i][0] = max(etiquetas[i][0], etiquetas[i - 1][0] + 11)
    for y, c, t, x in etiquetas:
        g.append(f'<text x="{x + 6:.1f}" y="{y + 3:.1f}" class="lbl" fill="{c}">{esc(t)}</text>')
    return (f'<svg viewBox="0 0 {ancho} {alto}" class="svgline" role="img" aria-label="{esc(titulo_y)}">'
            + "".join(g) + "</svg>")


# ─────────────────────────────────────────────────────────────────────────────
# TEXTOS (se generan desde los datos; editar a gusto en el HTML)
# ─────────────────────────────────────────────────────────────────────────────

def frase(f, f_ant, nombre, num_sec, dec=2):
    if f is None:
        return ""
    if f_ant is None:
        return f"{nombre} en {val(f['mediana'], num_sec, dec)}"
    d = f["mediana"] - f_ant["mediana"]
    if abs(d) < 1e-9:
        return f"{nombre} se mantiene en {val(f['mediana'], num_sec, dec)}"
    return f"{nombre} {verbo(d)} {val(f['mediana'], num_sec, dec)} desde {val(f_ant['mediana'], num_sec, dec)}"


def textos_clave(cur, prev, dist, dist_ant, periodo):
    F = lambda r, n, p: fila(r, n, p)  # noqa: E731
    out = []
    # TPM
    s = F(cur, 3, "siguiente reunión")
    t = [frase(s, F(prev, 3, "siguiente reunión"), "la mediana para la próxima reunión", 3)]
    if s is not None and dist.get(s["graf"]):
        moda = max(dist[s["graf"]], key=lambda d: d["k"])
        t[0] += f" ({num(moda['pct'], 1)}% de los encuestados responde {num(moda['valor'])}%)"
    t.append(frase(F(cur, 3, "11 meses"), F(prev, 3, "11 meses"), "a 11 meses", 3))
    t.append(frase(F(cur, 3, "23 meses"), F(prev, 3, "23 meses"), "a 23 meses", 3))
    out.append(("Tasa de política monetaria", "; ".join(x for x in t if x) + "."))
    # Inflación
    t = [frase(F(cur, 1, "11 meses"), F(prev, 1, "11 meses"), "la inflación esperada a 11 meses", 1, 1),
         frase(F(cur, 1, "23 meses"), F(prev, 1, "23 meses"), "a 23 meses", 1, 1)]
    g, g_ant = F(cur, 1, "23 meses"), F(prev, 1, "23 meses")
    if g is not None and dist.get(g["graf"]):
        p1 = D.prob_umbral(dist[g["graf"]], ">", 3.0)
        p0 = D.prob_umbral(dist_ant.get(g_ant["graf"]) if g_ant is not None else None, ">", 3.0)
        if p1 is not None:
            extra = f"el {num(p1, 1)}% de los encuestados espera más de 3% a dos años"
            if p0 is not None:
                extra += f" ({num(p0, 1)}% el mes anterior)"
            t.append(extra)
    out.append(("Inflación", (t[0][0].upper() + "; ".join(x for x in t if x)[1:]) + "."))
    # Tipo de cambio
    t = [frase(F(cur, 4, "2 meses"), F(prev, 4, "2 meses"), "el dólar esperado a 2 meses", 4),
         frase(F(cur, 4, "11 meses"), F(prev, 4, "11 meses"), "a 11 meses", 4)]
    out.append(("Tipo de cambio", "; ".join(x for x in t if x) + "."))
    # Actividad
    pat = f"Diciembre {periodo.year}"
    t = [frase(F(cur, 7, pat), F(prev, 7, pat), f"el crecimiento del PIB {periodo.year}", 7, 1),
         frase(F(cur, 7, f"Diciembre {periodo.year + 1}"), F(prev, 7, f"Diciembre {periodo.year + 1}"),
               f"el de {periodo.year + 1}", 7, 1)]
    out.append(("Actividad", "; ".join(x for x in t if x) + "."))
    return [(a, b[0].upper() + b[1:]) for a, b in out]


def insight(titulo, items):
    cuerpo = "<br><br>".join(f"<b>{esc(a)}.</b> {esc(b)}" for a, b in items)
    return (f'<div class="insight"><div class="insight-title">{esc(titulo)}</div>'
            f'<div class="insight-body">{cuerpo}</div></div>')


# ─────────────────────────────────────────────────────────────────────────────
# PESTAÑAS
# ─────────────────────────────────────────────────────────────────────────────

def panel_resumen(cur, prev, dist, dist_ant, periodo, vision=None):
    F = fila
    pib = F(cur, 7, f"Diciembre {periodo.year}")
    kpis = "".join([
        card_kpi("TPM · Próxima reunión", F(cur, 3, "siguiente reunión"), 3, "red", F(prev, 3, "siguiente reunión")),
        card_kpi(f"PIB · {periodo.year}", pib, 7, "gold", F(prev, 7, f"Diciembre {periodo.year}"), 1),
        card_kpi("IPC · 11 meses (var. 12m)", F(cur, 1, "11 meses"), 1, "green", F(prev, 1, "11 meses"), 1),
        card_kpi("USD/CLP · 2 meses", F(cur, 4, "2 meses"), 4, "blue", F(prev, 4, "2 meses")),
    ])
    return f'''
<div class="panel active" id="panel-resumen">
  <div class="grid g4" style="margin-bottom:1rem;">{kpis}</div>
  <div class="vision">{insight(f"Visión Estudios · EEE de {mes_txt(periodo, False)}",
                                vision or textos_clave(cur, prev, dist, dist_ant, periodo))}</div>
  <div class="grid g2">
    <div class="card"><div class="card-label">Trayectoria TPM esperada · medianas</div>{tpm_trayectoria(cur)}</div>
    <div class="card"><div class="card-label">Inflación IPC · Mediana y rango D1–D9 por horizonte</div>
      {rango_ipc(cur)}
      <div class="meta-legend"><div></div><span>META BCCh: 3,0%</span></div></div>
  </div>
</div>'''


def panel_inflacion(cur, comp, dist):
    F = fila
    cards = []
    for patron, titulo in [("En el mes", "Inflación en el mes"), ("próximo mes", "Inflación próximo mes"),
                           ("11 meses", "Inflación a 11 meses (var. 12m)"), ("23 meses", "Inflación a 23 meses (var. 12m)")]:
        f = F(cur, 1, patron)
        if f is None:
            continue
        cards.append(f'<div class="card"><div class="card-label">{titulo} · Distribución de respuestas · '
                     f'N={f["n"]} · Med: {num(f["mediana"])}%</div>{dist_chart(dist.get(f["graf"]), f["mediana"])}</div>')
    return f'''
<div class="panel" id="panel-inflacion">
  <div class="sec"><div class="sec-title"><span class="sec-num">01</span> Inflación IPC Total</div></div>
  <div class="grid g2" style="margin-bottom:1rem;">{"".join(cards)}</div>
  <div class="card" style="margin-bottom:1rem;"><div class="card-label">Inflación IPC Total · Tabla completa de medianas</div>
    {tabla(cur, 1, comp, hl=("12 meses",))}</div>
  <div class="sec"><div class="sec-title"><span class="sec-num">02</span> Inflación IPC sin volátiles</div></div>
  <div class="card"><div class="card-label">Inflación IPC sin volátiles · Tabla completa</div>
    {tabla(cur, 2, comp, hl=("12 meses",))}</div>
</div>'''


def panel_tpm(cur, comp, dist):
    cards = []
    for patron, titulo, acento in [("siguiente reunión", "Siguiente reunión", "red"),
                                   ("subsiguiente", "Subsiguiente reunión", "gold"),
                                   ("5 meses", "En 5 meses", "blue")]:
        f = fila(cur, 3, patron)
        if f is None:
            continue
        cards.append(f'<div class="card card-accent-{acento}"><div class="card-label">{titulo}</div>'
                     f'<div class="big">{num(f["mediana"])}<span class="big-unit">%</span></div>'
                     f'<div class="big-sub">{f["n"]} respuestas · D1: {num(f["d1"])}% · D9: {num(f["d9"])}%</div>'
                     f'{dist_chart(dist.get(f["graf"]), f["mediana"], 55)}</div>')
    return f'''
<div class="panel" id="panel-tpm">
  <div class="sec"><div class="sec-title"><span class="sec-num">03</span> Tasa de Política Monetaria</div></div>
  <div class="grid g3" style="margin-bottom:1rem;">{"".join(cards)}</div>
  <div class="card"><div class="card-label">Tabla completa · TPM en todos los horizontes</div>
    {tabla(cur, 3, comp, hl=("reunión",))}</div>
</div>'''


def panel_fx(cur, prev, dist):
    items = []
    for _, f in cur[cur["num"] == 4].iterrows():
        items.append(f'<div class="fx-item"><div><div class="fx-horizon">{esc(f["variable"])}</div>'
                     f'<div class="fx-n">N° resp: {f["n"]}</div></div><div class="fx-right">'
                     f'<div class="fx-val">${num(f["mediana"], 0)}<span class="fx-unit">CLP</span></div>'
                     f'<div class="fx-range">D1: ${num(f["d1"], 0)} &nbsp;·&nbsp; D9: ${num(f["d9"], 0)}</div></div></div>')
    f2 = fila(cur, 4, "2 meses")
    dist_card = ""
    if f2 is not None:
        dist_card = (f'<div class="card"><div class="card-label">Distribución · Tipo de cambio a 2 meses · '
                     f'N={f2["n"]} · Med: ${num(f2["mediana"], 0)}</div>{dist_chart(dist.get(f2["graf"]), f2["mediana"])}'
                     f'<div class="note">Rango D1–D9: ${num(f2["d9"] - f2["d1"], 0)}</div></div>')
    return f'''
<div class="panel" id="panel-fx">
  <div class="sec"><div class="sec-title"><span class="sec-num">04</span> Tipo de Cambio ($ por US$1, fines de mes)</div></div>
  <div class="grid g2"><div class="card"><div class="card-label">Expectativas medianas</div>
    <div class="fx-list">{"".join(items)}</div></div>{dist_card}</div>
</div>'''


def panel_actividad(cur, comp, dist, periodo):
    cards = "".join([
        card_kpi("IMACEC · Un mes atrás", fila(cur, 5, "mes atrás"), 5, "blue", dec=1),
        card_kpi("IMACEC no minero · Un mes atrás", fila(cur, 6, "mes atrás"), 6, "blue", dec=1),
        card_kpi("PIB · Trimestre en curso", fila(cur, 7, "trimestre"), 7, "gold", dec=1),
    ])
    pib = fila(cur, 7, f"Diciembre {periodo.year}")
    dist_pib = ""
    if pib is not None:
        dist_pib = (f'<div class="card-label">PIB {periodo.year} · Distribución de respuestas · N={pib["n"]} · '
                    f'Med: {num(pib["mediana"], 1)}%</div>{dist_chart(dist.get(pib["graf"]), pib["mediana"])}')
    return f'''
<div class="panel" id="panel-actividad">
  <div class="sec"><div class="sec-title"><span class="sec-num">05–08</span> Actividad Económica</div></div>
  <div class="grid g3" style="margin-bottom:1rem;">{cards}</div>
  <div class="card">{dist_pib}
    <div class="card-label" style="margin-top:1rem;">PIB total</div>{tabla(cur, 7, comp, "Período")}
    <div class="card-label" style="margin-top:1rem;">PIB no minero</div>{tabla(cur, 8, comp, "Período")}</div>
</div>'''


def panel_componentes(cur, comp, dist, periodo):
    cards = []
    for num_sec, titulo in [(9, "Consumo hogares e IPSFL"), (10, "Formación bruta de capital fijo (inversión)")]:
        f = fila(cur, num_sec, f"Diciembre {periodo.year}")
        d = dist_chart(dist.get(f["graf"]), f["mediana"], 55) if f is not None else ""
        cards.append(f'<div class="card"><div class="card-label">{titulo}</div>{tabla(cur, num_sec, comp, "Año")}'
                     f'<div class="note" style="margin-top:.75rem;">Distribución {periodo.year}</div>{d}</div>')
    estr = ""
    if (cur["num"] == 11).any():
        estr = (f'<div class="card" style="margin-top:1rem;"><div class="card-label">Parámetros estructurales · '
                f'promedio de largo plazo (se consultan trimestralmente)</div>{tabla(cur, 11, comp, "Variable")}</div>')
    return f'''
<div class="panel" id="panel-componentes">
  <div class="sec"><div class="sec-title"><span class="sec-num">09–11</span> Consumo, inversión y parámetros estructurales</div></div>
  <div class="grid g2">{"".join(cards)}</div>{estr}
</div>'''


def panel_comparacion(cur, prev, comp, dist, dist_ant, evo, hist, periodo):
    if prev is None:
        return '<div class="panel" id="panel-cmp"><div class="nodata">No está la encuesta del mes anterior.</div></div>'
    ant, act = mes_txt(periodo - 1, False), mes_txt(periodo, False)
    F = fila
    # 1. tarjetas de cambios
    claves = [(1, "11 meses", "IPC 11 meses", 1), (1, "23 meses", "IPC 23 meses", 1),
              (1, f"Diciembre {periodo.year + 1}", f"IPC dic-{periodo.year + 1}", 1),
              (3, "siguiente reunión", "TPM próx. reunión", 2), (3, "11 meses", "TPM 11 meses", 2),
              (3, "23 meses", "TPM 23 meses", 2), (4, "2 meses", "Dólar 2 meses", 0),
              (7, f"Diciembre {periodo.year}", f"PIB {periodo.year}", 1),
              (7, f"Diciembre {periodo.year + 1}", f"PIB {periodo.year + 1}", 1)]
    tarjetas = []
    for n_sec, pat, nombre, dec in claves:
        f, fa = F(cur, n_sec, pat), F(prev, n_sec, pat)
        if f is None:
            continue
        d = None if fa is None else f["mediana"] - fa["mediana"]
        tarjetas.append(
            f'<div class="chg"><div class="chg-name">{esc(nombre)}</div>'
            f'<div class="chg-vals"><span class="chg-ant">{val(fa["mediana"], n_sec, dec) if fa is not None else "—"}</span>'
            f'<span class="chg-arrow">→</span><span class="chg-act">{val(f["mediana"], n_sec, dec)}</span></div>'
            f'{delta(d, n_sec, dec)}<div class="chg-rng">D1–D9: {val(f["d1"], n_sec, dec)} – {val(f["d9"], n_sec, dec)}'
            f'{"" if fa is None else " (ant.: " + val(fa["d1"], n_sec, dec) + " – " + val(fa["d9"], n_sec, dec) + ")"}</div></div>')
    # 2. umbrales de inflación
    filas_u = []
    for n_sec, pat, nombre in [(1, "11 meses", "IPC a 11 meses"), (1, "23 meses", "IPC a 23 meses (2 años)"),
                               (1, "35 meses", "IPC a 35 meses"), (2, "23 meses", "IPC sin volátiles a 23 meses"),
                               (1, f"Diciembre {periodo.year + 1}", f"IPC diciembre {periodo.year + 1}")]:
        f, fa = F(cur, n_sec, pat), F(prev, n_sec, pat)
        if f is None:
            continue
        celdas = ""
        for op, t, _ in UMBRALES_IPC:
            p1 = D.prob_umbral(dist.get(f["graf"]), op, t)
            p0 = D.prob_umbral(dist_ant.get(fa["graf"]) if fa is not None else None, op, t)
            dd = None if p0 is None or p1 is None else p1 - p0
            pill = "" if dd is None else delta(dd, 1, 1).replace(" pp", " pp")
            celdas += f'<td class="d">{num(p0, 1) if p0 is not None else "—"}</td><td class="v">{num(p1, 1) if p1 is not None else "—"}</td><td>{pill}</td>'
        filas_u.append(f'<tr{" class=hl" if "23 meses (2" in nombre else ""}><td>{esc(nombre)}</td>{celdas}</tr>')
    cab_u = "".join(f'<th colspan="3" class="grp">{esc(n)}</th>' for *_, n in UMBRALES_IPC)
    sub_u = "".join(f"<th>{ant[:3]}</th><th>{act[:3]}</th><th>Δ</th>" for _ in UMBRALES_IPC)
    tabla_u = (f'<table class="dt dt-u"><thead><tr><th></th>{cab_u}</tr><tr><th>% de encuestados</th>{sub_u}</tr></thead>'
               f'<tbody>{"".join(filas_u)}</tbody></table>')
    # 3. distribuciones lado a lado
    dists = []
    for n_sec, pat, nombre in [(1, "11 meses", "Inflación a 11 meses"), (1, "23 meses", "Inflación a 23 meses"),
                               (3, "siguiente reunión", "TPM próxima reunión"), (3, "11 meses", "TPM a 11 meses"),
                               (4, "2 meses", "Tipo de cambio a 2 meses"), (7, f"Diciembre {periodo.year}", f"PIB {periodo.year}")]:
        f, fa = F(cur, n_sec, pat), F(prev, n_sec, pat)
        if f is None:
            continue
        med_ant = val(fa["mediana"], n_sec) if fa is not None else "—"
        dists.append(f'<div class="card"><div class="card-label">{esc(nombre)} · Med: {med_ant} → '
                     f'{val(f["mediana"], n_sec)}</div>'
                     f'{cmp_chart(dist_ant.get(fa["graf"]) if fa is not None else None, dist.get(f["graf"]))}</div>')
    leyenda = (f'<div class="legend"><span><i class="sw ant"></i>{esc(ant)}</span>'
               f'<span><i class="sw act"></i>{esc(act)}</span><span class="note">% de respuestas por tramo; '
               f'los tramos de los extremos son abiertos (≤ / ≥)</span></div>')
    # 4. evolución
    graf_umbral, graficos = '<div></div>', ""
    if hist is not None and len(hist):
        s = hist.set_index("mes")
        graf_umbral = (f'<div class="card"><div class="card-label">% de encuestados con inflación a 23 meses · '
                     f'desde {mes_txt(s.index[0], False)}</div>'
                     + svg_lineas([("> 3,0%", "#B8001F", s["> 3,0%"]), ("≥ 3,2%", "#8B6914", s["≥ 3,2%"]),
                                   ("< 3,0%", "#1B3A6B", s["< 3,0%"])], "umbrales", dec=0)
                     + '<div class="note">Calculado con las respuestas individuales (microdatos BASE EEE).</div></div>')
    if evo is not None:
        ult = [c for c in evo.columns if c <= periodo][-MESES_HISTORIA:]

        def serie(n_sec, etq):
            k = next((i for i in evo.index if i[0] == n_sec and etq in i[1]), None)
            return evo.loc[k, ult].astype(float) if k else None

        graficos += (f'<div class="card"><div class="card-label">Mediana de inflación esperada (var. 12m)</div>'
                     + svg_lineas([("11 meses", "#1A5C3A", serie(1, "11 meses")),
                                   ("23 meses", "#C9A84C", serie(1, "23 meses"))], "inflación", meta=3.0) + "</div>")
        graficos += (f'<div class="card"><div class="card-label">Mediana de TPM esperada</div>'
                     + svg_lineas([("próx. reunión", "#B8001F", serie(3, "siguiente reunión")),
                                   ("11 meses", "#C9A84C", serie(3, "11 meses")),
                                   ("23 meses", "#1B3A6B", serie(3, "23 meses"))], "tpm", dec=2) + "</div>")
        graficos += (f'<div class="card"><div class="card-label">Mediana del tipo de cambio esperado ($/US$)</div>'
                     + svg_lineas([("2 meses", "#1B3A6B", serie(4, "2 meses")),
                                   ("11 meses", "#C9A84C", serie(4, "11 meses"))], "tc", dec=0, sufijo="") + "</div>")
    # 5. tabla completa
    trs, sec_ant = [], None
    for _, f in comp.iterrows():
        if f["seccion"] != sec_ant:
            trs.append(f'<tr class="sec-row"><td colspan="8">{f["num"]:02d}. {esc(f["seccion"])}</td></tr>')
            sec_ant = f["seccion"]
        n_sec = f["num"]
        rng_a = "—" if pd.isna(f.get("d1_ant")) else f'{val(f["d1_ant"], n_sec)} – {val(f["d9_ant"], n_sec)}'
        trs.append(f'<tr><td>{esc(f["variable"])}</td><td class="d">{val(f.get("mediana_ant"), n_sec)}</td>'
                   f'<td class="v">{val(f["mediana"], n_sec)}</td><td>{delta(f.get("d_mediana"), n_sec)}</td>'
                   f'<td class="d">{rng_a}</td><td class="d">{val(f["d1"], n_sec)} – {val(f["d9"], n_sec)}</td>'
                   f'<td class="d">{"—" if pd.isna(f.get("n_ant")) else int(f["n_ant"])}</td><td class="v">{f["n"]}</td></tr>')
    tabla_c = (f'<table class="dt"><thead><tr><th>Variable</th><th>Med. {ant[:3]}</th><th>Med. {act[:3]}</th>'
               f'<th>Δ</th><th>D1–D9 {ant[:3]}</th><th>D1–D9 {act[:3]}</th><th>N {ant[:3]}</th><th>N {act[:3]}</th>'
               f'</tr></thead><tbody>{"".join(trs)}</tbody></table>')
    return f'''
<div class="panel" id="panel-cmp">
  <div class="sec"><div class="sec-title"><span class="sec-num">VS</span> {esc(mes_txt(periodo))} vs {esc(mes_txt(periodo - 1))}</div></div>
  <div class="chg-grid">{"".join(tarjetas)}</div>
  <div class="sec"><div class="sec-title"><span class="sec-num">A</span> Inflación: % de encuestados sobre/bajo umbrales</div></div>
  <div class="grid g21" style="margin-bottom:1rem;">
    <div class="card"><div class="card-label">Desde la distribución de respuestas de cada encuesta</div>{tabla_u}</div>
    {graf_umbral}
  </div>
  <div class="sec"><div class="sec-title"><span class="sec-num">B</span> Distribución de respuestas: mes anterior vs actual</div></div>
  {leyenda}
  <div class="grid g3" style="margin-bottom:1rem;">{"".join(dists)}</div>
  <div class="sec"><div class="sec-title"><span class="sec-num">C</span> Evolución de las medianas · últimos {MESES_HISTORIA} meses</div></div>
  <div class="grid g3" style="margin-bottom:1rem;">{graficos}</div>
  <div class="sec"><div class="sec-title"><span class="sec-num">D</span> Todas las preguntas</div></div>
  <div class="card">{tabla_c}</div>
</div>'''


# ─────────────────────────────────────────────────────────────────────────────
# DOCUMENTO
# ─────────────────────────────────────────────────────────────────────────────

CSS = (Path(__file__).resolve().parent / "minuta_eee.css")


def documento(periodo, cur, prev, comp, dist, dist_ant, evo, hist, vision=None):
    css = CSS.read_text(encoding="utf8")
    meta = cur.attrs
    n_max = int(cur["n"].max())
    tabs = [("resumen", "Resumen"), ("inflacion", "Inflación"), ("tpm", "TPM"), ("fx", "Tipo de Cambio"),
            ("actividad", "Actividad"), ("componentes", "Componentes PIB"), ("cmp", "Vs. mes anterior")]
    tabs_html = "".join(f'<div class="tab{" active" if i == 0 else ""}{" tab-new" if k == "cmp" else ""}" '
                        f'onclick="showTab(\'{k}\',this)">{v}</div>' for i, (k, v) in enumerate(tabs))
    return f'''<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>EEE {mes_txt(periodo)}</title>
<link href="https://fonts.googleapis.com/css2?family=DM+Mono:ital,wght@0,300;0,400;0,500;1,300&family=Cormorant+Garamond:ital,wght@0,400;0,600;0,700;1,400;1,600&display=swap" rel="stylesheet">
<style>{css}</style>
</head>
<body>
<header>
  <div class="header-inner">
    <div>
      <div class="h-eyebrow">Estudios Económicos · Encuesta de Expectativas Económicas (BCCh)</div>
      <h1>Expectativas<br><em>Económicas</em></h1>
      <div class="h-desc">Encuesta mensual del Banco Central de Chile a académicos, consultores y ejecutivos de instituciones financieras. Se cierra al día siguiente de conocerse el IPC del mes anterior.</div>
    </div>
    <div class="h-meta">
      <div class="h-meta-item"><span class="h-meta-val">{esc(mes_txt(periodo))}</span>
        <span class="h-meta-label">Hasta {n_max} respuestas</span></div>
      <div class="h-dates">Fuente: <b>{esc(meta.get("fuente", "microdatos BASE EEE"))}</b><br>
        Comparación: <b>{esc(mes_txt(periodo - 1))}</b></div>
    </div>
  </div>
</header>
<div class="tabs">{tabs_html}</div>
<main>
{panel_resumen(cur, prev, dist, dist_ant, periodo, vision)}
{panel_inflacion(cur, comp, dist)}
{panel_tpm(cur, comp, dist)}
{panel_fx(cur, prev, dist)}
{panel_actividad(cur, comp, dist, periodo)}
{panel_componentes(cur, comp, dist, periodo)}
{panel_comparacion(cur, prev, comp, dist, dist_ant, evo, hist, periodo)}
</main>
<footer>
  <span>Fuente: <a href="https://www.bcentral.cl/areas/encuestas-economicas" target="_blank" rel="noopener">Banco Central de Chile · EEE {esc(mes_txt(periodo))}</a>, microdatos (respuestas individuales).</span>
  <span>Medianas de la encuesta · No constituye asesoría de inversión</span>
</footer>
<script>
function showTab(name, el) {{
  document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
  document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
  document.getElementById('panel-' + name).classList.add('active');
  el.classList.add('active');
  try {{ history.replaceState(null, '', '#' + name); }} catch (e) {{}}
}}
(function () {{
  var h = location.hash.slice(1), el = h && document.querySelector('.tab[onclick*="' + h + '"]');
  if (el) showTab(h, el);
}})();
</script>
</body>
</html>
'''


def excel(periodo, comp, dist, dist_ant, hist, cur, prev):
    destino = OUTPUTS / f"Datos_EEE_{periodo}.xlsx"
    filas = []
    for per, res, ds in [(periodo, cur, dist), (periodo - 1, prev, dist_ant)]:
        if res is None:
            continue
        for _, f in res.iterrows():
            for d in ds.get(f["graf"], []):
                filas.append({"encuesta": str(per), "seccion": f["seccion"], "variable": f["variable"],
                              "tramo": d["etiqueta"], "respuestas": d["k"], "pct": d["pct"], "N": f["n"]})
    with pd.ExcelWriter(destino) as xl:
        comp.drop(columns=[c for c in comp.columns if c.startswith("graf")]).to_excel(xl, sheet_name="comparacion", index=False)
        pd.DataFrame(filas).to_excel(xl, sheet_name="distribuciones", index=False)
        if hist is not None and len(hist):
            h = hist.copy()
            h["mes"] = h["mes"].astype(str)
            h.to_excel(xl, sheet_name="umbrales_ipc_23m", index=False)
    return destino


def obtener_microdatos(periodo=None, descargar=True, via_excel=False, desde_macro=False):
    """BASE EEE más nueva y TPM; con cortafuego, a través de Lanzador_IPC.xlsm (descarga_bcch.py). Si nada resulta, usa la
    que ya esté en Inputs/raw."""
    import descarga_bcch as B

    def destino(nombre):
        per = M.periodo_de(nombre.replace("+", " ")) if re.search(r"\.xlsx?$", nombre, re.I) else None
        return M.D.RAW / M.nombre_base(per) if per is not None else None

    recogidas = B.recoger_descargas(destino)      # BASE EEE bajada a mano que esté en Descargas
    if recogidas:
        print(f">> {recogidas} archivo(s) EEE recogidos de Descargas -> Inputs/raw")
    if descargar:
        print(">> BASE EEE (microdatos, BCCh) y TPM efectiva (BDE)")
        tengo = M.bases_locales()       # una BASE trae todos los meses anteriores
        alcanza = periodo is not None and bool(tengo) and max(tengo) >= periodo
        B.descargar(M.D.RAW.parents[1], Path(__file__).name, [M.URL_ENCUESTAS], lambda h: [] if alcanza else M.por_bajar(h),
                    M.ARCHIVO_TPM, 2002, via_excel=via_excel, reusar=desde_macro)
    locales = M.bases_locales()
    if not locales:
        sys.exit("No hay ninguna 'BASE EEE <MMAAAA>.xlsx' en Inputs/raw. Bájala desde "
                 f"{M.URL_ENCUESTAS} (Descarga de microdatos) y déjala en Inputs/raw o en Descargas.")
    # la BASE más nueva trae todos los meses anteriores
    return M.Microdatos(list(locales.values())[-1])


def main():
    ap = argparse.ArgumentParser(description="Minuta EEE con comparación vs el mes anterior.")
    ap.add_argument("--mes", help="encuesta AAAA-MM (por defecto, la última publicada)")
    ap.add_argument("--sin-descarga", action="store_true", help="usar solo la BASE EEE que ya está en Inputs/raw")
    ap.add_argument("--regenerar-vision", action="store_true",
                    help="reescribir Inputs/vision_<AAAA-MM>.txt con el borrador automático (pierde lo editado)")
    ap.add_argument("--sin-presentacion", action="store_true", help="solo el HTML (sin PPTX/PDF)")
    ap.add_argument("--via-excel", action="store_true",
                    help="descargar con Lanzador_IPC.xlsm (se activa solo si Python no tiene internet)")
    ap.add_argument("--desde-macro", action="store_true", help="(lo usa la macro) páginas y TPM ya bajadas")
    ap.add_argument("--solo-descarga", action="store_true", help=argparse.SUPPRESS)
    args = ap.parse_args()
    if args.desde_macro:
        import descarga_bcch as B
        B.terminar_macro(M.D.RAW.parents[1])
        if args.solo_descarga:      # la macro solo tenía que bajar los archivos; la minuta sigue en el script que la llamó
            return
    periodo = pd.Period(args.mes, "M") if args.mes else None
    micro = obtener_microdatos(periodo, not args.sin_descarga, args.via_excel, args.desde_macro)
    periodo = periodo or micro.ultimo
    if not micro.hay(periodo):
        sys.exit(f"La {micro.path.name} no trae la encuesta de {mes_txt(periodo, False)} (llega hasta "
                 f"{mes_txt(micro.ultimo, False)}).")
    print(f">> EEE {mes_txt(periodo)} vs {mes_txt(periodo - 1)} (microdatos: {micro.path.name})")
    cur, prev, comp, dist, dist_ant, evo = cargar(periodo, micro)
    hist = historia_umbrales(micro, periodo)
    print(">> Visión")
    vision = V.vision(periodo, cur, prev, dist, dist_ant, evo, hist, regenerar=args.regenerar_vision)
    OUTPUTS.mkdir(parents=True, exist_ok=True)
    salida = OUTPUTS / f"Minuta_EEE_{periodo}.html"
    salida.write_text(documento(periodo, cur, prev, comp, dist, dist_ant, evo, hist, vision), encoding="utf8")
    print(f"✔ {salida}")
    print(f"✔ {excel(periodo, comp, dist, dist_ant, hist, cur, prev)}")
    if not args.sin_presentacion:
        print(">> Presentación formato Santander (PPTX y PDF)")
        import presentacion_eee as P
        print(">> TPM efectiva (BDE)")
        tpm = M.tpm_efectiva()
        P.Presentacion(periodo, cur, prev, comp, dist, dist_ant, evo, hist, vision, micro=micro, tpm=tpm).construir()


if __name__ == "__main__":
    main()
