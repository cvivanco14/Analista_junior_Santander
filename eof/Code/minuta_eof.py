# -*- coding: utf-8 -*-
r"""
Minuta EOF (Encuesta de Operadores Financieros, Banco Central de Chile): encuesta actual vs la anterior
=======================================================================================================
Compara la última encuesta publicada (Pre o Post RPM) con la inmediatamente anterior y genera:
    Outputs/Minuta_EOF_<AAAA-MM>_<Pre|Post>.html            minuta (mismo diseño de la Minuta EEE)
    Outputs/Datos_EOF_<AAAA-MM>_<Pre|Post>.xlsx             Excel con la comparación (fórmulas) y la historia
    Outputs/Presentación_EOF_<Pre|Post>_RPM_<mes>_<año>.*   presentación formato Santander

Ejecutar (no hay que editar nada):
    python minuta_eof.py                          # última encuesta vs la anterior
    python minuta_eof.py --encuesta 2026-10-Post  # una encuesta en particular vs la que la precede
    python minuta_eof.py --sin-descarga           # solo con lo que ya está en Inputs
    python minuta_eof.py --regenerar-vision       # rehace el borrador de visión

Requisitos (una vez):
    python -m pip install pandas openpyxl xlsxwriter numpy lxml playwright python-pptx
    python -m playwright install chromium   # en Windows, si falta, usa Microsoft Edge
"""
import argparse
import html
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
import datos_eof as D  # noqa: E402
import vision_eof as V  # noqa: E402
from datos_eof import cambio, num, valor  # noqa: E402

OUTPUTS = D.BASE / "Outputs"
CSS = Path(__file__).resolve().parent / "minuta_eof.css"


# ─────────────────────────────────────────────────────────────────────────────
# DATOS DE LA MINUTA
# ─────────────────────────────────────────────────────────────────────────────

class Minuta:
    """Todo lo que usan la visión, el HTML, el Excel y la presentación: encuesta actual vs la anterior."""

    def __init__(self, enc, act, tpm):
        """act: (RPM, 'Pre'|'Post'). La anterior es la publicada justo antes, sea Pre o Post."""
        self.enc, self.act, self.ant, self.tpm_ef = enc, act, enc.anterior(act), tpm
        self.n_act, self.n_ant = D.nombre_enc(self.act), D.nombre_enc(self.ant)
        self.c_act, self.c_ant = D.nombre_enc(self.act, True), D.nombre_enc(self.ant, True)
        self.archivo = f"{act[0]}_{act[1]}"
        self.fecha_max = enc.fechas[act]
        self.comp = D.comparar(enc, self.ant, self.act)
        # reunión de la encuesta: en una Post ya ocurrió (está entre ambas encuestas); en una Pre viene después
        self.es_post = act[1] == "Post"
        self.decision = D.decision(tpm, enc.fecha_rpm(act[0]))
        # último comunicado evaluado (solo se pregunta en la Post) y última reunión con Pre y Post
        posts = [e for e in enc.orden if e[1] == "Post" and enc.fechas[e] <= self.fecha_max]
        self.post = posts[-1] if posts else None
        self.c_post = D.nombre_enc(self.post, True) if posts else ""
        self.per = max((q for q in enc.pares() if enc.fechas[(q, "Post")] <= self.fecha_max), default=None)
        # TPM vigente al cerrar la encuesta actual: referencia para "sobre" y "bajo"
        s = tpm[tpm.index <= self.fecha_max]
        self.tpm = float(s.iloc[-1]) if len(s) else enc.valor(act, "tpm_r0")
        # próxima reunión que está en las dos encuestas
        com = self.comunes("tpm_20")
        self.prox = pd.Period(com["id"].iloc[0][4:], "M") if len(com) else None
        self.prox_claves = (com["clave_0"].iloc[0], com["clave_1"].iloc[0]) if len(com) else None
        # IPC conocido entre ambas encuestas: el primer mes que pregunta la anterior y ya no pregunta la actual
        a, b = (enc.resumen(e).at["ipc_m0", "objetivo"].to_period("M") for e in (self.ant, self.act))
        self.ipc_entre = a if b > a else None
        self.avisos = D.revisar(enc, [self.ant, self.act])
        self.tc_repetido = [e for e, k, _ in self.avisos if k == "tc"]

    def comunes(self, prefijo):
        """Preguntas con fecha ('ipc_20', 'tpm_20') que están en las dos encuestas."""
        c = self.comp
        return c[c["id"].str.startswith(prefijo) & c["med_0"].notna() & c["med_1"].notna()]

    def fecha_txt(self, e):
        f = self.enc.fechas[e]
        return f"{f.day} de {D.MESES[f.month - 1]} de {f.year}"

    def sobre_tpm(self, e, clave):
        return self.enc.pct(e, clave, ">", self.tpm)

    def bajo_tpm(self, e, clave):
        return self.enc.pct(e, clave, "<", self.tpm)


# ─────────────────────────────────────────────────────────────────────────────
# HTML
# ─────────────────────────────────────────────────────────────────────────────

def esc(t):
    return html.escape(str(t))


def pildora(d, clave):
    if d is None or pd.isna(d):
        return '<span class="delta delta-eq">—</span>'
    if abs(d) < 1e-9:
        return '<span class="delta delta-eq">=</span>'
    return (f'<span class="delta {"delta-up" if d > 0 else "delta-dn"}">{cambio(d, clave)}'
            f'{"" if clave.startswith("tc_") or "|" in clave else " pp"}</span>')


def barras(et, series, colores=("ant", "act"), alto=95):
    """Barras agrupadas en CSS. series: listas de % por tramo, en el orden de los colores."""
    mx = max(np.nanmax(s) for s in series if s is not None) or 1
    cols = []
    for i, e in enumerate(et):
        bs = "".join(f'<div class="cmp-par"><div class="cmp-pct {c}">{num(s[i], 0)}</div>'
                     f'<div class="cmp-bar {c}" style="height:{max(round(alto * s[i] / mx), 1)}px;" title="{num(s[i])}%"></div></div>'
                     for s, c in zip(series, colores) if s is not None)
        cols.append(f'<div class="cmp-col"><div class="cmp-bars">{bs}</div><div class="dist-lbl">{esc(e)}</div></div>')
    return f'<div class="cmp-chart" style="height:{alto + 34}px;">' + "".join(cols) + "</div>"


def tarjeta_dist(m, titulo, ca, cb):
    et, p = D.agrupar([m.enc.dist(m.ant, ca), m.enc.dist(m.act, cb)], cb)
    return (f'<div class="card"><div class="card-label">{esc(titulo)} · Mediana: {valor(m.enc.valor(m.ant, ca), ca)} → '
            f'{valor(m.enc.valor(m.act, cb), cb)}</div>{barras(et, p)}</div>')


def lineas(series, alto=190, ancho=560, meta=None, dec=1):
    """Líneas en SVG. series: [(nombre, color, pd.Series por fecha)]."""
    series = [(n, c, s.dropna()) for n, c, s in series if len(s.dropna())]
    t0, t1 = min(s.index[0] for *_, s in series), max(s.index[-1] for *_, s in series)
    v = np.concatenate([s.to_numpy(float) for *_, s in series] + ([[meta]] if meta is not None else []))
    pad = max((v.max() - v.min()) * 0.1, 0.05)
    lo, hi = v.min() - pad, v.max() + pad
    L, R, T, B = 36, 84, 10, 24
    X = lambda t: L + (ancho - L - R) * ((t - t0).days / max((t1 - t0).days, 1))  # noqa: E731
    Y = lambda x: T + (alto - T - B) * (1 - (x - lo) / (hi - lo))  # noqa: E731
    g = []
    for t in np.linspace(lo + pad, hi - pad, 4):
        g.append(f'<line x1="{L}" x2="{ancho - R}" y1="{Y(t):.1f}" y2="{Y(t):.1f}" class="grid"/>'
                 f'<text x="{L - 4}" y="{Y(t) + 3:.1f}" class="ax" text-anchor="end">{num(t, dec)}</text>')
    if meta is not None:
        g.append(f'<line x1="{L}" x2="{ancho - R}" y1="{Y(meta):.1f}" y2="{Y(meta):.1f}" class="meta"/>')
    anios = list(range(t0.year + 1, t1.year + 1))
    for a in anios[::max(1, -(-len(anios) // 9))]:
        g.append(f'<text x="{X(pd.Timestamp(a, 1, 1)):.1f}" y="{alto - 6}" class="ax" text-anchor="middle">{a}</text>')
    etq = []
    for n, c, s in series:
        pts = " ".join(f"{X(t):.1f},{Y(x):.1f}" for t, x in s.items())
        g.append(f'<polyline points="{pts}" fill="none" stroke="{c}" stroke-width="1.6"/>')
        etq.append([Y(s.iloc[-1]), c, f"{num(s.iloc[-1], dec)} {n}"])
    etq.sort()
    for i in range(1, len(etq)):
        etq[i][0] = max(etq[i][0], etq[i - 1][0] + 11)
    for y, c, t in etq:
        g.append(f'<text x="{ancho - R + 5}" y="{y + 3:.1f}" class="lbl" fill="{c}">{esc(t)}</text>')
    return f'<svg viewBox="0 0 {ancho} {alto}" class="svgline" role="img">' + "".join(g) + "</svg>"


def tabla_comp(m, secciones=(1, 2, 3, 4)):
    """Tabla con todas las preguntas: encuesta anterior vs actual."""
    trs = []
    for s in secciones:
        trs.append(f'<tr class="sec-row"><td colspan="8">{esc(D.SECCIONES[s])}</td></tr>')
        for _, f in m.comp[m.comp["num"] == s].iterrows():
            c = f["clave_1"] if isinstance(f["clave_1"], str) else f["clave_0"]
            rango = [("—" if pd.isna(f[f"d1_{i}"]) else f'{valor(f[f"d1_{i}"], c)} – {valor(f[f"d9_{i}"], c)}') for i in (0, 1)]
            ns = [("—" if pd.isna(f[f"n_{i}"]) else int(f[f"n_{i}"])) for i in (0, 1)]
            trs.append(f'<tr><td>{esc(f["nombre"])}</td><td class="d">{valor(f["med_0"], c)}</td>'
                       f'<td class="v">{valor(f["med_1"], c)}</td><td>{pildora(f["med_1"] - f["med_0"], c)}</td>'
                       f'<td class="d">{rango[0]}</td><td class="d">{rango[1]}</td><td class="d">{ns[0]}</td>'
                       f'<td class="d">{ns[1]}</td></tr>')
    return (f'<table class="dt"><thead><tr><th>Variable</th><th>{m.c_ant}</th><th>{m.c_act}</th><th>Cambio</th>'
            f'<th>D1–D9 anterior</th><th>D1–D9 actual</th><th>N ant.</th><th>N act.</th></tr></thead>'
            f'<tbody>{"".join(trs)}</tbody></table>')


def tarjetas(m):
    claves = [("tpm_12", "TPM 12 meses"), ("ipc_12", "Inflación 12 meses"), ("ipc_24", "Inflación 24 meses"),
              ("btp5", "BTP 5 años"), ("btp10", "BTP 10 años"), ("tc_7", "Dólar 7 días")]
    datos = [(n, m.ant, c, m.act, c) for c, n in claves]
    if m.prox is not None:
        datos.insert(0, (f"TPM RPM {D.mes_corto(m.prox)}", m.ant, m.prox_claves[0], m.act, m.prox_claves[1]))
    out = []
    for n, a, ca, b, cb in datos:
        x, y = m.enc.valor(a, ca), m.enc.valor(b, cb)
        if pd.isna(y):
            continue
        out.append(f'<div class="chg"><div class="chg-name">{esc(n)}</div><div class="chg-vals"><span class="chg-ant">'
                   f'{valor(x, cb)}</span><span class="chg-arrow">→</span><span class="chg-act">{valor(y, cb)}</span></div>'
                   f'{pildora(y - x, cb)}<div class="chg-rng">D1–D9: {valor(m.enc.valor(b, cb, "d1"), cb)} – '
                   f'{valor(m.enc.valor(b, cb, "d9"), cb)}</div></div>')
    return f'<div class="chg-grid">{"".join(out)}</div>'


def tabla_umbrales(m):
    filas = []
    grupos = [("ipc_12", "Inflación a 12 meses", [(">", 3.0), (">=", 3.5), ("<", 3.0)]),
              ("ipc_24", "Inflación a 24 meses", [(">", 3.0), (">=", 3.2), ("=", 3.0), ("<", 3.0)])]
    txt = {">": "sobre", ">=": "igual o sobre", "=": "igual a", "<": "bajo"}
    for c, n, us in grupos:
        for op, u in us:
            a, b = m.enc.pct(m.ant, c, op, u), m.enc.pct(m.act, c, op, u)
            filas.append(f'<tr><td>{n}: {txt[op]} {num(u)}%</td><td class="d">{num(a)}%</td><td class="v">{num(b)}%</td>'
                         f'<td>{pildora(b - a, "ipc_12")}</td></tr>')
    return ('<table class="dt"><thead><tr><th>% de respuestas</th><th>' + m.c_ant + '</th><th>' + m.c_act + '</th><th>Cambio</th></tr></thead>'
            f'<tbody>{"".join(filas)}</tbody></table>')


def tabla_reuniones(m):
    """% que espera una TPM sobre / bajo la vigente en cada reunión que preguntan las encuestas."""
    filas = []
    c = m.comp[(m.comp["num"] == 2) & m.comp["med_1"].notna()]
    for _, f in c.iterrows():
        def par(fn):
            a = fn(m.ant, f["clave_0"]) if isinstance(f["clave_0"], str) else np.nan
            b = fn(m.act, f["clave_1"])
            return f'<td class="d">{num(a)}%</td><td class="v">{num(b)}%</td>'.replace("–%", "—")
        filas.append(f'<tr><td>{esc(f["nombre"])}</td><td class="d">{valor(f["med_0"], "tpm_r0")}</td>'
                     f'<td class="v">{valor(f["med_1"], "tpm_r0")}</td>{par(m.sobre_tpm)}{par(m.bajo_tpm)}</tr>')
    r = num(m.tpm, 2)
    return (f'<table class="dt"><thead><tr><th>Horizonte</th><th>Mediana ant.</th><th>Mediana act.</th><th>Sobre {r}% ant.</th>'
            f'<th>Sobre {r}% act.</th><th>Bajo {r}% ant.</th><th>Bajo {r}% act.</th></tr></thead>'
            f'<tbody>{"".join(filas)}</tbody></table>')


CLAVES_REACCION = [("ipc_12", "IPC 12m"), ("ipc_24", "IPC 24m"), ("tpm_12", "TPM 12m"), ("btp5", "BTP 5"),
                   ("btp10", "BTP 10"), ("btu5", "BTU 5"), ("btu10", "BTU 10"), ("tc_7", "Dólar 7d")]


def tabla_reaccion(m, n=16):
    filas = []
    for p in [q for q in m.enc.pares() if q <= m.per][-n:][::-1]:
        dec = D.decision(m.tpm_ef, m.enc.fecha_rpm(p))
        tds = "".join(f"<td>{pildora(m.enc.valor((p, 'Post'), c) - m.enc.valor((p, 'Pre'), c), c)}</td>"
                      for c, _ in CLAVES_REACCION)
        filas.append(f'<tr{" class=hl" if p == m.per else ""}><td>{D.nombre_rpm(p).capitalize()}</td>'
                     f'<td class="d">{valor(m.enc.valor((p, "Pre"), "tpm_r0"), "tpm_r0")}</td>'
                     f'<td class="v">{num(dec[1], 2) + "%" if dec else "—"}</td>'
                     f'<td class="v">{num(m.enc.valor((p, "Post"), V.SESGO), 0)}</td>{tds}</tr>')
    return ('<table class="dt"><thead><tr><th>RPM</th><th>Esperada Pre</th><th>Decidida</th><th>Sesgo</th>'
            + "".join(f"<th>{n}</th>" for _, n in CLAVES_REACCION) + f'</tr></thead><tbody>{"".join(filas)}</tbody></table>')


def sec(n, t):
    return f'<div class="sec"><div class="sec-title"><span class="sec-num">{n}</span> {esc(t)}</div></div>'


def documento(m, vision):
    E = m.enc
    leyenda = ('<div class="legend"><span><i class="sw ant"></i>' + m.c_ant + '</span><span><i class="sw act"></i>' + m.c_act + '</span>'
               '<span class="note">% de respuestas por tramo; extremos abiertos (≤ / ≥)</span></div>')
    vis = "<br><br>".join(f"<b>{esc(a)}.</b> {esc(b)}" if a else esc(b) for a, b in vision)
    avisos = "".join(f'<div class="note" style="margin-top:.5rem;">Ojo: {esc(t)}</div>' for _, k, t in m.avisos if k == "tc")
    h = lambda c, d="2010-01-01": E.serie(c, d, m.fecha_max)  # noqa: E731
    ses = E.r[(E.r["clave"] == V.SESGO) & (E.r["fecha"] <= m.fecha_max)].set_index("fecha")["mediana"]
    sesgo = ""
    if len(ses):
        dist = {int(d["valor"]): d["pct"] for d in E.dist(m.post, V.SESGO)}
        sesgo = (f'<div class="grid g2" style="margin-bottom:1rem;"><div class="card"><div class="card-label">Sesgo del comunicado · '
                 f'{m.c_post} · mediana {num(E.valor(m.post, V.SESGO), 0)} (0 dovish, 5 neutral, 10 hawkish)</div>'
                 + barras([str(i) for i in range(11)], [np.array([dist.get(i, 0.0) for i in range(11)])], ("act",))
                 + '</div><div class="card"><div class="card-label">Mediana del sesgo por reunión</div>'
                 + lineas([("sesgo", "#B8001F", ses)], meta=5.0, dec=0) + "</div></div>")
    d_prox = (tarjeta_dist(m, f"TPM en la RPM de {D.nombre_rpm(m.prox)}", *m.prox_claves) if m.prox is not None else "")
    ipc = m.comunes("ipc_20")
    d_ipc = "".join(tarjeta_dist(m, f["nombre"], f["clave_0"], f["clave_1"]) for _, f in ipc.iterrows())
    fija = [c for c in ("btp5", "btp10", "btu5", "btu10") if E.dist(m.act, c) and E.dist(m.ant, c)]
    d_fija = "".join(tarjeta_dist(m, D.NOMBRES[c], c, c) for c in fija)
    tabs = [("resumen", "Resumen"), ("tpm", "TPM y comunicado"), ("inflacion", "Inflación"), ("tasas", "Tasas y dólar"),
            ("rpm", "Reacción por RPM"), ("todas", "Todas las preguntas")]
    tabs_html = "".join(f'<div class="tab{" active" if i == 0 else ""}" onclick="showTab(\'{k}\',this)">{v}</div>'
                        for i, (k, v) in enumerate(tabs))
    n_ant, n_act = (int(E.resumen(e)["n"].max()) for e in (m.ant, m.act))
    return f'''<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>EOF {m.n_act} vs {m.n_ant}</title>
<link href="https://fonts.googleapis.com/css2?family=DM+Mono:ital,wght@0,300;0,400;0,500;1,300&family=Cormorant+Garamond:ital,wght@0,400;0,600;0,700;1,400;1,600&display=swap" rel="stylesheet">
<style>{CSS.read_text(encoding="utf8")}</style>
</head>
<body>
<header>
  <div class="header-inner">
    <div>
      <div class="h-eyebrow">Estudios Económicos · Encuesta de Operadores Financieros (BCCh)</div>
      <h1>Operadores<br><em>Financieros</em></h1>
      <div class="h-desc">Encuesta del Banco Central de Chile a operadores del mercado financiero, antes y después de cada Reunión de Política Monetaria. Esta minuta compara la última encuesta con la anterior.</div>
    </div>
    <div class="h-meta">
      <div class="h-meta-item"><span class="h-meta-val">{esc(m.n_act)}</span>
        <span class="h-meta-label">vs {esc(m.n_ant)}</span></div>
      <div class="h-dates">{m.c_act}: <b>{m.fecha_txt(m.act)}</b> ({n_act} respuestas)<br>
        {m.c_ant}: <b>{m.fecha_txt(m.ant)}</b> ({n_ant} respuestas)</div>
    </div>
  </div>
</header>
<div class="tabs">{tabs_html}</div>
<main>
<div class="panel active" id="panel-resumen">
  {tarjetas(m)}
  <div class="vision"><div class="insight"><div class="insight-title">Visión Estudios · {esc(m.n_act)}</div>
    <div class="insight-body">{vis}</div></div></div>
  {leyenda}
  <div class="grid g3">{d_prox}{tarjeta_dist(m, "Inflación a 12 meses", "ipc_12", "ipc_12")}{tarjeta_dist(m, "Inflación a 24 meses", "ipc_24", "ipc_24")}</div>
</div>
<div class="panel" id="panel-tpm">
  {sec("01", "Tasa de Política Monetaria")}{leyenda}
  <div class="grid g3" style="margin-bottom:1rem;">{d_prox}{tarjeta_dist(m, "TPM en 12 meses", "tpm_12", "tpm_12")}{tarjeta_dist(m, "TPM en 24 meses", "tpm_24", "tpm_24")}</div>
  <div class="card" style="margin-bottom:1rem;">{tabla_reuniones(m)}<div class="note">{num(m.tpm, 2)}%: TPM vigente al cerrar la encuesta actual. La TPM se compara por fecha de reunión.</div></div>
  <div class="card"><div class="card-label">TPM esperada (mediana) y efectiva</div>
    {lineas([("efectiva", "#1A1612", m.tpm_ef[(m.tpm_ef.index >= "2018-01-01")].resample("MS").last()), ("12 meses", "#B8001F", h("tpm_12", "2018-01-01")), ("24 meses", "#C9A84C", h("tpm_24", "2018-01-01"))], ancho=900, dec=2)}</div>
  {sec("02", "Cómo leyó el mercado el último comunicado") + sesgo if sesgo else ""}
</div>
<div class="panel" id="panel-inflacion">
  {sec("03", "Inflación a 12 y 24 meses")}{leyenda}
  <div class="grid g2" style="margin-bottom:1rem;">{tarjeta_dist(m, "Inflación a 12 meses", "ipc_12", "ipc_12")}{tarjeta_dist(m, "Inflación a 24 meses", "ipc_24", "ipc_24")}</div>
  <div class="grid g2" style="margin-bottom:1rem;"><div class="card">{tabla_umbrales(m)}</div>
  <div class="card"><div class="card-label">Inflación esperada (mediana)</div>{lineas([("12 meses", "#B8001F", h("ipc_12")), ("24 meses", "#1B3A6B", h("ipc_24"))], meta=3.0)}</div></div>
  {sec("04", "IPC mensual (meses que están en ambas encuestas)")}<div class="grid g2">{d_ipc}</div>
</div>
<div class="panel" id="panel-tasas">
  {sec("05", "Tasas de renta fija esperadas a 14 días")}{leyenda}
  <div class="grid g2" style="margin-bottom:1rem;">{d_fija}</div>
  {sec("06", "Tipo de cambio")}
  <div class="grid g2">{tarjeta_dist(m, "Tipo de cambio en 7 días", "tc_7", "tc_7")}{tarjeta_dist(m, "Tipo de cambio en 28 días", "tc_28", "tc_28")}</div>{avisos}
</div>
<div class="panel" id="panel-rpm">
  {sec("07", "Cambio Post menos Pre en cada reunión")}
  <div class="card">{tabla_reaccion(m)}<div class="note">Historia: cambio de la mediana entre la Pre y la Post de cada reunión (pp; pesos en el dólar). Recoge también los datos conocidos entre una y otra.</div></div>
</div>
<div class="panel" id="panel-todas">
  {sec("08", "Todas las preguntas")}<div class="card">{tabla_comp(m)}
  <div class="note">El IPC se compara por mes y la TPM por fecha de reunión; “—” o “–”: la encuesta no pregunta por esa fecha.</div></div>
</div>
</main>
<footer>
  <span>Fuente: <a href="{D.URL_ENCUESTAS}" target="_blank" rel="noopener">Banco Central de Chile · EOF</a>; TPM efectiva: Base de Datos Estadísticos.</span>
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


# ─────────────────────────────────────────────────────────────────────────────
# EXCEL (con fórmulas; se guarda también el valor calculado para que se vea en cualquier visor)
# ─────────────────────────────────────────────────────────────────────────────

def excel(m, destino):
    import xlsxwriter
    from xlsxwriter.utility import xl_col_to_name as L
    E = m.enc
    encs, noms = [m.ant, m.act], [m.c_ant, m.c_act]
    wb = xlsxwriter.Workbook(str(destino), {"nan_inf_to_errors": True})
    base = {"font_name": "Arial", "font_size": 10}
    F = {"txt": wb.add_format(base), "n1": wb.add_format({**base, "num_format": "0.0"}),
         "n2": wb.add_format({**base, "num_format": "0.00"}), "n3": wb.add_format({**base, "num_format": "0.00#"}),
         "n0": wb.add_format({**base, "num_format": "#,##0"}),
         "dif": wb.add_format({**base, "num_format": "+0.00#;[Red]-0.00#;0.00", "bold": True}),
         "dif0": wb.add_format({**base, "num_format": "+#,##0;[Red]-#,##0;0", "bold": True}),
         "f": wb.add_format({**base, "num_format": "dd-mm-yyyy", "align": "left"}),
         "cab": wb.add_format({**base, "bold": True, "font_color": "white", "bg_color": "#EC0000", "text_wrap": True,
                               "align": "center", "valign": "vcenter"}),
         "sec": wb.add_format({**base, "bold": True, "font_color": "#EC0000", "bg_color": "#F2F2F2"}),
         "tit": wb.add_format({**base, "bold": True, "font_size": 14, "font_color": "#EC0000"}),
         "nota": wb.add_format({**base, "italic": True, "font_size": 9, "font_color": "#595959"}),
         "wrap": wb.add_format({**base, "text_wrap": True, "valign": "top"})}

    def w(ws, r, c, v, f):
        if v is None or (not isinstance(v, str) and pd.isna(v)):
            ws.write_blank(r, c, None, f)
        elif isinstance(v, pd.Timestamp):
            ws.write_datetime(r, c, v.to_pydatetime(), f)
        else:
            ws.write(r, c, v if isinstance(v, str) else float(v), f)

    hojas = {n: wb.add_worksheet(n) for n in ("Léeme", "Comparacion", "Distribuciones", "Reaccion_RPM", "Medianas",
                                              "Umbrales_IPC24", "TPM")}

    # ---- Comparacion
    ws = hojas["Comparacion"]
    ws.write(0, 0, f"EOF: {m.n_act} vs {m.n_ant}", F["tit"])
    cab = ["Variable", noms[0], noms[1], "Cambio (actual – anterior)"] \
        + [f"{x} {n}" for n in noms[:2] for x in ("D1", "D9", "N")] + [f"Rango D9–D1 {n}" for n in noms]
    for j, t in enumerate(cab):
        ws.write(2, j, t, F["cab"])
    r = 3
    for s in D.SECCIONES:
        for j in range(len(cab)):
            ws.write(r, j, D.SECCIONES[s] if j == 0 else "", F["sec"])
        r += 1
        for _, f in m.comp[m.comp["num"] == s].iterrows():
            tc = s == 4
            fn, fd = F["n0" if tc else "n3"], F["dif0" if tc else "dif"]
            ws.write(r, 0, f["nombre"], F["txt"])
            w(ws, r, 1, f["med_0"], fn)
            w(ws, r, 2, f["med_1"], fn)

            def resta(col, a, b, x, y):
                v = "" if pd.isna(x) or pd.isna(y) else round(float(x - y), 6)
                ws.write_formula(r, col, f'=IF(OR({a}{r + 1}="",{b}{r + 1}=""),"",{a}{r + 1}-{b}{r + 1})', fd, v)
            resta(3, "C", "B", f["med_1"], f["med_0"])
            for i in (0, 1):
                for k, x in enumerate(("d1", "d9", "n")):
                    w(ws, r, 4 + 3 * i + k, f[f"{x}_{i}"], F["n0"] if x == "n" else fn)
                a, b = L(4 + 3 * i + 1), L(4 + 3 * i)
                resta(10 + i, a, b, f[f"d9_{i}"], f[f"d1_{i}"])
            r += 1
    ws.write(r + 1, 0, "Medianas y deciles en % (pesos en el tipo de cambio); cambios en pp. El IPC se compara por mes y la "
                       "TPM por fecha de la reunión. Celda vacía: la encuesta no pregunta por esa fecha.", F["nota"])
    ws.write(r + 2, 0, "Fuente: Encuesta de Operadores Financieros, Banco Central de Chile.", F["nota"])
    ws.set_column(0, 0, 42, F["txt"])
    ws.set_column(1, len(cab) - 1, 12.5, F["txt"])
    ws.set_row(2, 42)
    ws.freeze_panes(3, 1)

    # ---- Distribuciones: respuestas (dato) y % (fórmula)
    ws = hojas["Distribuciones"]
    cab = ["Pregunta", "Nivel"] + [f"Respuestas {n}" for n in noms] + [f"% {n}" for n in noms] + ["Cambio actual – anterior (pp)"]
    for j, t in enumerate(cab):
        ws.write(0, j, t, F["cab"])
    k, r = len(encs), 1
    for _, f in m.comp.iterrows():
        ds = [{round(d["valor"], 4): d["k"] for d in E.dist(e, f[f"clave_{i}"])} if isinstance(f[f"clave_{i}"], str) else {}
              for i, e in enumerate(encs)]
        niv = sorted(set().union(*ds))
        ini, fin = r + 1, r + len(niv)
        c = f["clave_1"] if isinstance(f["clave_1"], str) else f["clave_0"]
        for v in niv:
            ws.write(r, 0, f["nombre"], F["txt"])
            w(ws, r, 1, v, F["n0"] if c.startswith("tc_") else F["n2"])
            pct = []
            for i, d in enumerate(ds):
                tot = sum(d.values())
                w(ws, r, 2 + i, d.get(v, 0) if d else None, F["n0"])
                col = L(2 + i)
                p = round(100 * d.get(v, 0) / tot, 6) if tot else ""
                pct.append(p)
                ws.write_formula(r, 2 + k + i, f'=IF(SUM({col}${ini}:{col}${fin})=0,"",100*{col}{r + 1}/SUM({col}${ini}:{col}${fin}))',
                                 F["n1"], p)
            a, b = L(2 + k), L(3 + k)
            ws.write_formula(r, 2 + 2 * k, f'=IF(OR({a}{r + 1}="",{b}{r + 1}=""),"",{b}{r + 1}-{a}{r + 1})', F["dif"],
                             "" if "" in pct[:2] else round(pct[1] - pct[0], 6))
            r += 1
    ws.autofilter(0, 0, r - 1, len(cab) - 1)
    ws.set_column(0, 0, 42)
    ws.set_column(1, len(cab) - 1, 13)
    ws.set_row(0, 42)
    ws.freeze_panes(1, 2)

    # ---- Medianas: una fila por encuesta
    ws = hojas["Medianas"]
    claves = [c for c in D.CLAVES if (E.m["clave"] == c).any()]
    t = E.m[E.m["fecha"] <= m.fecha_max].copy()
    t["rpm_t"] = ["" if pd.isna(p) else str(p) for p in t["rpm"]]
    t = t.pivot_table(index=["fecha", "tipo", "rpm_t"], columns="clave", values="mediana").reset_index().sort_values("fecha")
    posicion = {"ipc_m0": "IPC mes actual", "ipc_m1": "IPC 1 mes adelante", "ipc_m2": "IPC 2 meses adelante",
                "tpm_r0": "TPM próxima RPM", **{f"tpm_r{i}": f"TPM {i} RPM adelante" for i in range(1, 5)}}
    cab = ["Fecha de cierre", "Encuesta", "RPM"] + [posicion.get(c, D.NOMBRES.get(c)) for c in claves] \
        + ["Compensación 5 años", "Compensación 10 años", "Sesgo del comunicado"]
    for j, x in enumerate(cab):
        ws.write(0, j, x, F["cab"])
    col = {c: 3 + i for i, c in enumerate(claves)}
    fila_med = {}
    for r, (_, f) in enumerate(t.iterrows(), start=1):
        w(ws, r, 0, f["fecha"], F["f"])
        ws.write(r, 1, f["tipo"] if f["tipo"] == "Quincenal" else f"{f['tipo']} RPM", F["txt"])
        ws.write(r, 2, f["rpm_t"], F["txt"])
        for c in claves:
            w(ws, r, col[c], f.get(c), F["n0"] if c.startswith("tc_") else F["n3"])
        for i, p in enumerate(("5", "10")):
            a, b = L(col["btp" + p]), L(col["btu" + p])
            x, y = f.get("btp" + p), f.get("btu" + p)
            ws.write_formula(r, 3 + len(claves) + i, f'=IF(OR({a}{r + 1}="",{b}{r + 1}=""),"",{a}{r + 1}-{b}{r + 1})', F["n3"],
                             "" if pd.isna(x) or pd.isna(y) else round(x - y, 6))
        if f["rpm_t"]:
            e = (pd.Period(f["rpm_t"], "M"), f["tipo"])
            fila_med[e] = r + 1
            w(ws, r, 5 + len(claves), E.valor(e, V.SESGO), F["n1"])
    ws.set_column(0, len(cab) - 1, 12)
    ws.set_row(0, 42)
    ws.freeze_panes(1, 3)

    # ---- Reaccion_RPM: Post menos Pre (fórmulas sobre Medianas)
    ws = hojas["Reaccion_RPM"]
    cab = ["RPM", "Fecha de la reunión", "TPM esperada (mediana Pre)", "TPM decidida", "Sorpresa (decidida – esperada)",
           "Sesgo del comunicado"] + [f"Cambio {n}" for _, n in CLAVES_REACCION]
    for j, x in enumerate(cab):
        ws.write(0, j, x, F["cab"])
    for r, p in enumerate([q for q in E.pares() if q <= m.per][::-1], start=1):
        a, b = fila_med[(p, "Pre")], fila_med[(p, "Post")]
        dec = D.decision(m.tpm_ef, E.fecha_rpm(p))
        esp = E.valor((p, "Pre"), "tpm_r0")
        ws.write(r, 0, str(p), F["txt"])
        w(ws, r, 1, E.fecha_rpm(p), F["f"])
        ws.write_formula(r, 2, f"=Medianas!{L(col['tpm_r0'])}{a}", F["n3"], esp)
        w(ws, r, 3, dec[1] if dec else None, F["n2"])
        ws.write_formula(r, 4, f'=IF(D{r + 1}="","",D{r + 1}-C{r + 1})', F["dif"], round(dec[1] - esp, 6) if dec else "")
        s = E.valor((p, "Post"), V.SESGO)
        cs = L(5 + len(claves))
        ws.write_formula(r, 5, f'=IF(Medianas!{cs}{b}="","",Medianas!{cs}{b})', F["n1"], "" if pd.isna(s) else s)
        for j, (c, _) in enumerate(CLAVES_REACCION):
            x, y = E.valor((p, "Pre"), c), E.valor((p, "Post"), c)
            q = f"Medianas!{L(col[c])}"
            ws.write_formula(r, 6 + j, f'=IF(OR({q}{a}="",{q}{b}=""),"",{q}{b}-{q}{a})', F["dif0" if c.startswith("tc_") else "dif"],
                             "" if pd.isna(x) or pd.isna(y) else round(y - x, 6))
    ws.set_column(0, len(cab) - 1, 12)
    ws.set_row(0, 42)
    ws.freeze_panes(1, 1)

    # ---- Umbrales_IPC24
    ws = hojas["Umbrales_IPC24"]
    us = [(">=", 3.2, "3,2% o más"), (">", 3.0, "Más de 3,0%"), ("=", 3.0, "Igual a 3,0%"), ("<", 3.0, "Menos de 3,0%"),
          ("<=", 2.8, "2,8% o menos")]
    cab = ["Fecha de cierre", "Encuesta", "RPM", "N"] + [f"Respuestas {n}" for *_, n in us] + [f"% {n}" for *_, n in us]
    for j, x in enumerate(cab):
        ws.write(0, j, x, F["cab"])
    r = 1
    for e in E.orden:
        d = E.dist(e, "ipc_24")
        if not d or E.fechas[e] > m.fecha_max:
            continue
        tot = sum(x["k"] for x in d)
        w(ws, r, 0, E.fechas[e], F["f"])
        ws.write(r, 1, f"{e[1]} RPM", F["txt"])
        ws.write(r, 2, str(e[0]), F["txt"])
        ws.write(r, 3, tot, F["n0"])
        for j, (op, x, _) in enumerate(us):
            p = E.pct(e, "ipc_24", op, x)
            ws.write(r, 4 + j, round(p * tot / 100), F["n0"])
            ws.write_formula(r, 4 + len(us) + j, f"=100*{L(4 + j)}{r + 1}/$D{r + 1}", F["n1"], round(p, 6))
        r += 1
    ws.set_column(0, len(cab) - 1, 12)
    ws.set_row(0, 42)
    ws.freeze_panes(1, 3)

    # ---- TPM diaria (cambios) y fin de mes
    ws = hojas["TPM"]
    for j, x in enumerate(["Mes", "TPM a fin de mes (%)"]):
        ws.write(0, j, x, F["cab"])
    s = m.tpm_ef[m.tpm_ef.index >= "2009-12-01"].resample("MS").last().dropna()
    for r, (f, v) in enumerate(s.items(), start=1):
        w(ws, r, 0, f, F["f"])
        w(ws, r, 1, v, F["n2"])
    ws.set_column(0, 1, 14)
    ws.set_row(0, 30)
    ws.freeze_panes(1, 0)

    # ---- Léeme
    ws = hojas["Léeme"]
    ws.write(0, 0, f"Datos de la Minuta EOF: {m.n_act} vs {m.n_ant}", F["tit"])
    filas = [("Encuesta actual", f"{m.n_act}, cerrada el {m.fecha_txt(m.act)}"),
             ("Encuesta anterior", f"{m.n_ant}, cerrada el {m.fecha_txt(m.ant)}")]
    filas += [("Comparacion", "Medianas y deciles de cada pregunta y cambio actual – anterior (fórmulas)."),
              ("Distribuciones", "Respuestas por nivel (dato del BCCh) y % de respuestas (fórmulas)."),
              ("Reaccion_RPM", "Cambio Post – Pre en cada reunión desde 2018, sorpresa de TPM y sesgo del comunicado."),
              ("Medianas", "Medianas de todas las encuestas desde diciembre de 2009 y compensación inflacionaria implícita (BTP – BTU)."),
              ("Umbrales_IPC24", "Respuestas sobre/bajo umbrales de inflación a 24 meses (13 al 24), por encuesta desde 2018."),
              ("TPM", "TPM efectiva a fin de mes (Base de Datos Estadísticos, BCCh)."),
              ("Comparabilidad", "“Próxima RPM” o “mes actual” cambian de fecha de una encuesta a otra: aquí la TPM se compara por "
                                 "fecha de la reunión y el IPC por mes. Los horizontes a 12 y 24 meses se comparan tal como se preguntan.")]
    filas += [("Aviso", t) for _, _, t in m.avisos]
    for r, (a, b) in enumerate(filas, start=2):
        ws.write(r, 0, a, F["sec"])
        ws.write(r, 1, b, F["wrap"])
    ws.set_column(0, 0, 20)
    ws.set_column(1, 1, 110)
    try:
        wb.close()
    except xlsxwriter.exceptions.FileCreateError:
        sys.exit(f"No pude guardar {destino}: está abierto. Ciérralo y vuelve a correr.")
    return destino


# ─────────────────────────────────────────────────────────────────────────────
# PRINCIPAL
# ─────────────────────────────────────────────────────────────────────────────

def obtener_datos(descargar=True, via_excel=False, todas=False):
    """Actualiza la historia (planillas EOF) y la TPM. Si Python no tiene internet: planillas con el navegador y
    TPM con Excel (Lanzador_IPC.xlsm); si nada resulta, se usa lo guardado en Inputs/."""
    import cortafuego_eof as C
    n = C.barrer_descargas()
    if n:
        print(f">> {n} planilla(s) EOF recogidas de Descargas -> Inputs/raw")
    if descargar:
        print(">> Planillas de la EOF (BCCh)")
        ya = D.encuestas_en_historia()
        try:
            if via_excel:
                raise ConnectionError("--via-excel: las planillas no se pueden bajar con Excel, van por el navegador")
            D.descargar(ya, todas)
        except Exception as e:  # noqa: BLE001 - cortafuego o sin Playwright: navegador predeterminado
            print(f"  Python no descargó ({(str(e).splitlines() or [type(e).__name__])[0][:120]}). Sigo con el navegador:")
            C.descargar_con_navegador(ya, todas)
    k = D.actualizar_historia()
    if k:
        print(f"  {k} encuesta(s) nueva(s) en la historia")
    if descargar:
        print(">> TPM efectiva (BDE)")
        try:
            if via_excel:
                raise ConnectionError("--via-excel")
            D.actualizar_tpm()
        except Exception as e:  # noqa: BLE001 - cortafuego: se baja con Excel si está el lanzador
            motivo = str(e).splitlines()[0][:100] if str(e) else type(e).__name__
            if not C.tpm_via_excel():
                print(f"  aviso: no pude actualizar la TPM ({motivo}); uso Inputs/tpm_efectiva.csv")
    return D.Encuestas(), D.leer_tpm()


def main():
    ap = argparse.ArgumentParser(description="Minuta EOF: última encuesta vs la anterior.")
    ap.add_argument("--encuesta", help="AAAA-MM-Pre o AAAA-MM-Post (por defecto, la última publicada)")
    ap.add_argument("--sin-descarga", action="store_true", help="usar solo lo que ya está en Inputs")
    ap.add_argument("--regenerar-vision", action="store_true",
                    help="reescribir Inputs/vision_<AAAA-MM>_<Pre|Post>.txt con el borrador automático (pierde lo editado)")
    ap.add_argument("--sin-presentacion", action="store_true", help="solo HTML y Excel (sin PPTX/PDF)")
    ap.add_argument("--bajar-raw", action="store_true", help="bajar a Inputs/raw todas las planillas desde 2018 (70 MB)")
    ap.add_argument("--via-excel", action="store_true",
                    help="cortafuego: planillas con el navegador y TPM con Excel (Lanzador_IPC.xlsm)")
    ap.add_argument("--desde-macro", action="store_true", help="(lo usa la macro) lee la TPM que bajó Excel")
    args = ap.parse_args()
    if args.desde_macro:
        import cortafuego_eof as C
        return C.desde_macro()
    enc, tpm = obtener_datos(not args.sin_descarga, args.via_excel, args.bajar_raw)
    act = enc.orden[-1]
    if args.encuesta:
        x = re.fullmatch(r"(20\d\d-\d\d)[-_ ]?(pre|post)", args.encuesta.strip(), re.I)
        if not x:
            sys.exit("--encuesta va como 2026-12-Pre o 2026-10-Post.")
        act = (pd.Period(x.group(1), "M"), x.group(2).capitalize())
        if not enc.hay(*act) or enc.anterior(act) is None:
            sys.exit(f"No está la {D.nombre_enc(act)} (o no hay una anterior). La última es la {D.nombre_enc(enc.orden[-1])}.")
    m = Minuta(enc, act, tpm)
    print(f">> EOF: {m.n_act} vs {m.n_ant}")
    for _, _, t in m.avisos:
        print(f"  aviso: {t}")
    vision = V.vision(m, regenerar=args.regenerar_vision)
    OUTPUTS.mkdir(parents=True, exist_ok=True)
    salida = OUTPUTS / f"Minuta_EOF_{m.archivo}.html"
    salida.write_text(documento(m, vision), encoding="utf8")
    print(f"✔ {salida}")
    print(f"✔ {excel(m, OUTPUTS / f'Datos_EOF_{m.archivo}.xlsx')}")
    if not args.sin_presentacion:
        print(">> Presentación formato Santander (PPTX y PDF)")
        import presentacion_eof as P
        P.Presentacion(m, vision).construir()


if __name__ == "__main__":
    main()
