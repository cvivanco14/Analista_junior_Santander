# -*- coding: utf-8 -*-
r"""
Texto de visión de la Minuta EOF (Gerencia de Estudios)
=======================================================
Arma un borrador de visión a partir de la comparación Pre RPM vs Post RPM: lectura del comunicado y TPM, inflación,
tasas, tipo de cambio, lo que pasó después (si ya salió una encuesta más nueva) y síntesis.

El borrador se guarda en Inputs/vision_<AAAA-MM>.txt la primera vez. Ese archivo es el que manda: si se edita, la
minuta HTML y la presentación usan el texto editado. Formato: un párrafo por bloque, con el título antes de ":".
Las líneas que empiezan con "#" se ignoran.
"""
import re

import pandas as pd

import datos_eof as D
from datos_eof import num, valor

SESGO = "sesgo|Sesgo del comunicado"


def _mes(p):
    return D.MESES[p.month - 1]


def _mov(a, b, clave):
    """'baja a 3,4% desde 3,7%' o 'se mantiene en 3,2%'."""
    if abs(b - a) < 1e-9:
        return f"se mantiene en {valor(b, clave)}"
    return f"{'sube' if b > a else 'baja'} a {valor(b, clave)} desde {valor(a, clave)}"


def _pasa(a, b):
    return f"sigue en {num(b)}%" if num(a) == num(b) else f"pasa de {num(a)}% a {num(b)}%"


def _movimientos(V, pre, post):
    """Frase con lo que se movió de forma relevante entre las dos encuestas ('' si nada pasó el umbral)."""
    grupos = {"subió": [], "bajó": []}
    for clave, nombre, umbral in (("tpm_12", "la TPM esperada a 12 meses", 0.25), ("ipc_12", "la inflación a 12 meses", 0.2),
                                  ("ipc_24", "la inflación a 24 meses", 0.1), ("btp10", "el BTP a 10 años", 0.1),
                                  ("tc_7", "el dólar a 7 días", 0.015 * V(pre, "tc_7"))):
        d = V(post, clave) - V(pre, clave)
        if not pd.isna(d) and abs(d) >= umbral - 1e-9:
            grupos["subió" if d > 0 else "bajó"].append(nombre)
    partes = []
    for verbo, x in grupos.items():
        if x:
            partes.append((verbo if len(x) == 1 else {"subió": "subieron", "bajó": "bajaron"}[verbo]) + " " +
                          (", ".join(x[:-1]) + " y " if len(x) > 1 else "") + x[-1])
    return " y ".join(partes)


def lectura_sesgo(v):
    return "contractivo (hawkish)" if v >= 6 else "expansivo (dovish)" if v <= 4 else "neutral"


def borrador(m):
    """[(título, párrafo)]. m: objeto Minuta (minuta_eof.py) con las encuestas pre, post y última."""
    E, pre, post, per = m.enc, m.pre, m.post, m.per
    V = E.valor
    mes = _mes(per)
    out = []

    # ── Comunicado y TPM ──────────────────────────────────────────────────────
    t = []
    if m.decision:
        a, b = m.decision
        hizo = "mantuvo la TPM en" if abs(a - b) < 1e-9 else f"{'subió' if b > a else 'bajó'} la TPM a"
        esp = V(pre, "tpm_r0")
        t.append(f"En la reunión de {mes} el Banco Central {hizo} {num(b, 2)}%, " +
                 ("como esperaba la mediana de la encuesta previa" if abs(esp - b) < 1e-9 else
                  f"distinto de lo que esperaba la mediana de la encuesta previa ({valor(esp, 'tpm_r0')})") + ".")
    s = V(post, SESGO)
    sube_prob = 0
    if not pd.isna(s):
        h = E.r[(E.r["clave"] == SESGO) & (E.r["rpm"] < per)].sort_values("rpm")
        frase = (f"Los operadores leyeron el comunicado como {lectura_sesgo(s)}: sesgo mediano de {num(s, 0)} en una "
                 f"escala donde 0 es dovish, 5 neutral y 10 hawkish")
        if len(h):
            u = h.iloc[-1]
            frase += f" ({num(u['mediana'], 0)} tras la RPM de {_mes(u['rpm'])}"
            mayores = h[h["mediana"] >= s] if s > u["mediana"] else h[h["mediana"] <= s]
            if abs(s - u["mediana"]) > 1e-9 and len(mayores) and (per - mayores["rpm"].iloc[-1]).n > 12:
                w = mayores["rpm"].iloc[-1]
                frase += f"; el nivel más {'alto' if s > u['mediana'] else 'bajo'} desde {_mes(w)} de {w.year}"
            frase += ")"
        t.append(frase + ".")
    if m.prox is not None:
        ca, cb, mp = m.prox_claves[0], m.prox_claves[1], _mes(m.prox)
        a, b = V(pre, ca), V(post, cb)
        t.append(f"Para la reunión de {mp} la mediana {_mov(a, b, cb)}")
        pa, pb = m.sobre_tpm(pre, ca), m.sobre_tpm(post, cb)
        qa, qb = m.bajo_tpm(pre, ca), m.bajo_tpm(post, cb)
        sube_prob = pb - pa
        if max(pa, pb) >= max(qa, qb):
            nexo = ", pero" if abs(a - b) < 1e-9 and abs(pb - pa) >= 5 else " y"
            t[-1] += (f"{nexo} la proporción que espera una TPM sobre {num(m.tpm, 2)}% {_pasa(pa, pb)}.")
        else:
            nexo = ", pero" if abs(a - b) < 1e-9 and abs(qb - qa) >= 5 else " y"
            t[-1] += (f"{nexo} la proporción que espera una TPM bajo {num(m.tpm, 2)}% {_pasa(qa, qb)}.")
    x12, y12, x24, y24 = V(pre, "tpm_12"), V(post, "tpm_12"), V(pre, "tpm_24"), V(post, "tpm_24")
    if x12 == y12 == x24 == y24:
        t.append(f"A 12 y 24 meses la mediana sigue en {valor(y12, 'tpm_12')}.")
    else:
        t.append(f"A 12 meses la mediana {_mov(x12, y12, 'tpm_12')} y a 24 meses {_mov(x24, y24, 'tpm_24')}.")
    out.append(("Comunicado y TPM", " ".join(t)))

    # ── Inflación ─────────────────────────────────────────────────────────────
    a12, b12, a24, b24 = V(pre, "ipc_12"), V(post, "ipc_12"), V(pre, "ipc_24"), V(post, "ipc_24")
    p0, p1 = E.pct(pre, "ipc_24", ">", 3.0), E.pct(post, "ipc_24", ">", 3.0)
    t = [f"La inflación esperada a 12 meses {_mov(a12, b12, 'ipc_12')} y a 24 meses {_mov(a24, b24, 'ipc_24')}"
         + (", sobre la meta de 3%" if b24 > 3.05 else ", en torno a la meta de 3%" if b24 >= 2.95 else
            ", bajo la meta de 3%") + "."]
    t.append(f"A dos años, {num(p1)}% de los operadores espera más de 3% ({num(p0)}% antes de la reunión).")
    comunes = m.comp[m.comp["id"].str.startswith("ipc_20") & m.comp["med_0"].notna() & m.comp["med_1"].notna()]
    if len(comunes):
        t.append("En el margen, " + " y ".join(
            f"el IPC de {_mes(pd.Period(f['id'][4:], 'M'))} {_mov(f['med_0'], f['med_1'], 'ipc_m0')}"
            for _, f in comunes.iterrows()) + ".")
    if m.ipc_entre is not None:
        t.append(f"Entre ambas encuestas también se conoció el IPC de {_mes(m.ipc_entre)}, así que el ajuste no "
                 "responde solo a la reunión.")
    out.append(("Inflación", " ".join(t)))

    # ── Renta fija ────────────────────────────────────────────────────────────
    d5 = d10 = float("nan")
    if not pd.isna(V(post, "btp5")) and not pd.isna(V(pre, "btp5")):
        d5, d10 = V(post, "btp5") - V(pre, "btp5"), V(post, "btp10") - V(pre, "btp10")
        c0, c1 = V(pre, "btp5") - V(pre, "btu5"), V(post, "btp5") - V(post, "btu5")
        t = [f"El BTP a 5 años esperado a 14 días {_mov(V(pre, 'btp5'), V(post, 'btp5'), 'btp5')} y el BTP a 10 años "
             f"{_mov(V(pre, 'btp10'), V(post, 'btp10'), 'btp10')}; en UF, el BTU a 5 años "
             f"{_mov(V(pre, 'btu5'), V(post, 'btu5'), 'btu5')} y el BTU a 10 años "
             f"{_mov(V(pre, 'btu10'), V(post, 'btu10'), 'btu10')}.",
             f"La compensación inflacionaria implícita a 5 años (diferencia de medianas) pasa de {num(c0, 2)}% a "
             f"{num(c1, 2)}%"]
        if abs(d5) >= 0.05 and (c1 - c0) * d5 > 0 and abs(c1 - c0) >= 0.6 * abs(d5):
            t[-1] += f": la mayor parte {'de la baja' if d5 < 0 else 'del alza'} de la tasa nominal viene de ahí"
        t[-1] += "."
        out.append(("Tasas", " ".join(t)))

    # ── Tipo de cambio ────────────────────────────────────────────────────────
    a, b = V(pre, "tc_7"), V(post, "tc_7")
    t = [f"El dólar esperado a 7 días {_mov(a, b, 'tc_7')}, con un rango entre deciles de "
         f"{valor(V(post, 'tc_7', 'd1'), 'tc_7')} a {valor(V(post, 'tc_7', 'd9'), 'tc_7')} en la encuesta posterior."]
    if not m.tc_repetido:
        t.append(f"A 28 días {_mov(V(pre, 'tc_28'), V(post, 'tc_28'), 'tc_28')}.")
    out.append(("Tipo de cambio", " ".join(t)))

    # ── Lo que vino después ───────────────────────────────────────────────────
    if m.ult is not None:
        u = m.ult
        n_u = f"{u[1]} RPM de {_mes(u[0])}"
        t = [f"En la encuesta {n_u} la TPM esperada a 12 meses {_mov(V(post, 'tpm_12'), V(u, 'tpm_12'), 'tpm_12')}, la "
             f"inflación a 12 meses {_mov(b12, V(u, 'ipc_12'), 'ipc_12')} y el dólar a 7 días "
             f"{_mov(b, V(u, 'tc_7'), 'tc_7')}."]
        if m.dec_ult and u[1] == "Pre":
            x, y = m.dec_ult
            esp = V(u, "tpm_r0")
            if abs(y - esp) > 1e-9:
                acerto = E.pct(u, "tpm_r0", "=", y)
                t.append(f"El Banco Central {'subió' if y > x else 'bajó' if y < x else 'mantuvo'} la TPM "
                         f"{'en' if x == y else 'a'} {num(y, 2)}% en esa reunión, que solo anticipaba "
                         f"{num(acerto)}% de los operadores (mediana: {valor(esp, 'tpm_r0')}).")
            else:
                t.append(f"El Banco Central dejó la TPM en {num(y, 2)}%, en línea con la mediana.")
        out.append((f"Después de {mes}", " ".join(t)))

    # ── Síntesis ──────────────────────────────────────────────────────────────
    hawk = (not pd.isna(s) and s >= 6) or sube_prob >= 5
    dove = (not pd.isna(s) and s <= 4) or sube_prob <= -5
    d12 = b12 - a12
    if hawk and d12 < -1e-9:
        txt = ("El tono más duro vino acompañado de menor inflación esperada a 12 meses" +
               (" y tasas largas más bajas" if d10 < 0 else "") + ", lo que es coherente con un mensaje creíble.")
    elif hawk and d12 > 1e-9:
        txt = ("El mercado leyó un tono más duro y aun así subió su inflación esperada a 12 meses: el mensaje no "
               "alcanzó a contener las expectativas de corto plazo.")
    elif dove and d12 > 1e-9:
        txt = ("La lectura más expansiva del comunicado coincidió con mayor inflación esperada a 12 meses, una "
               "combinación que limita el espacio para recortes.")
    elif hawk or dove:
        txt = (f"El comunicado se leyó como {'contractivo' if hawk else 'expansivo'}, sin cambio en la inflación "
               "esperada a 12 meses." if abs(d12) < 1e-9 else
               "La lectura más expansiva del comunicado vino con menor inflación esperada a 12 meses, lo que abre "
               "espacio para una TPM más baja.")
    else:
        neutral = not pd.isna(s)     # el sesgo se pregunta desde octubre de 2021
        mov = _movimientos(V, pre, post)
        if mov:
            txt = ("El comunicado se leyó como neutral, pero entre ambas encuestas " if neutral else
                   "Entre ambas encuestas ") + mov + "."
        else:
            txt = "La reunión movió poco las expectativas" + (": el comunicado se leyó como neutral." if neutral else ".")
    if b24 > 3.05:
        txt += (f" El punto pendiente es el horizonte de política: a dos años la mediana está en {valor(b24, 'ipc_24')}, "
                "sobre la meta.")
    elif 2.95 <= b24:
        txt += " A dos años la mediana sigue anclada en la meta."
    if m.ult is not None and m.dec_ult and m.ult[1] == "Pre":
        y = m.dec_ult[1]
        t12 = V(m.ult, "tpm_12")
        rel = "igual a" if abs(t12 - y) < 1e-9 else "sobre" if t12 > y else "bajo"
        txt += (f" Con la TPM ya en {num(y, 2)}%, la mediana a 12 meses de la última encuesta ({valor(t12, 'tpm_12')}) "
                f"queda {rel} la tasa vigente; la Post RPM de {_mes(m.ult[0])} mostrará si el mercado incorpora "
                "movimientos adicionales.")
    out.append(("En síntesis", txt))
    return out


# ─────────────────────────────────────────────────────────────────────────────
# archivo editable
# ─────────────────────────────────────────────────────────────────────────────

def vision(m, regenerar=False):
    """Lee Inputs/vision_<AAAA-MM>.txt; si no existe (o regenerar=True) escribe el borrador primero."""
    ruta = D.INPUTS / f"vision_{m.per}.txt"
    if regenerar or not ruta.exists():
        cab = (f"# Visión Minuta EOF: Pre vs Post RPM de {D.nombre_rpm(m.per)}\n"
               f"# Encuesta más nueva al generar el borrador: {m.enc.orden[-1][1]} RPM {D.nombre_rpm(m.enc.orden[-1][0])}\n"
               "# Borrador generado desde los datos. Editar libremente: un párrafo por bloque, título antes\n"
               "# de ':'. La minuta usa este archivo tal como quede (volver a correr el script).\n\n")
        ruta.write_text(cab + "\n\n".join(f"{a}: {b}" for a, b in borrador(m)) + "\n", encoding="utf8")
        print(f"  Visión (borrador) -> {ruta}")
    else:
        crudo = ruta.read_text(encoding="utf8")
        ult = f"{m.enc.orden[-1][1]} RPM {D.nombre_rpm(m.enc.orden[-1][0])}"
        print(f"  Visión: se usa {ruta.name} (editado a mano o ya generado)")
        if "Encuesta más nueva al generar" in crudo and ult not in crudo:
            print(f"  aviso: ese texto se escribió antes de la {ult}; con --regenerar-vision se rehace "
                  "(se pierde lo editado).")
    texto = "\n".join(l for l in ruta.read_text(encoding="utf8").splitlines() if not l.startswith("#"))
    bloques = []
    for par in re.split(r"\n\s*\n", texto.strip()):
        par = " ".join(par.split())
        if par:
            x = re.match(r"^([^:]{2,40}):\s+(.*)$", par)
            bloques.append((x.group(1), x.group(2)) if x else ("", par))
    return bloques
