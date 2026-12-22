# -*- coding: utf-8 -*-
r"""
Texto de visión de la Minuta EOF (Gerencia de Estudios)
=======================================================
Arma un borrador de visión comparando la última encuesta con la anterior: TPM (y comunicado, si la última es una Post
RPM), inflación, tasas, tipo de cambio y síntesis.

El borrador se guarda en Inputs/vision_<AAAA-MM>_<Pre|Post>.txt la primera vez. Ese archivo es el que manda: si se edita, la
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


def _movimientos(V, ant, act):
    """Frase con lo que se movió de forma relevante entre las dos encuestas ('' si nada pasó el umbral)."""
    grupos = {"subió": [], "bajó": []}
    for clave, nombre, umbral in (("tpm_12", "la TPM esperada a 12 meses", 0.25), ("ipc_12", "la inflación a 12 meses", 0.2),
                                  ("ipc_24", "la inflación a 24 meses", 0.1), ("btp10", "el BTP a 10 años", 0.1),
                                  ("tc_7", "el dólar a 7 días", 0.015 * V(ant, "tc_7"))):
        d = V(act, clave) - V(ant, clave)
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


def _mov2(V, ant, act, c12, c24):
    """'A 12 meses la mediana sube a X desde Y y a 24 meses se mantiene en Z.'"""
    x12, y12, x24, y24 = V(ant, c12), V(act, c12), V(ant, c24), V(act, c24)
    if x12 == y12 == x24 == y24:
        return f"A 12 y 24 meses la mediana sigue en {valor(y12, c12)}."
    return f"A 12 meses la mediana {_mov(x12, y12, c12)} y a 24 meses {_mov(x24, y24, c24)}."


def _comunicado(m):
    """Decisión y lectura del comunicado (solo si la encuesta actual es una Post RPM)."""
    E, per = m.enc, m.act[0]
    t = []
    if m.decision:
        a, b = m.decision
        hizo = "mantuvo la TPM en" if abs(a - b) < 1e-9 else f"{'subió' if b > a else 'bajó'} la TPM a"
        t.append(f"En la reunión de {_mes(per)} el Banco Central {hizo} {num(b, 2)}%")
        esp = E.valor(m.ant, "tpm_r0") if m.ant == (per, "Pre") else float("nan")
        if not pd.isna(esp):
            t[-1] += (", como esperaba la mediana de la encuesta anterior" if abs(esp - b) < 1e-9 else
                      f", distinto de lo que esperaba la mediana de la encuesta anterior ({valor(esp, 'tpm_r0')})")
        t[-1] += "."
    s = E.valor(m.act, SESGO)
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
    return t


def borrador(m):
    """[(título, párrafo)]. m: objeto Minuta (minuta_eof.py) con las encuestas anterior (ant) y actual (act)."""
    E, ant, act = m.enc, m.ant, m.act
    V = E.valor
    out = []

    # ── TPM (y comunicado) ────────────────────────────────────────────────────
    t = _comunicado(m) if m.es_post else []
    s = V(act, SESGO)
    sube_prob = 0
    if m.prox is not None:
        ca, cb, mp = m.prox_claves[0], m.prox_claves[1], _mes(m.prox)
        a, b = V(ant, ca), V(act, cb)
        pa, pb, qa, qb = m.sobre_tpm(ant, ca), m.sobre_tpm(act, cb), m.bajo_tpm(ant, ca), m.bajo_tpm(act, cb)
        sube_prob = pb - pa
        lado, x, y = ("sobre", pa, pb) if max(pa, pb) >= max(qa, qb) else ("bajo", qa, qb)
        nexo = ", pero" if abs(a - b) < 1e-9 and abs(y - x) >= 5 else " y"
        t.append(f"Para la reunión de {mp} la mediana {_mov(a, b, cb)}{nexo} la proporción que espera una TPM {lado} "
                 f"{num(m.tpm, 2)}% {_pasa(x, y)}.")
    reun = m.comp[m.comp["id"].str.startswith("tpm_20") & m.comp["med_1"].notna()]
    dist = reun[(reun["med_1"] - m.tpm).abs() > 1e-9]
    if len(dist) and len(dist) < len(reun):     # algunas reuniones siguen en la tasa vigente y otras no
        f = dist.iloc[0]
        p = pd.Period(f["id"][4:], "M")
        t.append(f"La primera reunión con una mediana distinta de {num(m.tpm, 2)}% es la de {_mes(p)} de {p.year} "
                 f"({valor(f['med_1'], 'tpm_r0')}" +
                 (f"; {valor(f['med_0'], 'tpm_r0')} en la encuesta anterior)." if not pd.isna(f["med_0"]) else ")."))
    t.append(_mov2(V, ant, act, "tpm_12", "tpm_24"))
    if not m.es_post and m.decision:            # la reunión ya ocurrió, después de cerrada la encuesta
        x, y = m.decision
        esp = V(act, "tpm_r0")
        if abs(y - esp) > 1e-9:
            t.append(f"Después del cierre de la encuesta, el Banco Central {'subió' if y > x else 'bajó' if y < x else 'mantuvo'} "
                     f"la TPM {'en' if x == y else 'a'} {num(y, 2)}%, decisión que solo anticipaba "
                     f"{num(E.pct(act, 'tpm_r0', '=', y))}% de los operadores.")
        else:
            t.append(f"Después del cierre de la encuesta, el Banco Central dejó la TPM en {num(y, 2)}%, en línea con la mediana.")
    out.append(("Comunicado y TPM" if m.es_post else "Política monetaria", " ".join(t)))

    # ── Inflación ─────────────────────────────────────────────────────────────
    a12, b12, a24, b24 = V(ant, "ipc_12"), V(act, "ipc_12"), V(ant, "ipc_24"), V(act, "ipc_24")
    p0, p1 = E.pct(ant, "ipc_24", ">", 3.0), E.pct(act, "ipc_24", ">", 3.0)
    t = [f"La inflación esperada a 12 meses {_mov(a12, b12, 'ipc_12')} y a 24 meses {_mov(a24, b24, 'ipc_24')}"
         + (", sobre la meta de 3%" if b24 > 3.05 else ", en torno a la meta de 3%" if b24 >= 2.95 else
            ", bajo la meta de 3%") + "."]
    t.append(f"A dos años, {num(p1)}% de los operadores espera más de 3% ({num(p0)}% en la encuesta anterior).")
    comunes = m.comunes("ipc_20")
    if len(comunes):
        t.append("En el margen, " + " y ".join(
            f"el IPC de {_mes(pd.Period(f['id'][4:], 'M'))} {_mov(f['med_0'], f['med_1'], 'ipc_m0')}"
            for _, f in comunes.iterrows()) + ".")
    if m.ipc_entre is not None:
        t.append(f"Entre ambas encuestas se conoció el IPC de {_mes(m.ipc_entre)}" +
                 (", así que el ajuste no responde solo a la reunión." if m.es_post else "."))
    out.append(("Inflación", " ".join(t)))

    # ── Renta fija ────────────────────────────────────────────────────────────
    d10 = float("nan")
    if not pd.isna(V(act, "btp5")) and not pd.isna(V(ant, "btp5")):
        d5, d10 = V(act, "btp5") - V(ant, "btp5"), V(act, "btp10") - V(ant, "btp10")
        c0, c1 = V(ant, "btp5") - V(ant, "btu5"), V(act, "btp5") - V(act, "btu5")
        t = [f"El BTP a 5 años esperado a 14 días {_mov(V(ant, 'btp5'), V(act, 'btp5'), 'btp5')} y el BTP a 10 años "
             f"{_mov(V(ant, 'btp10'), V(act, 'btp10'), 'btp10')}; en UF, el BTU a 5 años "
             f"{_mov(V(ant, 'btu5'), V(act, 'btu5'), 'btu5')} y el BTU a 10 años "
             f"{_mov(V(ant, 'btu10'), V(act, 'btu10'), 'btu10')}.",
             "La compensación inflacionaria implícita a 5 años (diferencia de medianas) " +
             (f"sigue en {num(c1, 2)}%" if abs(c1 - c0) < 0.005 else f"pasa de {num(c0, 2)}% a {num(c1, 2)}%")]
        alza = "de la baja" if d5 < 0 else "del alza"
        if abs(d5) >= 0.05 and (c1 - c0) * d5 > 0 and abs(c1 - c0) >= 0.6 * abs(d5):
            t[-1] += f": la mayor parte {alza} de la tasa nominal viene de ahí"
        elif abs(d5) >= 0.05 and abs(c1 - c0) <= 0.3 * abs(d5):
            t[-1] += f": casi todo {'el alza' if d5 > 0 else 'el descenso'} de la tasa nominal viene de la tasa real"
        t[-1] += "."
        out.append(("Tasas", " ".join(t)))

    # ── Tipo de cambio ────────────────────────────────────────────────────────
    a, b = V(ant, "tc_7"), V(act, "tc_7")
    t = [f"El dólar esperado a 7 días {_mov(a, b, 'tc_7')}, con un rango entre deciles de "
         f"{valor(V(act, 'tc_7', 'd1'), 'tc_7')} a {valor(V(act, 'tc_7', 'd9'), 'tc_7')}."]
    if not m.tc_repetido:
        t.append(f"A 28 días {_mov(V(ant, 'tc_28'), V(act, 'tc_28'), 'tc_28')}.")
    elif act not in m.tc_repetido:
        t.append(f"A 28 días la mediana es {valor(V(act, 'tc_28'), 'tc_28')}.")
    out.append(("Tipo de cambio", " ".join(t)))

    # ── Síntesis ──────────────────────────────────────────────────────────────
    hawk = m.es_post and ((not pd.isna(s) and s >= 6) or sube_prob >= 5)
    dove = m.es_post and ((not pd.isna(s) and s <= 4) or sube_prob <= -5)
    d12, dt = b12 - a12, V(act, "tpm_12") - V(ant, "tpm_12")
    mov = _movimientos(V, ant, act)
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
    elif mov:
        neutral = m.es_post and not pd.isna(s)     # el sesgo se pregunta desde octubre de 2021
        txt = ("El comunicado se leyó como neutral, pero entre ambas encuestas " if neutral else
               "Entre ambas encuestas ") + mov + "."
    else:
        txt = "Las expectativas cambiaron poco entre ambas encuestas."
    if not m.es_post and dt * d12 < 0:
        r0, r1 = V(ant, "tpm_12") - a12, V(act, "tpm_12") - b12
        txt += (f" El mercado espera una TPM más {'alta' if dt > 0 else 'baja'} con {'menos' if dt > 0 else 'más'} inflación: "
                f"la TPM a 12 meses descontada la inflación esperada pasa de {num(r0, 2)}% a {num(r1, 2)}%, una política "
                f"monetaria más {'restrictiva' if dt > 0 else 'expansiva'}.")
    if b24 > 3.05:
        txt += (f" El punto pendiente es el horizonte de política: a dos años la mediana está en {valor(b24, 'ipc_24')}, "
                "sobre la meta.")
    elif 2.95 <= b24:
        txt += " A dos años la mediana está en la meta."
    if not m.es_post and m.decision:
        y, t12 = m.decision[1], V(act, "tpm_12")
        rel = "es igual a" if abs(t12 - y) < 1e-9 else "está sobre" if t12 > y else "está bajo"
        txt += f" Con la TPM en {num(y, 2)}%, la mediana a 12 meses ({valor(t12, 'tpm_12')}) {rel} la tasa vigente"
        if act == E.orden[-1]:
            txt += f"; la Post RPM de {_mes(act[0])} mostrará si el mercado incorpora movimientos adicionales"
        txt += "."
    out.append(("En síntesis", txt))
    return out


# ─────────────────────────────────────────────────────────────────────────────
# archivo editable
# ─────────────────────────────────────────────────────────────────────────────

def _dec_txt(m):
    return f"TPM en {num(m.decision[1], 2)}%" if m.decision else "sin dato"


def vision(m, regenerar=False):
    """Lee Inputs/vision_<AAAA-MM>_<Pre|Post>.txt; si no existe (o regenerar=True) escribe el borrador primero."""
    ruta = D.INPUTS / f"vision_{m.archivo}.txt"
    if regenerar or not ruta.exists():
        cab = (f"# Visión Minuta EOF: {m.n_act} vs {m.n_ant}\n"
               f"# Decisión de la RPM de {D.nombre_rpm(m.act[0])} al generar el borrador: {_dec_txt(m)}\n"
               "# Borrador generado desde los datos. Editar libremente: un párrafo por bloque, título antes\n"
               "# de ':'. La minuta usa este archivo tal como quede (volver a correr el script).\n\n")
        ruta.write_text(cab + "\n\n".join(f"{a}: {b}" for a, b in borrador(m)) + "\n", encoding="utf8")
        print(f"  Visión (borrador) -> {ruta}")
    else:
        print(f"  Visión: se usa {ruta.name} (editado a mano o ya generado)")
        if "borrador: sin dato" in ruta.read_text(encoding="utf8") and m.decision:
            print("  aviso: ese texto se escribió antes de conocer la decisión de TPM; con --regenerar-vision se rehace "
                  "(se pierde lo editado).")
    texto = "\n".join(l for l in ruta.read_text(encoding="utf8").splitlines() if not l.startswith("#"))
    bloques = []
    for par in re.split(r"\n\s*\n", texto.strip()):
        par = " ".join(par.split())
        if par:
            x = re.match(r"^([^:]{2,40}):\s+(.*)$", par)
            bloques.append((x.group(1), x.group(2)) if x else ("", par))
    return bloques
