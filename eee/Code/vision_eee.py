# -*- coding: utf-8 -*-
r"""
Texto de visión de la Minuta EEE (Gerencia de Estudios)
=======================================================
Arma un borrador de visión (interpretación, no solo descripción) a partir de los resultados de la
EEE: medianas del mes y del anterior, su evolución histórica y las distribuciones de respuestas.

El borrador se guarda en Inputs/vision_<AAAA-MM>.txt la primera vez. Ese archivo es el que manda:
si se edita (o se reescribe completo), la minuta HTML y la presentación usan el texto editado.
Formato del archivo: un párrafo por bloque, con el título del bloque antes de ":" en la primera línea
(p. ej. "Inflación: Las expectativas..."). Las líneas que empiezan con "#" se ignoran.
"""
import re

import numpy as np
import pandas as pd

import datos_eee as D

MESES = D.MESES


def _num(v, dec=1):
    return f"{v:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _pct(v, dec=1):
    return f"{_num(v, dec)}%"


def _mes(p):
    return MESES[p.month - 1]


def _fila(res, num_sec, patron):
    if res is None:
        return None
    f = res[(res["num"] == num_sec) & res["variable"].str.contains(patron, case=False, regex=True)]
    return f.iloc[0] if len(f) else None


def _serie(evo, num_sec, etiqueta, periodo, n=24):
    if evo is None:
        return None
    k = next((i for i in evo.index if i[0] == num_sec and etiqueta in i[1]), None)
    if k is None:
        return None
    s = evo.loc[k].astype(float)
    return s[s.index <= periodo].dropna().tail(n)


def _racha(s):
    """(n, sentido): cuántos meses seguidos se movió la serie en la misma dirección hasta el último dato."""
    if s is None or len(s) < 2:
        return 0, 0
    d = np.sign(np.round(np.diff(s.values), 6))
    if d[-1] == 0:
        return 0, 0
    n = 0
    for x in d[::-1]:
        if x == d[-1]:
            n += 1
        elif x == 0:
            continue   # los meses sin cambio no cortan la racha
        else:
            break
    return n, int(d[-1])


_ORD = {2: "segunda", 3: "tercera", 4: "cuarta", 5: "quinta", 6: "sexta", 7: "séptima", 8: "octava"}


def _reparto(dist, centro):
    """% bajo, igual y sobre 'centro' en una distribución de respuestas."""
    if not dist:
        return None
    tot = sum(d["k"] for d in dist) or 1
    bajo = sum(d["k"] for d in dist if d["valor"] is not None and d["valor"] < centro - 1e-9 and d["op"] != ">=")
    igual = sum(d["k"] for d in dist if d["valor"] is not None and abs(d["valor"] - centro) < 1e-9 and d["op"] == "=")
    return 100 * bajo / tot, 100 * igual / tot, 100 * (tot - bajo - igual) / tot


def borrador(periodo, cur, prev, dist, dist_ant, evo, hist):
    """[(título, párrafo)] con la visión del mes."""
    F = _fila
    mes, mes_ant = _mes(periodo), _mes(periodo - 1)
    out = []

    # ── Inflación ─────────────────────────────────────────────────────────────
    i11, i11a = F(cur, 1, "11 meses"), F(prev, 1, "11 meses")
    i23, i23a = F(cur, 1, "23 meses"), F(prev, 1, "23 meses")
    infl_sube = infl_baja = False
    t = []
    if i11 is not None and i11a is not None:
        d = i11["mediana"] - i11a["mediana"]
        infl_sube, infl_baja = d > 1e-9, d < -1e-9
        s = _serie(evo, 1, "11 meses", periodo)
        n, sentido = _racha(s)
        if infl_sube:
            frase = (f"Las expectativas de inflación de corto plazo siguen corrigiéndose al alza: la mediana a "
                     f"11 meses sube a {_pct(i11['mediana'])} ({_pct(i11a['mediana'])} en {mes_ant})")
            if n >= 2 and sentido > 0:
                ini = s.iloc[-(n + 1):] if len(s) > n else s
                frase += (f", su {_ORD.get(n, f'{n}ª')} alza consecutiva desde {_pct(ini.iloc[0])} en "
                          f"{_mes(ini.index[0])}")
            t.append(frase + ", y se aleja de la meta.")
        elif infl_baja:
            t.append(f"Las expectativas de inflación de corto plazo ceden: la mediana a 11 meses baja a "
                     f"{_pct(i11['mediana'])} desde {_pct(i11a['mediana'])}, en línea con un proceso de "
                     f"convergencia que vemos en marcha.")
        else:
            t.append(f"La inflación esperada a 11 meses se mantiene en {_pct(i11['mediana'])}"
                     + (", todavía sobre la meta." if i11["mediana"] > 3.05 else ", en torno a la meta."))
        if i11["d9"] >= 4.0:
            t.append(f"El decil superior ({_pct(i11['d9'])}) muestra que una parte relevante del mercado "
                     f"incorpora escenarios con inflación en torno a 4%.")
    if i23 is not None:
        g, ga = i23["graf"], i23a["graf"] if i23a is not None else None
        p1 = D.prob_umbral(dist.get(g), ">", 3.0)
        p0 = D.prob_umbral(dist_ant.get(ga), ">", 3.0) if ga else None
        anclada = abs(i23["mediana"] - 3.0) < 1e-9
        frase = ("A dos años la mediana sigue anclada en 3%" if anclada
                 else f"A dos años la mediana se ubica en {_pct(i23['mediana'])}, fuera de la meta")
        if p1 is not None:
            maximo = ""
            if hist is not None and len(hist) > 3:
                h = hist[hist["mes"] < periodo]
                antes = h[h["> 3,0%"] >= p1 - 1e-9]
                if len(antes) == 0:
                    maximo = f", el mayor nivel desde {_mes(h['mes'].iloc[0])} de {h['mes'].iloc[0].year} (inicio de la serie)"
                elif (periodo - antes["mes"].iloc[-1]).n > 12:
                    u = antes["mes"].iloc[-1]
                    maximo = f", el mayor nivel desde {_mes(u)} de {u.year}"
            if p0 is not None and p1 > p0 + 0.5:
                frase += (f", pero la proporción de encuestados que espera más de 3% sube a {_pct(p1)} "
                          f"({_pct(p0)} en {mes_ant})")
                frase += maximo
                frase += (". Lo leemos como una señal incipiente de pérdida de anclaje que hay que seguir "
                          "de cerca" if anclada else "")
            elif p0 is not None and p1 < p0 - 0.5:
                frase += (f" y la proporción que espera más de 3% baja a {_pct(p1)} ({_pct(p0)} en {mes_ant}), "
                          f"lo que refuerza el anclaje")
            else:
                frase += f"; el {_pct(p1)} de los encuestados espera más de 3%"
        t.append(frase + ".")
    if t:
        out.append(("Inflación", " ".join(t)))

    # ── Política monetaria ────────────────────────────────────────────────────
    sig, siga = F(cur, 3, "siguiente reunión"), F(prev, 3, "siguiente reunión")
    t = []
    if sig is not None:
        tpm = sig["mediana"]
        rep = _reparto(dist.get(sig["graf"]), tpm)
        frase = f"El mercado espera que la TPM se mantenga en {_pct(tpm, 2)} en la próxima reunión"
        if rep:
            frase += f" ({_pct(rep[1])} de las respuestas"
            if rep[0] > 0.5:
                frase += f"; {_pct(rep[0])} anticipa un recorte"
            if rep[2] > 0.5:
                frase += f"; {_pct(rep[2])} un alza"
            frase += ")"
        t.append(frase + ".")

        def primer_recorte(res):
            filas = res[res["num"] == 3] if res is not None else []
            for _, f in (filas.iterrows() if len(filas) else []):
                if not f["variable"].startswith("Diciembre") and f["mediana"] < tpm - 1e-9:
                    return f["variable"].replace("Dentro de ", "").replace("En ", "")
            return None

        r1, r0 = primer_recorte(cur), primer_recorte(prev)
        if r1 and r1 != r0:
            t.append(f"La trayectoria esperada incorpora el primer recorte {'recién ' if not r0 else ''}a "
                     f"{r1}" + (f" (antes, a {r0})" if r0 else "") + ".")
        elif r1:
            t.append(f"El primer recorte sigue ubicándose a {r1}.")
        else:
            t.append("La trayectoria mediana no incorpora recortes en el horizonte de la encuesta.")
        if infl_sube:
            t.append("Con expectativas de inflación de corto plazo al alza y un peso más débil, vemos poco espacio "
                     "para adelantar recortes: el escenario más probable es una pausa prolongada, con riesgo de "
                     "que el mercado vuelva a postergar el inicio del ciclo.")
        elif infl_baja:
            t.append("La moderación de las expectativas de inflación abre algo de espacio para que el ciclo de "
                     "recortes se adelante si la actividad sigue débil.")
    if t:
        out.append(("Política monetaria", " ".join(t)))

    # ── Tipo de cambio ────────────────────────────────────────────────────────
    c2, c2a = F(cur, 4, "2 meses"), F(prev, 4, "2 meses")
    c11, c11a = F(cur, 4, "11 meses"), F(prev, 4, "11 meses")
    if c2 is not None and c2a is not None:
        d = c2["mediana"] - c2a["mediana"]
        if abs(d) < 1e-9:
            txt = f"El tipo de cambio esperado a 2 meses se mantiene en ${_num(c2['mediana'], 0)}."
        else:
            txt = (f"El tipo de cambio esperado a 2 meses {'sube' if d > 0 else 'baja'} a "
                   f"${_num(c2['mediana'], 0)} (${_num(c2a['mediana'], 0)} en {mes_ant})")
            if c11 is not None and c11a is not None:
                txt += f" y a 11 meses a ${_num(c11['mediana'], 0)} (${_num(c11a['mediana'], 0)})"
            txt += (". Un peso más débil agrega presión a la inflación de bienes transables en los próximos meses."
                    if d > 0 else ". La apreciación esperada ayuda a contener la inflación de bienes transables.")
        out.append(("Tipo de cambio", txt))

    # ── Actividad ─────────────────────────────────────────────────────────────
    a0, a0a = F(cur, 7, f"Diciembre {periodo.year}"), F(prev, 7, f"Diciembre {periodo.year}")
    a1, a1a = F(cur, 7, f"Diciembre {periodo.year + 1}"), F(prev, 7, f"Diciembre {periodo.year + 1}")
    pib_baja = False
    t = []
    if a0 is not None and a0a is not None:
        d = a0["mediana"] - a0a["mediana"]
        pib_baja = d < -1e-9
        s = _serie(evo, 7, f"Diciembre {periodo.year}", periodo)
        if pib_baja:
            frase = (f"Las perspectivas de crecimiento para {periodo.year} vuelven a recortarse, a "
                     f"{_pct(a0['mediana'])} ({_pct(a0a['mediana'])} en {mes_ant})")
            if s is not None and len(s) > 2:
                maxi = s.idxmax()
                if s.max() - a0["mediana"] >= 0.5:
                    frase += (f": desde {_pct(s.max())} en {_mes(maxi)} de {maxi.year}, la corrección acumulada "
                              f"es de {_num(s.max() - a0['mediana'])} pp")
            t.append(frase + ".")
        elif d > 1e-9:
            t.append(f"La expectativa de crecimiento para {periodo.year} sube a {_pct(a0['mediana'])} "
                     f"({_pct(a0a['mediana'])} en {mes_ant}).")
        else:
            t.append(f"La expectativa de crecimiento para {periodo.year} se mantiene en {_pct(a0['mediana'])}.")
    if a1 is not None:
        d1 = a1["mediana"] - a1a["mediana"] if a1a is not None else 0
        if abs(d1) < 1e-9:
            t.append(f"Para {periodo.year + 1} el mercado mantiene un {_pct(a1['mediana'])}, es decir, sigue "
                     f"apostando a una recuperación que, a nuestro juicio, tiene riesgos a la baja si la "
                     f"debilidad de {periodo.year} se extiende a la inversión.")
        else:
            t.append(f"Para {periodo.year + 1} la expectativa {'sube' if d1 > 0 else 'baja'} a {_pct(a1['mediana'])}.")
    k0, k0a = F(cur, 10, f"Diciembre {periodo.year}"), F(prev, 10, f"Diciembre {periodo.year}")
    co, coa = F(cur, 9, f"Diciembre {periodo.year}"), F(prev, 9, f"Diciembre {periodo.year}")
    partes = []
    for nombre, f, fa in (("consumo privado", co, coa), ("inversión", k0, k0a)):
        if f is not None and fa is not None and abs(f["mediana"] - fa["mediana"]) > 1e-9:
            partes.append(f"{nombre} {_pct(f['mediana'])} ({_pct(fa['mediana'])})")
    if partes:
        t.append(f"Por componentes, la demanda interna también se corrige para {periodo.year}: "
                 + " e ".join(partes) + ".")
    if t:
        out.append(("Actividad", " ".join(t)))

    # ── Balance ───────────────────────────────────────────────────────────────
    tpm_txt = _pct(sig["mediana"], 2) if sig is not None else "su nivel actual"
    if infl_sube and pib_baja:
        txt = ("La encuesta muestra un deterioro del balance: menor crecimiento con expectativas de inflación de "
               f"corto plazo más altas. Esperamos que el Banco Central mantenga la TPM en {tpm_txt} por un período "
               "prolongado; los recortes dependerán de que la inflación esperada a 11 meses vuelva a converger "
               "y de que la proporción de encuestados sobre la meta a dos años deje de subir.")
    elif infl_baja and pib_baja:
        txt = ("Menor crecimiento y expectativas de inflación a la baja configuran un escenario que favorece "
               f"retomar los recortes de la TPM ({tpm_txt}) antes de lo que hoy descuenta la encuesta.")
    elif infl_sube:
        txt = ("Las presiones inflacionarias esperadas dominan el balance: el sesgo de la política monetaria "
               f"debería mantenerse neutral a contractivo, con la TPM en {tpm_txt}.")
    else:
        txt = (f"Sin cambios relevantes en el balance de riesgos; la TPM se mantendría en {tpm_txt} en los "
               "próximos meses.")
    out.append(("En síntesis", txt))
    return out


# ─────────────────────────────────────────────────────────────────────────────
# archivo editable
# ─────────────────────────────────────────────────────────────────────────────

def archivo(periodo):
    return D.INPUTS / f"vision_{periodo}.txt"


def vision(periodo, *datos, regenerar=False):
    """Lee Inputs/vision_<AAAA-MM>.txt; si no existe (o regenerar=True) escribe el borrador primero."""
    ruta = archivo(periodo)
    if regenerar or not ruta.exists():
        bloques = borrador(periodo, *datos)
        cab = ("# Visión Minuta EEE " + f"{_mes(periodo)} {periodo.year}" +
               "\n# Borrador generado desde los datos. Editar libremente: un párrafo por bloque, título antes"
               "\n# de ':'. La minuta usa este archivo tal como quede (volver a correr el script).\n\n")
        ruta.parent.mkdir(parents=True, exist_ok=True)
        ruta.write_text(cab + "\n\n".join(f"{a}: {b}" for a, b in bloques) + "\n", encoding="utf8")
        print(f"  Visión (borrador) -> {ruta}")
    else:
        print(f"  Visión: se usa {ruta.name} (editado a mano o ya generado)")
    texto = "\n".join(l for l in ruta.read_text(encoding="utf8").splitlines() if not l.startswith("#"))
    bloques = []
    for par in re.split(r"\n\s*\n", texto.strip()):
        par = " ".join(par.split())
        if not par:
            continue
        m = re.match(r"^([^:]{2,40}):\s+(.*)$", par)
        bloques.append((m.group(1), m.group(2)) if m else ("", par))
    return bloques
