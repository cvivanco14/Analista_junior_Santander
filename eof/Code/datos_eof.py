# -*- coding: utf-8 -*-
r"""
Datos de la Encuesta de Operadores Financieros (EOF) del Banco Central de Chile
===============================================================================
El BCCh hace la EOF dos veces por cada Reunión de Política Monetaria: antes (Pre RPM) y después (Post RPM).
No publica microdatos, pero cada planilla "EOF RESULTADOS Pre|Post RPM <mes> <año>.xlsx" trae:
- hoja EOF Resultado: mediana, decil 1, decil 9 y N de cada pregunta;
- hoja Distribución: número de respuestas en cada nivel (exacto; IPC en 0,1 pp, TPM en 25 pb, tasas en 5 pb, $5);
- hoja EOF Evolución: medianas de todas las encuestas desde diciembre de 2009.

Este módulo descarga las planillas (Inputs/raw), las lee y guarda la historia en dos archivos chicos, de modo que
en cada corrida solo se baja lo nuevo:
    Inputs/historia_resumen.csv         mediana, deciles y N por encuesta y pregunta (Pre/Post RPM desde 2018)
    Inputs/historia_distribuciones.csv  respuestas por nivel (Pre/Post RPM desde 2018)
    Inputs/historia_medianas.csv        medianas desde diciembre de 2009 (hoja EOF Evolución)

IMPORTANTE para comparar Pre y Post: "Próxima RPM", "1 RPM adelante" o "Mes actual" cambian de fecha entre las dos
encuestas (la próxima reunión de la Pre RPM de octubre es octubre; la de la Post RPM es diciembre). Por eso la
comparación se hace por fecha de la reunión y por mes del IPC, no por la posición de la pregunta (ver comparar()).
"""
import io
import os
import re
import time
import unicodedata
import urllib.parse
import warnings
from pathlib import Path

import numpy as np
import pandas as pd

CODE = Path(__file__).resolve().parent
BASE = CODE.parent
INPUTS = BASE / "Inputs"
RAW = INPUTS / "raw"
H_RESUMEN = INPUTS / "historia_resumen.csv"
H_DIST = INPUTS / "historia_distribuciones.csv"
H_MEDIANAS = INPUTS / "historia_medianas.csv"
ARCHIVO_TPM = INPUTS / "tpm_efectiva.csv"
CATALOGO = INPUTS / "planillas_eof.csv"      # enlace directo de cada planilla publicada (para bajarlas con el navegador)

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]
URL_ENCUESTAS = "https://www.bcentral.cl/areas/encuestas-economicas"
URL_EOF = "https://www.bcentral.cl/encuestas-economicas/resultados-anteriores-eof"
URL_TPM = ("https://si3.bcentral.cl/Siete/ES/Siete/Cuadro/CAP_TASA_INTERES/MN_TASA_INTERES_09/TPM_C1/T12"
           "?cbFrecuencia=DAILY&cbCalculo=NONE&cbFechaBase=&cbFechaDiaria={anio}")
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/141.0.0.0 Safari/537.36")

SECCIONES = {1: "Inflación (variaciones del IPC, %)", 2: "Tasa de Política Monetaria (%)",
             3: "Tasas de renta fija a 14 días (%)", 4: "Tipo de cambio ($ por US$)"}
# clave -> sección. ipc_m0..m2 y tpm_r0..r4 llevan fecha propia (columna "objetivo")
CLAVES = {"ipc_m0": 1, "ipc_m1": 1, "ipc_m2": 1, "ipc_12": 1, "ipc_24": 1,
          "tpm_r0": 2, "tpm_r1": 2, "tpm_r2": 2, "tpm_r3": 2, "tpm_r4": 2, "tpm_12": 2, "tpm_24": 2,
          "btp5": 3, "btp10": 3, "btu5": 3, "btu10": 3, "tc_7": 4, "tc_28": 4}
NOMBRES = {"ipc_12": "Inflación a 12 meses (1 al 12)", "ipc_24": "Inflación a 24 meses (13 al 24)",
           "tpm_12": "TPM en 12 meses", "tpm_24": "TPM en 24 meses",
           "btp5": "BTP 5 años", "btp10": "BTP 10 años", "btu5": "BTU 5 años", "btu10": "BTU 10 años",
           "tc_7": "Tipo de cambio en 7 días", "tc_28": "Tipo de cambio en 28 días"}
# preguntas de sensibilidad (0 a 10): (patrón del bloque, patrón de la pregunta) -> clave
FACTORES = {
    "inflacion": [("dinamismo", "Dinamismo de la demanda"), ("precio interno", "Precio interno/local"),
                  ("climatic", "Factores climáticos"), ("precio externo", "Precio externo y tipo de cambio")],
    "tpm": [("inflacion", "Inflación"), ("dinamismo", "Dinamismo de la demanda"),
            ("financieras", "Condiciones financieras locales"), ("entorno", "Entorno internacional")],
    "renta fija": [("politica", "Política monetaria"), ("premio", "Premio por plazo/liquidez"),
                   ("curvas", "Relación con curvas internacionales"), ("flujos", "Presión de flujos")],
    "tipo de cambio": [("cobre", "Cobre"), ("dolar", "Dólar global"), ("flujos", "Flujos locales/externos"),
                       ("riesgo", "Riesgo país")]}


def paso(clave):
    """Unidad en que el BCCh agrupa las respuestas."""
    return {"ipc": 0.1, "tpm": 0.25, "btp": 0.05, "btu": 0.05, "tc_": 5.0}.get(clave[:3], 1.0)


def decimales(clave):
    return {"ipc": 1, "tpm": 2, "btp": 2, "btu": 2}.get(clave[:3], 0)


def _sin_tildes(s):
    return "".join(c for c in unicodedata.normalize("NFD", str(s)) if unicodedata.category(c) != "Mn")


def _txt(v):
    return " ".join(_sin_tildes(v).replace("\xa0", " ").lower().split()) if isinstance(v, str) else ""


def _es_num(v):
    return isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool) and not pd.isna(v)


def _es_fecha(v):
    return hasattr(v, "year") and hasattr(v, "month") and not pd.isna(v)


def nombre_rpm(per):
    return f"{MESES[per.month - 1]} {per.year}"


def nombre_enc(e, corto=False):
    """'Pre RPM de diciembre 2026' o 'Pre RPM dic.26'."""
    return f"{e[1]} RPM {mes_corto(e[0])}" if corto else f"{e[1]} RPM de {nombre_rpm(e[0])}"


def mes_corto(per):
    return f"{MESES[per.month - 1][:3]}.{str(per.year)[2:]}"


# ─────────────────────────────────────────────────────────────────────────────
# ARCHIVOS: nombre, descarga
# ─────────────────────────────────────────────────────────────────────────────

# planillas publicadas con otro mes en el nombre (su título interno dice Post RPM Julio 2019)
ALIAS = {("2019-08", "Post"): "2019-07"}


def reconocer(nombre):
    """(Period de la RPM, 'Pre'|'Post') a partir del nombre de la planilla (cualquiera de sus variantes), o None."""
    n = _sin_tildes(urllib.parse.unquote_plus(str(nombre))).lower()
    n = re.sub(r"[ _+\-]+", " ", n)
    if not n.startswith("eof") or not re.search(r"xls[xm]?( \(\d+\))?$|\.xls[xm]?$", n):
        return None
    t = re.search(r"\b(pre|post) ?rpm\b", n)
    if not t:
        return None
    tipo = t.group(1).capitalize()
    m = re.search(r"\b(20\d\d)(\d\d)\b", n)
    if m:
        per = pd.Period(year=int(m.group(1)), month=int(m.group(2)), freq="M")
        return pd.Period(ALIAS.get((str(per), tipo), per), "M"), tipo
    m = re.search(r"\b(" + "|".join(MESES) + r") (20\d\d)\b", n)
    return (pd.Period(year=int(m.group(2)), month=MESES.index(m.group(1)) + 1, freq="M"), tipo) if m else None


def nombre_archivo(per, tipo):
    return f"EOF RESULTADOS {tipo} RPM {nombre_rpm(per).capitalize()}.xlsx"


def _abrir_navegador(p):
    args = ["--disable-blink-features=AutomationControlled"]
    opciones = []
    ruta = os.environ.get("CHROMIUM_PATH", "/opt/pw-browsers/chromium")
    if Path(ruta).exists():
        opciones.append({"executable_path": ruta})
    opciones += [{}, {"channel": "msedge"}, {"channel": "chrome"}]
    ultimo = None
    for kw in opciones:
        try:
            return p.chromium.launch(args=args, **kw)
        except Exception as e:  # noqa: BLE001 - se prueba el siguiente navegador
            ultimo = e
    raise RuntimeError(f"No pude abrir un navegador (python -m playwright install chromium): {ultimo}")


def leer_catalogo():
    """{(rpm, tipo): enlace} de las planillas publicadas la última vez que se pudo leer la página del BCCh."""
    if not CATALOGO.exists():
        return {}
    t = pd.read_csv(CATALOGO, sep=";", dtype=str)
    return {(pd.Period(r, "M"), x): u for r, x, u in zip(t["rpm"], t["tipo"], t["enlace"])}


def en_raw():
    """Encuestas cuya planilla está en Inputs/raw."""
    return {c for c in (reconocer(f.name) for f in RAW.glob("*.xls*") if not f.name.startswith("~$")) if c}


def por_bajar(publicadas, ya_estan, todas=False):
    """Planillas que faltan en Inputs/raw: las nuevas (no están en la historia) y siempre las dos últimas, que son las
    que compara la minuta. Las demás ya vienen leídas en Inputs/historia_*.csv; todas=True las baja igual."""
    orden = sorted(publicadas, key=lambda c: (c[0], c[1] == "Post"))
    tengo = en_raw()
    return [c for c in orden if c not in tengo and (todas or c not in ya_estan or c in orden[-2:])]


def descargar(ya_estan=(), todas=False):
    """Baja a Inputs/raw las planillas Pre/Post RPM que falten (ver por_bajar). Devuelve cuántas bajó. (El sitio del BCCh solo entrega archivos a un navegador: se usa Playwright.)"""
    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=1) as hilo:    # Playwright síncrono no corre dentro del loop de Spyder
        return hilo.submit(_descargar, set(ya_estan), todas).result()


def _descargar(ya_estan, todas):
    from playwright.sync_api import sync_playwright
    RAW.mkdir(parents=True, exist_ok=True)
    n = 0
    with sync_playwright() as p:
        nav = _abrir_navegador(p)
        pag = nav.new_context(accept_downloads=True, user_agent=UA).new_page()
        links = {}
        for url in (URL_EOF, URL_ENCUESTAS):       # la última puede estar solo en la página principal
            pag.goto(url, wait_until="networkidle", timeout=90_000)
            for h in pag.eval_on_selector_all("a[href*='/documents/']", "els => els.map(e => e.href)"):
                partes = urllib.parse.urlparse(h).path.split("/")
                c = reconocer(partes[4]) if len(partes) > 4 else None
                if c:
                    links.setdefault(c, h)
        if not links:
            nav.close()
            raise RuntimeError("No encontré planillas de la EOF en la página del BCCh (¿bloqueo del sitio?).")
        links = {**leer_catalogo(), **links}
        pd.DataFrame([(str(p_), t, links[p_, t]) for p_, t in sorted(links)], columns=["rpm", "tipo", "enlace"]
                     ).to_csv(CATALOGO, sep=";", index=False)
        faltan = por_bajar(links, ya_estan, todas)
        print(f"  {len(links)} planillas Pre/Post RPM publicadas, {len(en_raw())} en Inputs/raw, {len(faltan)} por descargar")
        for per, tipo in faltan:
            h = links[per, tipo]
            destino = RAW / nombre_archivo(per, tipo)
            try:
                with pag.expect_download(timeout=60_000) as d:
                    pag.evaluate("""(u) => { const a = document.createElement('a'); a.href = u; a.download = '';
                        document.body.appendChild(a); a.click(); a.remove(); }""", h)
                d.value.save_as(destino)
                if destino.stat().st_size < 10_000:
                    destino.unlink()
                    print(f"    bloqueada: {destino.name}")
                    continue
                n += 1
                print(f"    ok: {destino.name}")
            except Exception as e:  # noqa: BLE001 - se informa y se sigue con la siguiente
                print(f"    error: {destino.name} ({str(e).splitlines()[0][:100]})")
            time.sleep(0.5)
        nav.close()
    return n


# ─────────────────────────────────────────────────────────────────────────────
# LECTURA DE UNA PLANILLA
# ─────────────────────────────────────────────────────────────────────────────

def _clave_de(v, n_ipc, n_tpm, en_tpm):
    """Clave de la pregunta según su etiqueta (texto o fecha) y cuántas van antes en su sección."""
    if _es_fecha(v):
        if not en_tpm:
            return f"ipc_m{n_ipc}" if n_ipc < 3 else None
        return (f"tpm_r{n_tpm}" if n_tpm < 5 else {5: "tpm_12", 6: "tpm_24"}.get(n_tpm))
    t = _txt(v)
    if re.search(r"\(1 al 12\)", t):
        return "ipc_12"
    if re.search(r"13 al 24", t):
        return "ipc_24"
    m = re.search(r"\b(bt[pu]) ?(5|10) ?y", t)
    if m:
        return m.group(1) + m.group(2)
    if re.search(r"^28 dias", t):
        return "tc_28"
    if re.search(r"^7 dias", t):
        return "tc_7"
    return None


def _escala(clave):
    return 1.0 if clave.startswith("tc_") else 100.0


def leer_planilla(path):
    """dict con rpm, tipo, fecha (cierre), resumen [filas], dist [filas], factores [filas] y evolucion (DataFrame)."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        hojas = pd.read_excel(path, sheet_name=None, header=None, engine="openpyxl")
    h = {_txt(k).strip(): v for k, v in hojas.items()}
    res = next(v for k, v in h.items() if "resultado" in k)
    dist = next(v for k, v in h.items() if "distrib" in k)
    evo = next((v for k, v in h.items() if "evoluc" in k), None)
    per, tipo = reconocer(Path(path).name)
    titulo = next((_txt(v) for v in res.iloc[:6].to_numpy().ravel() if re.search(r"(pre|post) rpm", _txt(v))), "")
    m = re.search(r"(pre|post) rpm (" + "|".join(MESES) + r")", titulo)
    aviso = None
    if m and (m.group(1).capitalize() != tipo or MESES.index(m.group(2)) + 1 != per.month):
        aviso = f"{Path(path).name}: el título interno dice '{titulo}'"
    fechas = [pd.Timestamp(v) for v in res.iloc[3:6, 2] if _es_fecha(v)]
    fecha = max(fechas)

    # hoja EOF Resultado: etiqueta en la columna C; mediana, D1, D9 y N son los 4 números siguientes de la fila
    filas, factores = [], []
    n_ipc = n_tpm = 0
    en_tpm = False
    for i in range(6, len(res)):
        v = res.iat[i, 2]
        t = _txt(v)
        fila_txt = " ".join(_txt(x) for x in res.iloc[i, 2:12])
        if "expectativas de tpm" in fila_txt:
            en_tpm = True
            continue
        nums = [float(x) for x in res.iloc[i, 3:8] if _es_num(x)]
        if len(nums) >= 4 and "sesgo" in t:
            factores.append(("sesgo", "Sesgo del comunicado", *nums[:4]))
            continue
        c = _clave_de(v, n_ipc, n_tpm, en_tpm)
        if c is None or len(nums) < 4:
            continue
        n_ipc += c.startswith("ipc_m")
        n_tpm += c.startswith("tpm_")
        k = _escala(c)
        filas.append({"clave": c, "objetivo": pd.Timestamp(v) if _es_fecha(v) else pd.NaT,
                      "mediana": round(nums[0] * k, 4), "d1": round(nums[1] * k, 4), "d9": round(nums[2] * k, 4),
                      "n": int(nums[3])})

    # hoja Distribución: la fila de encabezados tiene varias celdas "Nivel"
    d_filas = []
    f_niv = next(i for i in range(len(dist)) if sum(_txt(x) == "nivel" for x in dist.iloc[i]) > 2)
    fin = next(i for i in range(f_niv, len(dist)) if any("de resp" in _txt(x) for x in dist.iloc[i, :3]))
    # hasta 2020 cada pregunta tiene su propio par Nivel | N° R, con la pregunta en la fila de arriba
    pares = any(_txt(x).startswith("n° r") or _txt(x) in ("n r", "no r") for x in dist.iloc[f_niv])
    n_ipc = n_tpm = 0
    niv = None
    vistos_12 = False
    for j in range(1, dist.shape[1]):
        enc = dist.iat[f_niv, j]
        if _txt(enc) == "nivel":
            niv = j
            if not pares:
                continue
            enc = dist.iat[f_niv - 1, j]
        elif pares or niv is None:
            continue
        col_n = j + 1 if pares else j
        c = _clave_de(enc, n_ipc, n_tpm, vistos_12)
        if c is None and pd.isna(enc) and 0 < n_tpm < 7:     # reunión sin fecha en el encabezado (jun. y jul. 2025)
            c = _clave_de(pd.Timestamp(2000, 1, 1), n_ipc, n_tpm, True)
        if c is None:
            continue
        n_ipc += c.startswith("ipc_m")
        n_tpm += c.startswith("tpm_")
        vistos_12 = vistos_12 or c == "ipc_24"     # después de la inflación a 24 meses vienen las fechas de TPM
        for i in range(f_niv + 1, fin):
            x, n = dist.iat[i, niv], dist.iat[i, col_n]
            if _es_num(x) and _es_num(n) and n > 0:
                d_filas.append({"clave": c, "nivel": round(float(x) * _escala(c), 4), "respuestas": int(n)})
    # preguntas de sensibilidad (0 a 10)
    f2 = next((i for i in range(fin, len(dist)) if any(_txt(x) == "nivel" for x in dist.iloc[i])), None)
    if f2 is not None:
        bloque = None
        for j in range(3, dist.shape[1]):
            b = _txt(dist.iat[f2, j])
            if b == "nivel":
                break
            bloque = b or bloque
            q = _txt(dist.iat[f2 + 1, j])
            if not q or bloque is None:
                continue
            nombre = None
            if "sesgo" in q or "expansivo" in q:
                grupo, nombre = "sesgo", "Sesgo del comunicado"
            else:
                grupo = bloque.strip()
                nombre = next((nm for pat, nm in FACTORES.get(grupo, []) if pat in q), None)
            if nombre is None:
                continue
            resp = {int(dist.iat[i, 2]): int(dist.iat[i, j]) for i in range(f2 + 2, min(f2 + 13, len(dist)))
                    if _es_num(dist.iat[i, 2]) and _es_num(dist.iat[i, j])}
            for x, n in resp.items():
                if n > 0:
                    d_filas.append({"clave": f"{grupo}|{nombre}", "nivel": x, "respuestas": n})
            if grupo != "sesgo":
                # mediana y deciles desde la distribución (misma regla de Excel, PERCENTILE.INC)
                x = np.repeat(list(resp), list(resp.values()))
                if len(x):
                    factores.append((grupo, nombre, *np.percentile(x, [50, 10, 90]).round(2), len(x)))
    for g, nm, med, d1, d9, n in factores:
        filas.append({"clave": f"{g}|{nm}", "objetivo": pd.NaT, "mediana": med, "d1": d1, "d9": d9, "n": int(n)})
    return {"rpm": per, "tipo": tipo, "fecha": fecha, "resumen": filas, "dist": d_filas, "evo": evo, "aviso": aviso}


EVO = [("inflacion", [(r"^mes actual", "ipc_m0"), (r"^1 mes adelante", "ipc_m1"), (r"^2 meses adelante", "ipc_m2"),
                      (r"1 al 12", "ipc_12"), (r"13 al 24", "ipc_24")]),
       ("expectativas de tpm", [(r"^proxima rpm", "tpm_r0"), (r"^1 rpm", "tpm_r1"), (r"^2 rpm", "tpm_r2"),
                                (r"^3 rpm", "tpm_r3"), (r"^4 rpm", "tpm_r4"), (r"^12 meses", "tpm_12"),
                                (r"^24 meses", "tpm_24")]),
       ("expectativas de tipo", [(r"^7 dias", "tc_7"), (r"^28 dias", "tc_28")]),
       ("expectativas de tasas", [(r"^btp 5", "btp5"), (r"^btp 10", "btp10"), (r"^btu 5", "btu5"),
                                  (r"^btu 10", "btu10")])]


def leer_evolucion(evo, fechas):
    """Medianas desde 2009 (hoja EOF Evolución), ordenadas como la hoja. fechas: {(rpm, tipo): fecha de cierre}.
    Las quincenales (hasta enero de 2018) se fechan el día 8 (1Q) y 22 (2Q)."""
    f0 = next(i for i in range(len(evo)) if re.match(r"^\d ?q-", _txt(evo.iat[i, 2])))
    enc = [(j, _txt(evo.iat[f0, j])) for j in range(2, evo.shape[1]) if _txt(evo.iat[f0, j])]
    cols, ant = [], None
    for j, e in enc:
        m = re.match(r"^(\d) ?q-(\d{2})-(\d{4})$", e)
        if m:
            f = pd.Timestamp(int(m.group(3)), int(m.group(2)), 8 if m.group(1) == "1" else 22)
            if ant is not None and abs((f - ant).days) > 200:      # la planilla dice 2Q-10-2012 en vez de 2011
                f = f.replace(year=ant.year)
            cols.append((j, f, pd.NaT, "Quincenal"))
        else:
            m = re.match(r"^(pre|post) rpm (" + "|".join(MESES) + r") (\d{4})$", e)
            if not m:
                continue
            per = pd.Period(year=int(m.group(3)), month=MESES.index(m.group(2)) + 1, freq="M")
            tipo = m.group(1).capitalize()
            f = fechas.get((per, tipo), per.to_timestamp() + pd.Timedelta(days=9 if tipo == "Pre" else 27))
            cols.append((j, f, per, tipo))
        ant = cols[-1][1]
    corte = next((i for i in range(f0, len(evo)) if "sensibilidad" in _txt(evo.iat[i, 1])), len(evo))
    filas, sec = [], None
    for i in range(f0, corte):
        t = _txt(evo.iat[i, 1])
        nueva = next((pats for ini, pats in EVO if t.startswith(ini)), None)
        if nueva is not None:
            sec = nueva
            continue
        c = next((c for pat, c in (sec or []) if re.search(pat, t)), None)
        if c is None:
            continue
        for j, f, per, tipo in cols:
            v = evo.iat[i, j]
            if _es_num(v):
                filas.append({"fecha": f, "rpm": per, "tipo": tipo, "clave": c,
                              "mediana": round(float(v) * _escala(c), 4)})
    return pd.DataFrame(filas)


# ─────────────────────────────────────────────────────────────────────────────
# HISTORIA (csv chicos en Inputs/)
# ─────────────────────────────────────────────────────────────────────────────

def _leer_csv(ruta, fechas):
    if not ruta.exists():
        return pd.DataFrame()
    df = pd.read_csv(ruta, parse_dates=fechas)
    df["rpm"] = [pd.Period(x, "M") if isinstance(x, str) else pd.NaT for x in df["rpm"]]
    return df


def encuestas_en_historia():
    r = _leer_csv(H_RESUMEN, ["fecha", "objetivo"])
    return set(zip(r["rpm"], r["tipo"])) if len(r) else set()


def actualizar_historia(forzar=False):
    """Agrega a la historia las planillas de Inputs/raw que no estén (forzar=True: relee todas)."""
    res, dist, med = (_leer_csv(H_RESUMEN, ["fecha", "objetivo"]), _leer_csv(H_DIST, []),
                      _leer_csv(H_MEDIANAS, ["fecha"]))
    tiene = set() if forzar or not len(res) else set(zip(res["rpm"], res["tipo"]))
    nuevas = {}
    for f in sorted(RAW.glob("*.xls*"), key=lambda x: x.stat().st_mtime):
        c = reconocer(f.name)
        if c and c not in tiene and not f.name.startswith("~$"):
            nuevas[c] = f
    if not nuevas:
        return 0
    leidas = []
    for c, f in sorted(nuevas.items()):
        try:
            leidas.append(leer_planilla(f))
        except Exception as e:  # noqa: BLE001 - una planilla dañada no detiene la minuta
            print(f"  aviso: no pude leer {f.name} ({type(e).__name__}: {e})")
    for e in leidas:
        if e["aviso"]:
            print(f"  aviso: {e['aviso']}")
    ids = {(e["rpm"], e["tipo"]) for e in leidas}
    r_n = pd.DataFrame([{"rpm": e["rpm"], "tipo": e["tipo"], "fecha": e["fecha"], **x}
                        for e in leidas for x in e["resumen"]])
    d_n = pd.DataFrame([{"rpm": e["rpm"], "tipo": e["tipo"], **x} for e in leidas for x in e["dist"]])

    def unir(viejo, nuevo):
        if not len(viejo):
            return nuevo
        return pd.concat([viejo[[k not in ids for k in zip(viejo["rpm"], viejo["tipo"])]], nuevo], ignore_index=True)

    res, dist = unir(res, r_n), unir(dist, d_n)
    orden = {"Pre": 0, "Post": 1}
    for df in (res, dist):
        df["_o"] = df["tipo"].map(orden)
    res = res.sort_values(["rpm", "_o"], kind="stable").drop(columns="_o")
    dist = dist.sort_values(["rpm", "_o"], kind="stable").drop(columns="_o")
    # la evolución de la planilla más nueva trae todas las medianas anteriores
    ult = max((e for e in leidas if e["evo"] is not None), key=lambda e: e["fecha"], default=None)
    if ult is not None and (not len(med) or ult["fecha"] >= med["fecha"].max()):
        fechas = {(p, t): f for p, t, f in zip(res["rpm"], res["tipo"], res["fecha"])}
        med = leer_evolucion(ult["evo"], fechas)
    INPUTS.mkdir(parents=True, exist_ok=True)
    res, dist, med = (df.assign(rpm=[str(x) if pd.notna(x) else "" for x in df["rpm"]]) for df in (res, dist, med))
    res.to_csv(H_RESUMEN, index=False, date_format="%Y-%m-%d")
    dist.to_csv(H_DIST, index=False)
    med.to_csv(H_MEDIANAS, index=False, date_format="%Y-%m-%d")
    return len(leidas)


# ─────────────────────────────────────────────────────────────────────────────
# CONSULTAS
# ─────────────────────────────────────────────────────────────────────────────

class Encuestas:
    """Historia de la EOF. Cada encuesta se identifica con (rpm, tipo): (Period('2026-10'), 'Post')."""

    def __init__(self):
        self.r = _leer_csv(H_RESUMEN, ["fecha", "objetivo"])
        self.d = _leer_csv(H_DIST, [])
        self.m = _leer_csv(H_MEDIANAS, ["fecha"])
        if not len(self.r):
            raise FileNotFoundError("No hay historia de la EOF en Inputs/ ni planillas en Inputs/raw.")
        self._r = {k: g.set_index("clave") for k, g in self.r.groupby(["rpm", "tipo"])}
        self._d = {k: g for k, g in self.d.groupby(["rpm", "tipo", "clave"])}
        self.fechas = {k: g["fecha"].iloc[0] for k, g in self._r.items()}
        self.orden = sorted(self.fechas, key=lambda k: (k[0], k[1] == "Post"))

    def hay(self, per, tipo):
        return (per, tipo) in self._r

    def pares(self):
        """RPM que tienen las dos encuestas."""
        return sorted({p for p, t in self._r if t == "Pre"} & {p for p, t in self._r if t == "Post"})

    def anterior(self, enc):
        """La encuesta publicada inmediatamente antes que `enc` (Pre o Post), o None."""
        i = self.orden.index(enc)
        return self.orden[i - 1] if i else None

    def resumen(self, enc):
        return self._r.get(enc)

    def valor(self, enc, clave, col="mediana"):
        r = self._r.get(enc)
        return float(r.at[clave, col]) if r is not None and clave in r.index else np.nan

    def fecha_rpm(self, per):
        """Fecha de la reunión: la 'próxima RPM' de la encuesta Pre."""
        r = self._r.get((per, "Pre"))
        return r.at["tpm_r0", "objetivo"] if r is not None and "tpm_r0" in r.index else None

    def dist(self, enc, clave):
        """[{valor, k, pct}] con las respuestas de la encuesta (vacía si no hay)."""
        g = self._d.get((*enc, clave))
        if g is None:
            return []
        g = g.groupby("nivel")["respuestas"].sum().sort_index()
        return [{"valor": float(v), "k": int(k), "pct": 100 * k / g.sum()} for v, k in g.items()]

    def pct(self, enc, clave, op, umbral):
        d = self.dist(enc, clave)
        if not d:
            return np.nan
        f = {">": lambda v: v > umbral + 1e-6, ">=": lambda v: v >= umbral - 1e-6, "=": lambda v: abs(v - umbral) < 1e-6,
             "<": lambda v: v < umbral - 1e-6, "<=": lambda v: v <= umbral + 1e-6}[op]
        return sum(x["pct"] for x in d if f(x["valor"]))

    def clave_rpm(self, enc, fecha):
        """Clave (tpm_r0..r4) con que la encuesta `enc` pregunta por la reunión del mes de `fecha`."""
        r = self._r.get(enc)
        if r is None or fecha is None:
            return None
        f = r[r.index.str.startswith("tpm_r")]
        f = f[f["objetivo"].dt.to_period("M") == pd.Timestamp(fecha).to_period("M")]
        return f.index[0] if len(f) else None

    def serie(self, clave, desde=None, hasta=None):
        """Mediana de todas las encuestas (quincenales, Pre y Post) por fecha de cierre."""
        s = self.m[self.m["clave"] == clave].set_index("fecha")["mediana"].sort_index()
        return s[(s.index >= pd.Timestamp(desde or "1900-01-01")) & (s.index <= pd.Timestamp(hasta or "2200-01-01"))]


# ---- formato de cifras (coma decimal; 3 decimales solo si la mediana cae entre dos niveles, p. ej. 4,625%)

def num(x, dec=1):
    if x is None or pd.isna(x):
        return "–"
    return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _dec(x, clave):
    d = decimales(clave)
    return d if d == 0 or abs(round(x, d) - x) < 1e-6 else d + 1


def valor(x, clave):
    if x is None or pd.isna(x):
        return "–"
    if clave.startswith("tc_"):
        return f"${num(x, 0)}"
    return num(x, 1) if "|" in clave else f"{num(x, _dec(x, clave))}%"


def cambio(d, clave):
    """Diferencia con signo: pesos en el tipo de cambio, pp en el resto."""
    if d is None or pd.isna(d):
        return "–"
    if abs(d) < 1e-9:
        return "="
    s = "+" if d > 0 else "–"
    return f"{s}${num(abs(d), 0)}" if clave.startswith("tc_") else f"{s}{num(abs(d), _dec(abs(d), clave))}"


def etiqueta(clave, objetivo):
    """Nombre de la pregunta con su fecha: 'IPC de noviembre 2026', 'TPM en la RPM de diciembre 2026'."""
    if clave.startswith("ipc_m"):
        return f"IPC de {nombre_rpm(objetivo)} (var. mensual)"
    if clave.startswith("tpm_r"):
        return f"TPM en la RPM de {nombre_rpm(objetivo)}"
    if "|" in clave:
        return clave.split("|")[1]
    return NOMBRES[clave]


def comparar(enc, *cuales):
    """Tabla con una fila por pregunta y las encuestas `cuales` en columnas, alineadas por lo que preguntan:
    el IPC por mes y la TPM por fecha de la reunión (no por 'próxima', '1 adelante', etc.).
    Columnas: id, num (sección), nombre, y para la encuesta i: med_i, d1_i, d9_i, n_i, clave_i."""
    filas = {}
    for i, e in enumerate(cuales):
        r = enc.resumen(e)
        if r is None:
            continue
        for c, x in r.iterrows():
            if c not in CLAVES:
                continue
            con_fecha = c.startswith(("ipc_m", "tpm_r"))
            k = (c[:3], str(x["objetivo"].to_period("M"))) if con_fecha else (c, "")
            f = filas.setdefault(k, {"id": "_".join(k).rstrip("_"), "num": CLAVES[c], "nombre": etiqueta(c, x["objetivo"]),
                                     "_o": (CLAVES[c], not con_fecha, k[1], list(CLAVES).index(c))})
            f.update({f"med_{i}": x["mediana"], f"d1_{i}": x["d1"], f"d9_{i}": x["d9"], f"n_{i}": x["n"], f"clave_{i}": c})
    df = pd.DataFrame(sorted(filas.values(), key=lambda f: f["_o"])).drop(columns="_o")
    for i in range(len(cuales)):
        for c in ("med", "d1", "d9", "n", "clave"):
            if f"{c}_{i}" not in df:
                df[f"{c}_{i}"] = np.nan
    return df


def agrupar(dists, clave, max_tramos=11):
    """Varias distribuciones en los mismos tramos, con colas abiertas (≤ / ≥). Devuelve (etiquetas, [pct por encuesta])."""
    dec = decimales(clave)
    vals = np.concatenate([np.repeat([d["valor"] for d in ds], [d["k"] for d in ds]) for ds in dists if ds])
    unidad = paso(clave)
    p_lo, p_hi = np.percentile(vals, 4), np.percentile(vals, 96)
    distintos = np.unique(np.round(vals, 6))
    if len(distintos) and round((distintos[-1] - distintos[0]) / unidad) + 1 <= max_tramos:
        p_lo, p_hi = distintos[0], distintos[-1]
    for mult in (1, 2, 4, 5, 10, 20, 40, 100):
        s = unidad * mult
        lo, hi = np.floor(p_lo / s + 1e-6) * s, np.ceil(p_hi / s - 1e-6) * s
        if round((hi - lo) / s) + 1 <= max_tramos:
            break
    centros = np.round(np.arange(lo, hi + s / 2, s), 6)
    out, bajo, alto = [], False, False
    for ds in dists:
        if not ds:
            out.append(None)
            continue
        k = np.zeros(len(centros))
        for d in ds:
            i = int(np.floor((d["valor"] - lo) / s + 0.5 + 1e-6))
            bajo, alto = bajo or d["valor"] < lo - 1e-6, alto or d["valor"] > hi + 1e-6
            k[int(np.clip(i, 0, len(centros) - 1))] += d["k"]
        out.append(100 * k / k.sum())
    et = [f"{c:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".") for c in centros]
    if bajo:
        et[0] = "≤" + et[0]
    if alto:
        et[-1] = "≥" + et[-1]
    return et, out


def revisar(enc, cuales):
    """Avisos de calidad de las planillas usadas: columnas repetidas y N distinto entre hojas."""
    avisos = []
    for e in cuales:
        a, b = enc.dist(e, "tc_7"), enc.dist(e, "tc_28")
        if a and [(x["valor"], x["k"]) for x in a] == [(x["valor"], x["k"]) for x in b]:
            avisos.append((e, "tc", f"En la planilla {e[1]} RPM {nombre_rpm(e[0])} las respuestas a 7 y 28 días son "
                                    "idénticas una a una: parece una columna repetida por el BCCh, así que el dato a "
                                    "28 días hay que tomarlo con cautela."))
        r = enc.resumen(e)
        for c in r.index:
            n = sum(x["k"] for x in enc.dist(e, c))
            if n and n != int(r.at[c, "n"]):
                avisos.append((e, c, f"{e[1]} RPM {nombre_rpm(e[0])}, {c}: la distribución suma {n} respuestas y el "
                                     f"resumen informa {int(r.at[c, 'n'])}."))
    return avisos


# ─────────────────────────────────────────────────────────────────────────────
# TPM EFECTIVA (BDE, web pública: no requiere usuario de la API)
# ─────────────────────────────────────────────────────────────────────────────

def leer_tpm():
    if not ARCHIVO_TPM.exists():
        return pd.Series(dtype=float)
    return pd.read_csv(ARCHIVO_TPM, index_col=0, parse_dates=True).iloc[:, 0].dropna().sort_index()


def guardar_tpm(nuevo):
    s = leer_tpm()
    s = pd.concat([s[~s.index.isin(nuevo.index)], nuevo]).sort_index()
    ARCHIVO_TPM.parent.mkdir(parents=True, exist_ok=True)
    s.rename("TPM").to_csv(ARCHIVO_TPM, index_label="fecha")
    return s


def _bajar_tpm(anios):
    from playwright.sync_api import sync_playwright
    meses = {m[:3]: i + 1 for i, m in enumerate(MESES)}
    datos = {}
    with sync_playwright() as p:
        nav = _abrir_navegador(p)
        pag = nav.new_context(user_agent=UA).new_page()
        for anio in anios:
            pag.goto(URL_TPM.format(anio=anio), wait_until="networkidle", timeout=90_000)
            t = pd.read_html(io.StringIO(pag.content()), decimal=",", thousands=".")[0]
            fila = t[t.iloc[:, 1].astype(str).str.contains("política monetaria", case=False)].iloc[0]
            for k, v in fila.iloc[2:].items():
                m = re.match(r"^(\d{2})\.([A-Za-z]{3})\.(\d{4})$", str(k))
                if m and pd.notna(v):
                    datos[pd.Timestamp(int(m.group(3)), meses[m.group(2).lower()], int(m.group(1)))] = float(v)
        nav.close()
    return pd.Series(datos, dtype=float).sort_index()


def actualizar_tpm():
    """Completa Inputs/tpm_efectiva.csv con la web del BDE. Lanza excepción si no hay internet."""
    from concurrent.futures import ThreadPoolExecutor
    s, hoy = leer_tpm(), pd.Timestamp.today().normalize()
    if len(s) and s.index.max() >= hoy - pd.Timedelta(days=1):
        return s
    desde = s.index.max().year if len(s) else 2009
    with ThreadPoolExecutor(max_workers=1) as hilo:
        nuevo = hilo.submit(_bajar_tpm, list(range(desde, hoy.year + 1))).result()
    return guardar_tpm(nuevo) if len(nuevo) else s


def decision(tpm, fecha_rpm):
    """(TPM antes, TPM después) de una reunión; None si aún no hay dato posterior. El BDE cambia la TPM el día de
    la reunión o el siguiente hábil."""
    if fecha_rpm is None or not len(tpm):
        return None
    f = pd.Timestamp(fecha_rpm)
    antes, desp = tpm[tpm.index < f - pd.Timedelta(days=2)], tpm[tpm.index > f]
    if not len(antes) or not len(desp):
        return None
    return float(antes.iloc[-1]), float(desp.iloc[: 2].iloc[-1])


if __name__ == "__main__":
    t0 = time.time()
    n = actualizar_historia(forzar=True)
    e = Encuestas()
    print(f"{n} planillas leídas en {time.time() - t0:.0f}s; {len(e.pares())} RPM con Pre y Post; última {e.orden[-1]}")
