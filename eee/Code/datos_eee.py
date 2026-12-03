# -*- coding: utf-8 -*-
r"""
Datos de la Encuesta de Expectativas Económicas (EEE) del Banco Central de Chile
================================================================================
- Descarga desde bcentral.cl las planillas "Datos mensuales <mes> <año>" (mes de la encuesta y
  mes anterior) y la "Evolución histórica" del mes (Inputs/raw/).
- Lee la hoja Resumen (mediana, decil 1, decil 9 y N de las 43 preguntas).
- Lee las distribuciones de respuestas: el BCCh solo las publica como imágenes (hojas Graf1 a
  Graf43), así que se leen con OCR (rapidocr) y se validan con las barras detectadas por color
  (cada % debe calzar con k/N y la distribución debe sumar 100%). El resultado queda en
  Inputs/distribuciones_<AAAA-MM>.json, así que el OCR corre una sola vez por mes.

Requisitos (una vez):  python -m pip install pandas openpyxl pillow numpy playwright rapidocr_onnxruntime
"""
import json
import re
import time
import unicodedata
import urllib.parse
import warnings
import zipfile
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd

CODE = Path(__file__).resolve().parent
BASE = CODE.parent
INPUTS = BASE / "Inputs"
RAW = INPUTS / "raw"

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]
URL_EEE = "https://www.bcentral.cl/encuestas-economicas/resultados-anteriores-eee"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/141.0.0.0 Safari/537.36")


def _sin_tildes(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def nombre_mes(periodo):
    return f"{MESES[periodo.month - 1]} {periodo.year}"


def archivo_datos(periodo):
    return RAW / f"Datos mensuales {nombre_mes(periodo)}.xlsx"


def archivo_evolucion(periodo):
    return RAW / f"Evolucion historica {nombre_mes(periodo)}.xlsx"


# ─────────────────────────────────────────────────────────────────────────────
# DESCARGA (Chromium vía Playwright: el sitio del BCCh bloquea descargas directas)
# ─────────────────────────────────────────────────────────────────────────────

def _clasificar(href):
    """(tipo, periodo) de un link de la página de resultados anteriores, o None."""
    partes = urllib.parse.urlparse(href).path.split("/")
    n = _sin_tildes(urllib.parse.unquote_plus("/".join(partes[2:]))).lower()
    for tipo, pat in (("datos", r"datos[ _+-]mensuales"), ("evolucion", r"evolucion[ _+-]historica")):
        m = re.search(pat + r"[ _+-](" + "|".join(MESES) + r")[ _+-](\d{4})", n)
        if m:
            return tipo, pd.Period(year=int(m.group(2)), month=MESES.index(m.group(1)) + 1, freq="M")
    m = re.search(r"/(resultado|evolucion)_?(\d{2})(\d{4})\.xlsx?", n)   # resultado_012025.xlsx
    if m:
        tipo = "datos" if m.group(1) == "resultado" else "evolucion"
        return tipo, pd.Period(year=int(m.group(3)), month=int(m.group(2)), freq="M")
    return None


def _abrir_navegador(p):
    import os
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


def descargar(periodo=None, meses_historia=0):
    """Baja (si faltan) los Datos mensuales del mes y del mes anterior y la Evolución histórica.

    periodo=None usa la última encuesta publicada. Devuelve el periodo de la encuesta.
    Corre en un hilo aparte porque la API síncrona de Playwright no funciona dentro del loop de
    asyncio de Spyder/Jupyter.
    """
    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=1) as hilo:
        return hilo.submit(_descargar, periodo, meses_historia).result()


def _descargar(periodo, meses_historia=0):
    from playwright.sync_api import sync_playwright
    RAW.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as p:
        nav = _abrir_navegador(p)
        page = nav.new_context(accept_downloads=True, user_agent=UA).new_page()
        page.goto(URL_EEE, wait_until="networkidle", timeout=90_000)
        links = {}
        for h in page.eval_on_selector_all("a[href*='/documents/']", "els => els.map(e => e.href)"):
            c = _clasificar(h)
            if c and c not in links:
                links[c] = h
        if periodo is None:
            periodo = max(per for tipo, per in links if tipo == "datos")
        pedidos = [(("datos", periodo), archivo_datos(periodo)),
                   (("datos", periodo - 1), archivo_datos(periodo - 1)),
                   (("evolucion", periodo), archivo_evolucion(periodo))]
        pedidos += [(("datos", periodo - i), archivo_datos(periodo - i)) for i in range(2, meses_historia)]
        for clave, destino in pedidos:
            if destino.exists():
                continue
            if clave not in links:
                print(f"  aviso: no está en la página: {destino.name}")
                continue
            with page.expect_download(timeout=60_000) as d:
                page.evaluate("""(u) => { const a = document.createElement('a'); a.href = u;
                    a.download = ''; document.body.appendChild(a); a.click(); a.remove(); }""", links[clave])
            d.value.save_as(destino)
            if destino.stat().st_size < 10_000:   # página de bloqueo, no un Excel
                destino.unlink()
                print(f"  bloqueado: {destino.name}")
            else:
                print(f"  ok: {destino.name}")
            time.sleep(1.0)
        nav.close()
    return periodo


def ultimo_periodo_local():
    pers = []
    for f in RAW.glob("Datos mensuales *.xlsx"):
        m = re.search(r"(" + "|".join(MESES) + r") (\d{4})", f.stem)
        if m:
            pers.append(pd.Period(year=int(m.group(2)), month=MESES.index(m.group(1)) + 1, freq="M"))
    return max(pers) if pers else None


# ─────────────────────────────────────────────────────────────────────────────
# HOJA RESUMEN
# ─────────────────────────────────────────────────────────────────────────────

def _limpia(s):
    return re.sub(r"\s+", " ", str(s).replace("\xa0", " ")).strip()


def leer_resumen(path):
    """DataFrame con una fila por pregunta: seccion, num, variable, mediana, d1, d9, n, graf."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        df = pd.read_excel(path, sheet_name=0, header=None, engine="openpyxl")
    filas, seccion, num = [], None, None
    meta = {}
    for _, fila in df.iterrows():
        celdas = [c for c in fila if not (isinstance(c, float) and np.isnan(c))]
        if not celdas:
            continue
        txt = _limpia(celdas[0])
        if len(celdas) == 1:
            m = re.match(r"^(\d{2})\.\s*(.*)$", txt)
            if m:
                num, seccion = int(m.group(1)), m.group(2)
            elif txt.lower().startswith("enviada"):
                meta["enviada"] = txt.split(":", 1)[1].strip()
            elif txt.lower().startswith("plazo"):
                meta["recepcion"] = txt.split(":", 1)[1].strip()
            continue
        nums = [c for c in celdas[1:] if isinstance(c, (int, float))]
        graf = next((c for c in celdas if isinstance(c, str) and re.match(r"^Graf\d+$", c)), None)
        if seccion and len(nums) >= 4 and graf:
            filas.append({"num": num, "seccion": seccion, "variable": txt, "mediana": float(nums[0]),
                          "d1": float(nums[1]), "d9": float(nums[2]), "n": int(nums[3]), "graf": graf})
    res = pd.DataFrame(filas)
    res.attrs.update(meta)
    return res


# ─────────────────────────────────────────────────────────────────────────────
# DISTRIBUCIONES (imágenes Graf1..Graf43 -> OCR)
# ─────────────────────────────────────────────────────────────────────────────

def imagenes_graf(path):
    """{'Graf1': bytes PNG, ...} siguiendo hoja -> dibujo -> imagen dentro del xlsx."""
    z = zipfile.ZipFile(path)

    def rels(p):
        d = {}
        try:
            xml = z.read(p).decode("utf8")
        except KeyError:
            return d
        for m in re.finditer(r'<Relationship [^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', xml):
            d[m.group(1)] = m.group(2)
        for m in re.finditer(r'<Relationship [^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', xml):
            d[m.group(2)] = m.group(1)
        return d

    wb = z.read("xl/workbook.xml").decode("utf8")
    wrels = rels("xl/_rels/workbook.xml.rels")
    out = {}
    for m in re.finditer(r'<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wb):
        nombre, rid = m.group(1), m.group(2)
        if not re.match(r"^Graf\d+$", nombre):
            continue
        hoja = "xl/" + wrels[rid].lstrip("/").replace("xl/", "")
        hrels = rels(hoja.replace("worksheets/", "worksheets/_rels/") + ".rels")
        dib = next((t for t in hrels.values() if "drawing" in t), None)
        if not dib:
            continue
        dib = "xl/drawings/" + Path(dib).name
        drels = rels(dib.replace("drawings/", "drawings/_rels/") + ".rels")
        img = next((t for t in drels.values() if "media" in t), None)
        if img:
            out[nombre] = z.read("xl/media/" + Path(img).name)
    return out


_OCR = None


def _ocr():
    global _OCR
    if _OCR is None:
        from rapidocr_onnxruntime import RapidOCR
        _OCR = RapidOCR()
    return _OCR


_AVISO_OCR = False


def _hay_ocr():
    """¿Está rapidocr? Si no, las distribuciones se leen sin OCR (altura de barras + plantillas de glifos)."""
    global _AVISO_OCR
    try:
        _ocr()
        return True
    except ImportError:
        if not _AVISO_OCR:
            print("  (sin rapidocr_onnxruntime: distribuciones leídas por altura de barras y plantillas de glifos)")
            _AVISO_OCR = True
        return False


def _ocr_textos(img):
    """[(texto, x_centro, y_centro)] de una imagen (array RGB)."""
    res, _ = _ocr()(img)
    out = []
    for caja, texto, _conf in res or []:
        xs, ys = [p[0] for p in caja], [p[1] for p in caja]
        out.append((texto.strip(), (min(xs) + max(xs)) / 2, (min(ys) + max(ys)) / 2, min(xs), max(xs)))
    return out


def _barras(a):
    """Barras de la distribución detectadas por su color (dorado SAS): [(x0, x1, y_top, y_base)]."""
    r, g, b = a[..., 0], a[..., 1], a[..., 2]
    mask = (abs(r - 186) < 14) & (abs(g - 161) < 14) & (abs(b - 87) < 18)
    cols = mask.sum(axis=0) > 0
    barras, x = [], 0
    while x < len(cols):
        if cols[x]:
            x0 = x
            while x < len(cols) and cols[x]:
                x += 1
            if x - x0 > 15:
                sub = mask[:, x0:x]
                ys = np.where(sub.any(axis=1))[0]
                barras.append((x0, x - 1, int(ys.min()), int(ys.max())))
        x += 1
    return barras


def _num(s):
    s = s.replace(",", ".").replace(" ", "")
    m = re.search(r"-?\d+(\.\d+)?", s)
    return float(m.group(0)) if m else None


def _parse_etiqueta(t):
    """'x<=0,2' -> ('<=', 0.2); 'x=>3,2' -> ('>=', 3.2); '3,1' -> ('=', 3.1)."""
    t = t.replace(" ", "").replace("≤", "<=").replace("≥", ">=")
    v = _num(t)
    if v is None:
        return None
    if "<" in t:
        return "<=", v
    if ">" in t:
        return ">=", v
    return "=", v


def _fmt_etiqueta(op, v):
    s = f"{v:g}".replace(".", ",")
    return {"<=": "≤", ">=": "≥"}.get(op, "") + s


GLIFOS = INPUTS / "glifos_eee.npz"     # plantillas de caracteres del eje X (se amplían solas)
_ANCHO_GLIFO = 14
_CARACTERES = set("0123456789,-x<=>")


def _glifos(gris, base, xa, xb):
    """Glifos (columnas oscuras contiguas) del rótulo del eje X entre xa y xb: [(x0, vector)]."""
    from scipy import ndimage
    xa = max(xa, 0)
    franja = gris[base + 10: base + 34, xa: xb]   # bajo las marcas del eje y el rótulo "0%"
    etiquetas, n = ndimage.label(franja < 160, structure=np.ones((3, 3)))   # componentes (8-vecinos)
    if not n:
        return []
    # una componente por carácter, salvo "=" (dos trazos): se juntan las que se solapan en x
    rangos = sorted((sl[1].start, sl[1].stop, [i + 1])
                    for i, sl in enumerate(ndimage.find_objects(etiquetas)))
    grupos = [list(rangos[0])]
    for a, b, ids in rangos[1:]:
        if a < grupos[-1][1]:
            grupos[-1][1] = max(grupos[-1][1], b)
            grupos[-1][2] += ids
        else:
            grupos.append([a, b, ids])
    out = []
    for a, b, ids in grupos:
        g = np.where(np.isin(etiquetas[:, a:b], ids), (255 - franja[:, a:b]) / 255.0, 0)
        v = np.zeros((franja.shape[0], _ANCHO_GLIFO))
        v[:, :min(g.shape[1], _ANCHO_GLIFO)] = g[:, :_ANCHO_GLIFO]
        out.append((xa + a, v.ravel()))
    return out


def _texto_ocr_rotulo(t):
    """Normaliza el texto OCR de un rótulo ('x<=0,6', 'x=>1,2', '3,1') o None si no es confiable."""
    t = t.replace(" ", "").replace(".", ",").lower()
    return t if set(t) <= _CARACTERES and _parse_etiqueta(t) else None


def _analizar_imagen(png, con_ocr=True):
    """Barras, % y glifos del eje X de un gráfico. Sin OCR (con_ocr=False) el % queda en None y se calcula
    después desde la altura de las barras (parten de 0% y suman 100%)."""
    from PIL import Image
    im = Image.open(BytesIO(png)).convert("RGB")
    a = np.asarray(im).astype(int)
    barras = _barras(a)
    if not barras:
        return None
    base = max(b[3] for b in barras)
    gris = np.asarray(im.convert("L")).astype(int)
    textos = _ocr_textos(np.asarray(im)) if con_ocr else []
    # Escala del eje Y a partir de sus rótulos (0%, 20%, 40%...): y = c + s * pct
    ticks = [(_num(t), yc) for t, xc, yc, *_ in textos
             if xc < barras[0][0] and re.fullmatch(r"\d+%", t.replace(" ", ""))]
    pct_alto = None
    if len(ticks) >= 2:
        s, c = np.polyfit([v for v, _ in ticks], [y for _, y in ticks], 1)
        if s < 0:
            pct_alto = lambda top: max((top - c) / s, 0)  # noqa: E731
    filas = []
    for i, (x0, x1, top, _) in enumerate(barras):
        # % sobre la barra: el número con % más cercano por encima de su borde superior
        cand = [(top - yc, _num(t)) for t, xc, yc, *_ in textos
                if re.fullmatch(r"\d+([.,]\d)?%", t.replace(" ", "")) and x0 - 10 <= xc <= x1 + 10
                and top - 40 < yc < top + 2]
        pct = min(cand)[1] if cand else None
        if pct_alto and (pct is None or abs(pct - pct_alto(top)) > 3):   # OCR ausente o mal leído
            pct = pct_alto(top)
        # rótulo del eje X: glifos entre los puntos medios con las barras vecinas
        xa = (barras[i - 1][1] + x0) // 2 if i else x0 - 30
        xb = (x1 + barras[i + 1][0]) // 2 if i + 1 < len(barras) else x1 + 30
        glifos = _glifos(gris, base, xa, xb)
        ocr = next((_texto_ocr_rotulo(t) for t, xc, yc, *_ in textos
                    if yc > base + 3 and xa <= xc <= xb and _texto_ocr_rotulo(t)), None)
        filas.append({"pct": pct, "alto": base - top + 1, "glifos": glifos, "ocr": ocr})
    return filas


def _cargar_plantillas():
    if GLIFOS.exists():
        z = np.load(GLIFOS)
        return list(z["chars"]), list(z["vecs"])
    return [], []


def _guardar_plantillas(chars, vecs):
    GLIFOS.parent.mkdir(parents=True, exist_ok=True)
    np.savez_compressed(GLIFOS, chars=np.array(chars), vecs=np.array(vecs))


def _aprender(analisis, chars, vecs):
    """Agrega plantillas con los rótulos que el OCR leyó con tantos caracteres como glifos."""
    for filas in analisis:
        for f in filas or []:
            if f["ocr"] and len(f["ocr"]) == len(f["glifos"]):
                for ch, (_, v) in zip(f["ocr"], f["glifos"]):
                    if not vecs or min(np.abs(np.array(vecs)[np.array(chars) == ch] - v).sum()
                                       if ch in chars else np.inf, np.inf) > 1.0:
                        chars.append(ch)
                        vecs.append(v)
    return chars, vecs


def _leer_glifos(glifos, chars, vecs):
    if not glifos or not vecs:
        return None
    m = np.array(vecs)
    texto = ""
    for _, v in glifos:
        d = ((m - v) ** 2).sum(axis=1)
        texto += chars[int(d.argmin())]
    return texto


_BORDE_PX = 2


def _k_por_altura(filas, n):
    """Respuestas por tramo desde la altura de las barras: % = altura / suma de alturas; se reparte N por
    restos mayores para que la suma sea exactamente N."""
    # el relleno detectado no incluye el borde de la barra: +2 px (calibrado contra el OCR: 92 de 92 gráficos
    # iguales con cualquier valor entre 1 y 4 px)
    altos = np.array([max(f.get("alto", 0), 0) + _BORDE_PX for f in filas], dtype=float)
    if altos.sum() <= 0 or not n:
        return [0] * len(filas)
    exacto = altos / altos.sum() * n
    k = np.floor(exacto).astype(int)
    for i in np.argsort(-(exacto - k))[: n - k.sum()]:
        k[i] += 1
    return [int(x) for x in k]


def _armar_distribucion(filas, n, chars, vecs):
    out = []
    k_alto = _k_por_altura(filas, n) if any(f["pct"] is None for f in filas) else None
    for i, f in enumerate(filas):
        texto = _leer_glifos(f["glifos"], chars, vecs) or f["ocr"]
        pe = _parse_etiqueta(texto) if texto else None
        k = k_alto[i] if k_alto else int(round((f["pct"] or 0) * n / 100))
        out.append({"op": pe[0] if pe else None, "valor": pe[1] if pe else None, "k": k,
                    "pct": round(100 * k / n, 1) if n else round(f["pct"] or 0, 1)})
    for o in out:
        o["etiqueta"] = _fmt_etiqueta(o["op"], o["valor"]) if o["valor"] is not None else "?"
    return out


def _validar(dist, fila, periodo, graf):
    avisos = []
    tot = sum(d["k"] for d in dist)
    if tot != fila["n"]:
        avisos.append(f"suma {tot} respuestas y N = {fila['n']}")
    vals = [d["valor"] for d in dist]
    if None in vals or any(b <= a for a, b in zip(vals, vals[1:])):
        avisos.append(f"rótulos no crecientes {[d['etiqueta'] for d in dist]}")
    else:   # la mediana publicada debe caer en el tramo donde la acumulada cruza 50%
        acum, med = 0, None
        for d in dist:
            acum += d["k"]
            if acum >= tot / 2:
                med = d
                break
        ok = (med["op"] == "=" and abs(med["valor"] - fila["mediana"]) < 1e-6) or \
             (med["op"] == "<=" and fila["mediana"] <= med["valor"] + 1e-6) or \
             (med["op"] == ">=" and fila["mediana"] >= med["valor"] - 1e-6)
        if not ok and abs(acum - tot / 2) > 0.5:
            avisos.append(f"mediana {fila['mediana']} fuera del tramo {med['etiqueta']}")
    for a in avisos:
        print(f"  aviso {periodo} {graf}: {a}")
    return not avisos


def distribuciones(periodo, solo=None, forzar=False):
    """{'Graf1': [{'etiqueta','op','valor','k','pct'}, ...], ...} del mes.

    solo: lista de gráficos a leer (por defecto, todos). Caché por gráfico en
    Inputs/distribuciones_<AAAA-MM>.json: el OCR corre una sola vez por gráfico.
    """
    cache = INPUTS / f"distribuciones_{periodo}.json"
    hecho = {} if forzar or not cache.exists() else json.loads(cache.read_text(encoding="utf8"))
    path = archivo_datos(periodo)
    if not path.exists():
        return hecho
    res = leer_resumen(path).set_index("graf")
    pedidos = [g for g in (solo or res.index) if g in res.index]
    faltan = [g for g in pedidos if g not in hecho]
    if faltan:
        con_ocr = _hay_ocr()
        chars, vecs = _cargar_plantillas()
        if not con_ocr and not chars:
            print("  aviso: sin rapidocr_onnxruntime ni plantillas (Inputs/glifos_eee.npz): la minuta sale sin "
                  "distribuciones.")
            return hecho
        imgs = imagenes_graf(path)
        analisis = {g: _analizar_imagen(imgs[g], con_ocr) for g in faltan if g in imgs}
        if con_ocr:
            chars, vecs = _aprender(analisis.values(), chars, vecs)
            _guardar_plantillas(chars, vecs)
        malos = 0
        for g, filas in analisis.items():
            if filas:
                hecho[g] = _armar_distribucion(filas, int(res.at[g, "n"]), chars, vecs)
                malos += not _validar(hecho[g], res.loc[g], periodo, g)
        cache.write_text(json.dumps(hecho, ensure_ascii=False, indent=1), encoding="utf8")
        print(f"  distribuciones {periodo}: {len(analisis)} gráficos leídos"
              f" ({'OCR' if con_ocr else 'altura de barras y plantillas, sin OCR'})"
              f" ({malos} con avisos) -> {cache.name}")
    return {g: hecho[g] for g in pedidos if g in hecho}


def graf_de(resumen, num, patron):
    """Nombre del gráfico (GrafN) de la pregunta de la sección num cuya etiqueta calza con patron."""
    f = resumen[(resumen["num"] == num) & resumen["variable"].str.contains(patron, case=False, regex=True)]
    return f["graf"].iloc[0] if len(f) else None


def prob_umbral(dist, op, t):
    """% de respuestas con valor (op) t, con op en '>', '>=', '<', '<=', '='. None si un tramo
    abierto de la distribución cruza el umbral (no se puede saber)."""
    if not dist:
        return None
    tot = sum(d["k"] for d in dist)
    k = 0
    for d in dist:
        v, o = d["valor"], d["op"]
        if v is None:
            return None
        lo, hi = (-np.inf, v) if o == "<=" else (v, np.inf) if o == ">=" else (v, v)
        cumple = {">": lambda x: x > t + 1e-9, ">=": lambda x: x >= t - 1e-9,
                  "<": lambda x: x < t - 1e-9, "<=": lambda x: x <= t + 1e-9,
                  "=": lambda x: abs(x - t) < 1e-9}[op]
        a, b = cumple(lo), cumple(hi)
        if a and b:
            k += d["k"]
        elif a != b:
            return None
    return 100 * k / tot if tot else None


# ─────────────────────────────────────────────────────────────────────────────
# EVOLUCIÓN HISTÓRICA (medianas mensuales desde 2007)
# ─────────────────────────────────────────────────────────────────────────────

def leer_evolucion(path):
    """DataFrame índice (num, variable) x columnas Period mensual con las medianas."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        df = pd.read_excel(path, sheet_name=0, header=None, engine="openpyxl")
    fila_meses = next(i for i in range(10) if any(isinstance(c, str) and re.match(r"^[A-Za-zé]+\d{4}$", c)
                                                     for c in df.iloc[i]))
    cols = {}
    for j, c in enumerate(df.iloc[fila_meses]):
        m = re.match(r"^([A-Za-zé]+)(\d{4})$", str(c))
        if m and _sin_tildes(m.group(1)).lower() in MESES:
            cols[j] = pd.Period(year=int(m.group(2)), month=MESES.index(_sin_tildes(m.group(1)).lower()) + 1,
                                freq="M")
    filas, num = {}, None
    for i in range(fila_meses + 1, len(df)):
        etiqueta = next((c for c in df.iloc[i, :3] if isinstance(c, str)), None)
        if etiqueta is None:
            continue
        etiqueta = _limpia(etiqueta)
        m = re.match(r"^(\d{2})\.", etiqueta)
        if m:
            num = int(m.group(1))
            continue
        if num is None:
            continue
        vals = {per: pd.to_numeric(df.iat[i, j], errors="coerce") for j, per in cols.items()}
        filas[(num, etiqueta)] = vals
    return pd.DataFrame(filas).T


def evolucion_desde_planillas(periodo, meses=36):
    """Como leer_evolucion, pero con las medianas de las planillas "Datos mensuales" que haya en Inputs/raw
    (cuando falta la planilla de Evolución histórica). None si no hay ninguna."""
    datos = {}
    for i in range(meses):
        per = periodo - i
        if archivo_datos(per).exists():
            res = leer_resumen(archivo_datos(per))
            datos[per] = {(int(n), v): m for n, v, m in zip(res["num"], res["variable"], res["mediana"])}
    if not datos:
        return None
    return pd.DataFrame(datos)[sorted(datos)]

