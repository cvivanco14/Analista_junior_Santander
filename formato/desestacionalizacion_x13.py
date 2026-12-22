# -*- coding: utf-8 -*-
r"""Desestacionalización común de la Gerencia de Estudios: X-13ARIMA-SEATS con calendario chileno.

Vive junto a formato_graficos.py (formato/ en el repositorio; en SharePoint
...\General\00_Administrativos\Manual de Estilo). Toda minuta que desestacionalice usa este módulo en vez de
tener su propio código.

Calendario: Calendario_Chile.xlsx, en esta misma carpeta (lo crea el módulo; se amplía solo si faltan años):
  - Calendario: una fila por mes ("AAAA MM"), con
      lun..dom        días de cada tipo en el mes,
      lun_f..sab_f    feriados que caen en cada día (de lunes a sábado),
      dias_hab        días hábiles = lunes a viernes - feriados de lunes a viernes,
      d_sept          1 en septiembre si hay un feriado de Fiestas Patrias adicional al 18 y 19 (17 o 20),
      d_esc           columna manual (0 por defecto): la escribes tú y se respeta al ampliar el calendario,
      s_santa         proporción de los 8 días previos al Domingo de Pascua que cae en el mes.
    Los conteos son fórmulas sobre la hoja Feriados: si agregas un feriado, Excel los recalcula; Python hace la
    misma cuenta desde la hoja Feriados.
  - Feriados: fecha, día y nombre (feriados legales de Chile, paquete `holidays`; puedes agregar filas).

Uso:
    import desestacionalizacion_x13 as dx
    sa, metodo = dx.desestacionalizar(serie)                          # mensual (DatetimeIndex o PeriodIndex)
    sa, metodo = dx.desestacionalizar(serie, trimestre_movil=True)    # ENE: trimestre móvil fechado en su último mes
    df_sa, metodos = dx.desestacionalizar_df(df, ...)                 # varias columnas, en paralelo

Regresores (variables=..., por defecto dias_hab, s_santa, d_sept y d_esc): cada uno menos su promedio del mismo mes
calendario (no compiten con la estacionalidad); en trimestre móvil, suma de los 3 meses. Los que no varían se
omiten. Especificación: transformación (auto/log/none), ARIMA automático (automdl, máx. (2,1)(1,1)), outliers
AO/LS/TC, aictest de los regresores y tabla d11. Si X-13 no converge se prueba con menos (ver INTENTOS).

X-13: variable X13PATH, una carpeta X13\ (x13as.exe o x13as_html.exe) dentro de las carpetas que se pasen en
`carpetas_x13`, junto a este módulo o el paquete x13binary (una vez: python -m pip install x13binary).
"""
import datetime as dt
import os
import subprocess
import tempfile
from pathlib import Path

import numpy as np
import pandas as pd

VERSION = "2026-12-22"
CARPETA = Path(__file__).resolve().parent
CALENDARIO = CARPETA / "Calendario_Chile.xlsx"
ANIO_INICIO, ANIO_FIN = 2000, 2028
DIAS = ["lun", "mar", "mie", "jue", "vie", "sab", "dom"]
DIAS_SEMANA_SANTA = 8
VARIABLES = ("dias_hab", "s_santa", "d_sept", "d_esc")
TIPO_X13 = {"dias_hab": "td", "s_santa": "holiday", "d_sept": "holiday", "d_esc": "holiday"}
# intentos de más a menos completo: (con regresores, outliers)
INTENTOS = ((True, "completo"), (False, "completo"), (False, "sin"))
OUTLIERS = {"completo": "outlier{ types=(ao ls tc) }", "ao": "outlier{ types=(ao) method=addone }", "sin": ""}


# ─────────────────────────────────────────────────────────────── X-13
def buscar_x13(carpetas_x13=()):
    """Ruta del ejecutable de X-13 o None."""
    if os.environ.get("X13PATH") and Path(os.environ["X13PATH"]).is_file():
        return os.environ["X13PATH"]
    for c in [*map(Path, carpetas_x13), CARPETA]:
        for nombre in ("x13as.exe", "x13as_html.exe", "x13as", "x13as_html"):
            if (c / "X13" / nombre).is_file():
                return str(c / "X13" / nombre)
    try:
        import x13binary
        return x13binary.find_x13_bin()
    except (ImportError, FileNotFoundError):
        return None


# ─────────────────────────────────────────────────────────────── feriados
def pascua(anio):
    """Domingo de Pascua (algoritmo de Meeus/Butcher)."""
    a, b, c = anio % 19, anio // 100, anio % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l_ = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l_) // 451
    return dt.date(anio, (h + l_ - 7 * m + 114) // 31, (h + l_ - 7 * m + 114) % 31 + 1)


def feriados_ley(anio):
    """{fecha: nombre} de los feriados legales de Chile (paquete holidays; si no está, tabla sin traslados)."""
    try:
        import holidays
        return dict(holidays.country_holidays("CL", years=anio, language="es").items())
    except Exception:  # noqa: BLE001
        fijos = {(1, 1): "Año Nuevo", (5, 1): "Día Nacional del Trabajo", (5, 21): "Día de las Glorias Navales",
                 (6, 29): "San Pedro y San Pablo", (7, 16): "Virgen del Carmen", (8, 15): "Asunción de la Virgen",
                 (9, 18): "Día de la Independencia", (9, 19): "Día de las Glorias del Ejército",
                 (10, 12): "Día del Encuentro de dos Mundos", (11, 1): "Día de Todos los Santos",
                 (12, 8): "La Inmaculada Concepción", (12, 25): "Navidad"}
        f = {dt.date(anio, m, d): n for (m, d), n in fijos.items()}
        if anio >= 2008:
            f[dt.date(anio, 10, 31)] = "Día de las Iglesias Evangélicas"
        if anio >= 2021:
            f[dt.date(anio, 6, 21 if anio % 4 else 20)] = "Día Nacional de los Pueblos Indígenas"
        f[pascua(anio) - dt.timedelta(days=2)] = "Viernes Santo"
        f[pascua(anio) - dt.timedelta(days=1)] = "Sábado Santo"
        return f


# ─────────────────────────────────────────────────────────────── calendario
def tabla_calendario(feriados, anio_ini=ANIO_INICIO, anio_fin=ANIO_FIN, d_esc=None):
    """DataFrame mensual (índice = primer día del mes) con las columnas de la hoja Calendario."""
    d_esc = d_esc or {}
    filas = []
    for p in pd.period_range(f"{anio_ini}-01", f"{anio_fin}-12", freq="M"):
        dias = [d.date() for d in pd.date_range(p.start_time, p.end_time.normalize(), freq="D")]
        fila = {"mes": f"{p.year} {p.month:02d}"}
        for k, nombre in enumerate(DIAS):
            fila[nombre] = sum(1 for d in dias if d.weekday() == k)
        for k, nombre in enumerate(DIAS[:6]):
            fila[f"{nombre}_f"] = sum(1 for d in dias if d.weekday() == k and d in feriados)
        fila["dias_hab"] = sum(fila[n] for n in DIAS[:5]) - sum(fila[f"{n}_f"] for n in DIAS[:5])
        extra = [d for d in dias if p.month == 9 and d in feriados and d.day not in (18, 19) and d.weekday() < 5]
        fila["d_sept"] = int(bool(extra))
        fila["d_esc"] = d_esc.get(fila["mes"], 0)
        previos = [pascua(p.year) - dt.timedelta(days=k) for k in range(1, DIAS_SEMANA_SANTA + 1)]
        fila["s_santa"] = sum(1 for d in previos if d.month == p.month) / DIAS_SEMANA_SANTA
        filas.append(fila)
    df = pd.DataFrame(filas)
    df.index = pd.to_datetime(df["mes"], format="%Y %m")
    return df


def _leer_excel(ruta):
    """(feriados {fecha: nombre}, d_esc {"AAAA MM": valor}) del Excel existente, o ({}, {})."""
    if not Path(ruta).exists():
        return {}, {}
    fer = pd.read_excel(ruta, sheet_name="Feriados").dropna(subset=["Fecha"])
    feriados = {pd.Timestamp(f).date(): (str(n) if pd.notna(n) else "") for f, n in zip(fer["Fecha"], fer["Feriado"])}
    cal = pd.read_excel(ruta, sheet_name="Calendario", dtype={"mes": str})
    d_esc = {}
    if "d_esc" in cal:
        d_esc = {m: float(v) for m, v in zip(cal["mes"], cal["d_esc"]) if pd.notna(v) and v != 0}
    return feriados, d_esc


def escribir_calendario(feriados, d_esc, ruta=CALENDARIO, anio_ini=ANIO_INICIO, anio_fin=ANIO_FIN):
    """Calendario_Chile.xlsx: hojas Calendario (conteos con fórmulas), Feriados y Léeme."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    rojo = PatternFill("solid", start_color="EC0000")
    tab = tabla_calendario(feriados, anio_ini, anio_fin, d_esc)
    wb = Workbook()
    wc = wb.active
    wc.title = "Calendario"
    wf = wb.create_sheet("Feriados")
    wl = wb.create_sheet("Léeme")

    wf.append(["Fecha", "Día", "Feriado", "mes", "N° día (1=lun)"])
    for i, (f, n) in enumerate(sorted(feriados.items()), start=2):
        wf.append([f, f'=PROPER(TEXT(A{i},"dddd"))', n, f'=YEAR(A{i})&" "&TEXT(MONTH(A{i}),"00")',
                   f"=WEEKDAY(A{i},2)"])
        wf.cell(i, 1).number_format = "dd-mm-yyyy"
    ultima_fer = len(feriados) + 1 + 300                     # 300 filas libres para feriados agregados a mano
    mes_f, dia_f = f"Feriados!$D$2:$D${ultima_fer}", f"Feriados!$E$2:$E${ultima_fer}"

    cols = ["mes"] + DIAS + [f"{d}_f" for d in DIAS[:6]] + ["dias_hab", "d_sept", "d_esc", "s_santa"]
    wc.append(cols)
    for i, (_, r) in enumerate(tab.iterrows(), start=2):
        ini = f'DATE(LEFT($A{i},4),RIGHT($A{i},2),1)'
        fila = [r["mes"]]
        for k in range(1, 8):                                  # lun..dom: días de ese tipo en el mes
            fila.append(f'=SUMPRODUCT(--(WEEKDAY(ROW(INDIRECT({ini}&":"&EOMONTH({ini},0))),2)={k}))')
        for k in range(1, 7):                                  # lun_f..sab_f: feriados en ese día
            fila.append(f'=COUNTIFS({mes_f},$A{i},{dia_f},{k})')
        fila.append(f"=SUM(B{i}:F{i})-SUM(I{i}:M{i})")         # dias_hab
        fila += [int(r["d_sept"]), r["d_esc"], r["s_santa"]]
        wc.append(fila)
        wc.cell(i, 18).number_format = "0.000"

    for ws, anchos in ((wc, [9] + [5] * 7 + [6] * 6 + [9, 8, 7, 8]), (wf, [12, 12, 55, 9, 9])):
        for j, a in enumerate(anchos, start=1):
            ws.column_dimensions[get_column_letter(j)].width = a
        for c in ws[1]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), rojo
            c.alignment = Alignment(horizontal="center")
        ws.freeze_panes = "B2"
    for fila in [["Calendario de Chile para la desestacionalización (desestacionalizacion_x13.py)"], [],
                 ["Calendario: una fila por mes. lun..dom = días de cada tipo; lun_f..sab_f = feriados que caen ese "
                  "día; dias_hab = lunes a viernes menos feriados de lunes a viernes (fórmulas sobre Feriados)."],
                 ["d_sept = 1 en septiembre con un feriado de Fiestas Patrias adicional al 18 y 19 (17 o 20)."],
                 ["d_esc = columna manual (0 por defecto): escríbela tú; se conserva cuando el módulo amplía el "
                  "calendario y entra como regresor si no es toda cero."],
                 ["s_santa = proporción de los 8 días previos al Domingo de Pascua que cae en el mes."],
                 ["Feriados: feriados legales de Chile (paquete holidays de Python). Puedes agregar feriados "
                  "especiales en las filas libres: Excel recalcula el Calendario y Python los usa en la corrida "
                  "siguiente."],
                 [], ["En X-13 cada regresor entra como desvío del promedio de su mes calendario (y, en trimestres "
                      "móviles, como la suma de los 3 meses)."]]:
        wl.append(fila)
    wl["A1"].font = Font(bold=True, size=13, color="EC0000")
    wl.column_dimensions["A"].width = 130
    wb.save(ruta)
    return ruta


def calendario(anio_fin=ANIO_FIN, ruta=CALENDARIO, log=print):
    """Tabla mensual del calendario chileno. Lee Calendario_Chile.xlsx (con tus feriados y d_esc); lo crea o lo
    amplía si faltan años."""
    feriados, d_esc = _leer_excel(ruta)
    anios = {f.year for f in feriados}
    faltan = [a for a in range(ANIO_INICIO, anio_fin + 1) if a not in anios]
    fin = max([anio_fin, *anios])
    if faltan:
        for a in faltan:
            feriados.update({f: n for f, n in feriados_ley(a).items() if f not in feriados})
        try:
            escribir_calendario(feriados, d_esc, ruta, ANIO_INICIO, fin)
            log(f"  ✅ Calendario: {ruta} ({ANIO_INICIO}-{fin})")
        except PermissionError:
            log(f"  ⚠️ No pude guardar {ruta} (está abierto); uso el calendario en memoria.")
    return tabla_calendario(feriados, ANIO_INICIO, fin, d_esc)


def regresores(tabla, variables=VARIABLES, trimestre_movil=False, centrar=None):
    """Regresores mensuales (índice = primer día del mes), cada uno menos su promedio del mismo mes calendario (así
    no compiten con la estacionalidad). centrar=(desde, hasta): tramo en que se calcula ese promedio (por defecto,
    todo el calendario). Ojo: el tramo cambia el nivel de la serie SA; usa siempre el mismo para una serie."""
    df = tabla[list(variables)].astype(float)
    if trimestre_movil:
        df = df.rolling(3).sum().dropna()
    base = df.loc[pd.Timestamp(centrar[0]):pd.Timestamp(centrar[1])] if centrar else df
    medias = base.groupby(base.index.month).mean()
    return df - medias.reindex(df.index.month).set_axis(df.index)


# ─────────────────────────────────────────────────────────────── X-13
def _spec(inicio, reg, transform, outliers, aictest=True):
    spec = [f'series{{ title="serie" start={inicio.year}.{inicio.month:02d} period=12 file="serie.dat" }}',
            f"transform{{ function={transform} }}"]
    if reg is not None:
        tipos = " ".join(TIPO_X13.get(c, "holiday") for c in reg.columns)
        spec.append(f"regression{{ user=({' '.join(reg.columns)}) usertype=({tipos}) "
                    f"start={reg.index[0].year}.{reg.index[0].month:02d} file=\"regresores.dat\""
                    + (" aictest=(user) }" if aictest else " }"))
    spec += ["automdl{ maxorder=(2 1) }", OUTLIERS[outliers], "forecast{ maxlead=12 }", "x11{ save=(d11) }"]
    return "\n".join(x for x in spec if x) + "\n"


def _correr(x13, carpeta, s, reg, transform, outliers, aictest=True):
    (carpeta / "serie.dat").write_text("\n".join(f"{v:.6f}" for v in s.values) + "\n")
    if reg is not None:
        (carpeta / "regresores.dat").write_text(
            "\n".join(" ".join(f"{v:.6f}" for v in fila) for fila in reg.values) + "\n")
    (carpeta / "sa.spc").write_text(_spec(s.index[0], reg, transform, outliers, aictest))
    for f in carpeta.glob("sa.*"):
        if f.suffix != ".spc":
            f.unlink()
    subprocess.run([x13, "sa"], cwd=carpeta, capture_output=True, timeout=180)
    salida = carpeta / "sa.d11"
    if not salida.exists():
        return None
    filas = [ln.split() for ln in salida.read_text().splitlines()[2:] if ln.strip()]
    sa = pd.Series({pd.Timestamp(f"{f[0][:4]}-{f[0][4:6]}-01"): float(f[1]) for f in filas if len(f) == 2})
    sa = sa.reindex(s.index)
    return sa if sa.notna().all() else None


def desestacionalizar(serie, trimestre_movil=False, transform="auto", variables=VARIABLES, x13=None, tabla=None,
                      intentos=INTENTOS, carpeta=None, aictest=True, centrar=None):
    """(serie desestacionalizada con el índice original, descripción del método); (None, motivo) si no se puede.
    serie: mensual (DatetimeIndex o PeriodIndex). trimestre_movil: regresores sumados en 3 meses (ENE).
    centrar: (desde, hasta) del promedio mensual de los regresores (ver regresores()).
    aictest: X-13 deja los regresores solo si mejoran el modelo (False: siempre entran, como en la Minuta IPC)."""
    x13 = x13 or buscar_x13()
    if not x13:
        return None, "sin X-13 (pip install x13binary, carpeta X13\\ o X13PATH)"
    original = serie.dropna()
    if len(original) < 36:
        return None, "sin ajuste (menos de 3 años de datos)"
    pi = isinstance(original.index, pd.PeriodIndex)
    s = original.copy()
    s.index = original.index.to_timestamp() if pi else pd.DatetimeIndex(original.index).to_period("M").to_timestamp()
    if tabla is None:
        tabla = calendario(max(ANIO_FIN, s.index[-1].year + 2), log=lambda *_: None)
    reg = regresores(tabla, variables, trimestre_movil, centrar) if variables else pd.DataFrame()
    reg = reg.loc[s.index[0]: s.index[-1] + pd.DateOffset(months=12)]
    con_tmp = carpeta is None
    tmp = tempfile.TemporaryDirectory() if con_tmp else None
    carpeta = Path(tmp.name) if con_tmp else Path(carpeta)
    try:
        for con_reg, outliers in intentos:
            r = reg.loc[:, reg.std() > 1e-9] if con_reg and not reg.empty else None
            if con_reg and (r is None or r.empty or len(r) < len(s) + 12):
                continue
            try:
                sa = _correr(x13, carpeta, s, r, transform, outliers, aictest)
            except Exception:  # noqa: BLE001
                sa = None
            if sa is not None:
                desc = "X-13 con calendario chileno" if con_reg else "X-13 sin calendario"
                desc += {"completo": "", "ao": " (solo outliers AO)", "sin": " (sin outliers)"}[outliers]
                sa.index = original.index
                return sa, desc
    finally:
        if con_tmp:
            tmp.cleanup()
    return None, "sin ajuste (X-13 no convergió)"


def desestacionalizar_df(df, minimo=36, hilos=None, **kw):
    """Cada columna de df con desestacionalizar(**kw), en paralelo. Devuelve (DataFrame SA, Series con el método).
    Las columnas que no se pueden ajustar quedan con la serie original (el método lo dice)."""
    from concurrent.futures import ThreadPoolExecutor
    kw.setdefault("x13", buscar_x13())
    if not kw["x13"]:
        return None, None
    if kw.get("tabla") is None:
        fin = pd.Timestamp(df.index.max().to_timestamp() if isinstance(df.index, pd.PeriodIndex) else df.index.max())
        kw["tabla"] = calendario(max(ANIO_FIN, fin.year + 2))

    def una(c):
        s = df[c].dropna()
        if len(s) < minimo:
            return c, s, "sin ajuste (pocos datos)"
        sa, m = desestacionalizar(s, **kw)
        return c, (sa if sa is not None else s), m

    with ThreadPoolExecutor(max_workers=hilos or min(8, os.cpu_count() or 2)) as ex:
        res = list(ex.map(una, df.columns))
    return (pd.DataFrame({c: s for c, s, _ in res}).reindex(df.index),
            pd.Series({c: m for c, _, m in res}))


if __name__ == "__main__":
    t = calendario()
    print(t.loc["2025-07":"2026-12"].drop(columns="mes").to_string())
    print("X-13:", buscar_x13())
