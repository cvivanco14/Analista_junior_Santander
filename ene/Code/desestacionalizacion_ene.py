# -*- coding: utf-8 -*-
r"""Desestacionalización X-13ARIMA-SEATS con calendario chileno de las tasas de participación y de ocupación
(Minuta ENE; el INE no las publica desestacionalizadas). Van en la hoja SA de Base_ENE.xlsx, desde la columna R.

* Calendario: Inputs\Calendario_Chile.xlsx (lo crea este script; puedes agregar feriados a mano en la hoja
  Feriados, p. ej. elecciones o feriados especiales, y se respetan en la corrida siguiente):
    - Feriados: fecha, día y nombre de cada feriado legal de Chile (paquete `holidays`, o una tabla propia si
      no está instalado), desde 2009 hasta 2028 (o 2 años después del último dato).
    - Dias_habiles: por mes, días del mes, lunes a viernes, feriados en día hábil, días hábiles (fórmula
      DIAS.LAB / NETWORKDAYS contra la hoja Feriados), sábados, domingos, proporción de Semana Santa y días
      hábiles del trimestre móvil que termina en ese mes.
* Regresores (trimestre móvil fechado en su último mes): días hábiles del trimestre (suma de los 3 meses) y
  proporción de la Semana Santa (8 días previos al Domingo de Pascua) en el trimestre, ambos menos su promedio
  del mismo mes calendario (así no compiten con la estacionalidad). X-13 los deja solo si mejoran el modelo
  (aictest).
* X-13: transformación automática, ARIMA automático (automdl), outliers AO/LS/TC (pandemia) y tabla d11.
  El ejecutable se busca en X13PATH, en Inputs\X13\ de este proyecto o de una carpeta hermana (p. ej.
  minuta_ipc\Inputs\X13\x13as.exe) y en el paquete x13binary (pip install x13binary).
"""
import datetime as dt
import os
import subprocess
import tempfile
from pathlib import Path

import numpy as np
import pandas as pd

CODE = Path(__file__).resolve().parent
PROYECTO = CODE.parent
INPUTS = PROYECTO / "Inputs"
CALENDARIO = INPUTS / "Calendario_Chile.xlsx"
ANIO_INICIO, ANIO_FIN = 2009, 2028
DIAS_SEMANA_SANTA = 8
DIAS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]

# Series a desestacionalizar: (columna nueva en SA, hoja, columna original)
SERIES = [("Tasa de participación SA (X-13)", "Indicadores", "Tasa de participación"),
          ("Tasa de ocupación SA (X-13)", "Indicadores", "Tasa de ocupación")]


# ─────────────────────────────────────────────────────────────── X-13
def buscar_x13():
    if os.environ.get("X13PATH") and Path(os.environ["X13PATH"]).is_file():
        return os.environ["X13PATH"]
    carpetas = [INPUTS / "X13"] + sorted(PROYECTO.parent.glob("*/Inputs/X13"))
    for c in carpetas:
        for nombre in ("x13as.exe", "x13as_html.exe", "x13as", "x13as_html"):
            if (c / nombre).is_file():
                return str(c / nombre)
    try:
        import x13binary
        return x13binary.find_x13_bin()
    except (ImportError, FileNotFoundError):
        return None


# ─────────────────────────────────────────────────────────────── calendario chileno
def _pascua(anio):
    """Domingo de Pascua (algoritmo de Meeus/Butcher)."""
    a, b, c = anio % 19, anio // 100, anio % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l_ = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l_) // 451
    mes = (h + l_ - 7 * m + 114) // 31
    return dt.date(anio, mes, (h + l_ - 7 * m + 114) % 31 + 1)


def _feriados_anio(anio):
    """{fecha: nombre} de los feriados legales de Chile en 'anio'."""
    try:
        import holidays
        return {f: n for f, n in holidays.country_holidays("CL", years=anio, language="es").items()}
    except Exception:  # noqa: BLE001 - sin el paquete: feriados legales (sin traslados a lunes de algunos años)
        fijos = {(1, 1): "Año Nuevo", (5, 1): "Día Nacional del Trabajo", (5, 21): "Día de las Glorias Navales",
                 (6, 29): "San Pedro y San Pablo", (7, 16): "Virgen del Carmen", (8, 15): "Asunción de la Virgen",
                 (9, 18): "Día de la Independencia", (9, 19): "Día de las Glorias del Ejército",
                 (10, 12): "Día del Encuentro de dos Mundos", (10, 31): "Día de las Iglesias Evangélicas",
                 (11, 1): "Día de Todos los Santos", (12, 8): "La Inmaculada Concepción", (12, 25): "Navidad"}
        f = {dt.date(anio, m, d): n for (m, d), n in fijos.items()}
        if anio >= 2021:
            f[dt.date(anio, 6, 21 if anio % 4 else 20)] = "Día Nacional de los Pueblos Indígenas"
        f[_pascua(anio) - dt.timedelta(days=2)] = "Viernes Santo"
        f[_pascua(anio) - dt.timedelta(days=1)] = "Sábado Santo"
        return f


def _leer_feriados():
    """Feriados del Excel (incluye los agregados a mano) o {} si no existe."""
    if not CALENDARIO.exists():
        return {}
    df = pd.read_excel(CALENDARIO, sheet_name="Feriados")
    df = df.dropna(subset=[df.columns[0]])
    return {pd.Timestamp(f).date(): (str(n) if pd.notna(n) else "") for f, n in zip(df.iloc[:, 0], df.iloc[:, 2])}


def tabla_mensual(feriados, anio_ini, anio_fin):
    """Días hábiles y Semana Santa por mes (valores; el Excel tiene las mismas cuentas con fórmulas)."""
    filas = []
    for p in pd.period_range(f"{anio_ini}-01", f"{anio_fin}-12", freq="M"):
        dias = pd.date_range(p.start_time, p.end_time.normalize(), freq="D")
        lv = [d for d in dias if d.weekday() < 5]
        fer = sum(1 for d in lv if d.date() in feriados)
        pascua = _pascua(p.year)
        previos = [pascua - dt.timedelta(days=k) for k in range(1, DIAS_SEMANA_SANTA + 1)]
        filas.append(dict(Mes=p.start_time, dias=len(dias), lv=len(lv), feriados=fer, habiles=len(lv) - fer,
                          sabados=sum(1 for d in dias if d.weekday() == 5),
                          domingos=sum(1 for d in dias if d.weekday() == 6),
                          semana_santa=sum(1 for d in previos if d.month == p.month) / DIAS_SEMANA_SANTA))
    return pd.DataFrame(filas).set_index("Mes")


def escribir_calendario(feriados, anio_ini, anio_fin):
    """Inputs/Calendario_Chile.xlsx: hojas Léeme, Feriados y Dias_habiles (con fórmulas)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    rojo = PatternFill("solid", start_color="EC0000")
    wb = Workbook()
    le = wb.active
    le.title = "Léeme"
    for fila in [["Calendario de Chile: feriados y días hábiles (Minuta ENE)"], [],
                 ["Feriados: un feriado por fila (fecha, día, nombre). Puedes agregar feriados a mano (elecciones, "
                  "feriados especiales): minuta_ene.py los respeta y la hoja Dias_habiles se recalcula sola."],
                 ["Dias_habiles: días hábiles = lunes a viernes que no son feriado (fórmula DIAS.LAB contra la hoja "
                  "Feriados). Trimestre móvil = suma del mes y los dos anteriores (trimestre fechado en su último mes, "
                  "como en Base_ENE.xlsx)."],
                 ["Semana Santa: proporción de los 8 días previos al Domingo de Pascua que cae en el mes."],
                 ["Uso: regresores de calendario de la desestacionalización X-13 de las tasas de participación y de "
                  "ocupación (hoja SA de Base_ENE.xlsx, desde la columna R), como desvío del promedio de cada mes "
                  "calendario."],
                 [], ["Fuente: feriados legales de Chile (paquete holidays de Python)."]]:
        le.append(fila)
    le["A1"].font = Font(bold=True, size=13, color="EC0000")
    le.column_dimensions["A"].width = 130

    ws = wb.create_sheet("Feriados")
    ws.append(["Fecha", "Día", "Feriado"])
    for i, (f, n) in enumerate(sorted(feriados.items()), start=2):
        ws.append([f, f"=PROPER(TEXT(A{i},\"dddd\"))", n])
        ws.cell(i, 1).number_format = "dd-mm-yyyy"
    n_fer = len(feriados) + 1
    rango = f"Feriados!$A$2:$A${n_fer + 200}"            # 200 filas libres para feriados agregados a mano

    wd = wb.create_sheet("Dias_habiles")
    wd.append(["Mes", "Año", "Mes N°", "Días del mes", "Lunes a viernes", "Feriados en lunes a viernes",
               "Días hábiles", "Sábados", "Domingos", "Semana Santa (proporción)", "Días hábiles trimestre móvil"])
    tab = tabla_mensual(feriados, anio_ini, anio_fin)
    for i, (mes, r) in enumerate(tab.iterrows(), start=2):
        fin = f"EOMONTH(A{i},0)"
        wd.append([mes.to_pydatetime(), f"=YEAR(A{i})", f"=MONTH(A{i})", f"=DAY({fin})",
                   f"=NETWORKDAYS(A{i},{fin})", f"=E{i}-G{i}", f"=NETWORKDAYS(A{i},{fin},{rango})",
                   f'=SUMPRODUCT(--(WEEKDAY(ROW(INDIRECT(A{i}&":"&{fin})),2)=6))',
                   f'=SUMPRODUCT(--(WEEKDAY(ROW(INDIRECT(A{i}&":"&{fin})),2)=7))',
                   r["semana_santa"], f"=SUM(G{max(2, i - 2)}:G{i})" if i >= 4 else ""])
        wd.cell(i, 1).number_format = "mmm-yy"
        wd.cell(i, 10).number_format = "0.000"
    for hoja, anchos in ((ws, [12, 12, 55]), (wd, [10, 7, 8, 10, 11, 13, 10, 9, 9, 13, 14])):
        for j, a in enumerate(anchos, start=1):
            hoja.column_dimensions[chr(64 + j)].width = a
        for c in hoja[1]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), rojo
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        hoja.freeze_panes = "A2"
    INPUTS.mkdir(parents=True, exist_ok=True)
    wb.save(CALENDARIO)
    return CALENDARIO


def calendario(anio_fin=ANIO_FIN, log=print):
    """Feriados (del Excel, más los años que falten) y tabla mensual. Crea o amplía Calendario_Chile.xlsx."""
    feriados = _leer_feriados()
    anios = {f.year for f in feriados}
    faltan = [a for a in range(ANIO_INICIO, anio_fin + 1) if a not in anios]
    if faltan:
        for a in faltan:
            feriados.update(_feriados_anio(a))
        try:
            escribir_calendario(feriados, ANIO_INICIO, max(anio_fin, max(anios, default=anio_fin)))
            log(f"  ✅ Calendario: {CALENDARIO} (feriados {ANIO_INICIO}-{anio_fin})")
        except PermissionError:
            log(f"  ⚠️ No pude guardar {CALENDARIO} (está abierto); uso el calendario en memoria.")
    return feriados, tabla_mensual(feriados, ANIO_INICIO, max(anio_fin, max(f.year for f in feriados)))


def regresores(tabla):
    """Regresores del trimestre móvil (fechado en su último mes), desviados del promedio del mes calendario."""
    tm = pd.DataFrame({"habiles": tabla["habiles"].rolling(3).sum(),
                       "semana_santa": tabla["semana_santa"].rolling(3).sum()}).dropna()
    return tm - tm.groupby(tm.index.month).transform("mean")


# ─────────────────────────────────────────────────────────────── X-13
def _spec(inicio, reg_inicio, con_reg):
    spec = [f'series{{ title="ene" start={inicio.year}.{inicio.month:02d} period=12 file="serie.dat" }}',
            "transform{ function=auto }"]
    if con_reg:
        spec.append(f"regression{{ user=(habiles semana_santa) usertype=(td holiday) "
                    f"start={reg_inicio.year}.{reg_inicio.month:02d} file=\"regresores.dat\" aictest=(user) }}")
    spec += ["automdl{ maxorder=(2 1) }", "outlier{ types=(ao ls tc) }", "forecast{ maxlead=12 }",
             "x11{ save=(d11) }"]
    return "\n".join(spec) + "\n"


def _correr(x13, carpeta, serie, reg):
    (carpeta / "serie.dat").write_text("\n".join(f"{v:.6f}" for v in serie.values) + "\n")
    if reg is not None:
        (carpeta / "regresores.dat").write_text(
            "\n".join(" ".join(f"{v:.6f}" for v in fila) for fila in reg.values) + "\n")
    (carpeta / "sa.spc").write_text(_spec(serie.index[0], reg.index[0] if reg is not None else None, reg is not None))
    for f in carpeta.glob("sa.*"):
        if f.suffix != ".spc":
            f.unlink()
    subprocess.run([x13, "sa"], cwd=carpeta, capture_output=True, timeout=180)
    salida = carpeta / "sa.d11"
    if not salida.exists():
        return None
    filas = [ln.split() for ln in salida.read_text().splitlines()[2:] if ln.strip()]
    sa = pd.Series({pd.Timestamp(f"{f[0][:4]}-{f[0][4:6]}-01"): float(f[1]) for f in filas if len(f) == 2})
    sa = sa.reindex(serie.index)
    return sa if sa.notna().all() else None


def desestacionalizar(serie, x13, reg, carpeta):
    """(serie SA, descripción). Con calendario chileno; si X-13 no converge, sin regresores; si no, None."""
    s = serie.dropna()
    fin = s.index[-1] + pd.DateOffset(months=12)
    r = reg.loc[s.index[0]:fin]
    for con_reg in (True, False):
        if con_reg and (len(r) < len(s) + 12):
            continue
        try:
            sa = _correr(x13, carpeta, s, r if con_reg else None)
        except Exception:  # noqa: BLE001
            sa = None
        if sa is not None:
            return sa, "X-13 con calendario chileno" if con_reg else "X-13 sin calendario"
    return None, "X-13 no convergió"


def agregar_sa(datos, log=print):
    """Agrega a datos['SA'] las columnas de SERIES (desde la R de la hoja SA). Devuelve el texto para el Léeme."""
    x13 = buscar_x13()
    if not x13:
        log("  ⚠️ No encontré X-13ARIMA-SEATS (pip install x13binary, o x13as.exe en Inputs\\X13\\ o en "
            "minuta_ipc\\Inputs\\X13\\, o variable X13PATH): no se actualizan las columnas X-13 de la hoja SA.")
        return ""
    ultimo = max(datos[h].dropna(how="all").index.max() for _, h, _ in SERIES)
    _feriados, tabla = calendario(max(ANIO_FIN, ultimo.year + 2), log)
    reg = regresores(tabla)
    textos = []
    with tempfile.TemporaryDirectory() as tmp:
        for nueva, hoja, col in SERIES:
            sa, desc = desestacionalizar(datos[hoja][col], x13, reg, Path(tmp))
            if sa is None:
                log(f"  ⚠️ {col}: {desc}; la columna queda vacía.")
                sa = pd.Series(np.nan, index=datos[hoja].index)
            datos["SA"][nueva] = sa.reindex(datos["SA"].index)
            textos.append(f"{nueva}: {desc}")
            log(f"  ✅ {nueva}: {desc} ({Path(x13).name})")
    return ("Columnas X-13 de la hoja SA (desde R; calculadas por minuta_ene.py, no por el INE): " + "; ".join(textos)
            + ". Regresores de días hábiles y Semana Santa del trimestre móvil (Inputs/Calendario_Chile.xlsx).")


if __name__ == "__main__":
    print(calendario()[1].tail(14))
