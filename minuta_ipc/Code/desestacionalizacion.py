"""Desestacionalización de los índices por subclase con X-13ARIMA-SEATS y calendario chileno (Minuta IPC).

Usa el módulo común desestacionalizacion_x13.py (junto a formato_graficos.py: formato/ o el Manual de Estilo de
SharePoint) con la misma especificación de abajo (log, días hábiles y Semana Santa siempre incluidos, intentos con
menos outliers). Si no lo encuentra, usa el código de este archivo (mismo resultado).

* X-13ARIMA-SEATS (Census Bureau), corrido directamente (spec + archivos de datos; tabla d11). El ejecutable se busca, en orden, en la variable de
  entorno X13PATH, en Inputs/X13/ (x13as.exe o x13as_html.exe) y en el paquete x13binary
  (una vez: python -m pip install x13binary).
* Especificación por subclase: logaritmo, modelo ARIMA automático (automdl, máx. (2,1)(1,1)), detección de outliers
  (AO, LS, TC) y dos regresores de calendario chileno:
    - días hábiles: número de días lunes a viernes que no son feriado en Chile, menos el promedio de ese mes calendario
      (así el regresor no compite con la estacionalidad);
    - Semana Santa: proporción de los 8 días previos al Domingo de Pascua que cae en el mes, menos su promedio del
      mes calendario (efecto en pescados, alimentos y pasajes).
  Si X-13 no converge con los regresores, se reintenta sin ellos; si tampoco, la subclase queda con su índice
  original (se informa cuáles).
* Feriados: paquete `holidays` (Chile) si está instalado; si no, una tabla con los feriados legales de Chile
  (fijos, Viernes Santo y Día de los Pueblos Indígenas), sin los traslados a lunes de algunos años.
"""

import datetime as dt
import os
from pathlib import Path

import pandas as pd

DIAS_SEMANA_SANTA = 8


# ------------------------------------------------------------------ ejecutable X-13
def buscar_x13(inputs: Path):
    """Ruta del ejecutable de X-13 o None."""
    if os.environ.get("X13PATH"):
        return os.environ["X13PATH"]
    for nombre in ("x13as.exe", "x13as_html.exe", "x13as", "x13as_html"):
        if (inputs / "X13" / nombre).is_file():
            return str(inputs / "X13" / nombre)
    try:
        import x13binary
        return x13binary.find_x13_bin()
    except (ImportError, FileNotFoundError):
        return None


# ------------------------------------------------------------------ calendario chileno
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
    dia = (h + l_ - 7 * m + 114) % 31 + 1
    return dt.date(anio, mes, dia)


def feriados_chile(anio):
    try:
        import holidays
        return set(holidays.country_holidays("CL", years=anio).keys())
    except Exception:  # noqa: BLE001 - sin el paquete: tabla de feriados legales
        fijos = [(1, 1), (5, 1), (5, 21), (6, 29), (7, 16), (8, 15), (9, 18), (9, 19), (10, 12), (11, 1),
                 (12, 8), (12, 25)]
        if anio >= 2008:
            fijos.append((10, 31))                       # Día de las Iglesias Evangélicas
        f = {dt.date(anio, m, d) for m, d in fijos}
        if anio >= 2021:
            f.add(dt.date(anio, 6, 21 if anio % 4 else 20))   # Día de los Pueblos Indígenas (solsticio)
        f.add(_pascua(anio) - dt.timedelta(days=2))      # Viernes Santo
        return f


def regresores_calendario(inicio: pd.Period, fin: pd.Period) -> pd.DataFrame:
    """Días hábiles y Semana Santa por mes (desviados del promedio del mes calendario), de 'inicio' a 'fin'."""
    meses = pd.period_range(inicio, fin, freq="M")
    anios = range(inicio.year - 1, fin.year + 2)
    feriados = set().union(*(feriados_chile(a) for a in anios))
    habiles, santa = [], []
    for p in meses:
        dias = pd.date_range(p.start_time, p.end_time.normalize(), freq="D")
        habiles.append(sum(1 for d in dias if d.weekday() < 5 and d.date() not in feriados))
        pascua = _pascua(p.year)
        previos = [pascua - dt.timedelta(days=k) for k in range(1, DIAS_SEMANA_SANTA + 1)]
        santa.append(sum(1 for d in previos if d.month == p.month) / DIAS_SEMANA_SANTA)
    df = pd.DataFrame({"habiles": habiles, "semana_santa": santa}, index=meses, dtype=float)
    return df - df.groupby(df.index.month).transform("mean")


# ------------------------------------------------------------------ X-13 por subclase
OUTLIERS = {"completo": "outlier{ types=(ao ls tc) }", "ao": "outlier{ types=(ao) method=addone }", "sin": ""}


def _especificacion(inicio: pd.Period, con_calendario: bool, inicio_reg: pd.Period, outliers="completo"):
    spec = [f'series{{\n  title="subclase"\n  start={inicio.year}.{inicio.month:02d}\n  period=12\n  file="serie.dat"\n}}',
            "transform{ function=log }"]
    if con_calendario:
        spec.append(f'regression{{\n  user=(habiles semana_santa)\n  usertype=(td holiday)\n'
                    f'  start={inicio_reg.year}.{inicio_reg.month:02d}\n  file="regresores.dat"\n}}')
    spec += ["automdl{ maxorder=(2 1) }", OUTLIERS[outliers], "forecast{ maxlead=12 }", "x11{ save=(d11) }"]
    return "\n".join(x for x in spec if x) + "\n"


def _correr_x13(x13, carpeta: Path, serie: pd.Series, reg, outliers="completo"):
    """Corre X-13 en 'carpeta' y devuelve la serie desestacionalizada (tabla d11) o None."""
    import subprocess
    (carpeta / "serie.dat").write_text("\n".join(f"{v:.6f}" for v in serie.values) + "\n")
    if reg is not None:
        (carpeta / "regresores.dat").write_text(
            "\n".join(" ".join(f"{v:.6f}" for v in fila) for fila in reg.values) + "\n")
    (carpeta / "sa.spc").write_text(_especificacion(serie.index[0], reg is not None,
                                                    reg.index[0] if reg is not None else None, outliers))
    for f in carpeta.glob("sa.d11"):
        f.unlink()
    subprocess.run([x13, "sa"], cwd=carpeta, capture_output=True, timeout=120)
    salida = carpeta / "sa.d11"
    if not salida.exists():
        return None
    filas = [ln.split() for ln in salida.read_text().splitlines()[2:] if ln.strip()]
    sa = pd.Series({pd.Period(f"{f[0][:4]}-{f[0][4:6]}", "M"): float(f[1]) for f in filas if len(f) == 2})
    return sa.reindex(serie.index) if len(sa) else None


def desestacionalizar_x13(serie: pd.Series, x13, reg: pd.DataFrame, carpeta: Path):
    """Serie desestacionalizada (X-13, tabla d11) y la especificación usada; (None, texto) si no converge."""
    s = serie.dropna()
    # intentos, de más a menos completo (las subclases con precios que cambian pocas veces al año pueden dejar la
    # regresión singular con outliers LS/TC)
    for con_calendario, outliers in ((True, "completo"), (True, "ao"), (False, "ao"), (True, "sin"), (False, "sin")):
        r = None
        if con_calendario:
            r = reg.loc[s.index[0]: s.index[-1] + 12]
            r = r.loc[:, r.std() > 1e-9]
            if r.empty:
                continue
        try:
            sa = _correr_x13(x13, carpeta, s, r, outliers)
        except Exception:  # noqa: BLE001
            sa = None
        if sa is not None and sa.notna().all():
            desc = "X-13 con calendario chileno" if con_calendario else "X-13 sin calendario"
            return sa, desc + {"completo": "", "ao": " (solo outliers AO)", "sin": " (sin outliers)"}[outliers]
    return None, "sin ajuste (X-13 no convergió): índice original"


INTENTOS_IPC = ((True, "completo"), (True, "ao"), (False, "ao"), (True, "sin"), (False, "sin"))


def _modulo_comun():
    """desestacionalizacion_x13 (módulo común del Manual de Estilo) o None."""
    import sys
    aqui = Path(__file__).resolve().parent
    candidatos = [Path(os.environ["FORMATO_GRAFICOS_DIR"])] if os.environ.get("FORMATO_GRAFICOS_DIR") else []
    for p in [aqui, *aqui.parents]:
        candidatos += [p / "formato"] + [p / adm / "Manual de Estilo" for adm in ("00_Administrativos", "Administrativos")]
    carpeta = next((c for c in candidatos if (c / "desestacionalizacion_x13.py").is_file()), None)
    if carpeta is None:
        return None
    if str(carpeta) not in sys.path:
        sys.path.insert(0, str(carpeta))
    import desestacionalizacion_x13
    return desestacionalizacion_x13


def indices_sa(indices: pd.DataFrame, inputs: Path, log=print):
    """Índices desestacionalizados por subclase (columnas = códigos). Devuelve (DataFrame, Series con el método por
    subclase) o (None, None) si no hay ejecutable de X-13. Con el módulo común si está; si no, con el código local."""
    dx = _modulo_comun()
    if dx is None:
        return _indices_sa_local(indices, inputs, log)
    x13 = dx.buscar_x13([inputs]) or buscar_x13(inputs)
    if not x13:
        log("Aviso: no encontré X-13ARIMA-SEATS. Instálalo una vez con: python -m pip install x13binary "
            "(o deja x13as.exe en Inputs\\X13\\, o define X13PATH). No se actualizan Indices_SA ni Agregados_SA.")
        return None, None
    log(f"Desestacionalizando {indices.shape[1]} subclases con X-13ARIMA-SEATS ({Path(x13).name}; módulo común "
        f"{Path(dx.__file__).name} {getattr(dx, 'VERSION', '')})...")
    sa, metodo = dx.desestacionalizar_df(indices, minimo=36, x13=x13, transform="log",
                                         variables=("dias_hab", "s_santa"), intentos=INTENTOS_IPC, aictest=False,
                                         centrar=(indices.index.min().to_timestamp(),
                                                  (indices.index.max() + 12).to_timestamp()))
    malos = metodo[~metodo.str.startswith("X-13")]
    if len(malos):
        log(f"  Aviso: {len(malos)} subclases sin ajuste X-13: {', '.join(map(str, malos.index[:10]))}"
            + (" ..." if len(malos) > 10 else ""))
    return sa, metodo


def _indices_sa_local(indices: pd.DataFrame, inputs: Path, log=print):
    """Índices desestacionalizados por subclase (columnas = códigos). Devuelve (DataFrame, Series con el método por
    subclase) o (None, None) si no hay ejecutable de X-13."""
    x13 = buscar_x13(inputs)
    if not x13:
        log("Aviso: no encontré X-13ARIMA-SEATS. Instálalo una vez con: python -m pip install x13binary "
            "(o deja x13as.exe en Inputs\\X13\\, o define X13PATH). No se actualizan Indices_SA ni Agregados_SA.")
        return None, None
    import tempfile
    from concurrent.futures import ThreadPoolExecutor
    reg = regresores_calendario(indices.index.min(), indices.index.max() + 12)
    log(f"Desestacionalizando {indices.shape[1]} subclases con X-13ARIMA-SEATS ({Path(x13).name})...")

    def una(c):
        s = indices[c].dropna()
        if len(s) < 36:
            return c, s, "sin ajuste (menos de 3 años de datos)"
        with tempfile.TemporaryDirectory() as tmp:      # una carpeta por subclase: se corren en paralelo
            sa, m = desestacionalizar_x13(s, x13, reg, Path(tmp))
        return c, (sa if sa is not None else s), m

    with ThreadPoolExecutor(max_workers=min(8, os.cpu_count() or 2)) as ex:
        res = list(ex.map(una, indices.columns))
    out = {c: s for c, s, _ in res}
    metodo = {c: m for c, _, m in res}
    metodo = pd.Series(metodo)
    malos = metodo[~metodo.str.startswith("X-13")]
    if len(malos):
        log(f"  Aviso: {len(malos)} subclases sin ajuste X-13: {', '.join(map(str, malos.index[:10]))}"
            + (" ..." if len(malos) > 10 else ""))
    return pd.DataFrame(out).reindex(indices.index), metodo
