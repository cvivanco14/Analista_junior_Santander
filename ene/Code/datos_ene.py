# -*- coding: utf-8 -*-
r"""Datos de la Minuta ENE (Encuesta Nacional de Empleo, INE): descarga y lectura de los tabulados.

1. Descarga del INE a Inputs\ los cuadros estadísticos de la ENE (series vigentes de trimestres móviles):
   indicadores principales (ambos sexos, hombres y mujeres), cifras con ajuste estacional, categoría en la
   ocupación (CISE-93 y CISO-18), rama de actividad, informalidad, horas, ocupados ausentes, indicadores
   complementarios (subutilización) y la comparación con los cotizantes de la Superintendencia de Pensiones.
2. Lee cada cuadro y arma un panel mensual: una fila por trimestre móvil, con 'Fecha' = último mes del trimestre
   (sep-nov 2026 = nov-2026) y todas las series en columnas con nombres cortos (ver SERIES).

Lo usa minuta_ene.py (no hace falta correrlo solo). Para probar la lectura:
    python datos_ene.py                 # descarga y muestra el último trimestre
    python datos_ene.py --sin-descarga  # solo lee lo que ya está en Inputs
"""
import argparse
import re
import sys
import unicodedata
from pathlib import Path

import numpy as np
import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

CODE = Path(__file__).resolve().parent
PROYECTO = CODE.parent
INPUTS = PROYECTO / "Inputs"
OUT = PROYECTO / "Outputs"

# ─────────────────────────────────────────────────────────────────────────────
# Archivos del INE (cuadros estadísticos, series vigentes). El parámetro sfvrsn es la versión del archivo en la
# web del INE: si cambia, el script pide el archivo sin él (y el INE entrega la versión vigente).
# ─────────────────────────────────────────────────────────────────────────────
_ENE = "https://www.ine.gob.cl/docs/default-source/ocupacion-y-desocupacion/cuadros-estadisticos/series-vigentes/"
_INF = ("https://www.ine.gob.cl/docs/default-source/informalidad-y-condiciones-laborales/cuadros-estadisticos/"
        "proyecciones_censo_2017/")
URLS = {
    "indicadores_principales.xlsx": _ENE + "indicadores_principales.xlsx?sfvrsn=afbd6d15_206",
    "ajuste_estacional.xlsx": _ENE + "ajuste_estacional.xlsx?sfvrsn=617886e6_109",
    "categoria_cise.xlsx": _ENE + "categoria_cise.xlsx?sfvrsn=70dc54db_216",
    "categoria_ciso.xlsx": _ENE + "categoria_ciso.xlsx?sfvrsn=ca29b1b6_14",
    "rama.xlsx": _ENE + "rama.xlsx?sfvrsn=23a76b12_216",
    "horas.xlsx": _ENE + "horas.xlsx?sfvrsn=d294ce0e_207",
    "ocupados_ausentes.xlsx": _ENE + "ocupados_ausentes.xlsx?sfvrsn=825be7ba_216",
    "complementarios.xlsx": _ENE + "complementarios.xlsx?sfvrsn=513dfbba_205",
    "comparacion_ene_rraa.xlsx": _ENE + "comparacion_ene_rraa.xlsx?sfvrsn=3213707b_206",
    "informalidad_tasas.xlsx": _INF + "informalidad_tasas.xlsx?sfvrsn=cbf364e1_225",
}

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]
MESES_CORTOS = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
_MES_NUM = {m: i + 1 for i, m in enumerate(MESES_CORTOS)}


# ─────────────────────────────────────────────────────────────────────────────
# Descarga
# ─────────────────────────────────────────────────────────────────────────────

def descargar(archivos=None):
    """Descarga los archivos del INE a Inputs. Si una descarga falla, conserva el archivo anterior."""
    INPUTS.mkdir(parents=True, exist_ok=True)
    sesion = requests.Session()
    sesion.mount("https://", HTTPAdapter(max_retries=Retry(total=3, backoff_factor=1,
                                                           status_forcelist=[429, 500, 502, 503, 504])))
    sesion.headers["User-Agent"] = "Mozilla/5.0"
    for nombre in archivos or URLS:
        url, destino, error = URLS[nombre], INPUTS / nombre, None
        for intento in (url, url.split("?")[0]):
            try:
                r = sesion.get(intento, timeout=90)
                r.raise_for_status()
                if not r.content.startswith(b"PK"):   # un .xlsx es un zip; si no, es una página de error
                    raise ValueError("la respuesta no es un archivo Excel")
                destino.write_bytes(r.content)
                print(f"  ✅ Descargado: {nombre}")
                break
            except Exception as e:  # noqa: BLE001
                error = e
        else:
            aviso = "se usa el archivo anterior" if destino.exists() else "no hay archivo anterior"
            print(f"  ❌ No pude descargar {nombre} ({error}); {aviso}.")
    sesion.close()


def hay_internet():
    """¿Python puede bajar un archivo del INE? (un .xlsx empieza con 'PK')."""
    try:
        r = requests.get(URLS["ajuste_estacional.xlsx"], timeout=20, headers={"User-Agent": "Mozilla/5.0"},
                         stream=True)
        ok = r.status_code == 200 and r.raw.read(2) == b"PK"
        r.close()
        return ok
    except Exception:  # noqa: BLE001
        return False


# ─────────────────────────────────────────────────────────────────────────────
# Lectura de los cuadros del INE
# ─────────────────────────────────────────────────────────────────────────────

def _norm(texto):
    """minúsculas, sin tildes, sin notas [n] y con un espacio entre palabras."""
    t = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode().lower()
    t = re.sub(r"\[\d+\]", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def fecha_trimestre(anio, trimestre):
    """Último mes del trimestre móvil: (2026, 'Sep - Nov') -> nov-2026; (2025, 'Nov - Ene') -> ene-2026;
    (2026, 'Dic - Feb') -> feb-2026."""
    try:
        anio = int(float(anio))
    except (TypeError, ValueError):
        return pd.NaT
    meses = re.findall(r"[a-z]{3}", _norm(trimestre))
    meses = [m for m in meses if m in _MES_NUM]
    if len(meses) < 2:
        return pd.NaT
    # el año del INE es el del mes central (2025 'Nov - Ene' = dic-2025; 2026 'Dic - Feb' = ene-2026)
    central = _MES_NUM[meses[0]] % 12 + 1
    return pd.Timestamp(year=anio, month=central, day=1) + pd.DateOffset(months=1)


def leer_tabulado(archivo, hoja):
    """Cuadro del INE: encabezado en la fila con 'Año'; la fila siguiente dice 'nota' (columna de notas: el
    nombre de la serie está en ella y el valor en la columna de la derecha) o la unidad (el valor está en la
    misma columna). Devuelve un DataFrame indexado por Fecha (último mes del trimestre móvil) con una
    columna por serie (nombre del INE, sin saltos de línea)."""
    df = pd.read_excel(INPUTS / archivo, sheet_name=hoja, header=None)
    fila = next(i for i in range(min(40, len(df))) if _norm(df.iat[i, 0]) == "ano")
    enc, uni = df.iloc[fila].tolist(), df.iloc[fila + 1].tolist()
    columnas = {}
    j = 2
    while j < len(enc):
        nombre = enc[j]
        if pd.notna(nombre) and str(nombre).strip():
            nombre = re.sub(r"\s+", " ", str(nombre)).strip()
            k = j + 1 if _norm(uni[j]) == "nota" else j
            if k < len(enc):
                columnas[nombre] = k
            j = k + 1
        else:
            j += 1
    datos = df.iloc[fila + 2:].copy()
    anio = pd.to_numeric(datos[0], errors="coerce").ffill()
    fechas = [fecha_trimestre(a, t) if isinstance(t, str) else pd.NaT for a, t in zip(anio, datos[1])]
    out = pd.DataFrame({n: pd.to_numeric(datos[k], errors="coerce").to_numpy() for n, k in columnas.items()},
                       index=pd.DatetimeIndex(fechas, name="Fecha"))
    out = out[out.index.notna()]
    return out[~out.index.duplicated(keep="last")].sort_index()


def _columna(df, claves, excluir=(), archivo=""):
    """Primera columna cuyo nombre (normalizado) contiene todas las 'claves' y ninguna de 'excluir'."""
    for c in df.columns:
        n = _norm(c)
        if all(_norm(k) in n for k in claves) and not any(_norm(e) in n for e in excluir):
            return c
    raise KeyError(f"{archivo}: no encontré una columna con {claves}. Columnas: {list(df.columns)}")


# Series: (archivo, hoja, [(nombre corto, claves, excluir)], sufijo, factor). El nombre corto + sufijo es la
# columna en el panel y en Base_ENE.xlsx.
_IND = [
    ("PET", ("edad de trabajar",), ()),
    ("Fuerza de trabajo", ("fuerza de trabajo", "total"), ("fuera",)),
    ("Ocupados", ("poblacion ocupada",), ()),
    ("Desocupados", ("poblacion desocupada", "total"), ()),
    ("Cesantes", ("cesantes",), ()),
    ("Buscan trabajo por primera vez", ("primera vez",), ()),
    ("Fuera de la fuerza de trabajo", ("fuera de la fuerza", "total"), ()),
    ("Iniciadores", ("iniciadores",), ()),
    ("Inactivos potencialmente activos", ("potencialmente",), ()),
    ("Inactivos habituales", ("habituales",), ()),
    ("Tasa de desocupación", ("tasa de desocupacion",), ()),
    ("Tasa de ocupación", ("tasa de ocupacion",), ()),
    ("Tasa de participación", ("tasa de participacion",), ()),
]
_SA_TASA = [("Tasa de desocupación oficial", ("tasa oficial",), ()),
            ("Tasa de desocupación SA", ("tasa ajustada",), ())]
_SA_NIVEL = [("Fuerza de trabajo SA", ("fuerza de trabajo", "cifras ajustadas"), ("no ajust",)),
             ("Ocupados SA", ("ocupadas", "cifras ajustadas"), ("no ajust",)),
             ("Desocupados SA", ("desocupadas", "cifras ajustadas"), ("no ajust",))]
CATEGORIAS_CISE = [
    ("Ocupados", ("poblacion ocupada",), ()),
    ("Independientes", ("independientes (total)",), ()),
    ("Empleadores", ("empleadores",), ()),
    ("Cuenta propia", ("cuenta propia",), ()),
    ("Familiar no remunerado", ("familiares no remunerados",), ()),
    ("Dependientes", ("dependientes (total)",), ("independientes",)),
    ("Asalariados", ("asalariados/as (total)",), ()),
    ("Asalariados sector privado", ("sector privado",), ()),
    ("Asalariados sector público", ("sector publico",), ()),
    ("Servicio doméstico", ("servicio domestico (total)",), ()),
    ("Servicio doméstico puertas afuera", ("puertas afuera",), ()),
    ("Servicio doméstico puertas adentro", ("puertas adentro",), ()),
]
CATEGORIAS_CISO = [
    ("Ocupados", ("poblacion ocupada",), ()),
    ("Independientes", ("independientes (total)",), ()),
    ("Empleadores", ("empleadores",), ()),
    ("Cuenta propia", ("cuenta propia",), ()),
    ("Dependientes", ("dependientes (total)",), ("independientes",)),
    ("Contratistas dependientes", ("contratistas",), ()),
    ("Asalariados sector privado", ("sector privado",), ()),
    ("Asalariados sector público", ("sector publico",), ()),
    ("Servicio doméstico", ("servicio domestico",), ()),
    ("Familiar no remunerado", ("familiares no remunerados",), ()),
]
# Ramas: (nombre corto en la base y los gráficos, claves, nombre largo para el texto de la minuta)
RAMAS = [
    ("Agricultura y pesca", ("agricultura",), "Agricultura, ganadería, silvicultura y pesca"),
    ("Minería", ("minas",), "Explotación de minas y canteras"),
    ("Industria manufacturera", ("manufactureras",), "Industrias manufactureras"),
    ("Electricidad y gas", ("electricidad",), "Suministro de electricidad, gas, vapor y aire acondicionado"),
    ("Agua", ("suministro de agua",), "Suministro de agua"),
    ("Construcción", ("construccion",), "Construcción"),
    ("Comercio", ("comercio",), "Comercio al por mayor y menor"),
    ("Transporte", ("transporte",), "Transporte y almacenamiento"),
    ("Alojamiento y comidas", ("alojamiento",), "Actividades de alojamiento y de servicio de comidas"),
    ("Información y comunicaciones", ("informacion y comunicaciones",), "Información y comunicaciones"),
    ("Financieras y seguros", ("financieras",), "Actividades financieras y de seguros"),
    ("Inmobiliarias", ("inmobiliarias",), "Actividades inmobiliarias"),
    ("Profesionales y técnicas", ("profesionales",), "Actividades profesionales, científicas y técnicas"),
    ("Servicios administrativos", ("administrativos y de apoyo",), "Actividades de servicios administrativos y de apoyo"),
    ("Administración pública", ("administracion publica",), "Administración pública y defensa"),
    ("Enseñanza", ("ensenanza",), "Enseñanza"),
    ("Salud", ("salud",), "Actividades de atención de la salud humana y de asistencia social"),
    ("Artes y entretenimiento", ("artisticas",), "Actividades artísticas, de entretenimiento y recreativas"),
    ("Otros servicios", ("otras actividades de servicios",), "Otras actividades de servicios"),
    ("Hogares como empleadores", ("hogares como empleadores",), "Actividades de los hogares como empleadores"),
    ("Org. extraterritoriales", ("extraterritoriales",), "Actividades de organizaciones y órganos extraterritoriales"),
    ("No sabe / No responde", ("no sabe",), "No sabe / No responde"),
]
# Servicios de la Figura de servicios (como en la minuta anterior)
SERVICIOS = ["Servicios administrativos", "Administración pública", "Enseñanza", "Otros servicios"]
_INFORMALIDAD = [
    ("Formales", ("ambos sexos (formales)",), ()), ("Informales", ("ambos sexos (informales)",), ()),
    ("Formales (H)", ("hombres (formales)",), ()), ("Informales (H)", ("hombres (informales)",), ()),
    ("Formales (M)", ("mujeres (formales)",), ()), ("Informales (M)", ("mujeres (informales)",), ()),
    ("Tasa de informalidad", ("ambos sexos", "tasa de ocupacion informal"), ()),
    ("Tasa de informalidad (H)", ("hombres", "tasa de ocupacion informal"), ()),
    ("Tasa de informalidad (M)", ("mujeres", "tasa de ocupacion informal"), ()),
]
_HORAS = [
    ("Ocupados 1-30 horas", ("entre 1 y 30",), ()),
    ("Tiempo parcial voluntario", ("parcial voluntario",), ()),
    ("Tiempo parcial involuntario", ("parcial involuntario",), ()),
    ("Ocupados 31-44 horas", ("entre 31 y 44",), ()),
    ("Ocupados 45 horas", ("trabajaron 45 horas",), ()),
    ("Ocupados más de 45 horas habituales", ("mas de 45 horas habituales",), ()),
    ("Horas efectivas", ("efectivas", "incluyendo"), ()),
    ("Horas efectivas (excl. ausentes)", ("efectivas", "excluyendo"), ()),
    ("Horas habituales", ("promedio de horas habitualmente",), ()),
]
_AUSENTES = [
    ("Ocupados presentes", ("ocupadas presentes",), ()),
    ("Ocupados ausentes", ("ocupadas ausentes (total)",), ()),
    ("Ausentes con vínculo efectivo", ("vinculo efectivo",), ()),
    ("Ausentes con pronto retorno", ("pronto retorno",), ()),
    ("Ausentes con sueldo o ganancia", ("sueldo o ganancia",), ()),
]
_COMPLEMENTARIOS = [
    ("Iniciadores disponibles", ("iniciadoras disponibles",), ()),
    ("Ocupados TPI", ("tiempo parcial involuntario",), ()),
    ("Ocupados que buscaron empleo", ("buscaron empleo",), ()),
    ("Fuerza de trabajo potencial", ("fuerza de trabajo potencial",), ()),
    ("Fuerza de trabajo ampliada", ("fuerza de trabajo ampliada",), ()),
    ("Deseo de trabajar", ("deseo de trabajar",), ()),
    ("Tasa de presión laboral", ("presion laboral",), ()),
    ("SU1", ("(su1)",), ()), ("SU2", ("(su2)",), ()), ("SU3", ("(su3)",), ()), ("SU4", ("(su4)",), ()),
]
_COTIZANTES = []
for _s, _n in (("ambos sexos", ""), ("hombres", " (H)"), ("mujeres", " (M)")):
    _COTIZANTES += [(f"ENE límite inferior{_n}", ("limite inferior", _s), ()),
                    (f"ENE estimación{_n}", ("estimacion ene", _s), ()),
                    (f"ENE límite superior{_n}", ("limite superior", _s), ()),
                    (f"SP{_n}", ("total sp", _s), ())]

# Hojas del panel: hoja de Base_ENE.xlsx -> [(archivo, hoja INE, series, sufijo, factor)]
FUENTES = {
    "Indicadores": [("indicadores_principales.xlsx", "AS", _IND, "", 1),
                    ("indicadores_principales.xlsx", "H", _IND, " (H)", 1),
                    ("indicadores_principales.xlsx", "M", _IND, " (M)", 1)],
    "SA": [("ajuste_estacional.xlsx", "tasa_as", _SA_TASA, "", 1),
           ("ajuste_estacional.xlsx", "tasa_h", _SA_TASA, " (H)", 1),
           ("ajuste_estacional.xlsx", "tasa_m", _SA_TASA, " (M)", 1),
           ("ajuste_estacional.xlsx", "niveles_as", _SA_NIVEL, "", 1e-3),
           ("ajuste_estacional.xlsx", "niveles_h", _SA_NIVEL, " (H)", 1e-3),
           ("ajuste_estacional.xlsx", "niveles_m", _SA_NIVEL, " (M)", 1e-3)],
    "Categoria": [("categoria_cise.xlsx", "AS", CATEGORIAS_CISE, "", 1)],
    "Categoria_CISO": [("categoria_ciso.xlsx", "AS", CATEGORIAS_CISO, "", 1)],
    "Rama": [("rama.xlsx", "AS", [(c, k, ()) for c, k, _ in RAMAS], "", 1)],
    "Informalidad": [("informalidad_tasas.xlsx", "AS", _INFORMALIDAD, "", 1)],
    "Horas": [("horas.xlsx", "AS", _HORAS, "", 1)],
    "Ausentes": [("ocupados_ausentes.xlsx", "nacional", _AUSENTES, "", 1)],
    "Complementarios": [("complementarios.xlsx", "AS", _COMPLEMENTARIOS, "", 1)],
    "Cotizantes": [("comparacion_ene_rraa.xlsx", "sp_ene", _COTIZANTES, "", 1e-3)],
}
UNIDADES = {   # unidad de cada hoja (Léeme y encabezados)
    "Indicadores": "miles de personas; tasas en %", "SA": "tasas en %; niveles en miles de personas",
    "Categoria": "miles de personas (CISE-93)", "Categoria_CISO": "miles de personas (CISO-18, desde 2020)",
    "Rama": "miles de personas (CIIU Rev.4 CL, desde 2013)", "Informalidad": "miles de personas; tasas en %",
    "Horas": "miles de personas; horas semanales promedio", "Ausentes": "miles de personas",
    "Complementarios": "miles de personas; tasas en %", "Cotizantes": "miles de personas (dependientes)",
}


def cargar(descarga=True):
    """Descarga (opcional) y lee todo. Devuelve {hoja: DataFrame indexado por Fecha}. Una hoja que no se
    puede leer se avisa y queda vacía."""
    if descarga:
        descargar()
    datos = {}
    for hoja, fuentes in FUENTES.items():
        partes = []
        for archivo, hoja_ine, series, sufijo, factor in fuentes:
            try:
                tab = leer_tabulado(archivo, hoja_ine)
                cols = {_columna(tab, claves, excluir, f"{archivo}/{hoja_ine}"): nombre + sufijo
                        for nombre, claves, excluir in series}
                partes.append(tab[list(cols)].rename(columns=cols) * factor)
            except FileNotFoundError:
                print(f"  ❌ Falta {archivo} en Inputs.")
            except Exception as e:  # noqa: BLE001
                print(f"  ❌ {archivo}/{hoja_ine}: {type(e).__name__}: {e}")
        datos[hoja] = pd.concat(partes, axis=1).sort_index() if partes else pd.DataFrame()
        if partes:
            d = datos[hoja].dropna(how="all")
            print(f"  ✅ {hoja}: {d.index.min():%b-%Y} a {d.index.max():%b-%Y}")
    return datos


def etiqueta_trimestre(fecha, largo=False, anio=True):
    """nov-2026 -> 'sep-nov 2026' (o 'septiembre-noviembre 2026'); el año es el del último mes."""
    ini = fecha - pd.DateOffset(months=2)
    nombres = MESES if largo else MESES_CORTOS
    texto = f"{nombres[ini.month - 1]}-{nombres[fecha.month - 1]}"
    return f"{texto} {fecha.year}" if anio else texto


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--sin-descarga", action="store_true")
    args, _ = p.parse_known_args()
    d = cargar(descarga=not args.sin_descarga)
    if d["Indicadores"].empty:
        sys.exit("Sin datos.")
    t = d["Indicadores"].dropna(how="all").index.max()
    print(f"Último trimestre: {etiqueta_trimestre(t, largo=True)}")
    for hoja, df in d.items():
        if not df.empty and t in df.index:
            print(hoja, df.loc[t].round(2).to_dict())
