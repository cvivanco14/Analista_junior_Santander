# -*- coding: utf-8 -*-
r"""Base_ENE.xlsx: libro de trabajo de la Minuta ENE (datos del INE y cálculos con fórmulas de Excel).

Todas las hojas de series tienen la misma disposición: fila 1 = encabezados, desde la fila 2 un trimestre
móvil por fila (columna A = Fecha, último mes del trimestre; columna B = trimestre en texto), desde mar-2010.
Así, la fila N es el mismo trimestre en todas las hojas y las fórmulas propias son fáciles de escribir.

Hojas de datos (valores del INE):
    Indicadores, SA, Categoria, Categoria_CISO, Rama, Informalidad, Horas, Ausentes, Complementarios, Cotizantes
Hojas de cálculo (fórmulas sobre las hojas de datos):
    Calculos       variaciones a/a y t/t, diferencias en pp, brecha con el nivel prepandemia, cotizantes SP vs ENE
    Rama_aa        diferencia a/a por sector (miles) e incidencia en la variación del empleo (pp)
    Categoria_aa   diferencias a/a y t/t por categoría y formalidad (miles), variación a/a (%)
    Estacional     diferencia t/t por mes calendario (años en columnas) con mín., máx. y promedio de referencia
    Resumen        Cuadro 1, Cuadro 2 y ranking de sectores para el trimestre de la celda C1 (se puede cambiar)

minuta_ene.py escribe solo estas hojas y columnas (desde A1): las columnas a la derecha y las hojas propias
(gráficos internos, etc.) se conservan.
"""
import datetime as dt

import numpy as np
import pandas as pd

from datos_ene import RAMAS, SERVICIOS, UNIDADES, etiqueta_trimestre

HOJAS_DATOS = ["Indicadores", "SA", "Categoria", "Categoria_CISO", "Rama", "Informalidad", "Horas", "Ausentes",
               "Complementarios", "Cotizantes"]
ANIO_PREPANDEMIA = pd.Timestamp("2020-02-01")   # dic-feb 2020: último trimestre antes del Covid
ANIOS_CUADRO = 4                                # años en los cuadros: 2019 y los últimos ANIOS_CUADRO

# Categorías y formalidad (hoja Categoria_aa y Estacional): (nombre, hoja, columna o lista de columnas a sumar)
CATEGORIAS_AA = [
    ("Empleadores", "Categoria", "Empleadores"),
    ("Cuenta propia", "Categoria", "Cuenta propia"),
    ("Familiar no remunerado", "Categoria", "Familiar no remunerado"),
    ("Asalariados sector privado", "Categoria", "Asalariados sector privado"),
    ("Asalariados sector público", "Categoria", "Asalariados sector público"),
    ("Servicio doméstico", "Categoria", "Servicio doméstico"),
    ("Independientes y servicio doméstico", "Categoria",
     ["Empleadores", "Cuenta propia", "Familiar no remunerado", "Servicio doméstico"]),
    ("Formales", "Informalidad", "Formales"),
    ("Informales", "Informalidad", "Informales"),
]
# Gráficos estacionales: (nombre en Categoria_aa, años de referencia)
ESTACIONALES = [("Empleadores", (2010, 2019)), ("Cuenta propia", (2010, 2019)),
                ("Asalariados sector privado", (2010, 2019)), ("Asalariados sector público", (2010, 2019)),
                ("Servicio doméstico", (2010, 2019)), ("Independientes y servicio doméstico", (2010, 2019)),
                ("Formales", (2017, 2019)), ("Informales", (2017, 2019))]

# Cuadro 1 (estadísticas generales): (fila, hoja, columna, tipo de variación: 'pp' o '%')
CUADRO1 = [
    ("Tasa de desocupación (SA)", "SA", "Tasa de desocupación SA", "pp"),
    ("Tasa de desocupación", "Indicadores", "Tasa de desocupación", "pp"),
    ("Tasa de participación", "Indicadores", "Tasa de participación", "pp"),
    ("Tasa de participación (hombres)", "Indicadores", "Tasa de participación (H)", "pp"),
    ("Tasa de participación (mujeres)", "Indicadores", "Tasa de participación (M)", "pp"),
    ("Tasa de ocupación", "Indicadores", "Tasa de ocupación", "pp"),
    ("Fuerza de trabajo (miles)", "Indicadores", "Fuerza de trabajo", "%"),
    ("Tasa de informalidad", "Informalidad", "Tasa de informalidad", "pp"),
    ("Horas efectivas", "Horas", "Horas efectivas", "%"),
    ("Horas habituales", "Horas", "Horas habituales", "%"),
]
# Cuadro 2 (ocupados, miles): (grupo, fila, hoja, columna, columna SA para la var. t/t o None)
CUADRO2 = [
    ("Sexo", "Hombres", "Indicadores", "Ocupados (H)", ("SA", "Ocupados SA (H)")),
    ("Sexo", "Mujeres", "Indicadores", "Ocupados (M)", ("SA", "Ocupados SA (M)")),
    ("Categoría ocupacional", "Empleadores", "Categoria", "Empleadores", None),
    ("Categoría ocupacional", "Cuenta propia", "Categoria", "Cuenta propia", None),
    ("Categoría ocupacional", "Familiar no remunerado", "Categoria", "Familiar no remunerado", None),
    ("Categoría ocupacional", "Asalariados", "Categoria", "Asalariados", None),
    ("Categoría ocupacional", "   Sector privado", "Categoria", "Asalariados sector privado", None),
    ("Categoría ocupacional", "   Sector público", "Categoria", "Asalariados sector público", None),
    ("Categoría ocupacional", "Servicio doméstico", "Categoria", "Servicio doméstico", None),
    ("Formalidad", "Formales", "Informalidad", "Formales", None),
    ("Formalidad", "Informales", "Informalidad", "Informales", None),
    ("", "Total", "Indicadores", "Ocupados", ("SA", "Ocupados SA")),
]

F_FECHA, F_MILES, F_TASA, F_PCT = "mmm-yy", "#,##0.0", "0.0", "0.0"


def _letra(j):
    """1 -> A, 27 -> AA."""
    s = ""
    while j:
        j, r = divmod(j - 1, 26)
        s = chr(65 + r) + s
    return s


class Libro:
    """Hojas de Base_ENE.xlsx como filas (valores y fórmulas) con su formato. Fila 1 = encabezados."""

    def __init__(self, fechas):
        self.fechas = list(fechas)
        self.n = len(self.fechas)
        self.fila = {f: i + 2 for i, f in enumerate(self.fechas)}   # fecha -> fila de Excel
        self.ultima = self.n + 1
        self.hojas = {}        # nombre -> dict(filas, formatos, anchos)
        self.col = {}          # (hoja, columna) -> letra

    def ref(self, hoja, col, r, absoluta=False):
        letra = self.col[(hoja, col)]
        return f"'{hoja}'!${letra}${r}" if absoluta else f"'{hoja}'!{letra}{r}"

    def rango(self, hoja, col):
        letra = self.col[(hoja, col)]
        return f"'{hoja}'!${letra}$2:${letra}${self.ultima}"

    def rango_fechas(self, hoja):
        return f"'{hoja}'!$A$2:$A${self.ultima}"

    def hoja_series(self, nombre, columnas):
        """columnas: [(encabezado, valores (lista de n) o función r -> fórmula, formato, ancho)]."""
        base = [("Fecha", self.fechas, F_FECHA, 10),
                ("Trimestre", [etiqueta_trimestre(f) for f in self.fechas], None, 13)]
        todas = base + columnas
        for j, (enc, *_r) in enumerate(todas, start=1):
            self.col[(nombre, enc)] = _letra(j)
        filas = [[c[0] for c in todas]]
        for i in range(self.n):
            r = i + 2
            fila = []
            for _enc, val, _fmt, _ancho in todas:
                v = val(r) if callable(val) else val[i]
                if isinstance(v, (float, np.floating)) and not np.isfinite(v):
                    v = None
                fila.append(v)
            filas.append(fila)
        self.hojas[nombre] = dict(filas=filas, formatos=[c[2] for c in todas], anchos=[c[3] for c in todas])

    def hoja_libre(self, nombre, filas, formatos=None, anchos=None):
        ancho = max(len(f) for f in filas)
        filas = [list(f) + [None] * (ancho - len(f)) for f in filas]   # filas del mismo largo (xlwings)
        self.hojas[nombre] = dict(filas=filas, formatos=formatos or {}, anchos=anchos or {}, libre=True)


# ─────────────────────────────────────────────────────────────────────────────
# fórmulas
# ─────────────────────────────────────────────────────────────────────────────

def _dif(a, b):
    return f'=IF(COUNT({a},{b})<2,"",{a}-{b})'


def _var(a, b):
    return f'=IF(COUNT({a},{b})<2,"",({a}/{b}-1)*100)'


def construir(datos, t):
    """datos: {hoja: DataFrame indexado por Fecha} (datos_ene.cargar); t: último trimestre (Fecha)."""
    inicio = min(df.dropna(how="all").index.min() for df in datos.values() if not df.empty)
    fechas = pd.date_range(inicio, t, freq="MS")
    lb = Libro(fechas)

    # 1) hojas de datos
    for hoja in HOJAS_DATOS:
        df = datos.get(hoja, pd.DataFrame()).reindex(fechas)
        cols = []
        for c in df.columns:
            tasa = c.lower().startswith(("tasa", "su")) or "horas" in c.lower() and "ocupados" not in c.lower()
            cols.append((c, df[c].tolist(), F_TASA if tasa else F_MILES, 12))
        lb.hoja_series(hoja, cols)

    def lag(hoja, col, k):
        return lambda r: (_dif(lb.ref(hoja, col, r), lb.ref(hoja, col, r - k)) if r - k >= 2 else "")

    def lagv(hoja, col, k):
        return lambda r: (_var(lb.ref(hoja, col, r), lb.ref(hoja, col, r - k)) if r - k >= 2 else "")

    # 2) Calculos
    pre = lb.fila.get(ANIO_PREPANDEMIA)
    c = [
        ("Ocupados: dif. a/a (miles)", lag("Indicadores", "Ocupados", 12), F_MILES, 13),
        ("Ocupados: var. a/a (%)", lagv("Indicadores", "Ocupados", 12), F_PCT, 13),
        ("Ocupados SA: dif. t/t (miles)", lag("SA", "Ocupados SA", 1), F_MILES, 13),
        ("Ocupados SA: var. t/t (%)", lagv("SA", "Ocupados SA", 1), F_PCT, 13),
        ("Ocupados hombres: var. a/a (%)", lagv("Indicadores", "Ocupados (H)", 12), F_PCT, 13),
        ("Ocupados mujeres: var. a/a (%)", lagv("Indicadores", "Ocupados (M)", 12), F_PCT, 13),
        ("Ocupados SA hombres: var. t/t (%)", lagv("SA", "Ocupados SA (H)", 1), F_PCT, 13),
        ("Ocupados SA mujeres: var. t/t (%)", lagv("SA", "Ocupados SA (M)", 1), F_PCT, 13),
        ("Fuerza de trabajo: var. a/a (%)", lagv("Indicadores", "Fuerza de trabajo", 12), F_PCT, 13),
        ("Fuerza de trabajo SA: var. t/t (%)", lagv("SA", "Fuerza de trabajo SA", 1), F_PCT, 13),
        ("Desocupados: var. a/a (%)", lagv("Indicadores", "Desocupados", 12), F_PCT, 13),
        ("Desocupados SA: dif. t/t (miles)", lag("SA", "Desocupados SA", 1), F_MILES, 13),
        ("Desocupados SA: var. t/t (%)", lagv("SA", "Desocupados SA", 1), F_PCT, 13),
        ("Tasa de desocupación: dif. a/a (pp)", lag("Indicadores", "Tasa de desocupación", 12), "0.00", 13),
        ("Tasa de desocupación SA: dif. t/t (pp)", lag("SA", "Tasa de desocupación SA", 1), "0.00", 13),
        ("Tasa de participación: dif. a/a (pp)", lag("Indicadores", "Tasa de participación", 12), "0.00", 13),
        ("Tasa de participación: dif. con 2019 (pp)",
         lambda r: (f"=IFERROR({lb.ref('Indicadores', 'Tasa de participación', r)}-INDEX("
                    f"{lb.rango('Indicadores', 'Tasa de participación')},MATCH(DATE(2019,MONTH($A{r}),1),"
                    f"{lb.rango_fechas('Indicadores')},0)),\"\")"), "0.00", 13),
        ("Tasa de ocupación: dif. a/a (pp)", lag("Indicadores", "Tasa de ocupación", 12), "0.00", 13),
        ("Tasa de informalidad: dif. a/a (pp)", lag("Informalidad", "Tasa de informalidad", 12), "0.00", 13),
        ("Tasa de informalidad: dif. t/t (pp)", lag("Informalidad", "Tasa de informalidad", 1), "0.00", 13),
        ("Formales: var. a/a (%)", lagv("Informalidad", "Formales", 12), F_PCT, 13),
        ("Informales: var. a/a (%)", lagv("Informalidad", "Informales", 12), F_PCT, 13),
        ("Horas efectivas: var. a/a (%)", lagv("Horas", "Horas efectivas", 12), F_PCT, 13),
        ("Horas efectivas: var. t/t (%)", lagv("Horas", "Horas efectivas", 1), F_PCT, 13),
        ("Horas habituales: var. a/a (%)", lagv("Horas", "Horas habituales", 12), F_PCT, 13),
        ("Ocupados SA: dif. con dic-feb 2020 (miles)",
         (lambda r: _dif(lb.ref("SA", "Ocupados SA", r), lb.ref("SA", "Ocupados SA", pre, True))) if pre else
         (lambda r: ""), F_MILES, 15),
        ("Ocupados ausentes (% de ocupados)",
         lambda r: (f'=IF(COUNT({lb.ref("Ausentes", "Ocupados ausentes", r)},{lb.ref("Indicadores", "Ocupados", r)})<2'
                    f',"",{lb.ref("Ausentes", "Ocupados ausentes", r)}/{lb.ref("Indicadores", "Ocupados", r)}*100)'),
         F_PCT, 13),
        ("Cotizantes: SP menos ENE (miles)", lambda r: _dif(lb.ref("Cotizantes", "SP", r),
                                                           lb.ref("Cotizantes", "ENE estimación", r)), F_MILES, 13),
        ("Cotizantes: SP dentro del intervalo ENE",
         lambda r: (f'=IF(COUNT({lb.ref("Cotizantes", "SP", r)})=0,"",IF(AND({lb.ref("Cotizantes", "SP", r)}>='
                    f'{lb.ref("Cotizantes", "ENE límite inferior", r)},{lb.ref("Cotizantes", "SP", r)}<='
                    f'{lb.ref("Cotizantes", "ENE límite superior", r)}),"Sí","No"))'), None, 13),
    ]
    lb.hoja_series("Calculos", c)

    # 3) Rama_aa: diferencia a/a (miles) e incidencia (pp) por sector
    ramas = [r for r, _k, _l in RAMAS]
    cols = []
    for s in ["Total ocupados"] + ramas + ["Servicios (agregado)"]:
        if s == "Total ocupados":
            f = lag("Indicadores", "Ocupados", 12)
        elif s == "Servicios (agregado)":
            def f(r, _s=SERVICIOS):
                if r - 12 < 2:
                    return ""
                hoy = "+".join(lb.ref("Rama", x, r) for x in _s)
                ant = "+".join(lb.ref("Rama", x, r - 12) for x in _s)
                return f'=IF(COUNT({lb.ref("Rama", _s[0], r - 12)})=0,"",({hoy})-({ant}))'
        else:
            f = lag("Rama", s, 12)
        cols.append((f"{s}: dif. a/a (miles)", f, F_MILES, 13))
    lb.hoja_series("Rama_aa", cols)
    inc = []
    for s in ["Total ocupados"] + ramas + ["Servicios (agregado)"]:
        def f(r, _s=s):
            if r - 12 < 2:
                return ""
            d = lb.ref("Rama_aa", f"{_s}: dif. a/a (miles)", r)
            base = lb.ref("Indicadores", "Ocupados", r - 12)
            return f'=IF(COUNT({d},{base})<2,"",{d}/{base}*100)'
        inc.append((f"{s}: incidencia (pp)", f, "0.00", 13))
    lb.hoja_series("Rama_aa", cols + inc)

    # 4) Categoria_aa
    cols = []
    for nombre, hoja, col in CATEGORIAS_AA:
        if isinstance(col, list):    # nivel (suma), en esta misma hoja
            cols.append((f"{nombre} (miles)",
                         lambda r, _c=col: (f'=IF(COUNT({lb.ref("Categoria", _c[0], r)})=0,"",'
                                            + "+".join(lb.ref("Categoria", x, r) for x in _c) + ")"), F_MILES, 13))
    lb.hoja_series("Categoria_aa", cols)   # primera pasada: registra la columna del nivel sumado
    for nombre, hoja, col in CATEGORIAS_AA:
        h, cc = ("Categoria_aa", f"{nombre} (miles)") if isinstance(col, list) else (hoja, col)
        cols += [(f"{nombre}: dif. a/a (miles)", lag(h, cc, 12), F_MILES, 13),
                 (f"{nombre}: var. a/a (%)", lagv(h, cc, 12), F_PCT, 13),
                 (f"{nombre}: dif. t/t (miles)", lag(h, cc, 1), F_MILES, 13)]
    lb.hoja_series("Categoria_aa", cols)

    # 5) Estacional: dif. t/t por mes calendario
    anios = list(range(2010, t.year + 1))
    filas, fmts = [], {}
    for nombre, (a0, a1) in ESTACIONALES:
        col = f"{nombre}: dif. t/t (miles)"
        filas.append([f"{nombre}: diferencia t/t (miles de ocupados) por mes calendario"])
        enc = ["Mes"] + [str(a) for a in anios] + [f"Mín {a0}-{a1}", f"Máx {a0}-{a1}", f"Prom. {a0}-{a1}"]
        filas.append(enc)
        r0 = len(filas) + 1
        for m in range(1, 13):
            r = len(filas) + 1
            fila = [m]
            for a in anios:
                fila.append(f"=IFERROR(INDEX({lb.rango('Categoria_aa', col)},MATCH(DATE({a},$A{r},1),"
                            f"{lb.rango_fechas('Categoria_aa')},0)),\"\")")
            ini, fin = _letra(2 + anios.index(a0)), _letra(2 + anios.index(a1))
            rng = f"{ini}{r}:{fin}{r}"
            fila += [f"=MIN({rng})", f"=MAX({rng})", f"=IFERROR(AVERAGE({rng}),\"\")"]
            filas.append(fila)
            fmts[r] = F_MILES
        filas.append([])
        del r0
    lb.hoja_libre("Estacional", filas, anchos={1: 8})

    # 6) Resumen (Cuadro 1, Cuadro 2 y ranking de sectores) para el trimestre de C1
    lb.hoja_libre("Resumen", _resumen(lb, t))
    return lb


def _resumen(lb, t):
    k = ANIOS_CUADRO
    filas = [["Trimestre (último mes; cámbialo para ver otro):", None, t.to_pydatetime(),
              '=TEXT(EDATE(C1,-2),"mmm")&"-"&TEXT(C1,"mmm yyyy")']]
    sel = "$C$1"
    fechas = (["DATE(2019,MONTH($C$1),1)"] + [f"EDATE($C$1,{-12 * j})" for j in range(k - 1, -1, -1)]
              + ["EDATE($C$1,-1)"])
    nombres = ["2019"] + [f'=TEXT({f},"yyyy")' for f in fechas[1:-1]] + ["Trim. anterior"]

    def busca(hoja, col, fecha):
        return f"IFERROR(INDEX({lb.rango(hoja, col)},MATCH({fecha},{lb.rango_fechas(hoja)},0)),\"\")"

    # Cuadro 1
    filas += [[], ["Cuadro 1: Estadísticas generales del mercado laboral"]]
    filas.append(["Indicador"] + nombres + ["Var. a/a", "Var. t/t"])
    filas.append(["(trimestre)"] + [f"={f}" for f in fechas])
    actual, previo, anio_ant = _letra(2 + k), _letra(3 + k), _letra(1 + k)
    for nombre, hoja, col, tipo in CUADRO1:
        r = len(filas) + 1
        fila = [nombre] + [f"={busca(hoja, col, f)}" for f in fechas]
        if tipo == "pp":
            fila += [f'=IFERROR({actual}{r}-{anio_ant}{r},"")', f'=IFERROR({actual}{r}-{previo}{r},"")']
        else:
            fila += [f'=IFERROR(({actual}{r}/{anio_ant}{r}-1)*100,"")', f'=IFERROR(({actual}{r}/{previo}{r}-1)*100,"")']
        filas.append(fila)
    filas.append(["Nota: variaciones de las tasas en pp; fuerza de trabajo y horas en %. Fuente: INE."])

    # Cuadro 2
    filas += [[], ["Cuadro 2: Ocupados (miles)"]]
    filas.append(["Grupo", "Subdivisión"] + nombres + ["Var. a/a (%)", "Var. t/t (%)"])
    filas.append([None, "(trimestre)"] + [f"={f}" for f in fechas])
    actual, previo, anio_ant = _letra(3 + k), _letra(4 + k), _letra(2 + k)
    for grupo, nombre, hoja, col, sa in CUADRO2:
        r = len(filas) + 1
        fila = [grupo, nombre] + [f"={busca(hoja, col, f)}" for f in fechas]
        fila.append(f'=IFERROR(({actual}{r}/{anio_ant}{r}-1)*100,"")')
        if sa:
            fila.append(f'=IFERROR(({busca(sa[0], sa[1], sel)}/{busca(sa[0], sa[1], "EDATE($C$1,-1)")}-1)*100,"")')
        else:
            fila.append(f'=IFERROR(({actual}{r}/{previo}{r}-1)*100,"")')
        filas.append(fila)
    filas.append(["Nota: la var. t/t de hombres, mujeres y total es la de la serie desestacionalizada; el resto, "
                  "de la serie original. Fuente: INE."])

    # Ranking de sectores
    filas += [[], ["Sectores: diferencia a/a de ocupados (miles) en el trimestre de C1"]]
    filas.append(["Sector", "Dif. a/a (miles)", "Incidencia (pp)", None, "Mayores alzas", "Miles", None,
                  "Mayores caídas", "Miles"])
    r_ini = len(filas) + 1
    ramas = [r for r, _k, _l in RAMAS if not r.startswith("No sabe")]
    for i, s in enumerate(ramas):
        r = len(filas) + 1
        fila = [s, f"={busca('Rama_aa', f'{s}: dif. a/a (miles)', sel)}",
                f"={busca('Rama_aa', f'{s}: incidencia (pp)', sel)}"]
        if i < 3:
            n = i + 1
            rng_v, rng_n = f"$B${r_ini}:$B${r_ini + len(ramas) - 1}", f"$A${r_ini}:$A${r_ini + len(ramas) - 1}"
            fila += [None, f'=IFERROR(INDEX({rng_n},MATCH(LARGE({rng_v},{n}),{rng_v},0)),"")',
                     f'=IFERROR(LARGE({rng_v},{n}),"")', None,
                     f'=IFERROR(INDEX({rng_n},MATCH(SMALL({rng_v},{n}),{rng_v},0)),"")',
                     f'=IFERROR(SMALL({rng_v},{n}),"")']
        filas.append(fila)
    return filas


def leeme(lb, t, fuente_sa=""):
    filas = [["Base_ENE.xlsx: datos de la Encuesta Nacional de Empleo (INE) y cálculos de la Minuta ENE"],
             [f"Actualizado: {dt.date.today():%d-%m-%Y}, con datos hasta el trimestre {etiqueta_trimestre(t, True)}."],
             [],
             ["Disposición: en todas las hojas de series, fila 1 = encabezados y desde la fila 2 un trimestre móvil "
              "por fila (A = Fecha, último mes del trimestre; B = trimestre). La fila N es el mismo trimestre en "
              "todas las hojas."],
             ["minuta_ene.py reescribe estas hojas y columnas en cada corrida (desde A1). Las columnas a la derecha "
              "y las hojas propias (gráficos internos, etc.) se conservan."],
             [],
             ["Hoja", "Contenido"]]
    textos = {
        "Indicadores": "Indicadores principales (ambos sexos, (H) hombres, (M) mujeres): PET, fuerza de trabajo, "
                       "ocupados, desocupados, fuera de la FT y tasas.",
        "SA": "Cifras con ajuste estacional del INE: tasa de desocupación oficial y ajustada; FT, ocupados y "
              "desocupados ajustados. Desde la columna R: tasas de participación y de ocupación desestacionalizadas "
              "por la Minuta (X-13ARIMA-SEATS con calendario chileno: desestacionalizacion_x13.py y Calendario_Chile.xlsx "
              "del Manual de Estilo); el INE no las publica.",
        "Categoria": "Ocupados según categoría en la ocupación (CISE-93), desde 2010.",
        "Categoria_CISO": "Ocupados según situación en la ocupación (CISO-18), desde 2020 (incluye contratistas "
                          "dependientes).",
        "Rama": "Ocupados según rama de actividad económica (CIIU Rev.4 CL), desde 2013.",
        "Informalidad": "Ocupados formales e informales y tasa de ocupación informal, desde jul-sep 2017.",
        "Horas": "Ocupados por tramo de horas, tiempo parcial y promedios de horas efectivas y habituales.",
        "Ausentes": "Ocupados presentes y ausentes.",
        "Complementarios": "Indicadores complementarios: fuerza de trabajo potencial, presión laboral y SU1 a SU4.",
        "Cotizantes": "Cotizantes dependientes: estimación de la ENE con su intervalo de confianza y registros "
                      "de la Superintendencia de Pensiones (SP; llegan con rezago).",
        "Calculos": "Fórmulas: variaciones a/a y t/t, diferencias en pp, brecha con el nivel prepandemia "
                    "(dic-feb 2020, SA) y cotizantes SP vs ENE.",
        "Rama_aa": "Fórmulas: diferencia a/a de ocupados por sector (miles) e incidencia en la variación anual del "
                   "empleo total (pp). Servicios (agregado) = " + ", ".join(SERVICIOS) + ".",
        "Categoria_aa": "Fórmulas: diferencias a/a y t/t (miles) y variación a/a (%) por categoría y formalidad.",
        "Estacional": "Fórmulas: diferencia t/t por mes calendario (años en columnas) y mín., máx. y promedio "
                      "del período de referencia (para los gráficos de variación mensual).",
        "Resumen": "Fórmulas: Cuadro 1, Cuadro 2 y ranking de sectores para el trimestre de la celda C1 (por "
                   "defecto el último; se puede cambiar).",
    }
    for h, txt in textos.items():
        filas.append([h, txt + (f" Unidad: {UNIDADES[h]}." if h in UNIDADES else "")])
    filas += [[], ["Fuente: INE, Encuesta Nacional de Empleo (cuadros estadísticos, series vigentes) y "
                   "Superintendencia de Pensiones (vía INE)."]]
    if fuente_sa:
        filas.append([fuente_sa])
    lb.hoja_libre("Léeme", filas, anchos={1: 16, 2: 120})


# ─────────────────────────────────────────────────────────────────────────────
# escritura
# ─────────────────────────────────────────────────────────────────────────────

ORDEN = ["Léeme", "Resumen"] + HOJAS_DATOS + ["Calculos", "Rama_aa", "Categoria_aa", "Estacional"]


def _valor(v):
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if isinstance(v, np.generic):
        return v.item()
    return v


def crear_xlsx(lb, ruta, hojas=None):
    """Libro nuevo (openpyxl) con formato: encabezados en rojo, fechas mmm-yy, anchos y paneles fijos.
    hojas: solo esas (por defecto, todas las de ORDEN)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    wb.remove(wb.active)
    rojo, gris = PatternFill("solid", start_color="EC0000"), PatternFill("solid", start_color="F2F2F2")
    for nombre in (hojas or ORDEN):
        h = lb.hojas[nombre]
        ws = wb.create_sheet(nombre)
        for fila in h["filas"]:
            ws.append([_valor(v) for v in fila])
        if h.get("libre"):
            for (col, ancho) in h["anchos"].items():
                ws.column_dimensions[_letra(col)].width = ancho
            if nombre == "Resumen":
                _formato_resumen(ws, rojo, gris)
            elif nombre == "Estacional":
                for fila in ws.iter_rows():
                    if fila[0].value == "Mes":
                        for c in fila:
                            if c.value is not None:
                                c.font, c.fill = Font(bold=True, color="FFFFFF"), rojo
                    elif isinstance(fila[0].value, str):
                        fila[0].font = Font(bold=True)
                    else:
                        for c in fila[1:]:
                            c.number_format = F_MILES
                for j in range(2, ws.max_column + 1):
                    ws.column_dimensions[_letra(j)].width = 9
            elif nombre == "Léeme":
                ws["A1"].font = Font(bold=True, size=13, color="EC0000")
                for c in ws[7]:
                    c.font = Font(bold=True)
                for fila in ws.iter_rows(min_row=8):
                    fila[1].alignment = Alignment(wrap_text=True, vertical="top")
            continue
        for j, (fmt, ancho) in enumerate(zip(h["formatos"], h["anchos"]), start=1):
            ws.column_dimensions[_letra(j)].width = ancho
            if fmt:
                for (c,) in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                    c.number_format = fmt
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = rojo
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 48
        ws.freeze_panes = "C2"
    try:
        wb.save(ruta)
    except PermissionError:
        raise SystemExit(f"No pude guardar {ruta}: está abierto. Ciérralo y vuelve a correr.")
    return ruta


def _formato_resumen(ws, rojo, gris):
    from openpyxl.styles import Font
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 24
    for j in range(3, 12):
        ws.column_dimensions[_letra(j)].width = 12
    ws["A1"].font = Font(bold=True)
    ws["C1"].number_format = F_FECHA
    ws["C1"].fill = PatternFillAmarillo()
    for fila in ws.iter_rows(min_row=2):
        a = fila[0].value
        if isinstance(a, str) and a.startswith(("Cuadro", "Sectores")):
            fila[0].font = Font(bold=True, size=12, color="EC0000")
        elif a in ("Indicador", "Grupo", "Sector"):
            for c in fila:
                if c.value is not None:
                    c.font, c.fill = Font(bold=True, color="FFFFFF"), rojo
        elif a == "(trimestre)" or (len(fila) > 1 and fila[1].value == "(trimestre)"):
            for c in fila:
                c.number_format = F_FECHA
                c.fill = gris
        elif isinstance(a, str) and a.startswith("Nota"):
            fila[0].font = Font(italic=True, size=9, color="595959")
        else:
            for c in fila[1:]:
                c.number_format = "#,##0.0"
            if a == "" or (len(fila) > 1 and fila[1].value == "Total"):
                for c in fila:
                    c.font = Font(bold=True)


def PatternFillAmarillo():  # noqa: N802
    from openpyxl.styles import PatternFill
    return PatternFill("solid", start_color="FFF2CC")
