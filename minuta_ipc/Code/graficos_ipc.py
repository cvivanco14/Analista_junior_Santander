"""Gráficos de la minuta IPC (matplotlib), en formato Santander.

Las imágenes no llevan título, unidad ni fuente: el documento y la presentación los escriben fuera de la imagen
("Gráfico N: título", unidad bajo el título y "Fuente: ..." abajo), como en la Minuta de Remuneraciones.
Colores de formato_graficos.PALETA: rojo, negro, turquesa, amarillo y gris.
"""

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import matplotlib.ticker as mticker  # noqa: E402
import pandas as pd  # noqa: E402

ROJO, NEGRO, TURQUESA, AMARILLO, GRIS = "#EC0000", "#000000", "#4DC4CA", "#FFAE42", "#B2B2B2"
GRIS_BANDA, GRILLA, TEXTO = "#DADADA", "#E5E5E5", "#333333"
COLORES = [ROJO, NEGRO, TURQUESA, AMARILLO, GRIS, "#9E3667"]
AZUL = TURQUESA   # el anexo de subclases usa AZUL para el promedio histórico
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
TAM = (6.6, 4.0)

plt.rcParams.update({
    "font.family": "sans-serif", "font.sans-serif": ["Arial", "Helvetica", "Liberation Sans", "DejaVu Sans"],
    "font.size": 11, "axes.spines.top": False, "axes.spines.right": False, "axes.spines.left": False,
    "axes.edgecolor": GRIS, "axes.grid": True, "axes.grid.axis": "y", "axes.axisbelow": True,
    "grid.color": GRILLA, "grid.linewidth": 0.8, "ytick.left": False, "xtick.color": TEXTO, "ytick.color": TEXTO,
    "legend.frameon": False, "savefig.dpi": 200,
})


def _num(dec=1):
    def f(x, _p=None):
        return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return mticker.FuncFormatter(f)


def _figura():
    fig, ax = plt.subplots(figsize=TAM)
    fig.subplots_adjust(top=0.86, bottom=0.11, left=0.09, right=0.91)
    return fig, ax


def _leyenda(fig, handles, ncol=None):
    fig.legend(handles=handles, loc="upper center", bbox_to_anchor=(0.5, 0.995),
               ncol=ncol or len(handles), fontsize=9.5, handlelength=1.4, columnspacing=1.0)


def _eje_tiempo(ax, periodos, linea_canasta=None):
    x = range(len(periodos))
    marcas = [i for i, p in enumerate(periodos) if p.month == 1]
    ax.set_xticks(marcas, [str(periodos[i].year) for i in marcas], fontsize=9.5)
    ax.set_xlim(-1, len(periodos))
    ax.tick_params(axis="x", length=0)
    if linea_canasta is not None and linea_canasta in list(periodos):
        ax.axvline(list(periodos).index(linea_canasta) + 0.5, color=GRIS, ls=":", lw=1.2)
    return x


def _ultimo(ax, x, valores, color, dec=1):
    """Etiqueta del último dato (formato Santander)."""
    v = pd.Series(list(valores)).dropna()
    if len(v):
        i = v.index[-1]
        ax.annotate(_num(dec)(v.iloc[-1]), (list(x)[i], v.iloc[-1]), xytext=(4, 0), textcoords="offset points",
                    fontsize=9, fontweight="bold", color=color, va="center")


def _guardar(fig, ruta):
    fig.savefig(ruta)
    plt.close(fig)
    return ruta


def lineas_barras(ruta, lineas: dict, barras: pd.Series = None, linea_canasta=None, dec=1,
                  etiqueta_barras="Var. % m/m (der.)", meta=None):
    """Líneas en el eje izquierdo y, opcionalmente, barras grises en el eje derecho. 'meta': línea horizontal."""
    fig, ax = _figura()
    periodos = next(iter(lineas.values())).index
    x = _eje_tiempo(ax, periodos, linea_canasta)
    handles = []
    if barras is not None:
        ax2 = ax.twinx()
        handles.append(ax2.bar(x, barras.reindex(periodos).values, color=GRIS_BANDA, width=0.8,
                               label=etiqueta_barras))
        ax2.grid(False)
        ax2.yaxis.set_major_formatter(_num(1))
        for lado in ("top", "left", "right"):
            ax2.spines[lado].set_visible(False)
        ax2.tick_params(axis="y", length=0)
        ax.set_zorder(ax2.get_zorder() + 1)
        ax.patch.set_visible(False)
    for (etq, s), color in zip(lineas.items(), COLORES):
        valores = s.reindex(periodos).values
        handles += ax.plot(x, valores, color=color, lw=2.25, label=etq)
        _ultimo(ax, x, valores, color, dec)
    if meta is not None:
        handles += [ax.axhline(meta, color=NEGRO, lw=1, ls=(0, (4, 3)), label=f"Meta {_num(0)(meta)}%")]
    ax.yaxis.set_major_formatter(_num(dec))
    ax.margins(y=0.08)
    _leyenda(fig, handles, ncol=min(len(handles), 4))
    return _guardar(fig, ruta)


def barras_mes(ruta, variacion: pd.Series, incid: pd.Series):
    """Variación m/m e incidencia por agregado para el mes."""
    fig, ax = _figura()
    n = range(len(variacion))
    h1 = ax.bar([i - 0.2 for i in n], variacion.values, width=0.4, color=ROJO, label="Var. % m/m")
    h2 = ax.bar([i + 0.2 for i in n], incid.values, width=0.4, color=GRIS, label="Incidencia (pp.)")
    ax.axhline(0, color=GRIS, lw=0.8)
    ax.set_xticks(list(n), [s.replace(" ", "\n", 1) for s in variacion.index], fontsize=9)
    ax.tick_params(axis="x", length=0)
    ax.yaxis.set_major_formatter(_num(1))
    ax.margins(y=0.12)
    _leyenda(fig, [h1, h2])
    return _guardar(fig, ruta)


def incidencias_apiladas(ruta, total: pd.Series, componentes: dict, linea_canasta=None):
    fig, ax = _figura()
    fig.subplots_adjust(top=0.80)
    periodos = total.index
    x = list(_eje_tiempo(ax, periodos, linea_canasta))
    pos = [0.0] * len(x)
    neg = [0.0] * len(x)
    handles = []
    for (etq, s), color in zip(componentes.items(), [GRIS, TURQUESA, AMARILLO, ROJO, "#9E3667"]):
        v = s.reindex(periodos).fillna(0).values
        base = [pos[i] if v[i] >= 0 else neg[i] for i in range(len(v))]
        handles.append(ax.bar(x, v, bottom=base, width=0.85, color=color, label=etq))
        for i in range(len(v)):
            if v[i] >= 0:
                pos[i] += v[i]
            else:
                neg[i] += v[i]
    handles += ax.plot(x, total.values, color=NEGRO, lw=2.25, label="IPC total")
    _ultimo(ax, x, total.values, NEGRO)
    ax.yaxis.set_major_formatter(_num(1))
    _leyenda(fig, handles, ncol=3)
    return _guardar(fig, ruta)


def difusion(ruta, hist: pd.DataFrame, previo: pd.Series, actual: pd.Series, anio_actual: int):
    """Banda mín–máx y promedio 2019-2022, año anterior (línea) y año actual (rombos)."""
    fig, ax = _figura()
    x = range(1, 13)
    banda = ax.fill_between(x, hist["min"], hist["max"], color=GRIS_BANDA, lw=0, label="Mín-Máx 2019-22")
    handles = [banda]
    handles += ax.plot(x, hist["prom"], color=TURQUESA, lw=2.25, label="Prom. 2019-22")
    handles += ax.plot(x, previo.reindex(x).values, color=NEGRO, lw=1.75, label=str(anio_actual - 1))
    handles += ax.plot(x, actual.reindex(x).values, ls="none", marker="D", ms=6, color=ROJO,
                       label=str(anio_actual))
    ax.set_xticks(list(x), MESES, fontsize=10)
    ax.tick_params(axis="x", length=0)
    ax.yaxis.set_major_formatter(_num(0))
    ax.margins(y=0.1)
    _leyenda(fig, handles)
    return _guardar(fig, ruta)
