# -*- coding: utf-8 -*-
r"""Datos de la Minuta IPEC (Índice de Percepción de la Economía, GfK Adimark, publicado en la BDE del
Banco Central de Chile).

1. Descarga las series del IPEC (índice y sus cinco componentes) y el IMCE sin minería (para comparar
   confianza de consumidores y de empresas) desde la API del BCCh (con formato_graficos.py) y deja el
   CSV en Inputs\ipec.csv.
2. Actualiza el Excel de bases Outputs\Base_IPEC.xlsx (siempre con ese nombre), con la misma lógica que
   Base_IMCE.xlsx:
     - si no existe, lo crea (hojas IPEC, Promedios, Grafs y Léeme; Grafs con gráficos de Excel);
     - hoja IPEC: fila 2 código BDE, fila 3 nombre, datos desde la fila 4;
     - hoja Promedios: con fórmulas de Excel sobre la hoja IPEC (IPEC recalculado como promedio de los
       cinco componentes, subíndice de condiciones actuales y subíndice de expectativas);
     - el archivo NUNCA se sobrescribe ni se borra una hoja: en cada hoja solo se escriben las
       columnas del script (ubicadas por su nombre en la fila 3) y se agregan los meses nuevos al
       final; columnas, fórmulas, hojas y gráficos propios se conservan, y los gráficos se extienden
       hasta el último mes.
   Si el archivo lo guardó Excel y tiene gráficos, lo actualiza con Excel (xlwings) cuando está
   disponible; si no, con openpyxl dejando un respaldo en Outputs\respaldo.

Carpetas (relativas a este script; sirven para cualquier usuario):
    <IPEC>\Code\      datos_ipec.py y minuta_ipec.py
    <IPEC>\Inputs\    ipec.csv (descarga)
    <IPEC>\Outputs\   Base_IPEC.xlsx (bases y cálculos) y la minuta: PPTX, PDF y _datos.xlsx

Uso (no hay que editar nada):
    python datos_ipec.py                 # descarga y actualiza Inputs y Outputs\Base_IPEC.xlsx
    python datos_ipec.py --sin-descarga  # solo rehace Base_IPEC.xlsx con el Inputs\ipec.csv existente

Credenciales: las maneja formato_graficos.py (API token BDE_TOKEN, o usuario y clave BDE_USER/BDE_PASS,
desde variables de entorno o el Llavero); nunca se escriben en el código (ver README principal).
"""
import argparse
import datetime as dt
import math
import os
import re
import shutil
import sys
import unicodedata
import zipfile
from pathlib import Path

import pandas as pd

CODE = Path(__file__).resolve().parent
PROYECTO = CODE.parent
INPUTS = PROYECTO / "Inputs"
OUT = PROYECTO / "Outputs"
CSV = INPUTS / "ipec.csv"
EXCEL = OUT / "Base_IPEC.xlsx"                 # salida: siempre Base_<proyecto>.xlsx
FECHA_INICIO = "2002-01-01"

MANUAL_ESTILO = Path("00_Administrativos") / "Manual de Estilo"
MANUAL_ESTILO_ANTERIOR = Path("Administrativos") / "Manual de Estilo"   # nombre anterior de la carpeta
BIBLIOTECA = Path("Estudios - Documentos") / "General"


# ─────────────────────────────────────────────────────────────────────────────
# Carpetas (formato_graficos.py en 00_Administrativos\Manual de Estilo, igual que la Minuta IMCE)
# ─────────────────────────────────────────────────────────────────────────────

ICLOUD = Path.home() / "Library" / "Mobile Documents" / "com~apple~CloudDocs"   # iCloud Drive (macOS)


def _raices_sincronizadas():
    """Carpetas de OneDrive/SharePoint/iCloud con 'Santander' (u OneDrive) en el nombre, de cualquier
    usuario: C:\\Users\\<usuario>\\... (Windows), ~/Library/CloudStorage/... e iCloud Drive (macOS)."""
    casa = Path.home()
    raices = []
    for base in (casa, casa / "Library" / "CloudStorage", ICLOUD):
        if base.is_dir():
            for raiz in sorted(base.iterdir()):
                if raiz.is_dir() and re.search(r"santander|onedrive|sharepoint", raiz.name, re.I):
                    raices.append(raiz)
    return raices


def _formato_en(raiz, profundidad=6):
    """Busca formato_graficos.py bajo 'raiz': primero en las rutas habituales y, en iCloud, en toda la
    carpeta (hasta 'profundidad' niveles). Avisa si iCloud lo tiene solo en la nube."""
    rutas = []
    for me in (MANUAL_ESTILO, MANUAL_ESTILO_ANTERIOR):
        rutas += [raiz / BIBLIOTECA / me, raiz / "General" / me, raiz / me]
        for sub in sorted(p for p in raiz.iterdir() if p.is_dir() and not p.name.startswith(".")):
            rutas += [sub / BIBLIOTECA / me, sub / "General" / me, sub / me]
    for r in rutas:
        if (r / "formato_graficos.py").is_file():
            return r
    if ICLOUD not in raiz.parents:
        return None
    base = len(raiz.parts)
    for carpeta, dirs, archivos in os.walk(raiz):
        dirs[:] = [d for d in dirs if not d.startswith(".")] if len(Path(carpeta).parts) - base < profundidad else []
        if "formato_graficos.py" in archivos:
            return Path(carpeta)
        if ".formato_graficos.py.icloud" in archivos:   # iCloud lo dejó solo en la nube
            sys.exit(f"formato_graficos.py está en iCloud pero no descargado en este Mac:\n    {carpeta}\n"
                     "Ábrelo en Finder y elige 'Descargar ahora' (o 'Mantener descargado'), y vuelve a correr.")
    return None


def _carpeta_formato() -> Path:
    """Carpeta de formato_graficos.py: 00_Administrativos/Manual de Estilo de la biblioteca de Estudios."""
    candidatos = []
    if os.environ.get("FORMATO_GRAFICOS_DIR"):
        candidatos.append(Path(os.environ["FORMATO_GRAFICOS_DIR"]))
    # 1) subiendo desde la carpeta de este script (...\General\...\IPEC\Code)
    for p in [CODE, *CODE.parents]:
        candidatos += [p / MANUAL_ESTILO, p / MANUAL_ESTILO_ANTERIOR, p / "formato"]   # "formato": repositorio
    for carpeta in candidatos:
        if (carpeta / "formato_graficos.py").is_file():
            return carpeta
    # 2) carpetas sincronizadas: OneDrive/SharePoint (Windows y macOS) e iCloud Drive (macOS)
    for raiz in _raices_sincronizadas():
        carpeta = _formato_en(raiz)
        if carpeta:
            return carpeta
    sys.exit("No encuentro formato_graficos.py. Debe estar en\n"
             f"    ...\\{BIBLIOTECA}\\{MANUAL_ESTILO}\n"
             "(también se busca en OneDrive/SharePoint y en la carpeta Santander de iCloud Drive).\n"
             "Para indicar otra carpeta: variable FORMATO_GRAFICOS_DIR.")


sys.path.insert(0, str(_carpeta_formato()))
import formato_graficos as fg  # noqa: E402

print(f"Formato: {fg.__file__} (versión {getattr(fg, 'VERSION', 'anterior a 2026-11-24')})")


# ─────────────────────────────────────────────────────────────────────────────
# Series: (clave, código BDE, nombre de la columna en Base_IPEC.xlsx, nombre corto para los gráficos)
# ─────────────────────────────────────────────────────────────────────────────

SERIES = [
    ("ipec", "F089.IPE.IND.75M2.M", "IPEC", "IPEC"),
    ("personal_actual", "F089.IPE.IND.70M2.M", "Situación económica personal actual", "Personal actual"),
    ("pais_actual", "F089.IPE.IND.71M2.M", "Situación económica del país actual", "País actual"),
    ("pais_12m", "F089.IPE.IND.72M2.M", "Situación económica del país a 12 meses", "País a 12 meses"),
    ("pais_5a", "F089.IPE.IND.73M2.M", "Situación económica del país a 5 años", "País a 5 años"),
    ("consumo", "F089.IPE.IND.74M2.M", "Expectativas de consumo de artículos para el hogar", "Consumo hogar"),
    # para comparar confianza de consumidores y de empresas (ICARE/UAI)
    ("imce_sin_mineria", "G089.IME.IND.A04.M", "IMCE sin minería", "IMCE sin minería"),
]
CLAVES = [k for k, *_ in SERIES]
CODIGO = {k: c for k, c, _, _ in SERIES}
NOMBRE = {k: n for k, _, n, _ in SERIES}
CORTO = {k: c for k, _, _, c in SERIES}
COMPONENTES = ["personal_actual", "pais_actual", "pais_12m", "pais_5a", "consumo"]

# Subíndices (promedio simple de componentes): (nombre de columna, componentes). El IPEC es el promedio
# simple de los cinco componentes (exacto desde 2019; diferencias < 0,1 p. desde 2008).
PROMEDIOS = [("IPEC (promedio de componentes)", COMPONENTES),
             ("Condiciones actuales", ["personal_actual", "pais_actual"]),
             ("Expectativas", ["pais_12m", "pais_5a", "consumo"])]


def cargar() -> pd.DataFrame:
    """Series del IPEC desde Inputs/ipec.csv (columnas = claves de SERIES)."""
    if not CSV.is_file():
        sys.exit(f"No encuentro {CSV}. Corre primero: python datos_ipec.py")
    m = pd.read_csv(CSV, index_col=0, parse_dates=True).asfreq("MS")
    return m.reindex(columns=CLAVES)   # series que falten (ej. CSV antiguo) quedan vacías


def promedios(m: pd.DataFrame) -> pd.DataFrame:
    """Subíndices de PROMEDIOS (promedio simple; solo meses con todos los componentes)."""
    return pd.DataFrame({n: m[ks].mean(axis=1, skipna=False) for n, ks in PROMEDIOS})


# ─────────────────────────────────────────────────────────────────────────────
# Descarga (API BDE del BCCh vía formato_graficos)
# ─────────────────────────────────────────────────────────────────────────────

def descargar() -> pd.DataFrame:
    INPUTS.mkdir(exist_ok=True)
    anterior = pd.read_csv(CSV, index_col=0, parse_dates=True) if CSV.is_file() else pd.DataFrame()
    try:   # todas las series en una consulta
        m = fg.bde([CODIGO[k] for k in CLAVES], nombres=CLAVES, desde=FECHA_INICIO)
    except SystemExit:
        raise
    except Exception as e:  # noqa: BLE001
        texto = f"{type(e).__name__} {e}".lower()
        if "invalid" in texto and ("password" in texto or "credential" in texto):
            sys.exit("El Banco Central rechazó el token (variable BDE_TOKEN / BCCH_API_token o Llavero).\n"
                     "Revisa la sección «Si aparece Invalid username or password» del README de imce.")
        if anterior.empty:
            sys.exit(f"No pude conectarme a la API del BCCh: {e}")
        print(f"  ⚠️ No pude descargar ({e}); sigo con el {CSV.name} existente.")
        return cargar()
    m.index = m.index.to_period("M").to_timestamp()
    m = m.reindex(columns=CLAVES).sort_index()
    for k in CLAVES:   # serie que viene vacía: se conserva el dato anterior
        if m[k].isna().all() and k in anterior:
            print(f"  ⚠️ {k} ({CODIGO[k]}) vino vacía; conservo la del CSV anterior")
            m[k] = anterior[k].reindex(m.index)
    m.index.name = "fecha"
    m.to_csv(CSV)
    print(f"  ✅ {CSV.name}: {m.shape[1]} series, último dato IPEC {m['ipec'].dropna().index.max():%Y-%m}")
    return m.asfreq("MS")


# ─────────────────────────────────────────────────────────────────────────────
# Excel de bases (Outputs/Base_IPEC.xlsx): misma lógica que Base_IMCE.xlsx
# ─────────────────────────────────────────────────────────────────────────────

FILA_CODIGO, FILA_TITULOS, FILA_DATOS = 2, 3, 4
HOJAS_DEL_SCRIPT = ["IPEC", "Promedios", "Léeme"]   # hojas con formato simple puesto por el script


def _norm(s):
    s = unicodedata.normalize("NFD", str(s) if s is not None else "")
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", s.strip().lower()).replace("–", "-").replace("—", "-")


def _mes(v):
    try:
        t = pd.Timestamp(v)
    except (ValueError, TypeError):
        return None
    return None if pd.isna(t) else t.to_period("M").to_timestamp()


def _letra(col):
    """1 -> A, 27 -> AA."""
    s = ""
    while col:
        col, r = divmod(col - 1, 26)
        s = chr(65 + r) + s
    return s


def _valor(v):
    return None if v is None or (isinstance(v, float) and math.isnan(v)) else float(v)


class _LibroOpenpyxl:
    """Edita el .xlsx con openpyxl (no necesita Excel). Conserva estilos y los gráficos que lee."""

    def __init__(self, ruta):
        from openpyxl import load_workbook
        self.ruta = ruta
        self.wb = load_workbook(ruta)

    def hojas(self):
        return self.wb.sheetnames

    def _hoja(self, nombre):
        return self.wb[nombre] if nombre in self.wb.sheetnames else self.wb.create_sheet(nombre)

    def valores(self, nombre):
        return [list(r) for r in self.wb[nombre].iter_rows(values_only=True)]

    def escribir(self, nombre, fila, col, filas, formulas=False):
        from copy import copy
        ws = self._hoja(nombre)
        propia = nombre in HOJAS_DEL_SCRIPT
        for i, f in enumerate(filas):
            for j, v in enumerate(f):
                c = ws.cell(fila + i, col + j)
                if not propia and not c.has_style and c.row > FILA_DATOS:
                    arriba = ws.cell(c.row - 1, c.column)   # filas nuevas: formato de la fila de arriba
                    if arriba.has_style:
                        c._style = copy(arriba._style)
                c.value = v
                if propia:   # hojas del script: formato simple
                    if isinstance(v, (dt.date, pd.Timestamp)):
                        c.number_format = "mmm-yy"
                    elif isinstance(v, float) or (formulas and isinstance(v, str) and v.startswith("=")):
                        c.number_format = "0.0"

    def ancho(self, nombre, col, ancho):
        self._hoja(nombre).column_dimensions[_letra(col)].width = ancho

    def guardar(self):
        self.wb.save(self.ruta)

    def cerrar(self):
        pass


class _LibroExcel:
    """Edita el .xlsx con Excel (xlwings): conserva todo lo que Excel guarda."""

    def __init__(self, ruta):
        import xlwings as xw
        self.app = xw.App(visible=False, add_book=False)
        self.app.display_alerts = False
        self.wb = self.app.books.open(str(ruta))

    def hojas(self):
        return [s.name for s in self.wb.sheets]

    def _hoja(self, nombre):
        if nombre not in self.hojas():
            self.wb.sheets.add(nombre, after=self.wb.sheets[-1])
        return self.wb.sheets[nombre]

    def valores(self, nombre):
        h = self.wb.sheets[nombre]
        ultima = h.used_range.last_cell
        return h.range((1, 1), (ultima.row, ultima.column)).options(ndim=2).value

    def escribir(self, nombre, fila, col, filas, formulas=False):
        if not filas:
            return
        if len({len(f) for f in filas}) > 1:   # filas de distinto largo (ej. Léeme): xlwings las rechaza juntas
            for i, f in enumerate(filas):
                if f:
                    self.escribir(nombre, fila + i, col, [list(f)], formulas)
            return
        hoja = self._hoja(nombre)
        rango = hoja.range((fila, col)).resize(len(filas), len(filas[0]))
        if fila > FILA_DATOS:   # filas nuevas: mismo formato que la fila de arriba
            hoja.range((fila - 1, col)).resize(1, len(filas[0])).copy()
            rango.paste(paste="formats")
        if formulas:
            rango.formula = [[("" if v is None else v) for v in f] for f in filas]   # fórmulas en inglés
        else:
            rango.value = filas

    def ancho(self, nombre, col, ancho):
        pass

    def guardar(self):
        self.wb.save()

    def cerrar(self):
        self.wb.close()
        self.app.quit()


def _guardado_por_openpyxl(ruta):
    """(lo guardó openpyxl por última vez, tiene gráficos)."""
    with zipfile.ZipFile(ruta) as z:
        app = z.read("docProps/app.xml").decode("utf-8", "ignore") if "docProps/app.xml" in z.namelist() else ""
        graficos = any(n.startswith(("xl/charts/", "xl/drawings/", "xl/pivotTables/")) for n in z.namelist())
    return "openpyxl" in app.lower(), graficos


def _abrir(ruta):
    de_openpyxl, graficos = _guardado_por_openpyxl(ruta)
    if graficos and not de_openpyxl:
        # guardado por Excel: con Excel (xlwings) no se pierde nada; si no, openpyxl con respaldo
        try:
            return _LibroExcel(ruta)
        except Exception as e:  # noqa: BLE001
            respaldo = OUT / "respaldo" / f"{ruta.stem}_{dt.date.today():%Y%m%d}.xlsx"
            respaldo.parent.mkdir(exist_ok=True)
            shutil.copy2(ruta, respaldo)
            print(f"  ⚠️ No pude abrir Excel con xlwings ({str(e)[:80]}). Actualizo con openpyxl, que "
                  f"conserva los gráficos pero puede simplificar parte de su formato.\n"
                  f"     Respaldo del archivo anterior: {respaldo}")
    return _LibroOpenpyxl(ruta)


def _tabla(libro, hoja, titulo, fila2, columnas, fechas, valor, formulas=False):
    """
    Actualiza una tabla por fecha (título en la fila 1, fila2 en la 2, nombres en la 3, datos desde la 4)
    SIN sobrescribir la hoja: solo escribe las columnas 'columnas' (las ubica por su nombre en la fila 3;
    las que falten se agregan al final), agrega al final los meses nuevos y deja intacto todo lo demás.
    valor(fecha, fila, nombre, letra) devuelve el valor o la fórmula de la celda; None conserva lo que
    ya tenía. letra(nombre) es la columna de otra serie de la misma hoja. Devuelve ({fecha: fila}, {nombre: letra}).
    """
    if hoja not in libro.hojas():
        libro.escribir(hoja, 1, 1, [[titulo], [""] + fila2, ["Periodo"] + columnas])
        libro.ancho(hoja, 1, 11)
        for j in range(len(columnas)):
            libro.ancho(hoja, j + 2, 16)
    v = libro.valores(hoja)
    v += [[] for _ in range(max(0, FILA_TITULOS - len(v)))]
    col = {_norm(t): j + 1 for j, t in enumerate(v[FILA_TITULOS - 1]) if t is not None}
    if "periodo" not in col:
        sys.exit(f"No encuentro 'Periodo' en la fila {FILA_TITULOS} de la hoja {hoja}.")
    c_per = col["periodo"]
    filas = {}
    for i in range(FILA_DATOS - 1, len(v)):
        d = _mes(v[i][c_per - 1]) if len(v[i]) >= c_per and v[i][c_per - 1] is not None else None
        if d is None:
            break
        filas[d] = i + 1
    ultima = max(filas.values(), default=FILA_DATOS - 1)
    desde = max(filas, default=pd.Timestamp.min)
    nuevas = sorted(d for d in fechas if d > desde)
    for d in nuevas:
        ultima += 1
        filas[d] = ultima
    if nuevas:
        libro.escribir(hoja, filas[nuevas[0]], c_per, [[d.to_pydatetime()] for d in nuevas])
    sig = max(col.values()) + 1
    for nombre, f2 in zip(columnas, fila2):
        if _norm(nombre) not in col:
            libro.escribir(hoja, FILA_CODIGO, sig, [[f2], [nombre]])
            col[_norm(nombre)] = sig
            sig += 1
    letra = lambda nombre: _letra(col[_norm(nombre)])  # noqa: E731
    por_fila = {r: d for d, r in filas.items()}
    for nombre in columnas:
        j = col[_norm(nombre)]
        bloque = []
        for r in range(FILA_DATOS, ultima + 1):
            d = por_fila.get(r)
            x = valor(d, r, nombre, letra) if d is not None else None
            if x is None:   # sin dato nuevo: se conserva lo que había
                x = v[r - 1][j - 1] if r - 1 < len(v) and j - 1 < len(v[r - 1]) else None
            bloque.append([x])
        libro.escribir(hoja, FILA_DATOS, j, bloque, formulas=formulas)
    return filas, {n: letra(n) for n in columnas}


def _crear_excel(ruta, n_filas):
    """Libro nuevo: hojas IPEC y Promedios (vacías, las llena _tabla) y Grafs con gráficos de Excel que
    leen esas hojas (filas 4 a 3 + n_filas; cada corrida los extiende hasta el último mes)."""
    from openpyxl import Workbook
    from openpyxl.chart import LineChart, Reference
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties

    wb = Workbook()
    wb.active.title = "IPEC"
    for nombre in ("Promedios", "Grafs"):
        wb.create_sheet(nombre)
    ult = FILA_DATOS + n_filas - 1
    colores = ["EC0000", "000000", "8E8E8E", "6FA8DC", "F4B183", "1F4E79"]

    def grafico(hoja, cols, titulo, celda):
        ch = LineChart()
        ch.title = titulo
        ch.y_axis.title = "Índice (0-100)"
        ch.y_axis.scaling.min, ch.y_axis.scaling.max = 0, 80
        ch.y_axis.majorGridlines = None
        ch.x_axis.number_format = "yyyy"
        ch.x_axis.majorTimeUnit = "years"
        ch.height, ch.width = 9, 22
        ch.legend.position = "b"
        ws = wb[hoja]
        for i, c in enumerate(cols):
            ref = Reference(ws, min_col=c, min_row=FILA_TITULOS, max_row=ult)
            ch.add_data(ref, titles_from_data=True)
            s = ch.series[-1]
            s.smooth = False
            s.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill=colores[i % len(colores)], w=22000))
        ch.set_categories(Reference(ws, min_col=1, min_row=FILA_DATOS, max_row=ult))
        wb["Grafs"].add_chart(ch, celda)

    # columnas según el orden con que _tabla crea las hojas: Periodo, luego SERIES / PROMEDIOS
    grafico("IPEC", [2], "IPEC", "A1")
    grafico("IPEC", [3, 4], "Situación actual: personal y del país", "N1")
    grafico("IPEC", [5, 6, 7], "Expectativas: país a 12 meses, a 5 años y consumo", "A20")
    grafico("Promedios", [3, 4], "Subíndices: condiciones actuales y expectativas", "N20")
    wb["Grafs"]["A39"] = ("Gráficos sobre las hojas IPEC y Promedios; cada corrida de datos_ipec.py los extiende "
                          "hasta el último mes.")
    # las hojas IPEC y Promedios quedan sin títulos: _tabla las reconoce como nuevas por la fila 3 vacía
    wb.save(ruta)
    print(f"  🆕 Creé {ruta.name} (hojas IPEC, Promedios, Grafs y Léeme)")


def _extender_graficos(ruta, ultima):
    """Rangos de los gráficos sobre las hojas IPEC y Promedios (filas 3/4 a N) hasta la última fila."""
    patron = re.compile(r"((?:'(?:IPEC|Promedios)'|IPEC|Promedios)!\$[A-Z]{1,3}\$[34]:\$[A-Z]{1,3}\$)(\d+)")
    cache = re.compile(r"<(?:\w+:)?(?:numCache|strCache)>.*?</(?:\w+:)?(?:numCache|strCache)>", re.S)
    with zipfile.ZipFile(ruta) as z:
        partes = {i: z.read(i.filename) for i in z.infolist()}
    cambios = 0
    for info in list(partes):
        if not (info.filename.startswith("xl/charts/chart") and info.filename.endswith(".xml")):
            continue
        xml = partes[info].decode("utf-8")
        nuevo = patron.sub(lambda mt: mt.group(1) + str(ultima), xml)
        if nuevo != xml or cache.search(xml):
            nuevo = cache.sub("", nuevo)   # sin valores en caché: Excel y LibreOffice leen las celdas al abrir
            partes[info] = nuevo.encode("utf-8")
            cambios += 1
    if cambios:
        tmp = ruta.with_suffix(".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for info, datos in partes.items():
                z.writestr(info, datos)
        tmp.replace(ruta)
    return cambios


def _hoja_vacia(libro, hoja):
    if hoja not in libro.hojas():
        return True
    v = libro.valores(hoja)
    return len(v) < FILA_TITULOS or not any(x is not None for x in v[FILA_TITULOS - 1])


def _leeme(libro, m):
    ult = m["ipec"].dropna().index.max()
    lineas = [
        ["Excel de bases de la Minuta IPEC"],
        [f"Actualizado: {dt.datetime.now():%d-%m-%Y %H:%M}. Último dato: {ult:%m-%Y}."],
        ["Fuente: GfK Adimark, publicado en la Base de Datos Estadísticos del Banco Central de Chile "
         "(IMCE sin minería: ICARE/UAI)."],
        [""],
        ["Hoja", "Contenido"],
        ["IPEC", "IPEC y sus cinco componentes (índices de difusión 0-100; fila 2: código BDE; fila 3: nombre) "
                 "e IMCE sin minería."],
        ["Promedios", "Fórmulas sobre la hoja IPEC: IPEC como promedio simple de los cinco componentes "
                      "(exacto desde 2019), condiciones actuales (personal y país actual) y expectativas "
                      "(país a 12 meses, a 5 años y consumo de artículos para el hogar)."],
        ["Grafs", "Gráficos de Excel sobre IPEC y Promedios (se extienden hasta el último mes)."],
        [""],
        ["Sobre (bajo) 50 indica optimismo (pesimismo)."],
        ["El archivo nunca se sobrescribe: en cada hoja el script solo escribe sus columnas (por nombre, en la fila 3) "
         "y agrega los meses nuevos al final. Columnas, fórmulas, hojas y gráficos propios se conservan."],
        ["Se actualiza con: python datos_ipec.py (carpeta Code) o run_minuta_ipec.py."],
    ]
    libro.escribir("Léeme", 1, 1, lineas)
    libro.ancho("Léeme", 1, 14)
    libro.ancho("Léeme", 2, 110)


def actualizar_excel(m):
    OUT.mkdir(exist_ok=True)
    m = m[m.notna().any(axis=1)]
    if not EXCEL.is_file():
        _crear_excel(EXCEL, len(m))
    print(f"  📂 {EXCEL}")
    try:
        libro = _abrir(EXCEL)
    except PermissionError:
        sys.exit(f"{EXCEL.name} está abierto en Excel o bloqueado por OneDrive. Ciérralo y vuelve a correr.")
    try:
        if _hoja_vacia(libro, "IPEC"):
            libro.escribir("IPEC", 1, 1, [["Índice de percepción de la economía (IPEC) y sus componentes, "
                                           "GfK Adimark. Índices de difusión (0-100)."],
                                          [""] + [CODIGO[k] for k in CLAVES], ["Periodo"] + [NOMBRE[k] for k in CLAVES]])
            libro.ancho("IPEC", 1, 11)
            for j in range(len(CLAVES)):
                libro.ancho("IPEC", j + 2, 18)

        def v_ipec(d, r, nombre, letra):
            k = next(k for k in CLAVES if _norm(NOMBRE[k]) == _norm(nombre))
            x = m.at[d, k] if d in m.index else float("nan")
            return None if pd.isna(x) else _valor(x)

        filas, col_ipec = _tabla(libro, "IPEC", "", [CODIGO[k] for k in CLAVES], [NOMBRE[k] for k in CLAVES],
                                 list(m.index), v_ipec)
        letra_k = {k: col_ipec[NOMBRE[k]] for k in CLAVES}
        completas = set(m[COMPONENTES].dropna().index)

        if _hoja_vacia(libro, "Promedios"):
            libro.escribir("Promedios", 1, 1, [["Subíndices del IPEC: promedio simple de los componentes "
                                                "(fórmulas sobre la hoja IPEC)."],
                                               [""] + [" + ".join(CODIGO[k] for k in ks) for _, ks in PROMEDIOS],
                                               ["Periodo"] + [n for n, _ in PROMEDIOS]])
            libro.ancho("Promedios", 1, 11)
            for j in range(len(PROMEDIOS)):
                libro.ancho("Promedios", j + 2, 22)

        def v_prom(d, r, nombre, letra):
            if d not in completas or d not in filas:
                return None
            ks = next(ks for n, ks in PROMEDIOS if n == nombre)
            return f"=AVERAGE({','.join(f'IPEC!{letra_k[k]}{filas[d]}' for k in ks)})"

        filas_p, _ = _tabla(libro, "Promedios", "", [" + ".join(CODIGO[k] for k in ks) for _, ks in PROMEDIOS],
                            [n for n, _ in PROMEDIOS], sorted(filas), v_prom, formulas=True)
        _leeme(libro, m)
        try:
            libro.guardar()
        except PermissionError:
            sys.exit(f"No pude guardar {EXCEL.name}: está abierto en Excel. Ciérralo y vuelve a correr.")
    finally:
        libro.cerrar()
    ultima = max(filas.values())
    g = _extender_graficos(EXCEL, ultima)
    print(f"  💾 {EXCEL.name}: {len(filas)} meses en la hoja IPEC; hoja Promedios al día"
          + (f"; {g} gráficos extendidos hasta la fila {ultima}" if g else ""))
    return EXCEL


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--sin-descarga", action="store_true", help="usa el Inputs/ipec.csv existente")
    a = ap.parse_args(argv)
    print("=" * 60 + "\n  Minuta IPEC: datos\n" + "=" * 60)
    m = cargar() if a.sin_descarga else descargar()
    actualizar_excel(m)
    return m


if __name__ == "__main__":
    main()
