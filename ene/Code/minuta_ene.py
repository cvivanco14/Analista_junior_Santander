# -*- coding: utf-8 -*-
r"""Minuta ENE (Encuesta Nacional de Empleo, INE): descarga los datos, arma la minuta, la presentación, los
bullets para el flash de empleo y actualiza Outputs\Base_ENE.xlsx.

1. Datos (datos_ene.py): descarga del INE a Inputs\ los cuadros de la ENE (indicadores principales, ajuste
   estacional, categoría, rama, informalidad, horas, ausentes, complementarios y cotizantes SP vs ENE).
2. Minuta (formato Santander, autor Gerencia de Estudios), en Outputs\:
     - Minuta_ENE_<trimestre>_<año>.pdf: título con la tasa de desocupación SA, principales resultados,
       Cuadro 1 (estadísticas generales), Cuadro 2 (ocupados), figuras y glosario.
     - Presentación_ENE_<trimestre>_<año>.pptx / .pdf (formato_graficos.py; gráficos nativos editables) y su
       _datos.xlsx (datos de cada cuadro y figura).
     - Flash_ENE_<trimestre>_<año>.txt: bullets cortos para el flash de empleo (también en la lámina 2).
     - Base_ENE.xlsx: datos del INE y hojas de cálculo con fórmulas (base_ene.py). Solo se escriben sus hojas
       y columnas: lo que agregues a la derecha y tus hojas propias (gráficos internos) se conservan.
   Al empezar, la minuta, la presentación, el _datos.xlsx y el flash anteriores pasan a Outputs\<año>\ con la
   fecha al inicio del nombre.
3. Cortafuego: si Python no tiene internet, Excel (Lanzador_IPC.xlsm, común a todas las minutas) descarga,
   vuelve a correr este script con --desde-macro y pega las hojas en Base_ENE.xlsx.

Uso (en Spyder: abrir ..\run_minuta_ene.py y F5):
    python minuta_ene.py                       # descarga del INE y arma todo
    python minuta_ene.py --sin-descarga        # usa los archivos que ya están en Inputs
    python minuta_ene.py --expectativa 8.9     # tasa de desocupación esperada por el mercado (para el flash)
    python minuta_ene.py --via-excel           # fuerza la descarga a través de Excel (cortafuego)
"""
import argparse
import copy
import datetime as dt
import os
import re
import shutil
import sys
import zipfile
from pathlib import Path

import numpy as np
import pandas as pd

CODE = Path(__file__).resolve().parent
if str(CODE) not in sys.path:
    sys.path.insert(0, str(CODE))
import base_ene as be  # noqa: E402
import datos_ene as de  # noqa: E402
from datos_ene import MESES, MESES_CORTOS, RAMAS, SERVICIOS, etiqueta_trimestre  # noqa: E402

PROYECTO = CODE.parent
INPUTS, OUT = de.INPUTS, de.OUT
FIGURAS = INPUTS / "Figuras"
BASE = OUT / "Base_ENE.xlsx"
VISION = INPUTS / "vision_flash.txt"          # texto libre de la Gerencia para cerrar el flash (opcional)

TITULO = "Encuesta Nacional de Empleo"
AUTOR = "Gerencia de Estudios"   # aparece en el documento, la portada y el pie de las láminas
DESDE = pd.Timestamp("2014-03-01")             # inicio de los gráficos de series (como la minuta anterior)
PREPANDEMIA = be.ANIO_PREPANDEMIA              # dic-feb 2020
FUENTE = "INE"
# colores Santander (formato_graficos.PALETA)
C_ROJO, C_NEGRO, C_TURQUESA, C_AMARILLO, C_GRIS = "#EC0000", "#000000", "#4DC4CA", "#FFAE42", "#B2B2B2"
C_BANDA, C_GRILLA, C_TEXTO = "#DADADA", "#E5E5E5", "#595959"
# nombres de las categorías en el texto
CAT_TEXTO = {"Empleadores": "Empleadores", "Cuenta propia": "Trabajadores por cuenta propia",
             "Familiar no remunerado": "Familiares no remunerados",
             "Asalariados sector privado": "Asalariados del sector privado",
             "Asalariados sector público": "Asalariados del sector público",
             "Servicio doméstico": "Personal de servicio doméstico"}
CAT_FLASH = {"Empleadores": "los empleadores", "Cuenta propia": "los trabajadores por cuenta propia",
             "Familiar no remunerado": "los familiares no remunerados",
             "Asalariados sector privado": "los asalariados privados",
             "Asalariados sector público": "los asalariados públicos",
             "Servicio doméstico": "el servicio doméstico"}
RAMA_LARGO = {c: largo for c, _k, largo in RAMAS}

GLOSARIO = [
    ("Asalariados", "persona que trabaja para un empleador, jefe o patrón y percibe una remuneración en forma de "
                    "sueldo, salario, comisión, propinas, pagos a destajo o en especie."),
    ("Desocupados", "todas las personas en edad de trabajar que no estaban ocupadas durante la semana de "
                    "referencia, que habían llevado a cabo actividades de búsqueda de un puesto de trabajo durante "
                    "las últimas cuatro semanas (incluyendo la de referencia) y que estaban disponibles para trabajar "
                    "en las próximas dos semanas (posteriores a la de referencia)."),
    ("Fuerza de trabajo", "personas en edad de trabajar que durante la semana de referencia cumplen los requisitos "
                          "para ser incluidas en la categoría de ocupados o desocupados."),
    ("Horas efectivas", "cuantifican el tiempo dedicado por las personas al desempeño de actividades económicas que "
                        "contribuyen a la producción de bienes y servicios durante un período de referencia corto (la "
                        "semana de referencia de la encuesta)."),
    ("Horas habituales", "corresponden a las horas comúnmente trabajadas en un período de referencia determinado "
                         "(promedio de los últimos tres meses)."),
    ("Ocupados", "todas las personas en edad de trabajar que durante la semana de referencia dedicaron al menos una "
                 "hora a alguna actividad para producir bienes o servicios a cambio de una remuneración o beneficios."),
    ("Ocupación informal", "comprende a todos los trabajadores dependientes que carecen de acceso al sistema de "
                           "seguridad social (pensión y salud) por concepto de su vínculo laboral. Para los "
                           "trabajadores independientes, se considera que poseen una ocupación informal si la "
                           "empresa, negocio o actividad que desarrollan pertenece al sector informal. Los familiares "
                           "no remunerados son todos clasificados como informales."),
    ("Población en edad de trabajar (PET)", "población actualmente residente en el país de 15 años y más."),
    ("Tasa de desocupación", "desocupados / fuerza de trabajo × 100."),
    ("Tasa de ocupación", "ocupados / PET × 100."),
    ("Tasa de ocupación informal", "ocupados informales / ocupados × 100."),
    ("Tasa de participación", "fuerza de trabajo / PET × 100."),
    ("SA", "serie desestacionalizada (con ajuste estacional) publicada por el INE."),
]


# ─────────────────────────────────────────────────────────────────────────────
# utilidades de texto
# ─────────────────────────────────────────────────────────────────────────────

def num(x, dec=1):
    """1.234,5 (coma decimal, punto de miles); sin '-0'."""
    x = round(float(x), dec) + 0.0
    return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def pct(x, dec=1):
    return f"{num(x, dec)}%"


def personas(miles):
    """miles de personas -> '147.541' (personas, sin decimales)."""
    return num(round(miles * 1000), 0)


def personas_s(miles):
    """con signo solo si es negativo (signo menos tipográfico): '−44.525'."""
    return ("−" if round(miles * 1000) < 0 else "") + personas(abs(miles))


def mil(miles, signo=False):
    """miles -> '35 mil' (flash); con signo: '+35 mil' / '−35 mil'."""
    v = round(float(miles))
    texto = f"{num(abs(v), 0)} mil" if v != 0 else f"{personas(abs(miles))}"
    if signo:
        return ("+" if v > 0 else "−" if v < 0 else "") + texto
    return texto


def sgn(x, dec=1):
    x = round(float(x), dec) + 0.0
    return ("+" if x > 0 else "−" if x < 0 else "") + num(abs(x), dec)


def verbo(x, sube, baja, igual, dec=1):
    r = round(float(x), dec)
    return sube if r > 0 else baja if r < 0 else igual


def lista(items):
    items = list(items)
    if len(items) <= 1:
        return "".join(items)
    return ", ".join(items[:-1]) + " y " + items[-1]


def comparar_esperado(real, esperado):
    d = round(real, 1) - round(esperado, 1)
    return "en línea con" if d == 0 else "por sobre" if d > 0 else "por debajo de"


def _partes_negrita(texto):
    """'<b>a</b> b' -> [('a', True), (' b', False)]."""
    return [(trozo, i % 2 == 1) for i, trozo in enumerate(re.split(r"</?b>", texto)) if trozo]


def sin_marcas(texto):
    return re.sub(r"</?b>", "", texto)


# ─────────────────────────────────────────────────────────────────────────────
# formato_graficos.py (00_Administrativos\Manual de Estilo; se busca como en las demás minutas)
# ─────────────────────────────────────────────────────────────────────────────
MANUALES_ESTILO = [Path("00_Administrativos") / "Manual de Estilo", Path("Administrativos") / "Manual de Estilo"]
BIBLIOTECA = Path("Estudios - Documentos") / "General"
ICLOUD = Path.home() / "Library" / "Mobile Documents" / "com~apple~CloudDocs"


def _raices_sincronizadas():
    casa = Path.home()
    raices = []
    for base in (casa, casa / "Library" / "CloudStorage", ICLOUD):
        if base.is_dir():
            for raiz in sorted(base.iterdir()):
                if raiz.is_dir() and re.search(r"santander|onedrive|sharepoint", raiz.name, re.I):
                    raices.append(raiz)
    return raices


def _formato_en(raiz, profundidad=6):
    rutas = [b / m for m in MANUALES_ESTILO for b in (raiz / BIBLIOTECA, raiz / "General", raiz)]
    try:
        subs = sorted(p for p in raiz.iterdir() if p.is_dir() and not p.name.startswith("."))
    except OSError:
        subs = []
    for sub in subs:
        rutas += [b / m for m in MANUALES_ESTILO for b in (sub / BIBLIOTECA, sub / "General", sub)]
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
    return None


def _carpeta_formato():
    """Carpeta del Manual de Estilo (formato_graficos.py y desestacionalizacion_x13.py) o None."""
    candidatos = [Path(os.environ["FORMATO_GRAFICOS_DIR"])] if os.environ.get("FORMATO_GRAFICOS_DIR") else []
    for p in [CODE, *CODE.parents]:
        candidatos += [p / m for m in MANUALES_ESTILO] + [p / "formato"]
    carpeta = next((c for c in candidatos if (c / "formato_graficos.py").is_file()), None)
    if carpeta is None:
        carpeta = next((c for c in map(_formato_en, _raices_sincronizadas()) if c), None)
    if carpeta is not None and str(carpeta) not in sys.path:
        sys.path.insert(0, str(carpeta))
    return carpeta


def _importar_formato():
    """formato_graficos (Manual de Estilo) o None si no se encuentra (entonces no se arma la presentación)."""
    carpeta = _carpeta_formato()
    if carpeta is None:
        return None
    import formato_graficos
    print(f"  Formato: {carpeta / 'formato_graficos.py'} (versión {getattr(formato_graficos, 'VERSION', '?')})")
    return formato_graficos


def _importar_desestacionalizacion():
    """desestacionalizacion_x13.py (módulo común de desestacionalización, junto a formato_graficos.py) o None."""
    carpeta = _carpeta_formato()
    if carpeta is None or not (carpeta / "desestacionalizacion_x13.py").is_file():
        return None
    import desestacionalizacion_x13
    print(f"  Desestacionalización: {carpeta / 'desestacionalizacion_x13.py'} "
          f"(versión {getattr(desestacionalizacion_x13, 'VERSION', '?')})")
    return desestacionalizacion_x13


# Series que la minuta desestacionaliza (el INE no las publica SA): (columna nueva en SA, hoja, columna original).
# Van en la hoja SA de Base_ENE.xlsx a continuación de las del INE (desde la columna R).
SERIES_X13 = [("Tasa de participación SA (X-13)", "Indicadores", "Tasa de participación"),
              ("Tasa de ocupación SA (X-13)", "Indicadores", "Tasa de ocupación")]


def agregar_sa(datos):
    """Agrega a datos['SA'] las columnas de SERIES_X13 con el módulo común desestacionalizacion_x13.py
    (X-13 con calendario chileno del trimestre móvil). Devuelve el texto para el Léeme ('' si no se pudo)."""
    dx = _importar_desestacionalizacion()
    if dx is None:
        print("  ⚠️ No encontré desestacionalizacion_x13.py junto a formato_graficos.py (Manual de Estilo): no se "
              "actualizan las columnas X-13 de la hoja SA.")
        return ""
    x13 = dx.buscar_x13([INPUTS, *sorted(PROYECTO.parent.glob("*/Inputs"))])
    if not x13:
        print("  ⚠️ No encontré X-13ARIMA-SEATS (pip install x13binary, x13as.exe en Inputs\\X13\\ o variable "
              "X13PATH): no se actualizan las columnas X-13 de la hoja SA.")
        return ""
    fin = max(datos[h].dropna(how="all").index.max() for _, h, _ in SERIES_X13)
    tabla = dx.calendario(max(dx.ANIO_FIN, fin.year + 2))
    textos = []
    for nueva, hoja, col in SERIES_X13:
        sa, metodo = dx.desestacionalizar(datos[hoja][col], trimestre_movil=True, x13=x13, tabla=tabla)
        if sa is None:
            print(f"  ⚠️ {col}: {metodo}; la columna queda vacía.")
            sa = pd.Series(np.nan, index=datos[hoja].index)
        datos["SA"][nueva] = sa.reindex(datos["SA"].index)
        textos.append(f"{nueva}: {metodo}")
        print(f"  ✅ {nueva}: {metodo}")
    return ("Columnas X-13 de la hoja SA (desde R; calculadas por la minuta con desestacionalizacion_x13.py del "
            "Manual de Estilo, no por el INE): " + "; ".join(textos) + ". Regresores del trimestre móvil: días "
            "hábiles, Semana Santa, Fiestas Patrias y d_esc (Calendario_Chile.xlsx, junto al módulo).")


# ─────────────────────────────────────────────────────────────────────────────
# Cortafuego (como en las demás minutas): si Python no tiene internet, la descarga la hace Excel
# ─────────────────────────────────────────────────────────────────────────────
NOMBRE_LANZADOR = "Lanzador_IPC.xlsm"
RUTA_LANZADOR = Path("10_Bases y Analisis") / "Local"   # común a todas las minutas
MANIFIESTO = INPUTS / "descargas_macro.csv"
TEMPORAL = OUT / "temporal"


def escribir_manifiesto():
    """Inputs/descargas_macro.csv: una fila por archivo del INE (tipo;url;archivo relativo a la carpeta)."""
    MANIFIESTO.parent.mkdir(parents=True, exist_ok=True)
    filas = [("INE", url, f"Inputs\\{nombre}") for nombre, url in de.URLS.items()]
    pd.DataFrame(filas, columns=["tipo", "url", "archivo"]).to_csv(MANIFIESTO, index=False, sep=";", encoding="utf-8")


def buscar_lanzador():
    """Lanzador_IPC.xlsm: en la carpeta del proyecto o sus carpetas superiores, en una carpeta hermana o en
    ...\\General\\10_Bases y Analisis\\Local dentro de la carpeta sincronizada de OneDrive/SharePoint."""
    for c in (PROYECTO, *PROYECTO.parents):
        if (c / NOMBRE_LANZADOR).is_file():
            return c / NOMBRE_LANZADOR
    hermano = next(iter(sorted(PROYECTO.parent.glob(f"*/{NOMBRE_LANZADOR}"))), None)
    if hermano is not None:
        return hermano
    casa = Path.home()
    for base in (casa, casa / "Library" / "CloudStorage"):
        if not base.is_dir():
            continue
        for raiz in sorted(base.iterdir()):
            if raiz.is_dir() and re.search(r"santander|onedrive|sharepoint", raiz.name, re.I):
                for c in (raiz / "Estudios - Documentos" / "General" / RUTA_LANZADOR, raiz / "General" / RUTA_LANZADOR,
                          raiz / RUTA_LANZADOR):
                    if (c / NOMBRE_LANZADOR).is_file():
                        return c / NOMBRE_LANZADOR
    return None


def usar_excel(forzar=False):
    if forzar:
        return True
    if sys.platform != "win32" or buscar_lanzador() is None:
        return False
    if de.hay_internet():
        return False
    print("  Python no tiene acceso a internet (cortafuego): se descarga a través de Excel.")
    return True


def correr_via_excel(argumentos=()):
    """Abre el lanzador en un Excel oculto y corre EjecutarDesdePython: Excel descarga, llama a este script con
    --desde-macro y pega en Base_ENE.xlsx. Requiere Windows, Excel y pywin32 (viene con Anaconda)."""
    lanz = buscar_lanzador()
    if lanz is None:
        sys.exit(f"No encuentro {NOMBRE_LANZADOR}. Debe estar en ...\\General\\10_Bases y Analisis\\Local (común a "
                 "todas las minutas). Si no existe: libro en blanco, importa minuta_ipc\\Code\\LanzadorIPC.bas "
                 f"(Alt+F11 > Archivo > Importar) y guárdalo ahí como {NOMBRE_LANZADOR}.")
    try:
        import win32com.client
    except ImportError:
        sys.exit("Falta pywin32 para manejar Excel desde Python (viene con Anaconda): pip install pywin32")
    print(f"  Excel (oculto) con {lanz.name}: descargas, minuta_ene.py y pegado en Base_ENE.xlsx; tarda unos minutos…")
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    wb, res = None, ""
    try:
        wb = xl.Workbooks.Open(str(lanz), 0, True)            # sin actualizar vínculos, solo lectura
        res = xl.Run(f"'{lanz.name}'!EjecutarDesdePython", str(PROYECTO), sys.executable, Path(__file__).name,
                     " ".join(argumentos)) or ""
    finally:
        if wb is not None:
            wb.Close(False)
        xl.Quit()
    for linea in str(res).replace("\r", "").split("\n"):
        if linea.strip():
            print(f"  {linea}")
    print(f"  Detalle de la corrida de Python en {TEMPORAL / 'log_macro.txt'}")
    if "Actualización terminada" not in str(res):
        sys.exit("La actualización a través de Excel no terminó bien (ver mensajes arriba).")


# ─────────────────────────────────────────────────────────────────────────────
# Base_ENE.xlsx: escribe solo sus hojas y columnas (conserva el resto del libro)
# ─────────────────────────────────────────────────────────────────────────────

class _LibroOpenpyxl:
    def __init__(self, ruta):
        from openpyxl import load_workbook
        self.ruta = ruta
        self.wb = load_workbook(ruta)

    def escribir(self, hoja, filas, formatos):
        ws = self.wb[hoja] if hoja in self.wb.sheetnames else self.wb.create_sheet(hoja)
        n_cols, previo = len(filas[0]), ws.max_row
        for i, fila in enumerate(filas, start=1):
            for j, v in enumerate(fila, start=1):
                c = ws.cell(i, j)
                c.value = be._valor(v)
                if i > 1 and j <= len(formatos) and formatos[j - 1] and v is not None:
                    c.number_format = formatos[j - 1]
        if formatos:                                  # encabezado de columnas nuevas (p. ej. las X-13 de SA) en rojo
            for j in range(2, n_cols + 1):
                c = ws.cell(1, j)
                if not c.fill or c.fill.fill_type is None:
                    c._style = copy.copy(ws.cell(1, 1)._style)
        for i in range(len(filas) + 1, previo + 1):   # filas que sobran de la corrida anterior (solo sus columnas)
            for j in range(1, n_cols + 1):
                ws.cell(i, j).value = None

    def guardar(self):
        self.wb.save(self.ruta)

    def cerrar(self):
        pass


class _LibroExcel:
    """Con Excel (xlwings): conserva todo lo que Excel guarda (gráficos, formatos, tablas)."""

    def __init__(self, ruta):
        import xlwings as xw
        self.app = xw.App(visible=False, add_book=False)
        self.app.display_alerts = False
        self.wb = self.app.books.open(str(ruta))

    def escribir(self, hoja, filas, formatos):
        nombres = [s.name for s in self.wb.sheets]
        sh = self.wb.sheets[hoja] if hoja in nombres else self.wb.sheets.add(hoja, after=self.wb.sheets[-1])
        n_cols = len(filas[0])
        previo = sh.range((sh.cells.last_cell.row, 1)).end("up").row
        if previo > len(filas):
            sh.range((len(filas) + 1, 1), (previo, n_cols)).clear_contents()
        filas = [[be._valor(v) for v in f] for f in filas]
        sh.range((1, 1)).value = filas            # filas del mismo largo; los textos '=...' quedan como fórmulas
        if formatos:                                  # encabezado de columnas nuevas (p. ej. las X-13 de SA) en rojo
            for j in range(2, n_cols + 1):
                if sh.range((1, j)).color is None and sh.range((1, 1)).color is not None:
                    sh.range((1, 1)).api.Copy()
                    sh.range((1, j)).api.PasteSpecial(-4122)     # xlPasteFormats
                    sh.range((1, j)).value = filas[0][j - 1]
        for j, fmt in enumerate(formatos, start=1):
            if fmt and len(filas) > 1:
                sh.range((2, j), (len(filas), j)).number_format = fmt

    def guardar(self):
        self.wb.save()

    def cerrar(self):
        self.wb.close()
        self.app.quit()


def _abrir_libro(ruta):
    """Si el archivo lo guardó Excel y tiene gráficos o tablas, se edita con Excel (xlwings); si no hay Excel,
    con openpyxl y respaldo en Outputs\\respaldo."""
    with zipfile.ZipFile(ruta) as z:
        nombres = z.namelist()
        app = z.read("docProps/app.xml").decode("utf-8", "ignore") if "docProps/app.xml" in nombres else ""
    con_objetos = any(n.startswith(("xl/charts/", "xl/drawings/", "xl/pivotTables/", "xl/tables/")) for n in nombres)
    if con_objetos and "openpyxl" not in app.lower():
        try:
            return _LibroExcel(ruta)
        except Exception as e:  # noqa: BLE001
            respaldo = OUT / "respaldo" / f"{ruta.stem}_{dt.date.today():%Y%m%d}.xlsx"
            respaldo.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(ruta, respaldo)
            print(f"  ⚠️ No pude abrir Excel con xlwings ({str(e)[:80]}); actualizo con openpyxl, que puede "
                  f"simplificar gráficos o formatos. Respaldo: {respaldo}")
    return _LibroOpenpyxl(ruta)


# Hojas de Base_ENE.xlsx que el script nunca toca (además de las que tengan color de pestaña): las editas tú.
HOJAS_PROPIAS = {"Calculos"}


def hojas_del_libro(ruta):
    """{hoja: tiene color de pestaña} de un .xlsx (leído del zip: funciona aunque el libro esté abierto)."""
    import xml.etree.ElementTree as ET
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    with zipfile.ZipFile(ruta) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        destino = {r.get("Id"): r.get("Target") for r in rels}
        hojas = {}
        for sh in wb.find("m:sheets", ns):
            t = destino[sh.get(f"{{{ns['r']}}}id")].lstrip("/")
            t = t if t.startswith("xl/") else "xl/" + t
            cabeza = z.read(t)[:4000].decode("utf-8", "ignore")   # sheetPr va al inicio de la hoja
            hojas[sh.get("name")] = "<tabColor" in cabeza or ":tabColor" in cabeza
    return hojas


def hojas_a_escribir(ruta=BASE):
    """Hojas que el script escribe en Base_ENE.xlsx: las suyas que no tienen color de pestaña ni están en
    HOJAS_PROPIAS. Si el libro ya existe, las de cálculo que hayas borrado no se vuelven a crear (las de datos sí)."""
    if not ruta.exists():
        return list(be.ORDEN), []
    try:
        libro = hojas_del_libro(ruta)
    except Exception as e:  # noqa: BLE001
        sys.exit(f"No pude leer las hojas de {ruta} ({e}).")
    escribir, omitidas = [], []
    for hoja in be.ORDEN:
        if hoja in HOJAS_PROPIAS or libro.get(hoja) or (hoja not in libro and hoja not in be.HOJAS_DATOS):
            omitidas.append(hoja)
        else:
            escribir.append(hoja)
    return escribir, omitidas


def _aviso_omitidas(omitidas):
    if omitidas:
        print(f"  Base_ENE: no se tocan {', '.join(omitidas)} (con color de pestaña, propias o borradas).")


def escribir_base(lb, ruta=BASE):
    """Crea Base_ENE.xlsx (con formato) o, si existe, reescribe solo sus hojas sin color y sus columnas."""
    ruta.parent.mkdir(parents=True, exist_ok=True)
    if not ruta.exists():
        return be.crear_xlsx(lb, ruta)
    hojas, omitidas = hojas_a_escribir(ruta)
    _aviso_omitidas(omitidas)
    libro = _abrir_libro(ruta)
    try:
        for hoja in hojas:
            h = lb.hojas[hoja]
            formatos = [] if h.get("libre") else h["formatos"]
            libro.escribir(hoja, h["filas"], formatos)
        libro.guardar()
    except PermissionError:
        sys.exit(f"No pude guardar {ruta}: está abierto. Ciérralo y vuelve a correr.")
    finally:
        libro.cerrar()
    return ruta


def dejar_para_la_macro(lb):
    """Con --desde-macro no se abre Base_ENE.xlsx: las hojas que se pueden escribir van a
    Outputs/temporal/Base_ENE_minuta.xlsx y Outputs/temporal/pegar.txt le dice a la macro que las pegue en
    Base_ENE.xlsx (cada hoja desde A1). Las hojas con color de pestaña y Calculos no van."""
    TEMPORAL.mkdir(parents=True, exist_ok=True)
    nuevo = TEMPORAL / "Base_ENE_minuta.xlsx"
    if nuevo.exists():
        nuevo.unlink()
    hojas, omitidas = hojas_a_escribir(BASE)
    _aviso_omitidas(omitidas)
    be.crear_xlsx(lb, nuevo, hojas)
    (TEMPORAL / "pegar.txt").write_text(f"{nuevo.resolve()};{BASE.resolve()};hojas", encoding="utf-8")
    return nuevo


def _archivar_anteriores():
    """Mueve la minuta, la presentación, su _datos.xlsx y el flash anteriores (sueltos en Outputs) a
    Outputs/<año>/, con la fecha al inicio del nombre (AAAAMMDD_<nombre>): la que el nombre ya traiga o, si no
    tiene, la de su última modificación. Base_ENE.xlsx y el zip del código se quedan en Outputs."""
    if not OUT.is_dir():
        return
    for archivo in sorted(OUT.iterdir()):
        n = archivo.name
        if (not archivo.is_file() or n.startswith("~$") or n == BASE.name
                or not (archivo.suffix.lower() in (".pdf", ".pptx", ".txt") or n.endswith("_datos.xlsx"))):
            continue
        fecha_nombre = re.match(r"(\d{8})_", n)
        if fecha_nombre:
            fecha, nombre = pd.to_datetime(fecha_nombre.group(1), format="%Y%m%d", errors="coerce"), n
        else:
            fecha = pd.Timestamp(dt.datetime.fromtimestamp(archivo.stat().st_mtime))
            nombre = f"{fecha:%Y%m%d}_{n}"
        if pd.isna(fecha):
            continue
        destino = OUT / str(fecha.year) / nombre
        destino.parent.mkdir(parents=True, exist_ok=True)
        try:
            archivo.replace(destino)
            print(f"  📁 {n} → {destino.parent.name}/{destino.name}")
        except PermissionError:
            print(f"  ⚠️ No pude mover {n}: está abierto. Ciérralo y vuelve a correr.")


# ─────────────────────────────────────────────────────────────────────────────
# Figuras (matplotlib: documento PDF) y gráficos nativos (presentación)
# ─────────────────────────────────────────────────────────────────────────────

def _plt():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    return plt


def _limites_eje(valores):
    from matplotlib.ticker import MaxNLocator
    v = np.asarray(valores, dtype=float).ravel()
    v = v[np.isfinite(v)]
    lo, hi = float(v.min()), float(v.max())
    if lo == hi:
        lo, hi = lo - 1, hi + 1
    ticks = MaxNLocator(nbins=6, steps=[1, 2, 2.5, 5, 10]).tick_values(lo, hi)
    return float(ticks[0]), float(ticks[-1]), float(ticks[1] - ticks[0])


def _dec_eje(paso):
    return 0 if paso >= 1 and float(paso).is_integer() else 1


TAM_FIG = (3.45, 2.15)


def figura_png(spec, ruta):
    """Imagen de una figura según su especificación (tipo 'lineas', 'banda', 'estacional' o 'barras')."""
    from matplotlib.ticker import FuncFormatter, FixedLocator
    plt = _plt()
    fig, ax = plt.subplots(figsize=TAM_FIG)
    tipo = spec["tipo"]
    if tipo in ("lineas", "banda"):
        df = spec["df"]
        if tipo == "banda":
            lo, hi = spec["banda"]
            ax.fill_between(df.index, df[lo], df[hi], color=C_BANDA, lw=0, label="Intervalo de confianza ENE")
            cols = [c for c in df.columns if c not in (lo, hi)]
        else:
            cols = list(df.columns)
        for c, color in zip(cols, spec["colores"]):
            ax.plot(df.index, df[c], color=color, lw=1.3, label=c)
        import matplotlib.dates as mdates
        anios = sorted({f.year for f in df.index})
        paso = 2 if len(anios) > 8 else 1
        ax.xaxis.set_major_locator(mdates.YearLocator(paso))
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
        ax.set_xlim(df.index.min() - pd.Timedelta(days=20), df.index.max() + pd.Timedelta(days=40))
        valores = df.to_numpy(dtype=float)
    elif tipo == "estacional":
        d = spec["datos"]
        x = np.arange(12)
        ax.fill_between(x, d.iloc[:, 0], d.iloc[:, 1], color=C_BANDA, lw=0, label=d.columns[1].replace("Máx", "Mín-Máx"))
        ax.plot(x, d.iloc[:, 2], color=C_TURQUESA, lw=1.3, label=d.columns[2])
        for col, color in zip(d.columns[3:], (C_NEGRO, C_ROJO)):
            if col == d.columns[-1]:
                ax.scatter(x, d[col], marker="D", s=13, color=C_ROJO, zorder=5, label=col)
            else:
                ax.plot(x, d[col], color=C_NEGRO, lw=1.2, label=col)
        ax.set_xticks(x, MESES_CORTOS)
        ax.set_xlim(-0.5, 11.5)
        valores = d.to_numpy(dtype=float)
    elif tipo == "barras":
        s = spec["serie"]
        y = np.arange(len(s))
        ax.barh(y, s.to_numpy(), color=[C_ROJO if v >= 0 else C_GRIS for v in s], height=0.7)
        ax.set_yticks(y, s.index, fontsize=5.5)
        ax.invert_yaxis()
        ax.axvline(0, color=C_GRIS, lw=0.8)
        for yi, v in zip(y, s):
            ax.annotate(num(v, 0), (v, yi), xytext=(2 if v >= 0 else -2, 0), textcoords="offset points",
                        va="center", ha="left" if v >= 0 else "right", fontsize=5)
        ax.spines[["top", "right", "left"]].set_visible(False)
        ax.tick_params(labelsize=6, length=0)
        ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: num(v, 0)))
        ax.grid(axis="x", color=C_GRILLA, lw=0.6)
        ax.set_axisbelow(True)
        lo, hi = s.min(), s.max()
        margen = 0.25 * (hi - lo)
        ax.set_xlim(min(lo, 0) - margen * (lo < 0), max(hi, 0) + margen)
        fig.tight_layout(pad=0.4)
        ruta.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(ruta, dpi=200)
        plt.close(fig)
        return ruta
    lo, hi, paso = _limites_eje(valores)
    ticks = np.arange(lo, hi + paso / 2, paso)
    ax.yaxis.set_major_locator(FixedLocator(ticks))
    ax.set_ylim(lo, hi)
    dec = _dec_eje(paso)
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: num(v, dec)))
    if lo < 0 < hi:
        ax.axhline(0, color=C_GRIS, lw=0.8)
    ax.spines[["top", "right", "left"]].set_visible(False)
    ax.spines["bottom"].set_color(C_GRIS)
    ax.grid(axis="y", color=C_GRILLA, lw=0.6)
    ax.set_axisbelow(True)
    ax.tick_params(labelsize=6.5, length=0, colors="#333333")
    h, l = ax.get_legend_handles_labels()
    if len(l) > 1:
        ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.0), ncol=min(len(l), 4), frameon=False, fontsize=6,
                  handlelength=1.5, columnspacing=0.9)
    fig.tight_layout(pad=0.4)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(ruta, dpi=200)
    plt.close(fig)
    return ruta


def _rgb(color):
    from pptx.dml.color import RGBColor
    return RGBColor.from_string(color.lstrip("#"))


def _valores(s):
    return [None if pd.isna(x) else float(x) for x in s]


def _grafico_nativo(lam, x, y, w, h, categorias, series, limites, formato_y="0", fechas=True, fuente="Arial"):
    """Gráfico nativo combinado (como en la Minuta de Remuneraciones). 'series': dicts con nombre, valores, tipo
    ('linea', 'area'), color y opcionales ancho, marcador ('rombo'), oculto (área transparente, fuera de la leyenda).
    Las áreas se apilan y quedan detrás de las líneas."""
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION
    from pptx.enum.chart import XL_TICK_MARK
    from pptx.oxml.ns import qn
    from pptx.util import Pt

    datos = CategoryChartData(number_format="#,##0.0")
    datos.categories = [c.date() if isinstance(c, pd.Timestamp) else c for c in categorias]
    for s in series:
        datos.add_series(s["nombre"], _valores(s["valores"]))
    chart = lam.shapes.add_chart(XL_CHART_TYPE.LINE, x, y, w, h, datos).chart
    chart.has_title = False
    chart.font.name = fuente
    chart.font.size = Pt(9)
    chart.font.color.rgb = _rgb("#333333")
    for ser, s in zip(chart.plots[0].series, series):
        ser.smooth = False
        if s["tipo"] == "linea":
            ln = ser.format.line
            ln.width = Pt(s.get("ancho", 2.0))
            if s.get("marcador") == "rombo":
                ln.fill.background()
                ser.marker.style = XL_MARKER_STYLE.DIAMOND
                ser.marker.size = 7
                ser.marker.format.fill.solid()
                ser.marker.format.fill.fore_color.rgb = _rgb(s["color"])
                ser.marker.format.line.fill.background()
            else:
                ln.color.rgb = _rgb(s["color"])
                ser.marker.style = XL_MARKER_STYLE.NONE
        else:
            if s.get("oculto"):
                ser.format.fill.background()
            else:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = _rgb(s["color"])
            ser.format.line.fill.background()
    area_graf = chart._chartSpace.find(qn("c:chart")).find(qn("c:plotArea"))
    linea_xml = area_graf.find(qn("c:lineChart"))
    ejes = [e.get("val") for e in linea_xml.findall(qn("c:axId"))]
    sers = linea_xml.findall(qn("c:ser"))
    mover = [sx for sx, s in zip(sers, series) if s["tipo"] == "area"]
    if mover:
        grupo = linea_xml.makeelement(qn("c:areaChart"), {})
        grupo.append(grupo.makeelement(qn("c:grouping"), {"val": "stacked"}))
        grupo.append(grupo.makeelement(qn("c:varyColors"), {"val": "0"}))
        for sx in mover:
            for hijo in (qn("c:marker"), qn("c:smooth")):
                for e in sx.findall(hijo):
                    sx.remove(e)
            grupo.append(sx)
        for eje in ejes:
            grupo.append(grupo.makeelement(qn("c:axId"), {"val": eje}))
        linea_xml.addprevious(grupo)
    y_min, y_max, paso = limites
    va = chart.value_axis
    va.minimum_scale, va.maximum_scale, va.major_unit = y_min, y_max, paso
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = _rgb(C_GRILLA)
    va.major_gridlines.format.line.width = Pt(0.75)
    va.format.line.fill.background()
    va.major_tick_mark = XL_TICK_MARK.NONE
    va.tick_labels.number_format = formato_y
    va.tick_labels.number_format_is_linked = False
    va.tick_labels.font.size = Pt(9)
    ca = chart.category_axis
    ca.format.line.color.rgb = _rgb(C_GRIS)
    ca.major_tick_mark = XL_TICK_MARK.NONE
    ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    ca.tick_labels.font.size = Pt(9)
    if fechas:
        ca.tick_labels.number_format = "yyyy"
        ca.tick_labels.number_format_is_linked = False
        eje_x = area_graf.find(qn("c:dateAx"))
        base = eje_x.find(qn("c:baseTimeUnit"))
        base.set("val", "months")
        mayor = base.makeelement(qn("c:majorUnit"), {"val": "2" if len(categorias) > 96 else "1"})
        base.addnext(mayor)
        mayor.addnext(base.makeelement(qn("c:majorTimeUnit"), {"val": "years"}))
    chart.has_legend = len([s for s in series if not s.get("oculto")]) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(9)
        leyenda = chart._chartSpace.find(qn("c:chart")).find(qn("c:legend"))
        pos = leyenda.find(qn("c:legendPos"))
        for i, s in reversed(list(enumerate(series))):
            if s.get("oculto"):
                entrada = leyenda.makeelement(qn("c:legendEntry"), {})
                entrada.append(entrada.makeelement(qn("c:idx"), {"val": str(i)}))
                entrada.append(entrada.makeelement(qn("c:delete"), {"val": "1"}))
                pos.addnext(entrada)
    return chart


def grafico_pptx(fg, lam, spec, x, y, w, h):
    """Gráfico nativo (editable) de una figura: los mismos datos, colores y ejes que la imagen del documento."""
    try:
        fuente = fg.tipografia("ejes")
    except Exception:  # noqa: BLE001
        fuente = "Arial"
    tipo = spec["tipo"]
    if tipo == "barras":
        df = spec["serie"].to_frame("Dif. a/a (miles)")
        return fg.agregar_barras(lam, df, x, y, w, h, decimales=0, horizontal=True, leyenda=None, tam=9)
    if tipo in ("lineas", "banda"):
        df = spec["df"]
        series = []
        if tipo == "banda":
            lo, hi = spec["banda"]
            series += [dict(nombre=lo, valores=df[lo], tipo="area", color=C_BANDA, oculto=True),
                       dict(nombre="Intervalo de confianza ENE", valores=df[hi] - df[lo], tipo="area", color=C_BANDA)]
            cols = [c for c in df.columns if c not in (lo, hi)]
        else:
            cols = list(df.columns)
        series += [dict(nombre=c, valores=df[c], tipo="linea", color=col) for c, col in zip(cols, spec["colores"])]
        lim = _limites_eje(df.to_numpy(dtype=float))
        return _grafico_nativo(lam, x, y, w, h, list(df.index), series, lim, formato_y="#,##0" if _dec_eje(lim[2]) == 0
                               else "#,##0.0", fuente=fuente)
    d = spec["datos"]
    series = [dict(nombre=d.columns[0], valores=d.iloc[:, 0], tipo="area", color=C_BANDA, oculto=True),
              dict(nombre=d.columns[1].replace("Máx", "Mín-Máx"), valores=d.iloc[:, 1] - d.iloc[:, 0], tipo="area",
                   color=C_BANDA),
              dict(nombre=d.columns[2], valores=d.iloc[:, 2], tipo="linea", color=C_TURQUESA)]
    for col in d.columns[3:]:
        if col == d.columns[-1]:
            series.append(dict(nombre=col, valores=d[col], tipo="linea", color=C_ROJO, marcador="rombo"))
        else:
            series.append(dict(nombre=col, valores=d[col], tipo="linea", color=C_NEGRO, ancho=1.5))
    lim = _limites_eje(d.to_numpy(dtype=float))
    return _grafico_nativo(lam, x, y, w, h, list(d.index), series, lim,
                           formato_y="#,##0" if _dec_eje(lim[2]) == 0 else "#,##0.0", fechas=False, fuente=fuente)


# ─────────────────────────────────────────────────────────────────────────────
# Minuta
# ─────────────────────────────────────────────────────────────────────────────

class Minuta:
    def __init__(self, datos, expectativa=None, hoy=None, texto_x13=""):
        self.d = datos
        self.texto_x13 = texto_x13
        faltan = [h for h in ("Indicadores", "SA", "Categoria", "Rama", "Informalidad", "Horas") if datos[h].empty]
        if faltan:
            sys.exit(f"Faltan datos del INE ({', '.join(faltan)}). Revisa los mensajes de descarga de arriba.")
        self.I, self.SA = datos["Indicadores"], datos["SA"]
        self.C, self.R, self.INF = datos["Categoria"], datos["Rama"], datos["Informalidad"]
        self.H, self.COT = datos["Horas"], datos["Cotizantes"]
        self.t = self.I["Ocupados"].dropna().index.max()
        self.ant = self.t - pd.DateOffset(months=1)
        self.a12 = self.t - pd.DateOffset(months=12)
        self.trim = etiqueta_trimestre(self.t, largo=True)            # 'agosto-octubre 2026'
        self.trim_c = etiqueta_trimestre(self.t)                      # 'ago-oct 2026'
        self.expectativa = expectativa
        self.hoy = pd.Timestamp(hoy or dt.date.today())
        self.nombre = f"{etiqueta_trimestre(self.t, anio=False)}_{self.t.year}"
        self.textos()
        self.flash()
        self.cuadros()
        self.figuras()

    # ---- acceso
    def v(self, df, col, f=None):
        f = self.t if f is None else f
        return float(df[col].get(f, np.nan))

    def dif(self, df, col, k=12):
        return self.v(df, col) - self.v(df, col, self.t - pd.DateOffset(months=k))

    def var(self, df, col, k=12):
        return (self.v(df, col) / self.v(df, col, self.t - pd.DateOffset(months=k)) - 1) * 100

    def ranking_sectores(self):
        s = pd.Series({c: self.dif(self.R, c) for c, _k, _l in RAMAS if not c.startswith("No sabe")})
        return s.dropna().sort_values(ascending=False)

    def ranking_categorias(self):
        s = pd.Series({c: self.dif(self.C, c) for c in CAT_TEXTO})
        return s.sort_values(ascending=False)

    # ---- textos
    @staticmethod
    def _frase_ranking(s, nombres, sujeto_pl, sujeto_sg, ninguno):
        """(frase de creación, frase de destrucción) con los 3 mayores de cada signo, en personas."""
        pos = s[s.round(3) > 0].sort_values(ascending=False)
        neg = s[s.round(3) < 0].sort_values()
        fmt = lambda k: f"{nombres[k]} ({personas_s(s[k])})"  # noqa: E731
        if pos.empty:
            f1 = f"En {ninguno} se observó creación de empleo en términos anuales."
        elif len(pos) == 1:
            f1 = f"{sujeto_sg[0]} que creó empleo en términos anuales fue {fmt(pos.index[0])}."
        elif len(pos) <= 3:
            f1 = f"{sujeto_pl[0]} en que se observó creación de empleo en términos anuales fueron {lista(map(fmt, pos.index))}."
        else:
            f1 = f"{sujeto_pl[1]} que más contribuyeron a crear empleo en términos anuales fueron {lista(map(fmt, pos.index[:3]))}."
        if neg.empty:
            f2 = f"En {ninguno} se observó destrucción de empleo en términos anuales."
        elif len(neg) == 1:
            f2 = f"{sujeto_sg[0]} con destrucción de empleo en términos anuales fue {fmt(neg.index[0])}."
        elif len(neg) <= 3:
            f2 = f"{sujeto_pl[0]} con destrucción de empleo en términos anuales fueron {lista(map(fmt, neg.index))}."
        else:
            f2 = (f"{sujeto_pl[2]} en que se observó una mayor destrucción de empleo en términos anuales fueron "
                  f"{lista(map(fmt, neg.index[:3]))}.")
        return f1, f2

    def textos(self):
        I, SA, t = self.I, self.SA, self.t
        d_ocu = self.dif(I, "Ocupados")
        v_ocu = self.var(I, "Ocupados")
        d_sa = self.dif(SA, "Ocupados SA", 1)
        tasa_sa, d_tasa_sa = self.v(SA, "Tasa de desocupación SA"), self.dif(SA, "Tasa de desocupación SA", 1)
        mov_tasa = verbo(d_tasa_sa, "aumentando", "disminuyendo", "sin variación", 2)
        self.titulo = (f"Encuesta Nacional de Empleo (ENE) {self.trim} | Tasa de desocupación se ubica en "
                       f"{pct(tasa_sa)} (SA), {mov_tasa}"
                       + (f" {num(abs(d_tasa_sa), 2)} pp respecto del trimestre anterior." if round(d_tasa_sa, 2)
                          else " respecto del trimestre anterior."))
        b = []
        crear = lambda x: verbo(x, "se crearon", "se perdieron", "no hubo creación de empleo", 3)  # noqa: E731
        b.append(f"<b>En el trimestre {self.trim}, {crear(d_ocu)} {personas(abs(d_ocu))} empleos respecto del mismo "
                 f"período del año anterior, equivalente a {verbo(v_ocu, 'un aumento', 'una caída', 'una variación')} "
                 f"de {pct(abs(v_ocu))} a/a.</b> En relación con el trimestre inmediatamente anterior, {crear(d_sa)} "
                 f"{personas(abs(d_sa))} empleos (SA), {verbo(self.var(SA, 'Ocupados SA', 1), 'un alza', 'una caída', 'una variación')} "
                 f"de {pct(abs(self.var(SA, 'Ocupados SA', 1)))} t/t.")
        # pandemia
        ocu_sa = SA["Ocupados SA"].dropna()
        if PREPANDEMIA in ocu_sa.index:
            pre = ocu_sa[PREPANDEMIA]
            minimo = ocu_sa[(ocu_sa.index > PREPANDEMIA) & (ocu_sa.index <= "2020-12-01")]
            perdidos, brecha = pre - minimo.min(), ocu_sa[t] - pre
            texto = (f"Respecto del nivel previo a la pandemia (dic-feb 2020, SA), se perdieron {personas(perdidos)} "
                     f"empleos hasta el mínimo de {etiqueta_trimestre(minimo.idxmin())}; ")
            texto += (f"a la fecha se ha recuperado la totalidad, con {personas(brecha)} empleos adicionales."
                      if brecha >= 0 else
                      f"a la fecha se ha recuperado el {pct((perdidos + brecha) / perdidos * 100)}, faltando "
                      f"{personas(-brecha)} empleos.")
            b.append(texto)
        d_des, v_des = self.dif(SA, "Desocupados SA", 1), self.var(SA, "Desocupados SA", 1)
        b.append(f"<b>En términos desestacionalizados, la tasa de desocupación se ubicó en {pct(tasa_sa)}, {mov_tasa}"
                 + (f" {num(abs(d_tasa_sa), 2)} pp t/t.</b>" if round(d_tasa_sa, 2) else " t/t.</b>")
                 + f" La cantidad de personas desocupadas {verbo(v_des, 'aumentó', 'disminuyó', 'no varió')} "
                 f"{pct(abs(v_des))} t/t, equivalente a {verbo(d_des, 'un aumento', 'una caída', 'una variación')} de "
                 f"{personas(abs(d_des))} desocupados. En la serie original, la tasa fue {pct(self.v(I, 'Tasa de desocupación'))}, "
                 f"{num(abs(self.dif(I, 'Tasa de desocupación')), 1)} pp "
                 f"{verbo(self.dif(I, 'Tasa de desocupación'), 'mayor', 'menor', 'igual')} que hace un año.")
        tp = self.v(I, "Tasa de participación")
        f19 = pd.Timestamp(year=2019, month=t.month, day=1)
        tp19 = self.v(I, "Tasa de participación", f19)
        b.append(f"<b>La tasa de participación alcanzó un {pct(tp)}</b> ({sgn(self.dif(I, 'Tasa de participación'))} pp "
                 f"a/a), ubicándose {verbo(tp - tp19, 'por sobre', 'por debajo de', 'en línea con')} lo observado en el "
                 f"mismo trimestre de 2019 ({pct(tp19)}). La tasa de ocupación se ubicó en "
                 f"{pct(self.v(I, 'Tasa de ocupación'))} ({sgn(self.dif(I, 'Tasa de ocupación'))} pp a/a).")
        f1, f2 = self._frase_ranking(self.ranking_sectores(), RAMA_LARGO, ("Los únicos sectores", "Los sectores", "Los sectores"),
                                     ("El único sector",), "ningún sector económico")
        b.append(f"{f1} {f2}")
        f1, f2 = self._frase_ranking(self.ranking_categorias(), CAT_TEXTO,
                                     ("Las únicas categorías", "Las categorías", "Las categorías"),
                                     ("La única categoría",), "ninguna categoría")
        b.append(f"Por categoría ocupacional, {f1[0].lower()}{f1[1:]} {f2}")
        ti = self.v(self.INF, "Tasa de informalidad")
        b.append(f"<b>En cuanto a la informalidad, la tasa se ubicó en {pct(ti)}, variando "
                 f"{sgn(self.dif(self.INF, 'Tasa de informalidad'))} pp a/a y "
                 f"{sgn(self.dif(self.INF, 'Tasa de informalidad', 1))} pp t/t.</b> Los ocupados informales "
                 f"variaron {sgn(self.var(self.INF, 'Informales'))}% a/a ({personas_s(self.dif(self.INF, 'Informales'))}) "
                 f"y los formales {sgn(self.var(self.INF, 'Formales'))}% a/a ({personas_s(self.dif(self.INF, 'Formales'))}).")
        he = self.v(self.H, "Horas efectivas")
        v_he = self.var(self.H, "Horas efectivas")
        b.append(f"En promedio, los ocupados trabajaron {num(he)} horas efectivas, "
                 f"<b>{verbo(v_he, 'aumentando', 'disminuyendo', 'sin variación')} {pct(abs(v_he))} a/a "
                 f"({sgn(self.var(self.H, 'Horas efectivas', 1))}% t/t).</b> Las horas habituales fueron "
                 f"{num(self.v(self.H, 'Horas habituales'))} ({sgn(self.var(self.H, 'Horas habituales'))}% a/a).")
        cot = self.COT.dropna(subset=["SP"]) if "SP" in self.COT else pd.DataFrame()
        if not cot.empty:
            fc = cot.index.max()
            r = cot.loc[fc]
            dentro = r["ENE límite inferior"] <= r["SP"] <= r["ENE límite superior"]
            partes = []
            for suf, quien in ((" (H)", "los hombres"), (" (M)", "las mujeres")):
                if f"SP{suf}" in r and pd.notna(r[f"SP{suf}"]):
                    partes.append(f"para {quien}, la SP reportó {personas(r[f'SP{suf}'])} y la ENE estimó "
                                  f"{personas(r[f'ENE estimación{suf}'])} ({personas_s(r[f'SP{suf}'] - r[f'ENE estimación{suf}'])} "
                                  f"de diferencia)")
            b.append(f"Para el trimestre {etiqueta_trimestre(fc, largo=True)}, la Superintendencia de Pensiones (SP) "
                     f"reportó un total de {personas(r['SP'])} cotizantes dependientes, mientras que la ENE estimó "
                     f"{personas(r['ENE estimación'])}, con una diferencia de {personas_s(r['SP'] - r['ENE estimación'])} "
                     f"cotizantes ({'dentro' if dentro else 'fuera'} del intervalo de confianza de la ENE). Por sexo, "
                     + "; ".join(partes) + ".")
        self.bullets = b

    def flash(self):
        """Bullets cortos para el flash de empleo."""
        I, SA, t = self.I, self.SA, self.t
        tasa, d_tasa = self.v(I, "Tasa de desocupación"), self.dif(I, "Tasa de desocupación")
        tasa_ant = self.v(I, "Tasa de desocupación", self.a12)
        f1 = f"<b>La tasa de desocupación nacional se ubicó en {pct(tasa)} en el trimestre {self.trim}</b>"
        if self.expectativa is not None:
            f1 += f", {comparar_esperado(tasa, self.expectativa)} lo esperado por el mercado ({pct(self.expectativa)}),"
        else:
            f1 += ","
        f1 += (f" {verbo(d_tasa, f'{num(abs(d_tasa))} pp por sobre', f'{num(abs(d_tasa))} pp por debajo de', 'igual a')} "
               f"la de igual trimestre de {self.a12.year} ({pct(tasa_ant)}). En términos desestacionalizados, la tasa "
               f"llegó a {pct(self.v(SA, 'Tasa de desocupación SA'))} "
               f"({sgn(self.dif(SA, 'Tasa de desocupación SA', 1), 2)} pp respecto del trimestre móvil anterior).")
        d_ocu, v_ocu = self.dif(I, "Ocupados"), self.var(I, "Ocupados")
        d_sa, v_sa = self.dif(SA, "Ocupados SA", 1), self.var(SA, "Ocupados SA", 1)
        f2 = (f"<b>Los ocupados {verbo(v_ocu, 'crecieron', 'cayeron', 'no variaron')} {pct(abs(v_ocu))} a/a "
              f"({mil(d_ocu, True)} puestos)</b>, mientras que la fuerza de trabajo "
              f"{verbo(self.var(I, 'Fuerza de trabajo'), 'creció', 'cayó', 'no varió')} "
              f"{pct(abs(self.var(I, 'Fuerza de trabajo')))} a/a, con lo que la tasa de participación se ubicó en "
              f"{pct(self.v(I, 'Tasa de participación'))} ({sgn(self.dif(I, 'Tasa de participación'))} pp a/a). En el "
              f"margen, el empleo desestacionalizado {verbo(d_sa, 'aumentó en', 'disminuyó en', 'no varió', 0)} "
              f"{mil(abs(d_sa)) + ' ' if round(d_sa) else ''}puestos t/t ({sgn(v_sa)}%).")
        sec = self.ranking_sectores()
        pos, neg = sec[sec > 0].head(3), sec[sec < 0].sort_values().head(3)
        partes = []
        if len(pos):
            partes.append("se explicó principalmente por " + lista(f"{_corto(k)} ({mil(v, True)})" for k, v in pos.items()))
        if len(neg):
            partes.append(("compensado por las caídas en " if len(pos) else "con caídas en ")
                          + lista(f"{_corto(k)} ({mil(v, True)})" for k, v in neg.items()))
        cat = self.ranking_categorias()
        f3 = f"Por sector, la variación anual del empleo {', '.join(partes)}."
        alza, baja = cat.idxmax(), cat.idxmin()
        f3 += (f" Por categoría ocupacional, destacó {'el alza' if cat[alza] > 0 else 'la menor caída'} de "
               f"{CAT_FLASH[alza]} ({mil(cat[alza], True)}) y {'la caída' if cat[baja] < 0 else 'el menor aumento'} de "
               f"{CAT_FLASH[baja]} ({mil(cat[baja], True)}).")
        ti = self.v(self.INF, "Tasa de informalidad")
        f4 = (f"La tasa de informalidad se ubicó en {pct(ti)} ({sgn(self.dif(self.INF, 'Tasa de informalidad'))} pp a/a): "
              f"los ocupados informales {verbo(self.var(self.INF, 'Informales'), 'crecieron', 'cayeron', 'no variaron')} "
              f"{pct(abs(self.var(self.INF, 'Informales')))} a/a y los formales "
              f"{verbo(self.var(self.INF, 'Formales'), 'crecieron', 'cayeron', 'no variaron')} "
              f"{pct(abs(self.var(self.INF, 'Formales')))} a/a.")
        self.flash_bullets = [f1, f2, f3, f4]
        vision = _leer_vision()
        if vision:
            self.flash_bullets.append(vision)

    # ---- cuadros
    def cuadros(self):
        t, k = self.t, be.ANIOS_CUADRO
        fechas = [pd.Timestamp(year=2019, month=t.month, day=1)] + [t - pd.DateOffset(years=j) for j in range(k - 1, -1, -1)]
        cols = [str(f.year) for f in fechas] + ["Trim. anterior", "Var. a/a", "Var. t/t"]
        filas = {}
        for nombre, hoja, col, tipo in be.CUADRO1:
            s = self.d[hoja][col]
            vals = [s.get(f, np.nan) for f in fechas] + [s.get(self.ant, np.nan)]
            act, a1, prev = vals[-2], vals[-3], vals[-1]
            if tipo == "pp":
                vals += [act - a1, act - prev]
            else:
                vals += [(act / a1 - 1) * 100, (act / prev - 1) * 100]
            filas[nombre] = vals
        self.cuadro1 = pd.DataFrame(filas, index=cols).T.rename_axis("Indicador")
        filas, grupos = {}, {}
        for grupo, nombre, hoja, col, sa in be.CUADRO2:
            s = self.d[hoja][col]
            vals = [s.get(f, np.nan) for f in fechas] + [s.get(self.ant, np.nan)]
            act, a1, prev = vals[-2], vals[-3], vals[-1]
            tt = ((self.d[sa[0]][sa[1]].get(t) / self.d[sa[0]][sa[1]].get(self.ant) - 1) * 100 if sa
                  else (act / prev - 1) * 100)
            filas[nombre.strip()] = vals + [(act / a1 - 1) * 100, tt]
            grupos[nombre.strip()] = grupo
        self.cuadro2 = pd.DataFrame(filas, index=cols).T.rename_axis("Subdivisión")
        self.cuadro2_grupos = grupos

    def cuadro_filas(self, n):
        df = self.cuadro1 if n == 1 else self.cuadro2
        filas = [[df.index.name] + list(df.columns)]
        grupo_prev = None
        for nombre, valores in df.iterrows():
            if n == 2:
                g = self.cuadro2_grupos[nombre]
                if g and g != grupo_prev:
                    filas.append([g] + [""] * len(df.columns))
                    grupo_prev = g
            filas.append([nombre] + [num(x, 1) if pd.notna(x) else "" for x in valores])
        return filas

    # ---- figuras
    def figuras(self):
        I, SA, t = self.I, self.SA, self.t
        desde = lambda df: df[(df.index >= DESDE) & (df.index <= t)].dropna(how="all")  # noqa: E731
        H, M, T = "Hombres", "Mujeres", "Total"
        figs = []   # (sección, título, unidad, spec, fuente/nota)

        def lin(df, colores):
            return dict(tipo="lineas", df=desde(df), colores=colores)

        sec = "Mercado laboral"
        figs += [
            (sec, "Ocupados", "(miles de personas)",
             lin(pd.DataFrame({"Serie original": I["Ocupados"], "Desestacionalizada": SA["Ocupados SA"]}),
                 [C_GRIS, C_ROJO]), FUENTE),
            (sec, "Ocupados por sexo", "(miles de personas, desestacionalizado)",
             lin(pd.DataFrame({H: SA["Ocupados SA (H)"], M: SA["Ocupados SA (M)"]}), [C_TURQUESA, C_ROJO]), FUENTE),
            (sec, "Fuerza de trabajo", "(miles de personas)",
             lin(pd.DataFrame({"Serie original": I["Fuerza de trabajo"], "Desestacionalizada": SA["Fuerza de trabajo SA"]}),
                 [C_GRIS, C_ROJO]), FUENTE),
            (sec, "Fuerza de trabajo por sexo", "(miles de personas)",
             lin(pd.DataFrame({H: I["Fuerza de trabajo (H)"], M: I["Fuerza de trabajo (M)"]}), [C_TURQUESA, C_ROJO]),
             FUENTE),
            (sec, "Tasa de participación", "(%)",
             lin(pd.DataFrame({H: I["Tasa de participación (H)"], M: I["Tasa de participación (M)"],
                               T: I["Tasa de participación"]}), [C_TURQUESA, C_AMARILLO, C_ROJO]), FUENTE),
            (sec, "Tasa de ocupación", "(%)",
             lin(pd.DataFrame({H: I["Tasa de ocupación (H)"], M: I["Tasa de ocupación (M)"], T: I["Tasa de ocupación"]}),
                 [C_TURQUESA, C_AMARILLO, C_ROJO]), FUENTE),
            (sec, "Tasa de desocupación por sexo", "(%, desestacionalizado)",
             lin(pd.DataFrame({H: SA["Tasa de desocupación SA (H)"], M: SA["Tasa de desocupación SA (M)"],
                               T: SA["Tasa de desocupación SA"]}), [C_TURQUESA, C_AMARILLO, C_ROJO]), FUENTE),
            (sec, "Tasa de desocupación", "(%)",
             lin(pd.DataFrame({"Serie original": I["Tasa de desocupación"],
                               "Desestacionalizada": SA["Tasa de desocupación SA"]}), [C_GRIS, C_ROJO]), FUENTE),
        ]
        sec = "Informalidad, cotizantes y horas"
        inf = self.INF
        figs += [
            (sec, "Tasa de informalidad", "(%)",
             lin(pd.DataFrame({H: inf["Tasa de informalidad (H)"], M: inf["Tasa de informalidad (M)"],
                               T: inf["Tasa de informalidad"]}), [C_TURQUESA, C_AMARILLO, C_ROJO]), FUENTE),
            (sec, "Ocupados formales e informales", "(var. % a/a)",
             lin(pd.DataFrame({"Formales": inf["Formales"].pct_change(12, fill_method=None) * 100,
                               "Informales": inf["Informales"].pct_change(12, fill_method=None) * 100,
                               "Total": I["Ocupados"].pct_change(12, fill_method=None) * 100}).loc["2018-09-01":],
                 [C_TURQUESA, C_AMARILLO, C_ROJO]), FUENTE),
        ]
        cot = self.COT
        for suf, quien in (("", "total"), (" (H)", "hombres"), (" (M)", "mujeres")):
            df = pd.DataFrame({"inf": cot[f"ENE límite inferior{suf}"], "sup": cot[f"ENE límite superior{suf}"],
                               "Cotizantes ENE": cot[f"ENE estimación{suf}"], "Cotizantes SP": cot[f"SP{suf}"]})
            figs.append((sec, f"Cotizantes dependientes: {quien}", "(miles de personas)",
                         dict(tipo="banda", df=desde(df), banda=("inf", "sup"), colores=[C_ROJO, C_NEGRO]),
                         "INE y Superintendencia de Pensiones. SP: promedio móvil de 3 meses del mes devengado"))
        figs.append((sec, "Horas semanales trabajadas", "(promedio de horas)",
                     lin(pd.DataFrame({"Efectivas": self.H["Horas efectivas"], "Habituales": self.H["Horas habituales"]}),
                         [C_ROJO, C_NEGRO]), FUENTE))
        sec = "Variación anual del empleo"
        figs += [
            (sec, f"Ocupados por sector: {self.trim_c}", "(diferencia a/a, miles de personas)",
             dict(tipo="barras", serie=self.ranking_sectores()), FUENTE),
            (sec, f"Ocupados por categoría: {self.trim_c}", "(diferencia a/a, miles de personas)",
             dict(tipo="barras", serie=pd.concat([self.ranking_categorias().rename(index=CAT_TEXTO),
                                                  pd.Series({"Formales": self.dif(inf, "Formales"),
                                                             "Informales": self.dif(inf, "Informales")})])
                  .sort_values(ascending=False)), FUENTE),
        ]
        sec = "Ocupados según sector económico"
        serv = self.R[SERVICIOS].sum(axis=1, min_count=len(SERVICIOS))
        for nombre, serie, nota in (("Industria manufacturera", self.R["Industria manufacturera"], None),
                                    ("Comercio", self.R["Comercio"], None),
                                    ("Construcción", self.R["Construcción"], None),
                                    ("Servicios (1)", serv, "(1) Servicios administrativos y de apoyo, administración "
                                                            "pública, enseñanza y otras actividades de servicios"),
                                    ("Agricultura, ganadería, silvicultura y pesca", self.R["Agricultura y pesca"], None),
                                    ("Alojamiento y servicio de comidas", self.R["Alojamiento y comidas"], None)):
            figs.append((sec, nombre, "(miles de personas)", lin(serie.rename(nombre).to_frame(), [C_ROJO]),
                         f"{FUENTE}. Nota: {nota}" if nota else FUENTE))
        self.estacionales = {}
        for nombre, rango in be.ESTACIONALES:
            seccion = "Ocupados según formalidad" if nombre in ("Formales", "Informales") else "Ocupados según categoría"
            datos = self.tabla_estacional(nombre, rango)
            self.estacionales[nombre] = datos
            titulo = CAT_TEXTO.get(nombre, "Ocupados " + nombre.lower() if nombre in ("Formales", "Informales") else nombre)
            figs.append((seccion, titulo, "(diferencia t/t, miles de personas; mes final del trimestre móvil)",
                         dict(tipo="estacional", datos=datos), FUENTE))
        self.figs = []
        for i, (sec, tit, uni, spec, fuente) in enumerate(figs, start=1):
            png = figura_png(spec, FIGURAS / f"Figura_{i:02d}.png")
            self.figs.append(dict(n=i, seccion=sec, titulo=tit, unidad=uni, spec=spec, fuente=fuente, png=png))

    def serie_nivel(self, nombre):
        hoja, col = next((h, c) for n, h, c in be.CATEGORIAS_AA if n == nombre)
        df = self.d[hoja]
        return df[col].sum(axis=1, min_count=len(col)) if isinstance(col, list) else df[col]

    def tabla_estacional(self, nombre, rango):
        """Diferencia t/t (miles) por mes calendario: mín., máx. y promedio de los años de referencia, año anterior
        y año en curso (como la hoja Estacional de Base_ENE.xlsx)."""
        a0, a1 = rango
        s = self.serie_nivel(nombre).diff()
        s = s[s.index <= self.t].dropna()
        tabla = s.to_frame("v").assign(anio=lambda x: x.index.year, mes=lambda x: x.index.month)
        tabla = tabla.pivot(index="mes", columns="anio", values="v").reindex(range(1, 13))
        ref = [a for a in tabla.columns if a0 <= a <= a1]
        a0r, a1r = min(ref), max(ref)
        datos = pd.DataFrame({f"Mín {a0r}-{a1r}": tabla[ref].min(axis=1), f"Máx {a0r}-{a1r}": tabla[ref].max(axis=1),
                              f"Prom. {a0r}-{a1r}": tabla[ref].mean(axis=1)})
        for a in (self.t.year - 1, self.t.year):
            datos[str(a)] = tabla[a] if a in tabla else np.nan
        datos.index = pd.Index(MESES_CORTOS, name="Mes")
        return datos

    # ================================================================ documento PDF
    def documento(self):
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_JUSTIFY
        from reportlab.lib.pagesizes import letter
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.units import cm
        from reportlab.platypus import (HRFlowable, Image, KeepTogether, ListFlowable, ListItem, PageBreak,
                                        Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle)

        rojo, gris = colors.HexColor(C_ROJO), colors.HexColor(C_TEXTO)
        st = {
            "titulo": ParagraphStyle("titulo", fontName="Helvetica-Bold", fontSize=14, leading=18, textColor=rojo),
            "fecha": ParagraphStyle("fecha", fontName="Helvetica-Bold", fontSize=10.5, leading=14, spaceBefore=8),
            "autor": ParagraphStyle("autor", fontName="Helvetica-Oblique", fontSize=9, leading=12, textColor=gris),
            "h1": ParagraphStyle("h1", fontName="Helvetica-Bold", fontSize=13, leading=17, textColor=rojo,
                                 spaceBefore=6, spaceAfter=4),
            "texto": ParagraphStyle("texto", fontName="Helvetica", fontSize=9.5, leading=13, alignment=TA_JUSTIFY),
            "cuadro": ParagraphStyle("cuadro", fontName="Helvetica", fontSize=9, leading=12, alignment=1),
            "nota": ParagraphStyle("nota", fontName="Helvetica", fontSize=7.5, leading=10, textColor=gris),
            "fig": ParagraphStyle("fig", fontName="Helvetica-Bold", fontSize=8.5, leading=10.5),
            "unidad": ParagraphStyle("unidad", fontName="Helvetica", fontSize=7, leading=9, textColor=gris),
            "fuente": ParagraphStyle("fuente", fontName="Helvetica", fontSize=6.5, leading=8, textColor=gris),
            "glosa": ParagraphStyle("glosa", fontName="Helvetica", fontSize=8.5, leading=11, alignment=TA_JUSTIFY),
        }
        fecha = f"{self.hoy.day} de {MESES[self.hoy.month - 1]} de {self.hoy.year}"

        def tabla(n):
            filas = self.cuadro_filas(n)
            ancho0 = 4.3 * cm
            resto = (17.6 * cm - ancho0) / (len(filas[0]) - 1)
            tb = Table(filas, colWidths=[ancho0] + [resto] * (len(filas[0]) - 1), repeatRows=1)
            estilo = [("FONT", (0, 0), (-1, 0), "Helvetica-Bold", 8), ("FONT", (0, 1), (-1, -1), "Helvetica", 8),
                      ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("BACKGROUND", (0, 0), (-1, 0), rojo),
                      ("ALIGN", (1, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                      ("LINEBELOW", (0, -1), (-1, -1), 0.8, rojo),
                      ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5)]
            for i in range(1, len(filas)):
                if i % 2 == 0:
                    estilo.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F5F5F5")))
                if n == 2 and all(v == "" for v in filas[i][1:]):
                    estilo += [("FONT", (0, i), (0, i), "Helvetica-Bold", 8), ("BACKGROUND", (0, i), (-1, i), colors.white)]
                elif n == 2 and filas[i][0] != "Total":
                    estilo.append(("LEFTPADDING", (0, i), (0, i), 12))
                if filas[i][0] == "Total":
                    estilo.append(("FONT", (0, i), (-1, i), "Helvetica-Bold", 8))
            tb.setStyle(TableStyle(estilo))
            return tb

        w, h = 8.6 * cm, 5.35 * cm

        def bloque(f):
            return [Paragraph(f"Figura {f['n']}: {f['titulo']}", st["fig"]), Paragraph(f["unidad"], st["unidad"]),
                    Image(str(f["png"]), width=w, height=h), Paragraph(f"Fuente: {f['fuente']}.", st["fuente"])]

        def viñetas(textos, estilo):
            return ListFlowable([ListItem(Paragraph(b, st[estilo]), value="■", bulletColor=rojo, bulletFontSize=7)
                                 for b in textos], bulletType="bullet", start="■", leftIndent=14, bulletOffsetY=-1)

        historia = [
            Paragraph(self.titulo, st["titulo"]), Paragraph(fecha, st["fecha"]),
            Paragraph(f"Autor: {AUTOR}", st["autor"]), Spacer(1, 4),
            HRFlowable(width="100%", thickness=1.2, color=rojo, spaceAfter=8),
            Paragraph("Principales resultados", st["h1"]), viñetas(self.bullets, "texto"), Spacer(1, 10),
            KeepTogether([Paragraph(f"Cuadro 1: Estadísticas generales del mercado laboral, trimestre {self.trim_c}",
                                    st["cuadro"]), Spacer(1, 3), tabla(1), Spacer(1, 3),
                          Paragraph("Nota: las variaciones de las tasas están en pp; las de la fuerza de trabajo y las "
                                    "horas, en %. SA: serie desestacionalizada. Fuente: INE.", st["nota"])]),
            Spacer(1, 10),
            KeepTogether([Paragraph(f"Cuadro 2: Ocupados (miles), trimestre {self.trim_c}", st["cuadro"]), Spacer(1, 3),
                          tabla(2), Spacer(1, 3),
                          Paragraph("Nota: la variación t/t de hombres, mujeres y total corresponde a la serie "
                                    "desestacionalizada; el resto no tiene ajuste estacional. Variaciones en %. "
                                    "Fuente: INE.", st["nota"])]),
            PageBreak(),
        ]
        secciones = []
        for f in self.figs:
            if not secciones or secciones[-1][0] != f["seccion"]:
                secciones.append((f["seccion"], []))
            secciones[-1][1].append(bloque(f))
        for k, (nombre, celdas) in enumerate(secciones):
            filas = [celdas[i:i + 2] for i in range(0, len(celdas), 2)]
            filas[-1] += [""] * (2 - len(filas[-1]))
            grilla = Table(filas, colWidths=[9.0 * cm, 9.0 * cm])
            grilla.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                        ("BOTTOMPADDING", (0, 0), (-1, -1), 10)]))
            historia += [Paragraph(nombre, st["h1"]), Spacer(1, 2), grilla]
        historia += [PageBreak(), Paragraph("Glosario", st["h1"]),
                     viñetas([f"<b>{a}</b>: {b}" for a, b in GLOSARIO], "glosa")]

        def pie(canvas, doc):
            canvas.saveState()
            canvas.setFont("Helvetica", 8)
            canvas.setFillColor(gris)
            canvas.drawString(2 * cm, 1.3 * cm, f"{AUTOR} | ENE {self.trim_c}")
            canvas.setFillColor(colors.black)
            canvas.drawCentredString(letter[0] / 2, 1.3 * cm, str(doc.page))
            canvas.setStrokeColor(rojo)
            canvas.setLineWidth(2)
            canvas.line(2 * cm, letter[1] - 1.4 * cm, letter[0] - 2 * cm, letter[1] - 1.4 * cm)
            canvas.restoreState()

        ruta = OUT / f"Minuta_ENE_{self.nombre}.pdf"
        doc = SimpleDocTemplate(str(ruta), pagesize=letter, leftMargin=2 * cm, rightMargin=2 * cm, topMargin=2.0 * cm,
                                bottomMargin=2.0 * cm, title=f"Minuta ENE {self.trim_c}", author=AUTOR)
        try:
            doc.build(historia, onFirstPage=pie, onLaterPages=pie)
        except PermissionError:
            sys.exit(f"No pude guardar {ruta}: está abierto. Ciérralo y vuelve a correr.")
        return ruta

    # ================================================================ presentación
    def presentacion(self):
        fg = _importar_formato()
        if fg is None:
            print("  ⚠️ No encontré formato_graficos.py (00_Administrativos\\Manual de Estilo): no se genera la "
                  "presentación. Para indicar la carpeta: variable FORMATO_GRAFICOS_DIR.")
            return None
        from pptx.dml.color import RGBColor
        from pptx.oxml.ns import qn
        from pptx.util import Cm, Pt

        prs = fg.nueva_presentacion()
        n = [1]
        pie_texto = f"Minuta ENE {self.trim_c}  |  {AUTOR}"
        gris_txt = getattr(fg, "GRIS_TEXTO", (89, 89, 89))

        def lamina(titulo):
            n[0] += 1
            try:
                return fg.lamina(prs, titulo, n[0], pie_texto=pie_texto)
            except TypeError:
                return fg.lamina(prs, titulo, n[0])

        fecha = f"{self.hoy.day:02d} de {MESES[self.hoy.month - 1]} de {self.hoy.year}"
        try:
            fg.portada(prs, "Encuesta Nacional\nde Empleo", f"Trimestre {self.trim}", autor=AUTOR, fecha=fecha)
        except TypeError:
            fg.portada(prs, f"Trimestre {self.trim}\n{fecha}", titulo="Encuesta Nacional de Empleo")

        def vinetas(titulo, textos, tam):
            lam = lamina(titulo)
            caja = lam.shapes.add_textbox(Cm(1.3), Cm(2.6), Cm(31), Cm(14.8))
            tf = caja.text_frame
            tf.word_wrap = True
            for i, texto in enumerate(textos):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.space_after = Pt(8)
                pPr = p._p.get_or_add_pPr()
                pPr.set("marL", str(Cm(0.6)))
                pPr.set("indent", str(-Cm(0.6)))
                clr = pPr.makeelement(qn("a:buClr"), {})
                clr.append(clr.makeelement(qn("a:srgbClr"), {"val": "EC0000"}))
                pPr.append(clr)
                pPr.append(pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"}))
                pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "■"}))
                for parte, negrita in _partes_negrita(texto):
                    run = p.add_run()
                    run.text = parte
                    run.font.bold = negrita
                    run.font.name = fg.tipografia("fuente")
                    run.font.size = Pt(tam)
                    run.font.color.rgb = RGBColor(*gris_txt)

        vinetas("Flash de empleo", self.flash_bullets, 15)
        mitad = (len(self.bullets) + 1) // 2
        vinetas("Principales resultados (1/2)", self.bullets[:mitad], 14)
        vinetas("Principales resultados (2/2)", self.bullets[mitad:], 14)

        for k, titulo, nota in ((1, "Estadísticas generales del mercado laboral",
                                 "Variaciones de las tasas en pp; fuerza de trabajo y horas en %. SA: desestacionalizado."),
                                (2, "Ocupados (miles)", "Var. t/t de hombres, mujeres y total: serie desestacionalizada; "
                                                        "el resto, serie original. Variaciones en %.")):
            lam = lamina(f"{titulo}: {self.trim_c}")
            filas = self.cuadro_filas(k)
            alto = Cm(0.78)
            tabla = lam.shapes.add_table(len(filas), len(filas[0]), Cm(1.3), Cm(2.7), Cm(31), alto * len(filas)).table
            tabla.columns[0].width = Cm(7.5)
            for j in range(1, len(filas[0])):
                tabla.columns[j].width = int((Cm(31) - Cm(7.5)) / (len(filas[0]) - 1))
            for i, fila in enumerate(filas):
                tabla.rows[i].height = alto
                grupo = k == 2 and i > 0 and all(v == "" for v in fila[1:])
                for j, texto in enumerate(fila):
                    celda = tabla.cell(i, j)
                    celda.text = texto
                    celda.margin_top = celda.margin_bottom = Cm(0.05)
                    celda.fill.solid()
                    celda.fill.fore_color.rgb = (RGBColor(0xEC, 0, 0) if i == 0 else RGBColor(0xF2, 0xF2, 0xF2)
                                                 if i % 2 == 0 else RGBColor(0xFF, 0xFF, 0xFF))
                    for p in celda.text_frame.paragraphs:
                        p.alignment = 2 if j else 1
                        for run in p.runs:
                            run.font.size = Pt(11 if i == 0 else 10.5)
                            run.font.bold = i == 0 or grupo or fila[0] == "Total"
                            run.font.name = fg.tipografia("fuente")
                            run.font.color.rgb = RGBColor(255, 255, 255) if i == 0 else RGBColor(0, 0, 0)
            fg.pie(lam, Cm(1.3), Cm(2.7) + alto * len(filas) + Cm(0.3), Cm(31), "INE", nota, h=Cm(1.2))

        for k in range(0, len(self.figs), 2):
            par = self.figs[k:k + 2]
            lam = lamina(par[0]["seccion"])
            for f, x in zip(par, (Cm(1.3), Cm(17.4))):
                fg._caja_texto(lam, f"Figura {f['n']}: {f['titulo']}", x, Cm(2.5), Cm(15), Cm(0.9),
                               fg.tipografia("titulo"), 14, negrita=True)
                fg._caja_texto(lam, f["unidad"], x, Cm(3.35), Cm(15), Cm(0.7), fg.tipografia("fuente"), 10,
                               color=gris_txt)
                grafico_pptx(fg, lam, f["spec"], x, Cm(4.1), Cm(15), Cm(9.4))
                fg.pie(lam, x, Cm(13.7), Cm(15), f["fuente"], h=Cm(1.2))

        pptx = OUT / f"Presentación_ENE_{self.nombre}.pptx"
        try:
            prs.save(pptx)
        except PermissionError:
            sys.exit(f"No pude guardar {pptx}: está abierto. Ciérralo y vuelve a correr.")
        print(f"  ✅ Presentación: {pptx} ({n[0]} láminas)")
        try:
            pdf = fg.exportar_pdf(pptx)
            if pdf:
                print(f"  ✅ PDF de la presentación: {pdf}")
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠️ No pude exportar el PDF de la presentación ({e}); el PPTX quedó listo.")
        return pptx

    # ================================================================ respaldos
    def datos_xlsx(self):
        """Presentación_ENE_<trim>_datos.xlsx: datos de cada cuadro y figura, el flash y los bullets."""
        ruta = OUT / f"Presentación_ENE_{self.nombre}_datos.xlsx"
        hojas = {"Flash": pd.DataFrame({"Bullet": [sin_marcas(b) for b in self.flash_bullets]}),
                 "Principales resultados": pd.DataFrame({"Bullet": [sin_marcas(b) for b in self.bullets]}),
                 "Cuadro 1": self.cuadro1, "Cuadro 2": self.cuadro2}
        for f in self.figs:
            s = f["spec"]
            df = (s["df"] if s["tipo"] in ("lineas", "banda") else s["datos"] if s["tipo"] == "estacional"
                  else s["serie"].to_frame("Dif. a/a (miles)"))
            if s["tipo"] == "banda":
                df = df.rename(columns={"inf": "ENE límite inferior", "sup": "ENE límite superior"})
            hojas[f"Figura {f['n']}"] = df
        try:
            with pd.ExcelWriter(ruta) as xl:
                for hoja, df in hojas.items():
                    df.to_excel(xl, sheet_name=hoja[:31], index=hoja not in ("Flash", "Principales resultados"))
        except PermissionError:
            sys.exit(f"No pude guardar {ruta}: está abierto. Ciérralo y vuelve a correr.")
        return ruta

    def flash_txt(self):
        ruta = OUT / f"Flash_ENE_{self.nombre}.txt"
        lineas = [f"Flash de empleo: ENE {self.trim} (INE)", ""]
        lineas += [f"• {sin_marcas(b)}" for b in self.flash_bullets]
        lineas += ["", f"Tasa de desocupación: {pct(self.v(self.I, 'Tasa de desocupación'))} "
                       f"(SA: {pct(self.v(self.SA, 'Tasa de desocupación SA'))})"
                   + (f"; esperado por el mercado: {pct(self.expectativa)}" if self.expectativa is not None else ""),
                   "", "Principales resultados (minuta):", ""]
        lineas += [f"• {sin_marcas(b)}" for b in self.bullets]
        ruta.write_text("\n".join(lineas) + "\n", encoding="utf-8")
        return ruta

    def construir(self, desde_macro=False):
        OUT.mkdir(parents=True, exist_ok=True)
        _archivar_anteriores()
        print(f"  ✅ Figuras: {FIGURAS}")
        print(f"  ✅ Documento: {self.documento()}")
        self.presentacion()
        print(f"  ✅ Datos de cuadros y figuras: {self.datos_xlsx()}")
        print(f"  ✅ Flash: {self.flash_txt()}")
        lb = be.construir(self.d, self.t)
        be.leeme(lb, self.t, "SA: series desestacionalizadas publicadas por el INE (ajuste_estacional.xlsx). "
                 + self.texto_x13)
        if desde_macro:
            print(f"  ✅ Hojas de Base_ENE en {dejar_para_la_macro(lb)} (la macro las pega en {BASE})")
        else:
            print(f"  ✅ Base_ENE: {escribir_base(lb)}")
        print("\n  Flash de empleo:")
        for b in self.flash_bullets:
            print(f"   • {sin_marcas(b)}")


def _corto(rama):
    """Nombre corto de la rama para el flash, en minúscula salvo nombres propios ('información y comunicaciones')."""
    return rama[0].lower() + rama[1:]


def _leer_vision():
    """Inputs/vision_flash.txt: líneas que no empiezan con '#'; si está vacío, no se agrega nada al flash."""
    if not VISION.exists():
        VISION.parent.mkdir(parents=True, exist_ok=True)
        VISION.write_text("# Visión de la Gerencia para cerrar el flash de empleo (opcional).\n"
                          "# Escribe el texto en las líneas sin '#'; se agrega como último bullet del flash.\n"
                          "# Déjalo vacío (solo comentarios) para no agregar nada.\n", encoding="utf-8")
        return ""
    lineas = [ln.strip() for ln in VISION.read_text(encoding="utf-8").splitlines()]
    return " ".join(ln for ln in lineas if ln and not ln.startswith("#"))


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--sin-descarga", action="store_true", help="usa los archivos del INE que ya están en Inputs")
    p.add_argument("--expectativa", type=float, default=None,
                   help="tasa de desocupación esperada por el mercado, en %% (ej. 8.9)")
    p.add_argument("--via-excel", action="store_true",
                   help="cortafuego: Excel (oculto) descarga y corre todo (automático si Python no tiene internet "
                        "y existe Lanzador_IPC.xlsm)")
    p.add_argument("--desde-macro", action="store_true",
                   help="sin red: usa lo que descargó la macro de Excel; la macro pega en Base_ENE.xlsx")
    args, _ = p.parse_known_args()   # parse_known_args: Spyder agrega sus propios argumentos
    print("=" * 60 + "\n  Minuta ENE (Encuesta Nacional de Empleo)\n" + "=" * 60)
    escribir_manifiesto()
    if not (args.sin_descarga or args.desde_macro) and usar_excel(args.via_excel):
        correr_via_excel(["--expectativa", str(args.expectativa)] if args.expectativa is not None else [])
        sys.exit(0)
    print("  1) Datos del INE")
    datos = de.cargar(descarga=not (args.sin_descarga or args.desde_macro))
    print("  2) Minuta")
    if args.expectativa is None:
        print("  Aviso: sin --expectativa (EXPECTATIVA en run_minuta_ene.py); el flash no compara con el mercado.")
    print("  Desestacionalización X-13 (calendario chileno): tasas de participación y de ocupación")
    texto_x13 = agregar_sa(datos)
    Minuta(datos, expectativa=args.expectativa, texto_x13=texto_x13).construir(desde_macro=args.desde_macro)
