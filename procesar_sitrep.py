"""
Extractor de SitRep SNGR (lluvias / alerta roja).

Lee los PDF "SitRep_No_<n>_..." (NO las infografías) de una carpeta y escribe
las tablas SitRep_* en un libro de Excel que alimenta la página 2 del
visualizador Power BI. Cada SitRep se identifica por su número: si ya existe
en el Excel, se reemplazan sus filas (no se duplica).

Uso:
  python procesar_sitrep.py                     # procesa PDF nuevos con las rutas por defecto
  python procesar_sitrep.py --forzar 138        # vuelve a procesar el SitRep 138
  python procesar_sitrep.py --pdf archivo.pdf   # procesa un PDF concreto
  python procesar_sitrep.py --descargar         # además descarga de la web los SitRep que falten

Privacidad: el reporte es público. No se guardan las descripciones de personas
fallecidas ni textos de declaratorias (pueden contener nombres de personas).
"""
from __future__ import annotations

import time
import json
import hashlib
import argparse
import bisect
import datetime as dt
import os
import re
import sys
import unicodedata
import urllib.request
from pathlib import Path

import openpyxl
import pdfplumber
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# ----------------------------------------------------------------------------
# Rutas por defecto (carpetas de este repositorio)
# ----------------------------------------------------------------------------
CARPETA_SITREP = Path("pdf")
EXCEL_DEFECTO = Path("datos") / "SitRep_Datos.xlsx"
ARCHIVO_ALERTA, ORIGEN = "alerta_nube.json", "GitHub"  # lo lee Power Automate
ESPERA_WEB = 40  # segundos entre reintentos
URL_LISTADO = "https://www.gestionderiesgos.gob.ec/sitrep-eventos-de-lluvias-por-alerta-roja/"
PATRON_PDF = re.compile(r"SitRep_No_(\d+)_Lluvias_\d[^/\"']*\.pdf$", re.I)  # solo nacionales: los provinciales llevan el nombre de la provincia

# ----------------------------------------------------------------------------
# Esquema de las tablas (orden de columnas en el Excel)
# ----------------------------------------------------------------------------
ESQUEMA = {
    "SitRep_Cabecera": ["SitRep", "Publicacion", "InicioPeriodo", "Corte", "Eventos", "Provincias",
                        "Cantones", "Parroquias", "PersonasImpactadas", "BienesAH", "Fallecidos",
                        "NivelAlerta", "CuerposDesbordados", "CuerposEnAscenso", "PuntosImportantes",
                        "Archivo", "URL", "Procesado"],
    "SitRep_CuerposHidricos": ["SitRep", "Estado", "Provincia", "Canton", "Parroquia", "Sector",
                               "CuerpoHidrico", "Fecha"],
    "SitRep_EventosTipo": ["SitRep", "Provincia", "TipoEvento", "Eventos"],
    "SitRep_Indicadores": ["SitRep", "Grupo", "Indicador", "Valor", "Orden"],
    "SitRep_Provincia": ["SitRep", "Provincia", "Indicador", "Valor", "Orden"],
    "SitRep_Mensual": ["SitRep", "Mes", "Eventos", "PersonasImpactadas"],
    "SitRep_Fallecidos": ["SitRep", "Provincia", "Canton", "Parroquia", "Evento", "Fallecidos", "Fecha"],
    "SitRep_Alojamientos": ["SitRep", "Estado", "Provincia", "Canton", "Parroquia", "Tipo", "Nombre",
                            "Apertura", "Cierre", "Familias", "Personas"],
    "SitRep_AH": ["SitRep", "Fuente", "Provincia", "FamiliasBeneficiadas", "PersonasBeneficiadas", "Bienes"],
    "SitRep_COE": ["SitRep", "Tipo", "Nivel", "Provincia", "Canton", "Parroquia", "Fecha", "FechaCierre",
                   "Estado", "NivelAlerta", "TotalCantones", "COEActivos"],
    "SitRep_AltoImpacto": ["SitRep", "Orden", "Zona", "Provincia", "Canton", "Parroquia", "Sector",
                           "TipoEvento", "FechaEvento", "Descripcion", "Cifras", "PersonasAfectadas",
                           "PersonasDamnificadas", "ViviendasAfectadas"],
}

# Columnas del detalle por provincia (sección 4), en el orden del PDF.
COLS_PROVINCIA = [
    "Eventos", "Personas fallecidas", "Personas heridas", "Personas impactadas", "Personas afectadas",
    "Personas damnificadas", "Familias afectadas", "Familias damnificadas", "Viviendas afectadas",
    "Viviendas destruidas", "Puentes afectados", "Puentes destruidos", "Bienes privados afectados",
    "Bienes privados destruidos", "Bienes públicos afectados", "Bienes públicos destruidos",
    "Centros de salud afectados", "Km de vías afectadas", "Hectáreas afectadas", "Hectáreas perdidas",
    "Hectáreas quemadas", "Animales afectados", "Animales muertos",
]
COL_EXTRAVIADAS = "Personas extraviadas"  # desde el SitRep 163, entre "heridas" e "impactadas"

TIPOS_EVENTO = [
    "Inundación", "Deslizamiento", "Lluvias intensas", "Erosión hídrica", "Vendaval", "Aluvión (flujos)",
    "Hundimiento", "Tormenta eléctrica", "Caídas (colapso)", "Granizada", "Exceso de humedad",
    "Reptación", "Tornillero", "Socavamiento", "Colapso estructural", "Desbordamiento", "Flujo de lodo",
    "Marejada", "Oleaje", "Sequía", "Incendio forestal", "Helada", "Avalancha", "Represamiento",
]

PROVINCIAS = [
    "Azuay", "Bolívar", "Cañar", "Carchi", "Chimborazo", "Cotopaxi", "El Oro", "Esmeraldas", "Galápagos",
    "Guayas", "Imbabura", "Loja", "Los Ríos", "Manabí", "Morona Santiago", "Napo", "Orellana", "Pastaza",
    "Pichincha", "Santa Elena", "Santo Domingo de los Tsáchilas", "Sucumbíos", "Tungurahua",
    "Zamora Chinchipe",
]
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]
MESES_CORTOS = {m[:3]: i + 1 for i, m in enumerate(MESES)}
MESES_CORTOS["set"] = 9


def sin_tildes(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def clave(s: str) -> str:
    return re.sub(r"[^a-z]", "", sin_tildes(s or "").lower())


_PROV_CLAVE = {clave(p): p for p in PROVINCIAS}
_PROV_CLAVE.update({"stodomingo": "Santo Domingo de los Tsáchilas", "santodomingo": "Santo Domingo de los Tsáchilas",
                    "santodomingodelostsachilas": "Santo Domingo de los Tsáchilas"})


def provincia(s: str | None) -> str | None:
    """Normaliza el nombre de provincia (MAYÚSCULAS, 'Sto Domingo', saltos de línea...)."""
    if not s:
        return None
    k = clave(s)
    if k in _PROV_CLAVE:
        return _PROV_CLAVE[k]
    # Celdas con letras intercaladas por texto girado: comparar multiconjunto de letras
    for kk, p in _PROV_CLAVE.items():
        if sorted(kk) == sorted(k):
            return p
        if len(k) >= 5 and kk[1:] == k:  # el PDF perdió la primera letra ("mbabura")
            return p
    return limpiar(s)


def limpiar(s) -> str | None:
    if s is None:
        return None
    s = str(s).replace("\u2060", "").replace("\n", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s or None


def num(s, decimal_coma: bool = True):
    """'52.852' -> 52852 ; '7.610,93' -> 7610.93 ; '-' -> 0 ; '59,29%' -> 0.5929."""
    s = limpiar(s)
    if s is None or s in ("-", "--", "—"):
        return 0
    pct = s.endswith("%")
    s = s.rstrip("%").strip()
    if decimal_coma:
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")
    try:
        v = float(s)
    except ValueError:
        return None
    if pct:
        return round(v / 100, 6)
    return int(v) if v.is_integer() and "." not in s else v


def fecha_iso(s):
    s = limpiar(s)
    if not s:
        return None
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    m = re.match(r"(\d{1,2}) (\w{3})\w* (\d{4})", s)
    if m and m[2].lower() in MESES_CORTOS:
        return dt.date(int(m[3]), MESES_CORTOS[m[2].lower()], int(m[1]))
    m = re.match(r"(\d{2})/(\d{2})/(\d{4})", s)
    if m:
        return dt.date(int(m[3]), int(m[2]), int(m[1]))
    return None


# ----------------------------------------------------------------------------
# Lectura de tablas: agrupa filas partidas en varias líneas alrededor de la
# fila "ancla" (la que trae el número o el dato principal).
# ----------------------------------------------------------------------------
def lineas_tabla(tabla, columnas_fijas=False):
    """Lee la tabla palabra por palabra: devuelve [(top, bottom, [celda por columna])] por línea de texto.
    Cada palabra va a la celda (geometría real de su fila) que contiene su centro; las líneas salen de la
    posición vertical del texto, porque pdfplumber a veces junta dos filas de la tabla en una sola."""
    filas = [r for r in tabla.rows]
    ncol = max(len(r.cells) for r in filas)
    x0, top, x1, bottom = tabla.bbox
    fuentes = [m["top"] for m in tabla.page.search(r"Fuente: Unidades", regex=True) if m["top"] > bottom - 2]
    if fuentes and min(fuentes) - bottom < 60:
        bottom = min(fuentes) - 0.5
    zona = tabla.page.crop((x0, top, min(x1, tabla.page.width), min(bottom, tabla.page.height)))
    # fuera el texto girado de los encabezados (matriz de rotación): solo caracteres horizontales
    zona = zona.filter(lambda o: o.get("object_type") != "char" or
                       (o["matrix"][0] > 0.5 and abs(o["matrix"][1]) < 0.1))
    palabras = zona.extract_words(keep_blank_chars=False, y_tolerance=1)

    encabezado = filas[0].cells if columnas_fijas and None not in filas[0].cells else None

    def celda_de(w):
        cx, cy = (w["x0"] + w["x1"]) / 2, (w["top"] + w["bottom"]) / 2
        if encabezado:  # la columna se decide por el ancho del encabezado, aunque la fila venga partida
            return min(range(ncol), key=lambda i: max(encabezado[i][0] - cx, cx - encabezado[i][2], 0))
        fila = min(filas, key=lambda r: 0 if r.bbox[1] <= cy <= r.bbox[3] else min(abs(cy - r.bbox[1]), abs(cy - r.bbox[3])))
        mejor, dist = 0, 9e9
        for i, c in enumerate(fila.cells):
            if c is None:
                continue
            d = 0 if c[0] <= cx <= c[2] else min(abs(cx - c[0]), abs(cx - c[2]))
            if d < dist:
                mejor, dist = i, d
        return mejor

    palabras.sort(key=lambda w: (w["top"], w["x0"]))
    grupos = []
    for w in palabras:
        if grupos and abs(grupos[-1][0] - w["top"]) <= 2.5:
            grupos[-1][2].append(w)
            grupos[-1][1] = max(grupos[-1][1], w["bottom"])
        else:
            grupos.append([w["top"], w["bottom"], [w]])
    salida = []
    for top, bottom, ws in grupos:
        celdas = [""] * ncol
        for w in sorted(ws, key=lambda w: w["x0"]):
            i = celda_de(w)
            celdas[i] = (celdas[i] + " " + w["text"]).strip()
        celdas = [limpiar(c) for c in celdas]
        # cifras partidas por el dibujo del PDF ("6 03" -> "603"); no tocar "- 9" (dos valores)
        celdas = [re.sub(r"(?<=\d) (?=\d)", "", c) if c and re.fullmatch(r"[\d .,%]+", c) else c for c in celdas]
        salida.append((top, bottom, celdas))
    return salida


def registros(tabla, es_ancla, columnas_fijas=False):
    """Agrupa las líneas de texto de una fila partida en varias líneas alrededor de la línea "ancla"
    (la que trae el número de fila o el dato principal)."""
    lineas = lineas_tabla(tabla, columnas_fijas)
    anclas = [i for i, (_, _, c) in enumerate(lineas) if es_ancla(c)]
    if not anclas:
        return []
    centros = [(t + b) / 2 for t, b, _ in lineas]
    limites = []
    for k, a in enumerate(anclas):
        # la primera y la última fila usan media distancia a su vecina (como máximo 12 pt),
        # para no absorber el encabezado ni la fila "Total general"
        paso = (centros[anclas[1]] - centros[anclas[0]]) if len(anclas) > 1 else 24
        if k:
            arriba = (centros[anclas[k - 1]] + centros[a]) / 2
        else:
            arriba = centros[a] - min(12, paso / 2)
        if k + 1 < len(anclas):
            abajo = (centros[a] + centros[anclas[k + 1]]) / 2
        else:
            ultimo = (centros[a] - centros[anclas[k - 1]]) if k else 24
            abajo = centros[a] + min(12, ultimo / 2)
        limites.append((arriba, abajo))
    salida = []
    for (arriba, abajo), a in zip(limites, anclas):
        miembros = [i for i in range(len(lineas)) if (arriba <= centros[i] < abajo and not es_total(lineas[i][2])
                                                     and not es_encabezado(lineas[i][2])) or i == a]
        ncol = len(lineas[a][2])
        celdas = []
        for c in range(ncol):
            partes = [lineas[i][2][c] for i in miembros if lineas[i][2][c]]
            celdas.append(limpiar(" ".join(partes)))
        salida.append(celdas)
    return salida


def es_total(celdas):
    return any(c and re.match(r"(Total|Porcentaje|Fuente)", c) for c in celdas)


def es_encabezado(celdas):
    """Encabezado de tabla repetido al inicio de una página («No. Provincia Cantón ...»)."""
    primera = next((c for c in celdas if c and c.strip()), "")
    return bool(re.fullmatch(r"(No|Nro|N[°º])\.?", primera.strip(), re.I))


def filas_simples(tabla):
    return [c for _, _, c in lineas_tabla(tabla)]


def no_vacias(fila):
    return [limpiar(c) for c in fila if c is not None and limpiar(c) is not None]


def es_numero_fila(f):
    return bool(f and f[0] and re.fullmatch(r"\d+", (f[0] or "").strip()))


# ----------------------------------------------------------------------------
# Secciones: se recorren las páginas en orden; cada tabla se asigna a la
# última sección cuyo título apareció antes que ella.
# ----------------------------------------------------------------------------
SECCIONES = [
    ("desbordados", r"CUERPOS H[ÍI]DRICOS DESBORDADOS"),
    ("ascenso", r"CUERPOS H[ÍI]DRICOS CON TENDENCIA"),
    ("eventos_tipo", r"3\. Eventos Adversos y Afectaciones"),
    ("detalle_prov", r"4\. Detalle de afectaciones"),
    ("mensual", r"Recurrencia de eventos vs"),
    ("fallecidos", r"4\.5\. Personas Fallecidas"),
    ("aloj_abiertos", r"5\.1\. Alojamientos"),
    ("aloj_cerrados", r"5\.2\. Alojamientos"),
    ("aloj_implementados", r"5\.3\. Alojamientos"),
    ("ah_sngr", r"6\. Asistencia Humanitaria"),
    ("ah_resto", r"El resto del SNDGIRD ha entregado"),
    ("ah_bonos", r"bonos de contingencia habilitados"),
    ("alerta", r"Declaratorias de niveles de alertas"),
    ("emerg_prov", r"Declaratoria de emergencia provincial"),
    ("emerg_cant", r"Declaratoria de emergencia cantonal"),
    ("emerg_parr", r"Declaratoria de emergencia parroquial"),
    ("coe_prov", r"COE provinciales"),
    ("coe_cant", r"COE cantonales activos de"),
    ("coe_parr", r"COE parroquiales"),
    ("alto_impacto", r"8\. Eventos adversos de alto impacto"),
    ("mapa", r"9\. Mapa de Personas"),
]


def tablas_por_seccion(pdf):
    actual = None
    resultado = []  # (seccion, tabla)
    for pagina in pdf.pages:
        items = []
        for nombre, patron in SECCIONES:
            for m in pagina.search(patron, regex=True, case=False):
                items.append((m["top"], 0, nombre))
        for t in pagina.find_tables():
            items.append((t.bbox[1], 1, t))
        for _, tipo, obj in sorted(items, key=lambda x: (x[0], x[1])):
            if tipo == 0:
                actual = obj
            else:
                resultado.append((actual, obj))
    return resultado


def texto_completo(pdf):
    lineas = []
    for pagina in pdf.pages:
        for ln in (pagina.extract_text() or "").splitlines():
            if ln.startswith(("Secretaría Nacional de Gestión", "Dirección de Monitoreo de Eventos",
                              "Fecha y hora de publicación")):
                continue
            lineas.append(ln)
    return "\n".join(lineas)


# ----------------------------------------------------------------------------
# Extracción
# ----------------------------------------------------------------------------
def extraer(ruta_pdf: Path, url: str | None = None) -> dict[str, list[dict]]:
    out = {k: [] for k in ESQUEMA}
    with pdfplumber.open(ruta_pdf) as pdf:
        p1 = pdf.pages[0].extract_text() or ""
        texto = texto_completo(pdf)
        secciones = tablas_por_seccion(pdf)

    if not re.search(r"SITUACI[ÓO]N\s+NACIONAL", p1, re.I):
        raise ValueError("no es un SitRep nacional (los provinciales tienen numeración propia)")
    m = re.search(r"SitRep\s+(\d+)", p1)
    if not m:
        raise ValueError("No se encontró el número de SitRep en la página 1")
    n = int(m[1])

    # --- Cabecera ----------------------------------------------------------
    cab = {"SitRep": n, "Archivo": ruta_pdf.name, "URL": url,
           "Procesado": dt.datetime.now().replace(microsecond=0)}
    m = re.search(r"publicación:\s*\w+,\s*(\d{1,2}) de (\w+) de (\d{4})\s*-\s*(\d{1,2}):(\d{2})(?::(\d{2}))?", p1)
    if m:
        cab["Publicacion"] = dt.datetime(int(m[3]), MESES.index(m[2].lower()) + 1, int(m[1]),
                                         int(m[4]), int(m[5]), int(m[6] or 0))
    m = re.search(r"desde el (\d{2}/\d{2}/\d{4}) hasta el (\d{2})/(\d{2})/(\d{4}),?\s*(\d{1,2}):(\d{2})", p1)
    if m:
        cab["InicioPeriodo"] = fecha_iso(m[1])
        cab["Corte"] = dt.datetime(int(m[4]), int(m[3]), int(m[2]), int(m[5]), int(m[6]))
    else:  # respaldo: la hora del corte va en el nombre del archivo (..._al_11122026_11h50)
        m = re.search(r"_al_(\d{2})(\d{2})(\d{4})_(\d{1,2})h(\d{2})", ruta_pdf.name)
        if m:
            cab["Corte"] = dt.datetime(int(m[3]), int(m[2]), int(m[1]), int(m[4]), int(m[5]))
    p1u = re.sub(r"\s+", " ", p1)
    m = re.search(r"registrado ([\d.]+) eventos adversos por lluvias,? (?:que han afectado|afectando) a (\d+) provincias, ([\d.]+) cantones y ([\d.]+) parroquias", p1u)
    if m:
        cab.update(Eventos=num(m[1]), Provincias=num(m[2]), Cantones=num(m[3]), Parroquias=num(m[4]))
    m = re.search(r"impactaron a ([\d.]+) personas", p1u)
    if m:
        cab["PersonasImpactadas"] = num(m[1])
    m = re.search(r"total de ([\d.]+) bienes de asistencia humanitaria", p1u)
    if m:
        cab["BienesAH"] = num(m[1])
    m = re.search(r"ALERTA (ROJA|NARANJA|AMARILLA)", p1u, re.I)
    cab["NivelAlerta"] = m[1].capitalize() if m else None
    m = re.search(r"(\d+) cuerpos hídricos con tendencia a subir de nivel y (\d+) cuerpos hídricos desbordados",
                  re.sub(r"\s+", " ", texto))
    if m:
        cab["CuerposEnAscenso"], cab["CuerposDesbordados"] = int(m[1]), int(m[2])
    m = re.search(r"1\. Puntos importantes(.*?)2\. Situaci", p1, re.S)
    if m:
        puntos = [limpiar(x) for x in m[1].split("●") if limpiar(x)]
        cab["PuntosImportantes"] = " | ".join(puntos)[:4000]
    m = re.search(r"han dejado ([\d.]+) personas fallecidas", texto) or \
        re.search(r"Personas Fallecidas:\s*([\d.]+)", texto)
    if m:
        cab["Fallecidos"] = num(m[1])
    out["SitRep_Cabecera"].append(cab)

    # --- Resumen de afectaciones (texto "Indicador: valor") ----------------
    m = re.search(r"se han registrado las siguientes afectaciones:(.*?)(?:Nota aclaratoria|\n\* Estas cifras|\n4\. Detalle de afectaciones)", texto, re.S)  # el SitRep 172 ya no trae la nota
    if m:
        grupo, orden = None, 0
        bloque = m[1].replace("Centros Educativos Afectados a la Centros Educativos Afectados", "")
        bloque = re.sub(r"\n(\d[\d.,]*) (\d[\d.,]*)\nInfraestructura: Funcionalmente:",
                        r"\nCentros educativos afectados a la infraestructura: \1 Centros educativos afectados funcionalmente: \2", bloque)
        # desde el SitRep 172 los centros de salud van en un recuadro de dos columnas
        bloque = re.sub(r"Establecimientos de Salud Afectados NO\n.*?\n([\d.]+) Operativos:\s*([\d.]+)\nOperativos:[^\n]*(?:\n(?!Afectaciones)[^\n]*)*",
                        r"Centros Salud Afectados: \1 Centros salud no operativos: \2", bloque)
        for ln in bloque.splitlines():
            ln = ln.strip()
            if not ln or ln.startswith("Fuente"):
                continue
            pares = re.findall(r"([A-Za-zÁÉÍÓÚáéíóúñÑ ]+?):\s*([\d.,]+)", ln)
            if not pares:
                grupo = ln
                continue
            for ind, val in pares:
                orden += 1
                out["SitRep_Indicadores"].append({"SitRep": n, "Grupo": grupo, "Indicador": ind.strip().capitalize(),
                                                  "Valor": num(val), "Orden": orden})

    # --- Mensual -----------------------------------------------------------
    anio_ini = cab.get("InicioPeriodo").year if cab.get("InicioPeriodo") else dt.date.today().year
    mes_ini = cab.get("InicioPeriodo").month if cab.get("InicioPeriodo") else 1
    for mm in re.finditer(r"^(" + "|".join(m.capitalize() for m in MESES) + r") ([\d.]+) ([\d.]+|-) [\d,]+% [\d,]+%$",
                          texto, re.M):
        mes = MESES.index(mm[1].lower()) + 1
        anio = anio_ini if mes >= mes_ini else anio_ini + 1
        out["SitRep_Mensual"].append({"SitRep": n, "Mes": dt.date(anio, mes, 1), "Eventos": num(mm[2]),
                                      "PersonasImpactadas": num(mm[3])})

    # --- Tablas por sección -------------------------------------------------
    encab_tipos = None
    prov_extraviadas = prov_quemadas = False
    for sec, t in secciones:
        if sec in ("desbordados", "ascenso"):
            for r in registros(t, es_numero_fila):
                if len(r) >= 7:
                    out["SitRep_CuerposHidricos"].append({
                        "SitRep": n, "Estado": "Desbordado" if sec == "desbordados" else "En ascenso",
                        "Provincia": provincia(r[1]), "Canton": r[2], "Parroquia": r[3], "Sector": r[4],
                        "CuerpoHidrico": r[5], "Fecha": fecha_iso(r[6])})
        elif sec == "eventos_tipo":
            filas = t.extract()
            if encab_tipos is None:
                encab = filas[0]
                # Un nombre girado puede quedar partido en celdas contiguas
                # ('atnem|roT' + 'acirtcéle'): se juntan antes de reconocerlo.
                grupos, actual = [], []
                for c in encab[2:]:
                    if c and c.strip():
                        actual.append(c)
                    elif actual:
                        grupos.append(actual)
                        actual = []
                if actual:
                    grupos.append(actual)
                encab_tipos = [tipo_desde_girado("\n".join(reversed(g))) for g in grupos]
            for r in registros(t, es_numero_fila):
                vals = no_vacias(r)[2:]
                prov = provincia(r[1])
                if len(vals) == len(encab_tipos) + 1:  # última columna = Total
                    vals = vals[:-1]
                for tipo, v in zip(encab_tipos, vals):
                    v = num(v)
                    if v:
                        out["SitRep_EventosTipo"].append({"SitRep": n, "Provincia": prov, "TipoEvento": tipo, "Eventos": v})
        elif sec == "detalle_prov":
            # Los títulos vienen girados (letras al revés): dicen qué columnas trae esta versión del SitRep
            titulos = clave(" ".join(c for c in t.extract()[0] if c)[::-1])
            prov_extraviadas = prov_extraviadas or "extraviadas" in titulos
            prov_quemadas = prov_quemadas or "quemadas" in titulos
            for r in registros(t, es_numero_fila):
                prov = provincia(r[1])
                if prov not in PROVINCIAS:  # "Total general" u otra fila que no es una provincia
                    continue
                vals = no_vacias(r)[2:]
                if len(vals) < 8:  # tabla de otra sección sin título reconocible: se ignora en silencio
                    continue
                cols = [c for c in COLS_PROVINCIA if c != "Hectáreas quemadas" or prov_quemadas
                        or (len(vals) == len(COLS_PROVINCIA) and not prov_extraviadas)]
                if prov_extraviadas:
                    cols.insert(cols.index("Personas impactadas"), COL_EXTRAVIADAS)
                if len(vals) != len(cols):
                    print(f"  ! SitRep {n}: detalle provincia con {len(vals)} columnas: {prov}", file=sys.stderr)
                    continue
                for ind, v in zip(cols, vals):
                    orden = len(COLS_PROVINCIA) + 1 if ind == COL_EXTRAVIADAS else COLS_PROVINCIA.index(ind) + 1
                    out["SitRep_Provincia"].append({"SitRep": n, "Provincia": prov, "Indicador": ind,
                                                    "Valor": num(v), "Orden": orden})
        elif sec == "fallecidos":
            out["SitRep_Fallecidos"] += filas_fallecidos(n, t)
        elif sec in ("aloj_abiertos", "aloj_cerrados", "aloj_implementados"):
            for r in registros(t, es_numero_fila):
                fila = {"SitRep": n, "Provincia": provincia(r[1]), "Canton": r[2], "Parroquia": r[3]}
                if sec == "aloj_abiertos" and len(r) >= 9:
                    fila.update(Estado="Abierto", Tipo=r[4], Nombre=r[5], Apertura=fecha_iso(r[6]),
                                Familias=num(r[7]), Personas=num(r[8]))
                elif sec == "aloj_cerrados" and len(r) >= 8:
                    fila.update(Estado="Cerrado", Tipo=r[4], Nombre=r[5], Apertura=fecha_iso(r[6]),
                                Cierre=fecha_iso(r[7]))
                elif sec == "aloj_implementados" and len(r) >= 6:
                    fila.update(Estado="Implementado", Nombre=r[4], Apertura=fecha_iso(r[5]))
                else:
                    continue
                out["SitRep_Alojamientos"].append(fila)
        elif sec in ("ah_sngr", "ah_resto", "ah_bonos"):
            fuente = {"ah_sngr": "SNGR", "ah_resto": "Resto del SNDGIRD", "ah_bonos": "Bonos de contingencia (MTDH)"}[sec]
            for f in filas_simples(t):
                vals = no_vacias(f)
                if len(vals) < 4 or not re.fullmatch(r"[\d.\-]+", vals[1]):
                    continue
                if vals[0].lower().startswith("total"):
                    continue
                if sec == "ah_bonos":  # bonos, personas, familias
                    reg = {"FamiliasBeneficiadas": num(vals[3]), "PersonasBeneficiadas": num(vals[2]), "Bienes": num(vals[1])}
                else:  # familias, personas, total bienes, ...
                    reg = {"FamiliasBeneficiadas": num(vals[1]), "PersonasBeneficiadas": num(vals[2]), "Bienes": num(vals[3])}
                out["SitRep_AH"].append({"SitRep": n, "Fuente": fuente, "Provincia": provincia(vals[0]), **reg})
        elif sec == "alerta":
            for r in registros(t, lambda f: (f[0] or "").strip() in ("Cantonal", "Provincial", "Parroquial", "Nacional")):
                out["SitRep_COE"].append({"SitRep": n, "Tipo": "Declaratoria de alerta", "Nivel": r[0].split()[-1],
                                          "Provincia": provincia(r[1]), "Canton": none_si_guion(r[2]),
                                          "Parroquia": none_si_guion(r[3]), "Fecha": fecha_iso(r[4]),
                                          "NivelAlerta": solo_nivel(r[5])})
        elif sec in ("emerg_prov", "emerg_cant", "emerg_parr"):
            for r in registros(t, es_numero_fila):
                vals = r
                fechas = [i for i, c in enumerate(vals) if fecha_iso(c)]
                if not fechas:
                    continue
                i0 = fechas[0]
                lugar, f_texto = [], None
                for c in vals[2:i0]:
                    if not c:
                        continue
                    if len(c) > 40:  # texto de la declaratoria (puede traer nombres): no se guarda
                        m_f = re.search(r"(\d{1,2} \w{3}\w* \d{4})\s*$", c)
                        if m_f:  # la fecha de la declaratoria viene pegada al final del texto
                            f_texto = m_f[1]
                        continue
                    lugar.append(c)
                estado = next((c for c in vals[i0 + 1:] if c in ("Vigente", "No Vigente")), None)
                if f_texto:  # entonces la primera fecha de la fila es la de cierre
                    cierre, vals = vals[i0], vals[:i0] + [f_texto] + vals[i0:]
                else:
                    cierre = vals[i0 + 1] if i0 + 1 < len(vals) and fecha_iso(vals[i0 + 1]) else None
                out["SitRep_COE"].append({"SitRep": n, "Tipo": "Declaratoria de emergencia", "Nivel": vals[1],
                                          "Provincia": provincia(lugar[0]) if lugar else None,
                                          "Canton": lugar[1] if len(lugar) > 1 else None,
                                          "Parroquia": lugar[2] if len(lugar) > 2 else None,
                                          "Fecha": fecha_iso(vals[i0]), "FechaCierre": fecha_iso(cierre),
                                          "Estado": estado})
        elif sec in ("coe_prov", "coe_parr", "coe_cant"):
            filas = filas_simples(t)
            cab_t = " ".join(" ".join(c or "" for c in f) for f in filas[:3])
            if "Cantones" in cab_t:
                for f in filas:
                    v = no_vacias(f)
                    if len(v) >= 3 and not v[0].lower().startswith("total") and v[1].isdigit():
                        out["SitRep_COE"].append({"SitRep": n, "Tipo": "COE cantonales", "Nivel": "Cantonal",
                                                  "Provincia": provincia(v[0]), "TotalCantones": int(v[1]),
                                                  "COEActivos": int(v[2])})
            elif "Parroquia" in cab_t:
                for r in registros(t, es_numero_fila):
                    out["SitRep_COE"].append({"SitRep": n, "Tipo": "COE activado", "Nivel": "Parroquial",
                                              "Provincia": provincia(r[1]), "Canton": r[2], "Parroquia": r[3],
                                              "Fecha": fecha_iso(r[4]), "Estado": r[5]})
            else:
                for r in registros(t, es_numero_fila):
                    out["SitRep_COE"].append({"SitRep": n, "Tipo": "COE activado", "Nivel": "Provincial",
                                              "Provincia": provincia(r[1]), "Fecha": fecha_iso(r[2]),
                                              "Estado": r[3]})

    # --- Eventos de alto impacto (texto) -----------------------------------
    m = re.search(r"8\. Eventos adversos de alto impacto(.*?)(9\. Mapa|\Z)", texto, re.S)
    if m:
        out["SitRep_AltoImpacto"] = alto_impacto(n, m[1])

    return out


def solo_tipo(s):
    """Quita restos de la descripción pegados delante del tipo de evento («se del Deslizamiento»)."""
    for t in TIPOS_EVENTO:
        if s and clave(s) != clave(t) and clave(s).endswith(clave(t)):
            return t
    return s


def solo_nivel(s):
    """Nivel de alerta sin el texto de la resolución: «... declarar la ALERTA ROJA en todo...» -> «Rojo»."""
    m = re.search(r"\b(roj|naranja|amarill)[oa]?\b", s or "", re.I)
    return {"roj": "Rojo", "naranja": "Naranja", "amarill": "Amarillo"}[m[1].lower()] if m else none_si_guion((s or "")[:30])


def filas_fallecidos(n, t):
    salida = []
    # el orden de "Fallecidos" y "Fecha" cambió entre versiones del SitRep
    for r in registros(t, lambda f: es_numero_fila(f) and (fecha_iso(f[-1]) or fecha_iso(f[-2])) is not None,
                       columnas_fijas=True):
        fecha, cant = (r[7], r[6]) if fecha_iso(r[7]) else (r[6], r[7])
        salida.append({"SitRep": n, "Provincia": provincia(r[1]), "Canton": r[2], "Parroquia": r[3],
                       "Evento": solo_tipo(r[5]), "Fallecidos": num(cant), "Fecha": fecha_iso(fecha)})
    return salida


def none_si_guion(s):
    return None if not s or s.strip("- ") == "" else s


def tipo_desde_girado(celda: str) -> str:
    """Los encabezados vienen girados: 'otneim\\nazilseD' -> 'Deslizamiento'."""
    k = clave(celda)
    for t in TIPOS_EVENTO:
        if sorted(clave(t)) == sorted(k):
            return t
    txt = " ".join(limpiar(x) for x in celda.split("\n"))[::-1]
    return limpiar(txt).capitalize()


def alto_impacto(n: int, bloque: str) -> list[dict]:
    filas, zona, orden = [], None, 0
    partes = re.split(r"^(ZONA \d+|• )", bloque, flags=re.M)
    actual = None
    for p in partes:
        if p.startswith("ZONA"):
            zona = p.title()
            continue
        if p == "• ":
            actual = ""
            continue
        if actual is None:
            continue
        orden += 1
        filas.append(evento_alto_impacto(n, orden, zona, p))
        actual = None
    return [f for f in filas if f]


def evento_alto_impacto(n, orden, zona, txt):
    cuerpo = txt.split("Acciones de respuesta:")[0]
    m = re.search(r"^(.*?)\n([A-ZÁÉÍÓÚ][^\n•]+?) • (\d{4}-\d{2}-\d{2}) ?(\d{2}:\d{2})?\s*$", cuerpo, re.S | re.M)
    if not m:
        return None
    cabecera = re.sub(r"\s+", " ", m[1]).strip()
    lugar, _, descripcion = cabecera.partition(". ")
    partes = [x.strip() for x in lugar.split("/")]
    cifras = re.findall(r"^- (.+?)\.?$", cuerpo[m.end():], re.M)

    def cifra(patron):
        for c in cifras:
            mm = re.match(r"([\d,]+) " + patron, c)
            if mm:
                return int(mm[1].replace(",", ""))
        return None

    fecha = None
    if m[3]:
        fecha = dt.datetime.fromisoformat(m[3] + (" " + m[4] if m[4] else " 00:00"))
    return {"SitRep": n, "Orden": orden, "Zona": zona,
            "Provincia": provincia(partes[0]) if partes else None,
            "Canton": partes[1] if len(partes) > 1 else None,
            "Parroquia": partes[2] if len(partes) > 2 else None,
            "Sector": " / ".join(partes[3:])[:255] if len(partes) > 3 else None,
            "TipoEvento": m[2].strip(), "FechaEvento": fecha,
            "Descripcion": descripcion[:1500],
            "Cifras": "; ".join(cifras)[:1000] or None,
            "PersonasAfectadas": cifra(r"personas afectadas"),
            "PersonasDamnificadas": cifra(r"personas damnificadas"),
            "ViviendasAfectadas": cifra(r"viviendas afectadas")}


# ----------------------------------------------------------------------------
# Excel
# ----------------------------------------------------------------------------
def leer_excel(ruta: Path) -> dict[str, list[dict]]:
    datos = {k: [] for k in ESQUEMA}
    if not ruta.exists():
        return datos
    wb = openpyxl.load_workbook(ruta)
    for hoja in wb.sheetnames:
        if hoja not in ESQUEMA:
            continue
        filas = list(wb[hoja].iter_rows(values_only=True))
        if not filas:
            continue
        enc = filas[0]
        datos[hoja] = [dict(zip(enc, f)) for f in filas[1:] if any(v is not None for v in f)]
    return datos


def escribir_excel(ruta: Path, datos: dict[str, list[dict]]):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for hoja, cols in ESQUEMA.items():
        ws = wb.create_sheet(hoja)
        ws.append(cols)
        filas = sorted(datos[hoja], key=lambda r: (r.get("SitRep") or 0))
        for r in filas:
            ws.append([r.get(c) for c in cols])
        for i, c in enumerate(cols, 1):
            ws.column_dimensions[get_column_letter(i)].width = max(10, min(40, len(c) + 4))
            for cell in ws.iter_cols(min_col=i, max_col=i, min_row=2):
                for x in cell:
                    if isinstance(x.value, dt.datetime):
                        x.number_format = "yyyy-mm-dd hh:mm"
                    elif isinstance(x.value, dt.date):
                        x.number_format = "yyyy-mm-dd"
        ref = f"A1:{get_column_letter(len(cols))}{max(2, len(filas) + 1)}"
        tabla = Table(displayName=hoja, ref=ref)
        tabla.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
        ws.add_table(tabla)
        ws.freeze_panes = "A2"
    tmp = ruta.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    os.replace(tmp, ruta)


def comprobar(nuevos) -> list[str]:
    """Sumas de control: la SNGR cambia el formato sin aviso, y una cifra corrida de columna no da error."""
    cab, avisos = nuevos["SitRep_Cabecera"][0], []

    def cuadra(nombre, total, filas, campo):
        suma = sum(f.get(campo) or 0 for f in filas)
        if total is None or suma != total:
            avisos.append(f"{nombre}: la portada dice {total} y el detalle suma {suma}")

    if not nuevos["SitRep_Indicadores"]:
        avisos.append("Indicadores: no se leyó el cuadro de afectaciones (¿cambió el formato del PDF?)")
    cuadra("Eventos", cab.get("Eventos"), nuevos["SitRep_EventosTipo"], "Eventos")
    cuadra("Personas impactadas", cab.get("PersonasImpactadas"),
           [f for f in nuevos["SitRep_Provincia"] if f["Indicador"] == "Personas impactadas"], "Valor")
    cuadra("Fallecidos", cab.get("Fallecidos"), nuevos["SitRep_Fallecidos"], "Fallecidos")
    for campo, estado in (("CuerposDesbordados", "Desbordado"), ("CuerposEnAscenso", "En ascenso")):
        filas = sum(f["Estado"] == estado for f in nuevos["SitRep_CuerposHidricos"])
        if cab.get(campo) != filas:
            avisos.append(f"{campo}: el texto dice {cab.get(campo)} y la tabla trae {filas}")
    return avisos


def calcular_alertas(datos, errores=()) -> list[str]:
    """Problemas de lectura del último SitRep, en textos estables (sin hora) para no repetir el mismo correo."""
    alertas = list(errores)
    numeros = sorted({r["SitRep"] for r in datos["SitRep_Cabecera"]})
    if not numeros:
        return alertas + ["El Excel no tiene ningún SitRep"]
    n = numeros[-1]
    de = lambda k: {h: [r for r in filas if r["SitRep"] == k] for h, filas in datos.items()}
    actual = de(n)
    alertas += [f"SitRep {n}: {a}" for a in comprobar(actual)]
    faltan = [str(k) for k in range(numeros[0], n) if k not in numeros]
    if faltan:
        alertas.append("Faltan los SitRep " + ", ".join(faltan))
    if len(numeros) > 1:  # lo que el anterior traía y este no
        previo = de(numeros[-2])
        for h in ESQUEMA:
            if h not in ("SitRep_AltoImpacto", "SitRep_Indicadores") and previo[h] and not actual[h]:
                alertas.append(f"SitRep {n}: la tabla {h.split('_')[1]} salió vacía y en el anterior tenía {len(previo[h])} filas")
        for c in ("Publicacion", "Corte", "Cantones", "Parroquias", "NivelAlerta", "PuntosImportantes"):
            if previo["SitRep_Cabecera"][0].get(c) and not actual["SitRep_Cabecera"][0].get(c):
                alertas.append(f"SitRep {n}: no se leyó el dato {c} de la portada")
        if actual["SitRep_Indicadores"]:
            ind = lambda d: {r["Indicador"] for r in d["SitRep_Indicadores"]}
            for i in ("Personas damnificadas", "Viviendas afectadas", "Viviendas destruidas"):
                if i in ind(previo) - ind(actual):
                    alertas.append(f"SitRep {n}: no se leyó el indicador {i}")
    return alertas


def guardar_alertas(ruta: Path, origen: str, alertas: list[str]):
    """Deja un JSON que Power Automate lee para enviar el correo. Solo se reescribe si cambia."""
    ident = hashlib.sha256("\n".join(alertas).encode("utf-8")).hexdigest()[:16] if alertas else ""
    texto = json.dumps({"origen": origen, "alerta_id": ident, "alertas": alertas}, ensure_ascii=False, indent=2) + "\n"
    if not ruta.exists() or ruta.read_text(encoding="utf-8") != texto:
        ruta.write_text(texto, encoding="utf-8", newline="\n")


def integrar(datos, nuevos, n):
    for hoja in ESQUEMA:
        datos[hoja] = [r for r in datos[hoja] if r.get("SitRep") != n] + nuevos[hoja]


# ----------------------------------------------------------------------------
# Descarga (respaldo del flujo de Power Automate)
# ----------------------------------------------------------------------------
def listar_web() -> dict[int, str]:
    req = urllib.request.Request(URL_LISTADO, headers={"User-Agent": "Mozilla/5.0"})
    html = urllib.request.urlopen(req, timeout=60).read().decode("utf-8", "ignore")
    enlaces = {}
    for url in re.findall(r'href="(https://[^"]+\.pdf)"', html):
        nombre = url.rsplit("/", 1)[-1]
        if nombre.lower().startswith("infograf"):
            continue
        m = PATRON_PDF.search(nombre)
        if m:
            enlaces[nombre] = url
    return enlaces  # {nombre de archivo: URL}


def descargar(url: str, carpeta: Path) -> Path:
    carpeta.mkdir(parents=True, exist_ok=True)
    destino = carpeta / url.rsplit("/", 1)[-1]
    if not destino.exists():
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        destino.write_bytes(urllib.request.urlopen(req, timeout=120).read())
    return destino


def numero_archivo(p: Path):
    # tolerante: la SNGR a veces publica nombres mal escritos (p. ej. «29-082026», «1-2-h-2-3»)
    m = PATRON_PDF.search(p.name) or re.match(r"SitRep_No_(\d+)_", p.name, re.I)
    return int(m[1]) if m else None


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--carpeta", type=Path, default=CARPETA_SITREP, help="carpeta con los PDF del SitRep")
    ap.add_argument("--excel", type=Path, default=EXCEL_DEFECTO)
    ap.add_argument("--pdf", type=Path, action="append", help="procesar solo este PDF")
    ap.add_argument("--forzar", type=int, action="append", default=[], help="volver a procesar el N.º indicado")
    ap.add_argument("--descargar", action="store_true", help="descargar de la web los SitRep que falten")
    ap.add_argument("--desde", type=int, default=0, help="con --descargar: solo SitRep >= este número")
    ap.add_argument("--log", type=Path, help="anexar la salida a este archivo (para la tarea programada)")
    args = ap.parse_args()
    if not args.log and sys.stdout is None:  # pythonw (tarea programada): sin consola
        args.log = Path(__file__).with_name("extraccion.log")
    if args.log:
        sys.stdout = sys.stderr = open(args.log, "a", encoding="utf-8")

    datos = leer_excel(args.excel)
    hechos = {r["SitRep"] for r in datos["SitRep_Cabecera"]}
    urls, errores = {}, []
    if args.descargar:
        try:
            for intento in range(3):  # un corte breve del sitio no debe generar un correo
                try:
                    urls = listar_web()
                    break
                except Exception:
                    if intento == 2:
                        raise
                    time.sleep(ESPERA_WEB)
            if not urls:
                errores.append("La página de la SNGR no muestra ningún SitRep nacional (¿cambió el sitio o los nombres de archivo?)")
        except Exception as e:
            errores.append("No se pudo leer la página de la SNGR")
            print(f"{dt.datetime.now():%Y-%m-%d %H:%M} ERROR al leer la web: {e}", file=sys.stderr)
        for nombre, url in urls.items():
            nro = int(PATRON_PDF.search(nombre)[1])
            if nro >= args.desde and nro not in hechos and not (args.carpeta / nombre).exists():
                try:
                    descargar(url, args.carpeta)
                except Exception as e:
                    errores.append(f"No se pudo descargar {nombre}")
                    print(f"{dt.datetime.now():%Y-%m-%d %H:%M} ERROR al descargar {nombre}: {e}", file=sys.stderr)

    pdfs = args.pdf or sorted(args.carpeta.glob("SitRep_No_*.pdf"), key=lambda p: numero_archivo(p) or 0)
    cambios = 0
    for p in pdfs:
        nro = numero_archivo(p)
        if not args.pdf and nro in hechos and nro not in args.forzar:
            continue
        try:
            nuevos = extraer(p, urls.get(p.name))
        except Exception as e:  # un PDF raro no debe frenar al resto
            print(f"{dt.datetime.now():%Y-%m-%d %H:%M} ERROR {p.name}: {e}", file=sys.stderr)
            if "provinciales" not in str(e):  # los provinciales se descartan a propósito
                errores.append(f"No se pudo leer {p.name}: {type(e).__name__}")
            continue
        nuevos["SitRep_AltoImpacto"] = []  # texto libre: no se publica
        n = nuevos["SitRep_Cabecera"][0]["SitRep"]
        if not nuevos["SitRep_Cabecera"][0].get("URL"):
            viejo = next((r for r in datos["SitRep_Cabecera"] if r.get("SitRep") == n), None)
            if not (viejo or {}).get("URL") and not urls:
                try:  # enlace público del PDF en la web de la SNGR
                    urls = listar_web()
                except Exception as e:
                    print(f"  (sin acceso a la web de la SNGR: {e})", file=sys.stderr)
                    urls = {"": ""}
            nuevos["SitRep_Cabecera"][0]["URL"] = (viejo or {}).get("URL") or urls.get(p.name)
        integrar(datos, nuevos, n)
        cambios += 1
        resumen = ", ".join(f"{k.split('_')[1]}={len(v)}" for k, v in nuevos.items())
        print(f"{dt.datetime.now():%Y-%m-%d %H:%M} SitRep {n}: {resumen}")
        for aviso in comprobar(nuevos):
            print(f"  ! SitRep {n} NO CUADRA - {aviso}", file=sys.stderr)
    if cambios:
        escribir_excel(args.excel, datos)
        print(f"Excel actualizado: {args.excel} ({cambios} SitRep)")
    guardar_alertas(args.excel.with_name(ARCHIVO_ALERTA), ORIGEN, calcular_alertas(datos, errores))
    if not cambios and not args.log:  # en la tarea programada no se llena el registro cada 15 min
        print("Sin SitRep nuevos.")


if __name__ == "__main__":
    main()
