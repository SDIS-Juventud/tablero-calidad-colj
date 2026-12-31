# -*- coding: utf-8 -*-
"""
2026

Genera el tablero de seguimiento de los COLJ del año: portada, páginas internas, recursos/ y datos/

Se corre después de los pasos 2 y 3 de la revisión periódica
    python programas/generar_tablero_calidad_colj.py   desde tablero-calidad-colj
    python 4_generar_tablero.py                        desde revision_periodica
    --anio AAAA   regenera un año anterior en su propia carpeta
"""

import os
import re
import sys
import json
import base64
import shutil
import subprocess
import unicodedata
import collections
import datetime
import warnings

warnings.filterwarnings("ignore")

import numpy as np   
import pandas as pd

AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ_TABLERO = os.path.dirname(AQUI)
RAIZ_COLJ = os.path.dirname(RAIZ_TABLERO)

CARPETA_DRIVE = os.path.join(RAIZ_COLJ, "Drive")


def buscar_excel_seguimiento():
    """el navegador le agrega (1), (2) al nombre en cada descarga, se toma el más reciente"""
    candidatos = [
        os.path.join(CARPETA_DRIVE, nombre)
        for nombre in os.listdir(CARPETA_DRIVE)
        if nombre.lower().startswith("seguimiento")
        and nombre.lower().endswith(".xlsx")
        and not nombre.startswith("~$")
    ]
    if not candidatos:
        raise FileNotFoundError(
            "No se encontró ningún Excel de seguimiento en:\n  "
            + CARPETA_DRIVE
            + "\nDescarga las respuestas del formulario y déjalas ahí.")
    return max(candidatos, key=os.path.getmtime)


EXCEL_SEGUIMIENTO = buscar_excel_seguimiento()

# primer año que se trabaja con estas carpetas y programas
PRIMER_ANIO = 2026


def anio_mas_reciente():
    """se descartan años futuros, una fecha mal digitada como 2062 no puede mover el año"""
    fechas = pd.read_excel(EXCEL_SEGUIMIENTO,
                           sheet_name="Respuestas de formulario 1",
                           usecols=["Fecha del comité"])["Fecha del comité"]
    anios = pd.to_datetime(fechas, errors="coerce",
                           dayfirst=True).dt.year.dropna().astype(int)
    anios = anios[(anios >= PRIMER_ANIO)
                  & (anios <= datetime.date.today().year)]
    if anios.empty:
        sys.exit("El Excel del formulario no trae sesiones desde %d."
                 % PRIMER_ANIO)
    return int(anios.max())


def anio_pedido():
    if "--anio" not in sys.argv:
        return None
    try:
        return int(sys.argv[sys.argv.index("--anio") + 1])
    except (IndexError, ValueError):
        sys.exit("--anio va seguido del año, por ejemplo --anio 2026")


ANIO_RECIENTE = anio_mas_reciente()
ANIO = anio_pedido() or ANIO_RECIENTE
# --cerrado lo pone el mismo generador cuando guarda el año que cerró
ABIERTO = ANIO >= ANIO_RECIENTE and "--cerrado" not in sys.argv
ANIOS_SERIE = list(range(2024, ANIO + 1))
RAIZ_SITIO = RAIZ_TABLERO if ABIERTO else os.path.join(RAIZ_TABLERO, str(ANIO))
TITULO_ZOOM = "Zoom año en curso" if ABIERTO else "Zoom %d" % ANIO

JSON_ACTAS = os.path.join(RAIZ_COLJ, "programas", "calidad_actas_%d.json" % ANIO)


def json_completo(anio):
    """ajustes por acta y pendientes no se publican, quedan en COLJ/programas/ para los pasos 5 y 6"""
    return os.path.join(RAIZ_COLJ, "programas", "calidad_colj_%d.json" % anio)


CARPETA_ANIO = os.path.join(RAIZ_COLJ, str(ANIO))
CARPETA_DATOS = os.path.join(RAIZ_SITIO, "datos")
CARPETA_RECURSOS = os.path.join(RAIZ_SITIO, "recursos")
CARPETA_FUENTES = os.path.join(RAIZ_TABLERO, "fuentes")
CARPETA_HTML = os.path.join(RAIZ_SITIO, "html")
CARPETA_ACTUALIZACION = os.path.join(RAIZ_TABLERO, "actualizacion")
EXCEL_ENLACES = os.path.join(CARPETA_ACTUALIZACION, "enlaces.xlsx")

FUENTES = [
    ("Anton", "400", "normal", "anton-latin-400.woff2"),
    ("Antonio", "700", "normal", "antonio-latin-700.woff2"),
    ("Figtree", "400 600", "normal", "figtree-latin-variable.woff2"),
]

BANNER = "imagenes/Header.png"
MARCA_PIE = "imagenes/marca-pie.png"

ORDEN = ["Usaquén", "Chapinero", "Santa Fe", "San Cristóbal", "Usme",
         "Tunjuelito", "Bosa", "Kennedy", "Fontibón", "Engativá",
         "Suba", "Barrios Unidos", "Teusaquillo", "Los Mártires",
         "Antonio Nariño", "Puente Aranda", "La Candelaria",
         "Rafael Uribe Uribe", "Ciudad Bolívar", "Sumapaz"]

CAMPOS = ["no_juveniles", "juveniles", "consejeros", "plataformas", "otros"]

# las filas como se llaman en el formato del acta, ahí las busca quien recibe el aviso
NOMBRE_FILA = {
    "no_juveniles": "asistentes no juveniles",
    "juveniles": "total de jóvenes",
    "consejeros": "consejeros de juventud",
    "plataformas": "plataforma de juventud",
    "otros": "otros jóvenes",
}


def lista_es(items):
    """une nombres con comas y una «y» al final"""
    if len(items) == 1:
        return items[0]
    return ", ".join(items[:-1]) + " y " + items[-1]

# Decreto 647 de 2025, sesiones ordinarias cada dos meses
# dependen del corte, construir() las calcula antes de armar las páginas
BIMESTRES_CERRADOS = []
ORDINARIAS_EXIGIDAS = 0

# en presencial la asistencia se firma en papel, no hay Excel que pedir
MODALIDADES_CON_DIGITAL = {"Virtual", "Mixta"}

# una localidad que corrige la fecha vuelve a cargar la sesión con el mismo número y tipo
# en 2025 y 2026 las sesiones distintas con número repetido quedaron a 23 días o más, o eran de otro tipo
DIAS_CORRECCION = 21

# cargas repetidas que la regla de corrección no ve, por ejemplo si también cambió el tipo
# o la fecha nueva queda a tres semanas o más; van a mano por marca temporal, así:
#     "2026-06-14 13:16:06": "comité 2 del 23 de abril, la carga nueva lo pasó al 29",
CARGAS_REPETIDAS = {}

# sesiones convocadas que no se hicieron por falta de quórum, lo dice su acta
# siguen contando porque se convocaron y tienen acta, el tablero les pone una nota
# van por localidad y fecha; las que lleguen con la pregunta del final del formulario no hace falta ponerlas
SESIONES_SIN_QUORUM = {
    ("Barrios Unidos", "2026-03-26"): "el acta dice que sin quórum se dio por finalizado el encuentro",
    ("Kennedy", "2026-06-26"): "el acta dice que se canceló por falta de quórum y se reprogramó",
    ("Usaquén", "2026-10-20"): "el acta dice que no se pudo dar inicio sin quórum y se reprogramó",
    ("Usaquén", "2026-11-03"): "el acta dice que no se dio inicio porque no hubo quórum",
    ("Puente Aranda", "2026-11-27"): "acta de sesión no celebrada por falta de quórum",
    ("Puente Aranda", "2026-12-10"): "acta de sesión no celebrada por falta de quórum",
}

# la pregunta del final del formulario, «¿La sesión se realizó?», se busca por estas palabras sin tildes
PREGUNTA_REALIZADA = "se realizo"

# los dos meses del reglamento en días corridos, no es regla del decreto
DIAS_SIN_SESIONAR_ALERTA = 61

# hábiles desde el día siguiente a la sesión, sin sábados, domingos ni festivos
PLAZO_CARGA_DIAS = 15


def festivos_colombia(anio):
    """Ley 51 de 1983 (Emiliani), se calculan para no mantener una lista a mano"""
    from dateutil.easter import easter

    def al_lunes(fecha):
        return fecha + datetime.timedelta(days=(7 - fecha.weekday()) % 7)

    d = datetime.date
    pascua = easter(anio)
    dias = datetime.timedelta
    fijos = [d(anio, 1, 1), d(anio, 5, 1), d(anio, 7, 20), d(anio, 8, 7),
             d(anio, 12, 8), d(anio, 12, 25)]
    trasladables = [al_lunes(d(anio, m, n)) for m, n in
                    ((1, 6), (3, 19), (6, 29), (8, 15), (10, 12), (11, 1),
                     (11, 11))]
    de_pascua = [pascua - dias(days=3), pascua - dias(days=2),   # jueves y viernes santo
                 al_lunes(pascua + dias(days=39)),   # Ascensión
                 al_lunes(pascua + dias(days=60)),   # Corpus Christi
                 al_lunes(pascua + dias(days=68))]   # Sagrado Corazón
    return sorted(fijos + trasladables + de_pascua)


def dias_habiles(desde, hasta):
    """sin contar el día de la sesión y contando el de la carga"""
    anios = range(min(desde.year, hasta.year), max(desde.year, hasta.year) + 1)
    festivos = [f for a in anios for f in festivos_colombia(a)]
    inicio = desde + datetime.timedelta(days=1)
    fin = hasta + datetime.timedelta(days=1)
    return int(np.busday_count(inicio, fin, holidays=festivos))
NOMBRE_BIMESTRE = {1: "enero y febrero", 2: "marzo y abril",
                   3: "mayo y junio", 4: "julio y agosto",
                   5: "septiembre y octubre", 6: "noviembre y diciembre"}

ABREV_BIMESTRE = {1: "Ene-feb", 2: "Mar-abr", 3: "May-jun",
                  4: "Jul-ago", 5: "Sep-oct", 6: "Nov-dic"}

EN_LETRA = {0: "cero", 1: "una", 2: "dos", 3: "tres",
            4: "cuatro", 5: "cinco", 6: "seis"}
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
         "agosto", "septiembre", "octubre", "noviembre", "diciembre"]


def personas(cantidad, singular, plural):
    """cantidad con su palabra en singular o plural, que no salga «1 jóvenes»"""
    return "%d %s" % (cantidad, singular if cantidad == 1 else plural)


def texto_fecha(iso):
    """fecha del nombre del archivo en palabras, va tal cual aunque traiga el año mal"""
    try:
        anio, mes, dia = (int(x) for x in iso.split("-"))
        return "%d de %s de %d" % (dia, MESES[mes - 1], anio)
    except (AttributeError, ValueError, IndexError):
        return str(iso)


def fecha_larga(fecha):
    return "%d de %s de %d" % (fecha.day, MESES[fecha.month - 1], fecha.year)

# actas de 2024 en el orden de ORDEN, del balance COLJ 2024-2026, ese material no está en la carpeta
# OJO son actas archivadas, no sesiones, la matriz de Power BI trae 234 (doce sin acta radicada)
ACTAS_2024 = [11, 7, 10, 12, 12, 12, 11, 14, 12, 11,
              12, 6, 10, 10, 9, 12, 12, 14, 13, 12]
SESIONES_MATRIZ_2024 = 234

CARPETA_2025 = os.path.join(RAIZ_COLJ, "2025", "COLJ - Actas")

# solo para crear enlaces.xlsx la primera vez, después manda el Excel
ENLACES_INICIALES = [
    ("SharePoint", "Carpeta institucional donde se archivan actas y planillas.",
     "", "Restringido"),
    ("Google Drive", "Carpeta de trabajo con lo que llega por el formulario.",
     "", "Restringido"),
    ("Formulario de seguimiento",
     "El formulario que diligencian los equipos locales tras cada sesión.", "",
     "Público"),
    ("NotebookLM", "Cuadernos con las actas sistematizadas por año.", "",
     "Público"),
    ("Tablero Power BI", "Sesiones y asistencia de la vigencia 2024.", "",
     "Público"),
    ("Protocolo de sistematización",
     "Convención de nombres y reglas de archivo de las actas.", "",
     "Restringido"),
]


# ---------------------------------------------------------------- utilidades

def leer_enlaces():
    os.makedirs(CARPETA_ACTUALIZACION, exist_ok=True)
    if not os.path.exists(EXCEL_ENLACES):
        crear_excel_enlaces()
    df = pd.read_excel(EXCEL_ENLACES, sheet_name="Enlaces", header=3)
    fichas, sin_clasificar = [], []
    for _, fila in df.iterrows():
        nombre = str(fila.get("Nombre") or "").strip()
        if not nombre or nombre.lower() == "nan":
            continue
        # no u off apaga el enlace sin borrar la fila, vacío se muestra
        mostrar = sin_tildes(str(fila.get("Mostrar") or "")).strip()
        if mostrar in ("no", "off"):
            continue
        detalle = str(fila.get("Detalle") or "").strip()
        enlace = str(fila.get("Link") or "").strip()
        if detalle.lower() == "nan":
            detalle = ""
        if enlace.lower() == "nan":
            enlace = ""
        # se acepta «con acceso», el nombre viejo de restringido
        # sin clasificar va con las restringidas, es el error menos grave
        acceso = sin_tildes(str(fila.get("Acceso") or "")).strip()
        if acceso.startswith("publico"):
            acceso = "publico"
        else:
            if not acceso.startswith(("restringido", "con acceso")):
                sin_clasificar.append(nombre)
            acceso = "restringido"
        fichas.append({"nombre": nombre, "glosa": detalle, "url": enlace,
                       "acceso": acceso})
    if sin_clasificar:
        print("\nOJO: en enlaces.xlsx hay enlaces sin Público ni Restringido "
              "en la columna Acceso.\nSalen con los enlaces con acceso "
              "restringido: %s\n" % lista_es(sin_clasificar))
    return fichas


def crear_excel_enlaces():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.worksheet.datavalidation import DataValidation

    libro = Workbook()
    hoja = libro.active
    hoja.title = "Enlaces"
    hoja["A1"] = "Enlaces del tablero COLJ"
    hoja["A1"].font = Font(name="Calibri", size=14, bold=True,
                           color="FF2F3E3C")
    hoja["A2"] = ("Edita esta hoja para agregar, quitar o corregir un enlace. "
                  "Después vuelve a correr programas/"
                  "generar_tablero_calidad_colj.py y la página se actualiza. "
                  "En Acceso elige Público si el enlace se abre sin iniciar "
                  "sesión, o Restringido si pide una cuenta autorizada. En "
                  "Mostrar elige No para ocultar un enlace sin borrar la fila. "
                  "Las filas sin link salen marcadas como pendientes; las "
                  "filas sin nombre se ignoran.")
    hoja["A2"].font = Font(name="Calibri", size=9, color="FF83766C")
    hoja["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    hoja.merge_cells("A2:E2")
    hoja.row_dimensions[2].height = 66

    for i, titulo_col in enumerate(["Nombre", "Detalle", "Link", "Acceso",
                                    "Mostrar"]):
        celda = hoja.cell(row=4, column=i + 1, value=titulo_col)
        celda.font = Font(name="Calibri", size=10, bold=True,
                          color="FFFFFFFF")
        celda.fill = PatternFill("solid", fgColor="FF663A93")
    for j, (nombre, detalle, enlace, acceso) in enumerate(ENLACES_INICIALES):
        hoja.cell(row=5 + j, column=1, value=nombre)
        hoja.cell(row=5 + j, column=2, value=detalle)
        hoja.cell(row=5 + j, column=3, value=enlace)
        hoja.cell(row=5 + j, column=4, value=acceso)
        hoja.cell(row=5 + j, column=5, value="Sí")
    # listas desplegables para no escribir a mano
    for columna, opciones in (("D", '"Público,Restringido"'), ("E", '"Sí,No"')):
        lista = DataValidation(type="list", formula1=opciones, allow_blank=True)
        hoja.add_data_validation(lista)
        lista.add("%s5:%s200" % (columna, columna))
    hoja.column_dimensions["A"].width = 30
    hoja.column_dimensions["B"].width = 62
    hoja.column_dimensions["C"].width = 58
    hoja.column_dimensions["D"].width = 16
    hoja.column_dimensions["E"].width = 12
    hoja.freeze_panes = "A5"
    libro.save(EXCEL_ENLACES)


def sin_tildes(texto):
    """sin tildes y en minúscula, para comparar nombres"""
    texto = unicodedata.normalize("NFD", str(texto))
    return "".join(c for c in texto if unicodedata.category(c) != "Mn").lower()


# las tablas van en orden alfabético porque así se buscan
# ORDEN no se toca, ACTAS_2024 está en el orden oficial
ORDEN_ALFABETICO = sorted(ORDEN, key=sin_tildes)


def bimestres_cerrados_al(fecha):
    """cerrado es cuando su último mes ya pasó, solo a esos se les exige ordinaria"""
    return [b for b in range(1, 7) if 2 * b < fecha.month]


def bimestre_de(mes):
    return ((mes - 1) // 2) + 1


# ------------------------------------------------------- revisión de actas

def revisar_numeracion(acta, comite_form=None):
    """se compara contra el comité del formulario, que es lo que se reporta"""
    if acta["texto_leido"] < 300:
        return "escaneo", ("el PDF está guardado como imagen, así que no se "
                           "alcanza a leer el número por dentro")
    estado = acta["estado_num_declarado"]
    if estado == "sin_linea":
        return "sin_linea", "al documento le falta la línea ACTA N°"
    if estado == "en_blanco":
        return "blanco", "la línea ACTA N° quedó sin número"
    if comite_form is not None:
        if acta["num_declarado"] != comite_form:
            return "distinto", ("en el formulario quedó como comité %s y por "
                                "dentro dice ACTA N° %s"
                                % (comite_form, acta["num_declarado"]))
    elif acta["num_declarado"] != acta["num_nombre"]:
        return "distinto", ("el nombre del archivo dice acta %s y por dentro "
                            "dice ACTA N° %s"
                            % (acta["num_nombre"], acta["num_declarado"]))
    return "ok", None


def revisar_recuadro(acta):
    if acta["texto_leido"] < 300:
        return "escaneo", ("el PDF está guardado como imagen, así que no se "
                           "alcanza a leer el recuadro")
    etiquetas = acta["etiquetas_recuadro"]
    rec = acta["recuadro"]
    if not etiquetas:
        return "sin_recuadro", "falta el recuadro de participantes"
    if acta.get("recuadro_con_fila_propia"):
        return "modificado", ("el recuadro usa «entidades locales» donde el "
                              "formato pide «otros jóvenes»")
    faltantes = [c for c in CAMPOS if c not in etiquetas]
    if faltantes:
        return "modificado", ("al recuadro le falta la fila de %s"
                              % lista_es([NOMBRE_FILA[c] for c in faltantes])
                              if len(faltantes) == 1 else
                              "al recuadro le faltan las filas de %s"
                              % lista_es([NOMBRE_FILA[c] for c in faltantes]))

    # no juveniles y jóvenes son obligatorias, sin ellas no hay con qué comparar
    vacias = [c for c in ("no_juveniles", "juveniles") if rec.get(c) is None]
    if vacias:
        return "modificado", (
            "la fila de %s del recuadro quedó sin número"
            % NOMBRE_FILA[vacias[0]] if len(vacias) == 1 else
            "las filas de %s del recuadro quedaron sin número"
            % lista_es([NOMBRE_FILA[c] for c in vacias]))

    # el desglose sí puede ir en blanco, vacío es lo mismo que cero
    suma = sum(rec[c] or 0 for c in ("consejeros", "plataformas", "otros"))
    if suma != rec["juveniles"]:
        return "no_cuadra", ("el total de jóvenes dice %d %s y las tres filas "
                             "de abajo suman %d"
                             % (rec["juveniles"],
                                "joven" if rec["juveniles"] == 1 else "jóvenes",
                                suma))
    return "ok", None


# ------------------------------------------------- documentos de cada sesión

def es_planilla(nombre):
    return bool(re.search(r"_asistencia(_\d+)?\.(pdf|jpg|jpeg|png)$",
                          sin_tildes(nombre)))


def es_digital(nombre):
    return bool(re.search(r"_asistencia_digital", sin_tildes(nombre)))


def numero_al_final(nombre):
    m = re.search(r"_(\d+)\.[a-z]+$", sin_tildes(nombre))
    return int(m.group(1)) if m else None


def contar_actas_2025():
    """en 2025 los archivos no siempre dicen acta, se cuenta todo lo que no sea planilla"""
    conteo = {}
    if not os.path.isdir(CARPETA_2025):
        return {loc: 0 for loc in ORDEN}
    for carpeta in sorted(os.listdir(CARPETA_2025)):
        ruta = os.path.join(CARPETA_2025, carpeta)
        if not os.path.isdir(ruta):
            continue
        nombre = re.sub(r"^\d+[\.\s_]*", "", carpeta).strip()
        plano = sin_tildes(nombre).replace(" ", "")
        localidad = next(
            (o for o in ORDEN if sin_tildes(o).replace(" ", "") == plano), None)
        if localidad is None:
            localidad = next(
                (o for o in ORDEN if sin_tildes(o).replace(" ", "") in plano),
                nombre)
        n = 0
        for raiz, _, archivos in os.walk(ruta):
            for archivo in archivos:
                if archivo.startswith("~$"):
                    continue
                if os.path.splitext(archivo)[1].lower() not in (".pdf", ".docx",
                                                                ".doc"):
                    continue
                if "_asistencia" in sin_tildes(os.path.splitext(archivo)[0]):
                    continue
                n += 1
        conteo[localidad] = n
    return {loc: conteo.get(loc, 0) for loc in ORDEN}


def contar_actas_de(anio):
    """años cerrados desde 2026, con lo que leyó el paso 3 ese año"""
    ruta = os.path.join(RAIZ_COLJ, "programas", "calidad_actas_%d.json" % anio)
    conteo = collections.Counter()
    if not os.path.exists(ruta):
        print("  aviso: falta %s, así que las actas de %d salen en cero"
              % (os.path.basename(ruta), anio), file=sys.stderr)
        return conteo
    with open(ruta, encoding="utf-8") as f:
        for acta in json.load(f):
            conteo[acta["localidad"]] += 1
    return conteo


def inventario_carpeta():
    inventario = collections.defaultdict(list)
    if not os.path.isdir(CARPETA_ANIO):
        return inventario
    for carpeta in sorted(os.listdir(CARPETA_ANIO)):
        ruta = os.path.join(CARPETA_ANIO, carpeta)
        if not os.path.isdir(ruta):
            continue
        nombre = re.sub(r"^\d+[\.\s]*", "", carpeta).strip()
        plano = sin_tildes(nombre).replace(" ", "")
        localidad = next(
            (o for o in ORDEN if sin_tildes(o).replace(" ", "") == plano),
            nombre)
        for raiz, _, archivos in os.walk(ruta):
            for archivo in archivos:
                if not archivo.startswith("~$"):
                    inventario[localidad].append(archivo)
    return inventario


def revisar_carga(acta, archivos, usados=None):
    """primero por número de sesión y después por fecha, hay nombres con la fecha mal"""
    # usados evita que dos actas con el mismo número se lleven la misma planilla
    if usados is None:
        usados = set()
    disponibles = [a for a in archivos if a not in usados]
    numero = acta["num_nombre"]
    clave_fecha = (acta["fecha_nombre"] or "").replace("-", "")
    candidatos = [a for a in disponibles
                  if (numero is not None and numero_al_final(a) == numero)
                  or (clave_fecha and clave_fecha in a)]
    planilla = next((a for a in candidatos if es_planilla(a)), None)
    if planilla is None and clave_fecha:
        # hay planillas sin número al final, como en Tunjuelito
        planilla = next((a for a in disponibles
                         if clave_fecha in a and es_planilla(a)), None)
    digital = next((a for a in candidatos if es_digital(a)), None)
    for archivo in (planilla, digital):
        if archivo is not None:
            usados.add(archivo)
    return planilla is not None, digital is not None


# ------------------------------------------------------------------- datos

def texto_marca(marcas):
    return marcas.dt.strftime("%Y-%m-%d %H:%M:%S")


def correcciones_de_fecha(unicas):
    """misma localidad, número y tipo con otra fecha a menos de DIAS_CORRECCION días: queda la última carga"""
    corregidas = {}
    for (loc, num, _), grupo in unicas.groupby(["Localidad", "Número de comité",
                                                "Tipo"]):
        grupo = grupo.sort_values("Marca temporal")
        for i in range(len(grupo) - 1):
            vieja = grupo.iloc[i]
            despues = grupo.iloc[i + 1:]
            dias = (despues["fecha"] - vieja["fecha"]).abs().dt.days
            cerca = despues[(dias > 0) & (dias < DIAS_CORRECCION)]
            if len(cerca):
                nueva = cerca.iloc[-1]
                corregidas[(loc, vieja["fecha"])] = {
                    "por": (loc, nueva["fecha"]),
                    "motivo": "%s, comité %g del %s; la carga del %s lo pasó "
                              "al %s" % (loc, num,
                                         vieja["fecha"].strftime("%d/%m"),
                                         nueva["Marca temporal"].strftime("%d/%m"),
                                         nueva["fecha"].strftime("%d/%m"))}
    return corregidas


def depurar_cargas(del_anio):
    """una fila por sesión; el paso 0, el Word de cierre y el control de NotebookLM la importan para contar igual"""
    del_anio = del_anio[~texto_marca(del_anio["Marca temporal"])
                        .isin(CARGAS_REPETIDAS)]
    # misma fecha cargada dos veces, quedan las cifras de la última, suele ser una corrección
    # la fecha de reporte es la primera carga, va en datos_por_mes()
    del_anio = del_anio.sort_values("Marca temporal")
    unicas = del_anio.drop_duplicates(subset=["Localidad", "fecha"], keep="last")
    # la regla va sobre la última carga de cada fecha, así un número que la localidad
    # ya arregló en esa misma fecha no se lleva por delante otra sesión
    corregidas = correcciones_de_fecha(unicas)
    del_anio = del_anio[[c not in corregidas for c in
                         zip(del_anio["Localidad"], del_anio["fecha"])]]
    unicas = del_anio.drop_duplicates(subset=["Localidad", "fecha"], keep="last")
    return del_anio, unicas, corregidas


def reemplazos(del_anio):
    """carga descartada -> carga que quedó en su lugar, None si salió por CARGAS_REPETIDAS"""
    _, unicas, corregidas = depurar_cargas(del_anio)
    queda = dict(zip(zip(unicas["Localidad"], unicas["fecha"]),
                     texto_marca(unicas["Marca temporal"])))
    salida = {}
    for loc, fecha, marca in zip(del_anio["Localidad"], del_anio["fecha"],
                                 texto_marca(del_anio["Marca temporal"])):
        clave = (loc, fecha)
        # la fecha corregida pudo corregirse otra vez, la cadena avanza siempre hacia cargas más nuevas
        while clave in corregidas:
            clave = corregidas[clave]["por"]
        nueva = queda.get(clave)
        if nueva != marca:
            salida[marca] = nueva
    return salida


def sin_quorum(unicas):
    """verdadero en las sesiones que no se hicieron por falta de quórum, por la lista o por el formulario"""
    claves = zip(unicas["Localidad"], unicas["fecha"].dt.strftime("%Y-%m-%d"))
    marca = pd.Series([c in SESIONES_SIN_QUORUM for c in claves],
                      index=unicas.index, dtype=bool)
    pregunta = next((c for c in unicas.columns
                     if PREGUNTA_REALIZADA in sin_tildes(c)), None)
    if pregunta is not None:
        respuesta = unicas[pregunta].fillna("").map(sin_tildes).str.strip()
        marca = marca | respuesta.str.startswith("no")
    return marca


def avisar_sin_quorum(unicas):
    fuera = unicas[sin_quorum(unicas)]
    if len(fuera):
        print("\nSesiones sin quórum: cuentan y el tablero les pone una nota.")
        for loc, fecha in zip(fuera["Localidad"], fuera["fecha"]):
            print("  %s, %s" % (loc, fecha_larga(fecha)))
        print()


def avisar_correcciones(corregidas):
    if corregidas:
        print("\nCorrecciones de fecha: queda la última carga de cada una.")
        for c in sorted(v["motivo"] for v in corregidas.values()):
            print("  " + c)
        print("Si alguna era una sesión distinta, la localidad corrige el número "
              "en una carga nueva.\n")


def avisar_numeros_repetidos(unicas):
    """no detiene el programa, a veces el número está mal digitado y la sesión sí es distinta"""
    avisos = []
    for (loc, num), grupo in unicas.groupby(["Localidad",
                                             "Número de comité"]):
        fechas = sorted(set(grupo["fecha"]))
        if len(fechas) > 1:
            avisos.append("  %s, comité %g en %s"
                          % (loc, num,
                             " y ".join(f.strftime("%d/%m") for f in fechas)))
    if avisos:
        print("\nOJO: el mismo número de comité aparece con fechas distintas.")
        print("Casi siempre es un número mal escrito, que se le pide corregir a "
              "la localidad.")
        print("\n".join(avisos))
        print("Si es la misma sesión con la fecha corregida y la regla no la vio, "
              "agrégala a CARGAS_REPETIDAS.\n")


def datos_por_mes(del_anio, unicas, fecha_corte):
    """la sesión cuenta en el mes en que se hizo, el reporte es su primera carga"""
    def indice(fecha):
        # desde enero del año del tablero, que enero del año siguiente no se confunda
        return (fecha.year - ANIO) * 12 + fecha.month

    primera = del_anio.groupby(["Localidad", "fecha"])["Marca temporal"].min()
    ses = unicas.set_index(["Localidad", "fecha"]).copy()
    ses["reporte"] = primera
    ses = ses.reset_index()
    ses["mes"] = ses["fecha"].apply(indice)
    ses["mes_reporte"] = ses["reporte"].apply(indice)
    ses["dias"] = [dias_habiles(f.date(), r.date())
                   for f, r in zip(ses["fecha"], ses["reporte"])]
    jovenes = pd.to_numeric(ses["Cantidad de asistentes jóvenes"],
                            errors="coerce").fillna(0)
    no_juveniles = pd.to_numeric(
        ses["Cantidad de asistentes (no juveniles)"], errors="coerce").fillna(0)
    ses["jovenes"] = jovenes
    ses["asistencias"] = jovenes + no_juveniles

    mes_corte = indice(fecha_corte)
    meses = list(range(int(ses["mes"].min()), mes_corte + 1))
    meses_reporte = list(range(meses[0], int(ses["mes_reporte"].max()) + 1))

    def nombre_mes(i):
        return MESES[(i - 1) % 12]

    filas = []
    for m in meses:
        del_mes = ses[ses["mes"] == m]
        filas.append({
            "nombre": nombre_mes(m).capitalize(),
            "abrev": nombre_mes(m)[:3].capitalize(),
            "preliminar": m == mes_corte,
            "sesiones": len(del_mes),
            "localidades": int(del_mes["Localidad"].nunique()),
            "asistencias": int(del_mes["asistencias"].sum()),
            "jovenes": int(del_mes["jovenes"].sum()),
            "en_plazo": int((del_mes["dias"] <= PLAZO_CARGA_DIAS).sum()),
            "cargas": [int((del_mes["mes_reporte"] == r).sum())
                       for r in meses_reporte],
        })

    por_localidad = [{"localidad": loc,
                      "meses": [int(((ses["Localidad"] == loc)
                                     & (ses["mes"] == m)).sum())
                                for m in meses]}
                     for loc in ORDEN_ALFABETICO]

    # una fila por sesión, sin nada que nombre personas
    # el número de sesión va por fecha, el formulario a veces lo trae mal
    orden_loc = {loc: i for i, loc in enumerate(ORDEN_ALFABETICO)}
    lista = ses.assign(pos=ses["Localidad"].map(orden_loc)) \
               .sort_values(["pos", "fecha"])
    lista["numero"] = lista.groupby("Localidad").cumcount() + 1
    # un tipo vacío o mal escrito sale tal cual, no se vuelve ordinaria en silencio
    tipos = {"Ordinario": "Ordinaria", "Extraordinario": "Extraordinaria"}
    sesiones = [{"localidad": loc,
                 "numero": int(n),
                 "dia": int(f.day),
                 "mes": int(m),
                 "tipo": tipos.get(t, t or "Sin dato"),
                 "asistencias": int(a),
                 "jovenes": int(j),
                 "sin_quorum": bool(q)}
                for loc, n, f, m, t, a, j, q in zip(
                    lista["Localidad"], lista["numero"], lista["fecha"],
                    lista["mes"], lista["Tipo"], lista["asistencias"],
                    lista["jovenes"], lista["sin_quorum"])]

    # el plazo solo sobre meses cerrados, en el mes abierto las tardías no han llegado
    cerradas = ses[ses["mes"] < mes_corte]
    return {
        "meses": filas,
        "sesiones": sesiones,
        # arranca en enero aunque no haya sesiones, quien pregunta de enero a marzo busca enero
        "nombres_consulta": [nombre_mes(m) for m in range(1, mes_corte + 1)],
        "meses_reporte": [nombre_mes(r)[:3].capitalize()
                          for r in meses_reporte],
        "por_localidad": por_localidad,
        "plazo_dias": PLAZO_CARGA_DIAS,
        "cerradas": len(cerradas),
        "en_plazo_cerradas": int((cerradas["dias"] <= PLAZO_CARGA_DIAS).sum()),
        "mediana_dias": (int(round(cerradas["dias"].median()))
                         if len(cerradas) else None),
        # van a la presentación del paso 6, no al tablero
        "entre_plazo_30": int(((cerradas["dias"] > PLAZO_CARGA_DIAS)
                               & (cerradas["dias"] <= 30)).sum()),
        "entre_31_60": int(((cerradas["dias"] > 30)
                            & (cerradas["dias"] <= 60)).sum()),
        "mas_60": int((cerradas["dias"] > 60).sum()),
        "primer_mes": nombre_mes(meses[0]),
        "ultimo_mes_cerrado": nombre_mes(mes_corte - 1),
        "mes_abierto": nombre_mes(mes_corte),
    }


def cifras_del_formulario(del_anio, unicas):
    """para la presentación del paso 6, salen de las mismas sesiones del tablero"""
    def hora(valor):
        if isinstance(valor, datetime.datetime):
            return valor.time()
        return valor if isinstance(valor, datetime.time) else None

    inicio = [hora(v) for v in unicas["Hora de inicio"]]
    fin = [hora(v) for v in unicas["Hora de finalización"]]
    # entre la 1 y las 6 a. m. nadie convoca, casi seguro es una hora de la tarde mal escrita
    madrugada = [t is not None and (1 <= t.hour < 6
                                    or (t.hour == 6 and t.minute == 0))
                 for t in inicio]
    cierre_manana = sum(1 for f, m in zip(fin, madrugada)
                        if m and f is not None and f.hour < 12)
    termina_antes = sum(1 for i, f, m in zip(inicio, fin, madrugada)
                        if m and f is not None and f < i)

    # pandas ya lee «NA» y «N/A» como vacío, queda el «no» escrito a mano
    lugar = unicas["Lugar"].fillna("").astype(str).str.strip().str.lower()
    sin_lugar = int(lugar.isin(["", "na", "n/a", "no"]).sum())

    # misma sesión cargada más de una vez, el tablero toma la última
    recargadas = int((del_anio.groupby(["Localidad", "fecha"]).size() > 1).sum())

    # misma regla de avisar_numeros_repetidos()
    veces = collections.Counter()
    for (loc, _), grupo in unicas.groupby(["Localidad", "Número de comité"]):
        n = grupo["fecha"].nunique()
        if n > 1:
            veces[loc] = max(veces[loc], n)

    arrancan_en_1 = 0
    for _, grupo in unicas.groupby("Localidad"):
        primero = grupo.sort_values("fecha").iloc[0]["Número de comité"]
        arrancan_en_1 += int(pd.notna(primero) and int(primero) == 1)

    return {
        "hora_madrugada": sum(madrugada),
        "hora_madrugada_cierre_manana": cierre_manana,
        "hora_termina_antes": termina_antes,
        "sin_lugar": sin_lugar,
        "sesiones_recargadas": recargadas,
        "localidades_numero_repetido": len(veces),
        "max_veces_numero_repetido": max(veces.values()) if veces else 0,
        "localidades_con_sesion": int(unicas["Localidad"].nunique()),
        "localidades_arrancan_en_1": arrancan_en_1,
    }


def construir():
    """resumen por localidad cruzando actas, carpeta y formulario"""
    with open(JSON_ACTAS, encoding="utf-8") as f:
        actas = json.load(f)
    archivos = inventario_carpeta()

    df = pd.read_excel(EXCEL_SEGUIMIENTO,
                       sheet_name="Respuestas de formulario 1")
    df["fecha"] = pd.to_datetime(df["Fecha del comité"], errors="coerce",
                                 dayfirst=True)
    del_anio = df[df["fecha"].dt.year == ANIO]

    # una marca sin fila es una exclusión que ya no aplica
    # se busca en todo el Excel, una marca de otro año no quiere decir que se borró
    todas = set(texto_marca(df["Marca temporal"]))
    huerfanas = [m for m in CARGAS_REPETIDAS if m not in todas]
    if huerfanas:
        print("\nOJO: %d entrada(s) de CARGAS_REPETIDAS ya no encuentran fila "
              "en el Excel." % len(huerfanas))
        for m in huerfanas:
            print("  %s  ->  %s" % (m, CARGAS_REPETIDAS[m]))
        print("Esa respuesta se corrigio o se borro. Si ya no hace falta, "
              "quitala de la lista.\n")

    del_anio, unicas, corregidas = depurar_cargas(del_anio)
    avisar_correcciones(corregidas)
    avisar_numeros_repetidos(unicas)
    avisar_sin_quorum(unicas)
    unicas = unicas.assign(sin_quorum=sin_quorum(unicas))

    fecha_corte = del_anio["fecha"].max()
    corte = fecha_larga(fecha_corte)

    # en un año cerrado terminaron los seis bimestres, aunque la última sesión fuera a mitad de diciembre
    global BIMESTRES_CERRADOS, ORDINARIAS_EXIGIDAS
    BIMESTRES_CERRADOS = (bimestres_cerrados_al(fecha_corte) if ABIERTO
                          else list(range(1, 7)))
    ORDINARIAS_EXIGIDAS = len(BIMESTRES_CERRADOS)

    ultima_carga = fecha_larga(del_anio["Marca temporal"].max())

    # el último comité no siempre es la carga más reciente, las actas no entran en orden
    fecha_ultima = del_anio["fecha"].max()
    locs_ultima = sorted(set(del_anio[del_anio["fecha"] == fecha_ultima]["Localidad"]))
    if len(locs_ultima) == 1:
        quienes = locs_ultima[0]
    elif len(locs_ultima) == 2:
        quienes = " y ".join(locs_ultima)
    else:
        quienes = ", ".join(locs_ultima[:-1]) + " y " + locs_ultima[-1]
    ultima_sesion = "%s, %s" % (quienes, fecha_larga(fecha_ultima))

    # cada respuesta va por fecha y por comité, el nombre del archivo puede traer mal uno de los dos
    reportado = {}
    modalidad = {}
    reportado_num = {}
    modalidad_num = {}
    fecha_form_num = {}
    comite_fecha = {}
    for _, fila in unicas.iterrows():
        clave = (fila["Localidad"], fila["fecha"].strftime("%Y-%m-%d"))
        cifras_fila = (fila["Cantidad de asistentes (no juveniles)"],
                       fila["Cantidad de asistentes jóvenes"])
        reportado[clave] = cifras_fila
        modalidad[clave] = fila["Modalidad"]
        try:
            clave_num = (fila["Localidad"], int(fila["Número de comité"]))
        except (TypeError, ValueError):
            continue
        comite_fecha[clave] = clave_num[1]
        # número repetido en la localidad no se usa, no se sabe a qué sesión va
        if clave_num in reportado_num:
            reportado_num[clave_num] = None
            modalidad_num[clave_num] = None
            fecha_form_num[clave_num] = None
        else:
            reportado_num[clave_num] = cifras_fila
            modalidad_num[clave_num] = fila["Modalidad"]
            fecha_form_num[clave_num] = fila["fecha"]

    def respuesta_de(acta_loc, acta, por_fecha, por_numero):
        valor = por_fecha.get((acta_loc, acta["fecha_nombre"]))
        if valor is not None:
            return valor
        try:
            return por_numero.get((acta_loc, int(acta["num_nombre"])))
        except (TypeError, ValueError):
            return None

    por_loc = collections.defaultdict(list)
    for a in actas:
        por_loc[a["localidad"]].append(a)

    localidades = []
    for nombre in ORDEN_ALFABETICO:
        propias = sorted(por_loc.get(nombre, []),
                         key=lambda x: x["fecha_nombre"] or "")
        del_form = unicas[unicas["Localidad"] == nombre]

        # ---- periodicidad
        ordinarias = del_form[del_form["Tipo"] == "Ordinario"]
        extraordinarias = del_form[del_form["Tipo"] == "Extraordinario"]
        bimestres = set(bimestre_de(f.month) for f in ordinarias["fecha"])
        cubiertos = sorted(b for b in bimestres if b in BIMESTRES_CERRADOS)
        faltantes_bim = [b for b in BIMESTRES_CERRADOS if b not in bimestres]

        # se cumple por número de ordinarias y no por bimestre
        # hay localidades que sesionan parejo pero sus fechas caen a los lados del corte
        faltan_ordinarias = max(0, ORDINARIAS_EXIGIDAS - len(ordinarias))

        # cuenta cualquier sesión, lo que importa es si el espacio está activo
        if len(del_form):
            dias_sin_sesionar = int((fecha_corte
                                     - del_form["fecha"].max()).days)
        else:
            dias_sin_sesionar = None

        # ---- documentos cargados
        # el universo son las sesiones reportadas, no las actas archivadas, así se ve el acta que falta
        planillas = digitales = completas = 0
        pendientes_carga = []

        piden_digital = int(
            del_form["Modalidad"].isin(MODALIDADES_CON_DIGITAL).sum())

        actas_faltantes = 0
        sin_emparejar = list(propias)
        usados = set()
        for _, fila in del_form.sort_values("fecha").iterrows():
            iso = fila["fecha"].strftime("%Y-%m-%d")
            try:
                numero_form = int(fila["Número de comité"])
            except (TypeError, ValueError):
                numero_form = None

            acta = next((a for a in sin_emparejar
                         if a["fecha_nombre"] == iso), None)
            if acta is None and numero_form is not None:
                acta = next((a for a in sin_emparejar
                             if a["num_nombre"] == numero_form), None)
            if acta is not None:
                sin_emparejar.remove(acta)
                referencia = acta
                etiqueta = acta["num_nombre"]
            else:
                # sin acta archivada las planillas pueden estar igual
                actas_faltantes += 1
                referencia = {"num_nombre": numero_form, "fecha_nombre": iso}
                etiqueta = numero_form

            tiene_planilla, tiene_digital = revisar_carga(
                referencia, archivos.get(nombre, []), usados)
            planillas += tiene_planilla

            # el registro digital es solo cifra de control, no es pendiente ni define si está completa
            if fila["Modalidad"] in MODALIDADES_CON_DIGITAL:
                digitales += tiene_digital

            if acta is not None and tiene_planilla:
                completas += 1

            if not tiene_planilla:
                pendientes_carga.append(
                    "falta el «Registro de asistencia (fotografía o PDF)» "
                    "del comité %s" % etiqueta)

        if actas_faltantes:
            pendientes_carga.append(
                "falta cargar el acta de %s"
                % ("una sesión reportada al formulario" if actas_faltantes == 1
                   else "%d sesiones reportadas al formulario"
                        % actas_faltantes))
        pendientes_sesion = []
        if faltan_ordinarias:
            pendientes_sesion.append(
                "%s para llegar a las %d que se esperan al corte"
                % ("queda pendiente una sesión ordinaria" if faltan_ordinarias
                   == 1 else "quedan pendientes %d sesiones ordinarias"
                   % faltan_ordinarias, ORDINARIAS_EXIGIDAS))
        if dias_sin_sesionar is not None                 and dias_sin_sesionar > DIAS_SIN_SESIONAR_ALERTA:
            pendientes_sesion.append(
                "lleva %d días sin reunirse" % dias_sin_sesionar)

        # ---- revisión documento por documento
        num = collections.Counter()
        rec = collections.Counter()
        cifras = {"comparables": 0, "coinciden": 0, "difieren": 0}
        fechas = {"difieren": 0}
        limpias = 0
        acta_uno = invertidas = 0
        detalle = []
        pendientes_imagen = []

        # dos actas con el mismo número por dentro, si el formulario también lo repite el error no se ve
        # se marca la segunda, y solo cuenta como primera la que coincide con el formulario
        primera_con_numero = {}
        for acta in sorted(propias, key=lambda a: a["fecha_nombre"] or ""):
            comite_form = comite_fecha.get((nombre, acta["fecha_nombre"]))
            if revisar_numeracion(acta, comite_form)[0] == "ok":
                primera_con_numero.setdefault(acta["num_declarado"], acta)

        for acta in propias:
            # si el acta solo cruza por número no hay nada que señalar en la numeración, la fecha va aparte
            comite_form = comite_fecha.get((nombre, acta["fecha_nombre"]))
            estado_num, nota_num = revisar_numeracion(acta, comite_form)
            primera = primera_con_numero.get(acta["num_declarado"])
            if estado_num == "ok" and primera is not None \
                    and primera["fecha_nombre"] != acta["fecha_nombre"]:
                estado_num = "repetido"
                nota_num = ("por dentro dice ACTA N° %s, el mismo número del "
                            "acta del %s; la numeración tiene que seguir el "
                            "orden de las sesiones"
                            % (acta["num_declarado"],
                               texto_fecha(primera["fecha_nombre"])))
            estado_rec, nota_rec = revisar_recuadro(acta)
            num[estado_num] += 1
            rec[estado_rec] += 1
            # el error más común es dejar «Acta 1» en todas las actas del año
            if estado_num == "distinto" and acta["num_declarado"] == 1:
                acta_uno += 1

            # escaneada no se puede leer, va como pendiente de entrega y no como ajuste
            if estado_num == "escaneo":
                pendientes_imagen.append(
                    "hay que volver a subir el «Acta de la reunión» del "
                    "comité %s: la que está cargada es una imagen escaneada y "
                    "no se alcanza a revisar" % acta["num_nombre"])

            # solo se compara si cruzó por número y no por fecha, si cruzó por fecha coinciden
            nota_fecha = None
            if (nombre, acta["fecha_nombre"]) not in modalidad:
                try:
                    fecha_form = fecha_form_num.get(
                        (nombre, int(acta["num_nombre"])))
                except (TypeError, ValueError):
                    fecha_form = None
                if fecha_form is not None:
                    fechas["difieren"] += 1
                    nota_fecha = (
                        "el nombre del archivo dice que la sesión fue el %s y "
                        "en el formulario quedó el %s, hay que definir cuál es "
                        "la fecha real y dejarla igual en los dos"
                        % (texto_fecha(acta["fecha_nombre"]),
                           fecha_larga(fecha_form)))

            nota_cif = None
            del_formulario = respuesta_de(nombre, acta, reportado,
                                          reportado_num)
            caja = acta["recuadro"]
            if del_formulario is not None \
                    and caja.get("no_juveniles") is not None \
                    and caja.get("juveniles") is not None:
                cifras["comparables"] += 1
                rep_nj, rep_j = del_formulario
                if int(rep_nj) == caja["no_juveniles"] \
                        and int(rep_j) == caja["juveniles"]:
                    cifras["coinciden"] += 1
                else:
                    cifras["difieren"] += 1
                    # jóvenes y no jóvenes escritos en la fila del otro
                    if int(rep_nj) == caja["juveniles"] \
                            and int(rep_j) == caja["no_juveniles"]:
                        invertidas += 1
                    nota_cif = (
                        "el formulario reporta %s y %s; el acta dice %s y "
                        "%s, hay que definir cuál queda"
                        % (personas(int(rep_nj), "asistente no juvenil",
                                    "asistentes no juveniles"),
                           personas(int(rep_j), "asistente joven",
                                    "asistentes jóvenes"),
                           personas(caja["no_juveniles"],
                                    "asistente no juvenil",
                                    "asistentes no juveniles"),
                           personas(caja["juveniles"], "asistente joven",
                                    "asistentes jóvenes")))

            ajustes = [x for x in (nota_num, nota_rec, nota_cif, nota_fecha)
                       if x]
            if not ajustes:
                limpias += 1
            else:
                detalle.append({"archivo": acta["archivo"],
                                "fecha": acta["fecha_nombre"],
                                "ajustes": ajustes})

        # ---- estado general de la localidad
        if faltan_ordinarias:
            estado = "falta sesionar"
        elif pendientes_carga:
            estado = "falta cargar"
        elif detalle:
            estado = "revisar forma"
        else:
            estado = "al día"

        localidades.append({
            "localidad": nombre,
            "actas": len(propias),
            "respuestas_formulario": int((del_anio["Localidad"] == nombre).sum()),
            "sesiones_formulario": len(del_form),
            "sin_quorum": ["%d de %s" % (f.day, MESES[f.month - 1])
                           for f in sorted(del_form.loc[del_form["sin_quorum"],
                                                        "fecha"])],
            "ordinarias": len(ordinarias),
            "extraordinarias": len(extraordinarias),
            "bimestres_cubiertos": len(cubiertos),
            # incluye el bimestre en curso, el cuadro se pinta apenas la localidad sesiona
            "bimestres_con_ordinaria": sorted(bimestres),
            "bimestres_exigidos": len(BIMESTRES_CERRADOS),
            "bimestres_faltantes": [NOMBRE_BIMESTRE[b] for b in faltantes_bim],
            "ordinarias_exigidas": ORDINARIAS_EXIGIDAS,
            "faltan_ordinarias": faltan_ordinarias,
            "dias_sin_sesionar": dias_sin_sesionar,
            "planillas": planillas,
            "digitales": digitales,
            "piden_digital": piden_digital,
            "sesiones_completas": completas,
            "actas_faltantes": actas_faltantes,
            "pendientes_carga": pendientes_carga,
            "pendientes_imagen": pendientes_imagen,
            "pendientes_sesion": pendientes_sesion,
            "estado": estado,
            "limpias": limpias,
            "numeracion": {"ok": num["ok"], "distinto": num["distinto"],
                           "repetido": num["repetido"],
                           "blanco": num["blanco"],
                           "sin_linea": num["sin_linea"],
                           "escaneo": num["escaneo"]},
            "recuadro": {"ok": rec["ok"], "sin_recuadro": rec["sin_recuadro"],
                         "modificado": rec["modificado"],
                         "no_cuadra": rec["no_cuadra"],
                         "escaneo": rec["escaneo"]},
            "cifras": cifras,
            "fechas": fechas,
            "acta_uno": acta_uno,
            "cifras_invertidas": invertidas,
            "detalle": detalle,
        })

    def suma(*camino):
        total = 0
        for loc in localidades:
            valor = loc
            for paso in camino:
                valor = valor[paso]
            total += valor
        return total

    resumen = {
        "actas": suma("actas"),
        "respuestas_formulario": suma("respuestas_formulario"),
        "sesiones_formulario": suma("sesiones_formulario"),
        "sin_quorum": sum(len(l["sin_quorum"]) for l in localidades),
        "ordinarias": suma("ordinarias"),
        "extraordinarias": suma("extraordinarias"),
        "planillas": suma("planillas"),
        "digitales": suma("digitales"),
        "piden_digital": suma("piden_digital"),
        "sesiones_completas": suma("sesiones_completas"),
        "actas_faltantes": suma("actas_faltantes"),
        "al_dia_sesiones": sum(1 for l in localidades
                               if not l["faltan_ordinarias"]),
        "en_silencio": sum(1 for l in localidades
                           if l["dias_sin_sesionar"] is not None
                           and l["dias_sin_sesionar"]
                           > DIAS_SIN_SESIONAR_ALERTA),
        "dias_alerta": DIAS_SIN_SESIONAR_ALERTA,
        "ordinarias_exigidas": ORDINARIAS_EXIGIDAS,
        "carga_completa": sum(1 for l in localidades
                              if not l["pendientes_carga"]),
        "sin_pendientes": sum(1 for l in localidades
                              if l["estado"] == "al día"),
        "con_pendientes": sum(1 for l in localidades
                              if l["pendientes_sesion"]
                              or l["pendientes_carga"]
                              or l["pendientes_imagen"]),
        "actas_con_ajustes": sum(len(l["detalle"]) for l in localidades),
        "localidades_con_ajustes": sum(1 for l in localidades if l["detalle"]),
        "limpias": suma("limpias"),
        "num_problema": (suma("numeracion", "distinto")
                         + suma("numeracion", "repetido")
                         + suma("numeracion", "blanco")
                         + suma("numeracion", "sin_linea")),
        "rec_problema": (suma("recuadro", "sin_recuadro")
                         + suma("recuadro", "modificado")
                         + suma("recuadro", "no_cuadra")),
        "cifras_difieren": suma("cifras", "difieren"),
        "fechas_difieren": suma("fechas", "difieren"),
        "cifras_comparables": suma("cifras", "comparables"),
        "escaneadas": suma("numeracion", "escaneo"),
    }
    # 2024 y 2025 son conteos ya documentados, no se recalcularon con el método de 2026
    conteos = {2024: dict(zip(ORDEN, ACTAS_2024)), 2025: contar_actas_2025()}
    for anio in range(PRIMER_ANIO, ANIO):
        conteos[anio] = contar_actas_de(anio)
    conteos[ANIO] = {l["localidad"]: l["actas"] for l in localidades}
    serie = [dict([("localidad", loc)]
                  + [("a%d" % a, conteos[a].get(loc, 0)) for a in ANIOS_SERIE])
             for loc in ORDEN_ALFABETICO]
    totales_serie = {"a%d" % a: sum(x["a%d" % a] for x in serie)
                     for a in ANIOS_SERIE}
    totales_serie["sesiones_matriz_2024"] = SESIONES_MATRIZ_2024

    # solo para la presentación a los equipos locales
    presentacion = cifras_del_formulario(del_anio, unicas)
    con_mas_uno = max(localidades, key=lambda l: l["acta_uno"])
    presentacion.update({
        "acta_uno": suma("acta_uno"),
        "acta_uno_max": con_mas_uno["acta_uno"],
        "acta_uno_max_actas": con_mas_uno["actas"],
        "cifras_invertidas": suma("cifras_invertidas"),
    })

    return {"anio": ANIO, "abierto": ABIERTO, "anios_serie": ANIOS_SERIE,
            "corte": corte, "ultima_carga": ultima_carga,
            "ultima_sesion": ultima_sesion,
            "bimestres_exigidos": len(BIMESTRES_CERRADOS),
            "resumen": resumen, "localidades": localidades,
            "serie": serie, "totales_serie": totales_serie,
            "meses": datos_por_mes(del_anio, unicas, fecha_corte),
            "presentacion": presentacion,
            "enlaces": leer_enlaces()}


# ------------------------------------------------------------------ estilos

CSS = """
:root {
  /* el acento es solo cromo, nunca estado */
  --acento: #663a93;

  --crema: #f5efd2;
  --gris-oscuro: #2f2b28;
  --gris: #83766c;
  --gris-claro: #f4f2ee;
  --blanco: #ffffff;

  --bueno: #1e7895;
  --neutral: #bbb4ae;
  --malo: #c35258;
}
* { box-sizing: border-box; margin: 0; padding: 0; }
/* alto completo para que el pie quede abajo en las páginas cortas */
body {
  font-family: 'Figtree', 'Segoe UI', sans-serif;
  background: var(--blanco);
  color: var(--gris-oscuro);
  line-height: 1.5;
  display: flex;
  flex-direction: column;
  min-height: 100vh;
}
a { color: inherit; }

/* --------------------------------------------------------------- cabecera */

.banner { display: block; width: 100%; height: auto; }
.container {
  width: 100%; max-width: 1320px; margin: 0 auto; padding: 1.5rem;
}

.titulo-zona {
  width: 100%; max-width: 1320px; margin: 0 auto; padding: 2.2rem 1.5rem 0;
}
.titulo-zona h1 {
  font-family: 'Anton', 'Segoe UI', sans-serif; font-weight: 400;
  text-transform: uppercase; letter-spacing: 0.01em;
  font-size: 2.9rem; line-height: 1.08; color: var(--gris-oscuro);
}
.titulo-zona .intro {
  margin-top: 0.7rem; max-width: 74ch; color: var(--gris); font-size: 0.98rem;
}

.volver {
  display: inline-block; text-decoration: none;
  font-family: 'Antonio', 'Segoe UI', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.05em; font-size: 0.78rem;
  color: var(--acento); padding: 7px 15px; border-radius: 8px;
  background: var(--gris-claro); margin-bottom: 1.3rem;
}
.volver:hover { background: var(--acento); color: var(--blanco); }

/* ------------------------------------------------------------- estructura */

.rotulo-seccion { margin: 2.4rem 0 1rem; }
.rotulo-seccion:first-child { margin-top: 0.6rem; }
.rotulo-seccion h2 {
  font-family: 'Anton', 'Segoe UI', sans-serif; font-weight: 400;
  text-transform: uppercase; letter-spacing: 0.01em;
  font-size: 1.6rem; line-height: 1.15; color: var(--gris-oscuro);
}
.rotulo-seccion p {
  margin-top: 0.45rem; max-width: 82ch; color: var(--gris); font-size: 0.9rem;
}

.franja {
  display: flex; background: var(--acento);
  border-radius: 10px; overflow: hidden; margin-bottom: 1.5rem;
}
.franja .casilla { position: relative; flex: 1; padding: 26px 24px 22px; }
.franja .casilla:not(:first-child)::before {
  content: ''; position: absolute; left: 0; top: 50%;
  width: 1px; height: 58%; background: rgba(255,255,255,0.22);
  transform: translateY(-50%);
}
.franja .rotulo {
  display: block; color: var(--crema);
  font-family: 'Antonio', 'Figtree', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.04em;
  font-size: 0.74rem; margin-bottom: 18px;
}
.franja .valor {
  font-family: 'Anton', 'Figtree', sans-serif; font-weight: 400;
  font-size: 2.4rem; color: var(--blanco); line-height: 1; margin-bottom: 8px;
}
.franja .glosa { font-size: 0.78rem; color: var(--crema); }
@media (max-width: 860px) {
  .franja { flex-direction: column; }
  .franja .casilla:not(:first-child)::before {
    left: 50%; top: 0; width: 58%; height: 1px; transform: translateX(-50%);
  }
}

.tarjeta {
  background: var(--blanco); border-radius: 10px; padding: 1.4rem;
  box-shadow: 0 2px 8px rgba(0,0,0,0.06); margin-bottom: 1.2rem;
}

/* --------------------------------------------------------------- portada */

.portada {
  width: 100%; max-width: 1320px; margin: 0 auto; padding: 2.6rem 1.5rem 1rem;
  display: grid; grid-template-columns: minmax(320px, 1.05fr) 1fr;
  gap: 3rem;
  flex: 1;
  align-items: center;
  align-content: center;
}
@media (max-width: 980px) {
  .portada { grid-template-columns: 1fr; gap: 2rem; }
}
.portada h1 {
  font-family: 'Anton', 'Segoe UI', sans-serif; font-weight: 400;
  text-transform: uppercase; letter-spacing: 0.01em;
  font-size: clamp(4rem, 8vw, 6.4rem); line-height: 0.92;
  color: var(--gris-oscuro);
}
.portada .nombre-largo {
  font-family: 'Anton', 'Segoe UI', sans-serif; font-weight: 400;
  text-transform: uppercase; letter-spacing: 0.01em;
  font-size: clamp(1.6rem, 2.6vw, 2.2rem); line-height: 1.05;
  color: var(--acento); margin-top: 0.6rem; max-width: 20ch;
}
/* no bajar de 0.9rem, el gris secundario pierde contraste sobre blanco */
.portada .ultimo-registro {
  font-size: 0.9rem; color: var(--gris); margin-top: 0.9rem; line-height: 1.7;
}
.portada .ultimo-registro span { display: block; }
.portada .ultimo-registro b { font-weight: 600; color: var(--gris-oscuro); }
.portada .ultimo-registro a {
  font-weight: 600; color: var(--acento); text-underline-offset: 2px;
}

.portada .seguimiento {
  font-family: 'Antonio', 'Segoe UI', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.045em;
  font-size: clamp(0.95rem, 1.5vw, 1.18rem); line-height: 1.25;
  color: var(--gris); margin-top: 0.55rem;
}

.instruccion {
  font-family: 'Antonio', 'Segoe UI', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.05em; font-size: 0.82rem;
  color: var(--gris); margin-bottom: 0.9rem;
}

/* colores que no se usan para estado, que nadie los lea como semáforo */
.campos { display: flex; flex-direction: column; gap: 0.9rem; }
.campo {
  display: block; text-decoration: none; border-radius: 12px;
  padding: 1.15rem 1.4rem 1.25rem; color: var(--blanco);
  transition: transform 0.15s ease;
}
.campo:hover { transform: translateY(-2px); }
/* teal y azul cielo en variante oscura, la base no da contraste con texto blanco */
.campo:nth-child(1) { background: #663a93; }
.campo:nth-child(2) { background: #14666b; }
.campo:nth-child(3) { background: #217394; }
.campo .titulo-campo {
  font-family: 'Antonio', 'Segoe UI', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.05em; font-size: 1.12rem;
}
.campo .titulo-campo .num { opacity: 0.72; margin-right: 0.45rem; }
.campo .glosa-campo {
  font-size: 0.87rem; margin-top: 0.3rem; color: var(--crema);
}


/* --------------------------------------------------------------- enlaces */

.enlace {
  display: block; text-decoration: none; background: var(--blanco);
  border-radius: 10px; padding: 1.1rem 1.3rem;
  box-shadow: 0 2px 8px rgba(0,0,0,0.06);
}
a.enlace:hover { transform: translateY(-2px); }
a.enlace { transition: transform 0.15s ease; }
.enlace .nombre-enlace {
  font-family: 'Antonio', 'Segoe UI', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.05em; font-size: 0.92rem;
  color: var(--gris-oscuro);
}
.enlace .glosa { font-size: 0.85rem; color: var(--gris); margin-top: 0.3rem; }
.enlace .marca-pendiente {
  display: inline-block; margin-top: 0.7rem; padding: 3px 10px;
  border-radius: 4px; background: var(--gris-claro);
  /* en gris secundario no da contraste sobre el gris claro */
  color: var(--gris-oscuro);
  font-family: 'Antonio', 'Segoe UI', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.05em; font-size: 0.68rem;
}
.enlace .ir {
  display: block; margin-top: 0.7rem;
  font-family: 'Antonio', 'Segoe UI', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.05em; font-size: 0.72rem;
  color: var(--acento);
}

/* ---------------------------------------------------------------- tablas */

table { width: 100%; border-collapse: collapse; }
thead th {
  font-family: 'Antonio', 'Segoe UI', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.04em; font-size: 0.7rem;
  color: var(--gris); padding: 10px 9px 12px; text-align: center;
  border-bottom: 2px solid var(--gris-claro); vertical-align: bottom;
}
thead th:first-child { text-align: left; padding-left: 16px; }
tbody td {
  padding: 9px; text-align: center; font-size: 0.88rem;
  border-bottom: 1px solid var(--gris-claro);
}
tbody td:first-child { text-align: left; padding-left: 16px; font-weight: 600; }
tbody tr:hover td { background: var(--gris-claro); }
tbody tr.total td {
  font-weight: 600; border-top: 2px solid var(--gris-oscuro);
  border-bottom: 0; background: var(--blanco);
}
tbody tr.total:hover td { background: var(--blanco); }

.pastilla {
  display: inline-block; min-width: 28px; padding: 2px 9px; border-radius: 4px;
  font-weight: 600; font-size: 0.85rem;
}
.pastilla.mal { background: var(--malo); color: var(--blanco); }
/* no en tono apagado, se leería como sin dato */
.neutro { color: var(--gris-oscuro); }

.bimestres { display: inline-flex; gap: 4px; }
.bimestres i {
  width: 15px; height: 15px; border-radius: 3px; display: block;
  font-style: normal;
}
.bimestres i.si { background: var(--bueno); }
/* neutral y no rojo, un bimestre sin ordinaria no es incumplimiento */
.bimestres i.no { background: var(--neutral); }
/* vacío y no lleno, si no en enero todas parecerían haber faltado */
.bimestres i.pendiente {
  background: transparent; border: 1.5px solid var(--neutral);
  box-sizing: border-box;
}

/* --------------------------------------------------------- listas y pie */

.rejilla {
  display: grid; grid-template-columns: repeat(auto-fill, minmax(320px, 1fr));
  gap: 1rem;
}
.leyenda {
  display: flex; flex-wrap: wrap; gap: 16px; align-items: center;
  font-size: 0.82rem; color: var(--gris); margin: 0.2rem 0 0.4rem;
}
.leyenda .punto {
  display: inline-block; width: 11px; height: 11px; border-radius: 3px;
  margin-right: 6px; vertical-align: -1px;
}
.leyenda .punto.bien { background: var(--bueno); }
.leyenda .punto.sin { background: var(--neutral); }
.leyenda .punto.pendiente {
  background: transparent; border: 1.5px solid var(--neutral);
  box-sizing: border-box;
}

.nota-general {
  font-size: 0.9rem; color: var(--gris);
  margin-bottom: 1.6rem; max-width: 82ch;
}
.nota-general strong { color: var(--gris-oscuro); }
/* aclaración debajo de una tabla, en letra chica; vacía no ocupa espacio */
.nota-tabla {
  font-size: 0.8rem; color: var(--gris);
  margin: 0.5rem 0 1.6rem; max-width: 82ch;
}
.nota-tabla:empty { display: none; }
/* el asterisco de la nota no agranda la fila */
.tarjeta sup { line-height: 0; }

.corte-aviso {
  font-size: 0.85rem; color: var(--gris); margin-top: 0.7rem;
}
.corte-aviso b { font-weight: 600; color: var(--gris-oscuro); }

.pie-nota {
  font-size: 0.8rem; line-height: 1.6; color: var(--gris); margin-top: 2.4rem;
}
.pie-nota strong { color: var(--gris-oscuro); }
.marca-pie {
  display: block; width: 100%; height: auto;
  margin-top: auto;   /* empuja el pie al fondo cuando sobra alto */
}
/* el margen automático del pie se consume al empujar, el aire lo pone el contenido */
.container, .portada { padding-bottom: 2.5rem; }

/* ------------------------------------------- consulta por mes y localidad */

/* rótulos en gris oscuro, el secundario queda en 4,4:1
   el borde no va en --neutral, que es color de estado */
.filtros { display: flex; flex-wrap: wrap; gap: 0.8rem 1.4rem; margin-bottom: 1.1rem; }
.filtros label {
  display: flex; flex-direction: column; gap: 5px;
  font-family: 'Antonio', 'Segoe UI', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.05em; font-size: 0.72rem;
  color: var(--gris-oscuro);
}
.filtros select {
  font-family: 'Figtree', 'Segoe UI', sans-serif; font-size: 0.92rem;
  text-transform: none; letter-spacing: 0; color: var(--gris-oscuro);
  padding: 7px 10px; min-width: 170px; cursor: pointer;
  border: 1px solid var(--gris); border-radius: 8px; background: var(--blanco);
}
.filtros select:focus { outline: 2px solid var(--acento); outline-offset: 1px; }
.resumen-consulta {
  font-size: 0.98rem; max-width: 82ch; margin-bottom: 1rem;
}
.resumen-consulta b { font-weight: 600; }
.resumen-consulta .sin-sesion {
  display: block; font-size: 0.88rem; color: var(--gris-oscuro); margin-top: 0.3rem;
}
/* a todo el ancho las cifras quedaban lejos de la fecha */
.tarjeta.tabla-consulta { max-width: 880px; }
/* con una sola localidad la primera columna es el número de sesión */
.tabla-consulta .una-localidad th:first-child,
.tabla-consulta .una-localidad td:first-child { width: 1%; white-space: nowrap; }
/* solo se ve con filtros puestos, lo maneja pintarConsulta */
.filtros .quitar {
  align-self: flex-end; background: none; border: 0; cursor: pointer;
  font-family: 'Antonio', 'Segoe UI', sans-serif; font-weight: 700;
  text-transform: uppercase; letter-spacing: 0.05em; font-size: 0.78rem;
  color: var(--acento); padding: 10px 4px;
}
.filtros .quitar:hover { text-decoration: underline; }
.filtros .quitar:focus-visible { outline: 2px solid var(--acento); outline-offset: 2px; }
.tabla-consulta th button.ordenar {
  background: none; border: 0; padding: 0; margin: 0; cursor: pointer;
  font: inherit; letter-spacing: inherit; text-transform: inherit;
  color: inherit; white-space: nowrap;
}
.tabla-consulta th button.ordenar:hover,
.tabla-consulta th button.activa { color: var(--gris-oscuro); }
.tabla-consulta th button.ordenar:focus-visible {
  outline: 2px solid var(--acento); outline-offset: 2px;
}
.tabla-consulta .flecha {
  width: 0.5em; height: 0.75em; margin-left: 4px; vertical-align: -0.05em;
  overflow: visible;
}
.tabla-consulta th button:not(.activa) .flecha { opacity: 0.5; }
/* "27 de abril" partido en tres renglones no se lee como fecha */
.tabla-consulta td.sin-corte { white-space: nowrap; }
.tabla-consulta .corto { display: none; }

@media (max-width: 700px) {
  /* tipo y ordenar a todo el ancho, si no se cortan las opciones
     16 px para que el iPhone no haga zoom al tocar */
  .filtros label { flex: 1 1 120px; }
  .filtros label:first-child, .filtros label.tipo,
  .filtros label:last-of-type { flex-basis: 100%; }
  .filtros select { min-width: 0; width: 100%; font-size: 1rem; }
  /* abreviado para que una localidad quepa entera en 375 px */
  .tabla-consulta .largo { display: none; }
  .tabla-consulta .corto { display: inline; }
  .tarjeta.tabla-consulta { padding: 0.8rem 0.4rem; }
  .tabla-consulta table { min-width: 0; }
  .tabla-consulta td, .tabla-consulta th { padding-left: 6px; padding-right: 6px; }
  .tabla-consulta td:first-child, .tabla-consulta th:first-child {
    position: sticky; left: 0; background: var(--blanco); z-index: 1;
  }
  /* la celda fija tiene fondo propio, hay que pintarla en el hover */
  .tabla-consulta tbody tr:not(.total):hover td:first-child {
    background: var(--gris-claro);
  }
}

@media (max-width: 700px) {
  .titulo-zona h1 { font-size: 2rem; }
  .rotulo-seccion h2 { font-size: 1.3rem; }
  .tabla-ancha { overflow-x: auto; }
  table { min-width: 640px; }
}
"""


# ------------------------------------------------------------- javascript

JS_COMUN = """
/* lo genera programas/generar_tablero_calidad_colj.py, no editar a mano */

var D = window.DATOS_COLJ;

/* recibe la lista de bimestres con ordinaria y no cuántos, una localidad se puede saltar uno del medio */
function bimestres(conOrdinaria, cerrados) {
  var h = '<span class="bimestres">';
  for (var i = 1; i <= 6; i++) {
    var clase = conOrdinaria.indexOf(i) >= 0 ? 'si' :
                (i <= cerrados ? 'no' : 'pendiente');
    h += '<i class="' + clase + '" title="' + NOMBRE_BIMESTRE[i] +
         (clase === 'pendiente' ? ', en curso o por venir' : '') + '"></i>';
  }
  return h + '</span>';
}

var NOMBRE_BIMESTRE = {1: 'enero y febrero', 2: 'marzo y abril',
                       3: 'mayo y junio', 4: 'julio y agosto',
                       5: 'septiembre y octubre', 6: 'noviembre y diciembre'};

/* solo se marca pasado el umbral, todas las localidades tienen algún número aquí */
function silencio(dias) {
  if (dias === null) return '<span class="neutro">sin sesiones</span>';
  var texto = dias + (dias === 1 ? ' día' : ' días');
  if (dias > D.resumen.dias_alerta) {
    return '<span class="pastilla mal">' + texto + '</span>';
  }
  return '<span class="neutro">' + texto + '</span>';
}

function franja(id, casillas) {
  var nodo = document.getElementById(id);
  if (!nodo) return;
  nodo.innerHTML = casillas.map(function (c) {
    return '<div class="casilla">' +
      '<span class="rotulo">' + c.rot + '</span>' +
      '<div class="valor">' + c.v + '</div>' +
      '<div class="glosa">' + c.glosa + '</div></div>';
  }).join('');
}

/* --------------------------------------------------------------- portada */

function pintarCorte() {
  var nodo = document.getElementById('corte-aviso');
  if (!nodo) return;
  nodo.innerHTML = 'La fecha de corte es el <b>' + D.corte + '</b>: el día ' +
    'en que sesionó el último COLJ registrado.';
}

function listaAnios(anios) {
  if (anios.length < 2) return String(anios[0]);
  return anios.slice(0, -1).join(', ') + ' y ' + anios[anios.length - 1];
}

function tituloZoom() {
  return D.abierto ? 'Zoom año en curso' : 'Zoom ' + D.anio;
}

function pintarCampos() {
  var r = D.resumen;
  var campos = [
    {href: 'html/estadisticas.html', num: '1', titulo: 'Estadísticas generales',
     glosa: 'Las sesiones de ' + listaAnios(D.anios_serie) +
            ' en las veinte localidades.'},
    {href: 'html/zoom.html', num: '2', titulo: tituloZoom(),
     glosa: 'Cómo va cada localidad en ' + D.anio + '.'},
    {href: 'html/enlaces.html', num: '3',
     titulo: 'Enlaces generales para el análisis de los COLJ', glosa: ''}
  ];
  var nodo = document.getElementById('campos');
  if (!nodo) return;
  nodo.innerHTML = campos.map(function (c) {
    return '<a class="campo" href="' + c.href + '">' +
      '<div class="titulo-campo"><span class="num">' + c.num + '.</span>' +
      c.titulo + '</div>' +
      (c.glosa ? '<div class="glosa-campo">' + c.glosa + '</div>' : '') + '</a>';
  }).join('');
}

/* el asterisco marca el año abierto, todavía puede recibir actas */
function pintarFranjaAnios() {
  var t = D.totales_serie;
  var glosas = {2024: 'Año completo, con sesiones mensuales.',
                2025: 'Año completo, ya con sesiones ordinarias bimensuales.'};
  franja('franja-anios', D.anios_serie.map(function (a) {
    var delTablero = a === D.anio;
    return {
      v: t['a' + a] + (delTablero && D.abierto ? '*' : ''),
      rot: 'Actas ' + a,
      glosa: !delTablero ? (glosas[a] || 'Año completo.') :
        (D.abierto ? 'Año en curso' : 'Año completo') +
        ', con corte al ' + D.corte + '.'
    };
  }));
}

function pintarSerie() {
  var anios = D.anios_serie;
  var celdas = function (fila) {
    return anios.map(function (a) {
      return '<td>' + fila['a' + a] + '</td>';
    }).join('');
  };
  var filas = D.serie.map(function (l) {
    return '<tr><td>' + l.localidad + '</td>' + celdas(l) + '</tr>';
  }).join('');
  document.getElementById('tabla-serie').innerHTML = filas +
    '<tr class="total"><td>Total</td>' + celdas(D.totales_serie) + '</tr>';
}

/* dentro de innerHTML &reg= o &para= se leen como entidades y rompen el enlace sin avisar */
function escaparUrl(u) {
  return String(u).replace(/&/g, '&amp;').replace(/"/g, '%22');
}

function fichaEnlace(e) {
  var cuerpo = '<div class="nombre-enlace">' + e.nombre + '</div>' +
    '<div class="glosa">' + e.glosa + '</div>';
  if (e.url) {
    return '<a class="enlace" href="' + escaparUrl(e.url) + '" target="_blank" ' +
      'rel="noopener">' + cuerpo +
      '<span class="ir">Abrir &rarr;</span></a>';
  }
  return '<div class="enlace">' + cuerpo +
    '<span class="marca-pendiente">Dirección por definir</span></div>';
}

function pintarEnlaces() {
  [['enlaces-publicos', 'publico'], ['enlaces-restringidos', 'restringido']]
    .forEach(function (grupo) {
      var nodo = document.getElementById(grupo[0]);
      if (!nodo) return;
      var fichas = D.enlaces.filter(function (e) {
        return e.acceso === grupo[1];
      });
      nodo.innerHTML = fichas.map(fichaEnlace).join('');
      // un grupo sin enlaces se esconde con su título, para no dejar un rótulo solo
      var rotulo = nodo.previousElementSibling;
      var visible = fichas.length ? '' : 'none';
      nodo.style.display = visible;
      if (rotulo && rotulo.classList.contains('rotulo-seccion')) {
        rotulo.style.display = visible;
      }
    });
}

// cuentan como sesión porque se convocaron y tienen acta, la nota dice que no se hicieron
function sinQuorum(n) {
  if (!n) return '';
  return n === 1 ? ' Una no se realizó por falta de quórum.'
                 : ' De ellas, ' + n + ' no se realizaron por falta de quórum.';
}

function pintarPanorama() {
  var r = D.resumen;
  franja('franja-general', [
    {v: r.sesiones_formulario, rot: 'Sesiones reportadas',
     glosa: r.ordinarias + ' ordinarias y ' + r.extraordinarias +
            ' extraordinarias en las 20 localidades.' + sinQuorum(r.sin_quorum)},
    {v: r.al_dia_sesiones + ' de 20', rot: 'Localidades al día en sesiones',
     glosa: 'Reportaron las ' + r.ordinarias_exigidas +
            ' sesiones ordinarias que se esperan al corte.'}
  ]);
}

/* ------------------------------------------------------- páginas internas */

function pintarPeriodicidad() {
  var filas = D.localidades.map(function (l) {
    return '<tr>' +
      '<td>' + l.localidad + '</td>' +
      '<td>' + bimestres(l.bimestres_con_ordinaria, l.bimestres_exigidos) +
      '</td>' +
      '<td>' + (l.faltan_ordinarias
                ? '<span class="pastilla mal">' + l.ordinarias + ' de ' +
                  l.ordinarias_exigidas + '</span>'
                : '<span class="neutro">' + l.ordinarias + '</span>') +
      '</td>' +
      '<td>' + l.extraordinarias + '</td>' +
      '<td>' + l.sesiones_formulario +
        (l.sin_quorum.length ? '<sup>*</sup>' : '') + '</td>' +
      '<td>' + silencio(l.dias_sin_sesionar) + '</td></tr>';
  }).join('');
  var conNota = D.localidades.filter(function (l) {
    return l.sin_quorum.length;
  });
  document.getElementById('nota-sin-quorum').innerHTML = conNota.length
    ? '* El total incluye sesiones que se convocaron y no se realizaron por ' +
      'falta de quórum, según sus actas (' + conNota.map(function (l) {
        return l.localidad + ', ' + l.sin_quorum.join(' y ');
      }).join('; ') + '). Se cuentan porque se convocaron y tienen acta.'
    : '';
  var r = D.resumen;
  document.getElementById('tabla-periodicidad').innerHTML = filas +
    '<tr class="total"><td>Total</td><td></td>' +
    '<td>' + r.ordinarias + '</td>' +
    '<td>' + r.extraordinarias + '</td>' +
    '<td>' + r.sesiones_formulario + '</td>' +
    '<td></td></tr>';

  // va en la leyenda y no en el total, esa fila solo suma columnas
  var aviso = document.getElementById('resumen-silencio');
  if (aviso) {
    aviso.innerHTML = r.en_silencio
      ? 'Al corte, ' + r.en_silencio + (r.en_silencio === 1 ? ' localidad.' : ' localidades.')
      : 'Al corte, ninguna.';
  }
}

function miles(n) {
  var s = String(n), salida = '';
  while (s.length > 3) {
    salida = '.' + s.slice(-3) + salida;
    s = s.slice(0, -3);
  }
  return s + salida;
}
function mayuscula(t) { return t.charAt(0).toUpperCase() + t.slice(1); }
function enumerar(lista) {
  if (lista.length < 2) return lista.join('');
  return lista.slice(0, -1).join(', ') + ' y ' + lista[lista.length - 1];
}

function pintarConsulta() {
  var selLoc = document.getElementById('filtro-localidad');
  if (!selLoc) return;
  var selDesde = document.getElementById('filtro-desde');
  var selHasta = document.getElementById('filtro-hasta');
  var selTipo = document.getElementById('filtro-tipo');
  var selOrden = document.getElementById('filtro-orden');
  var quitar = document.getElementById('quitar-filtros');
  var tabla = document.getElementById('tabla-consulta');
  var M = D.meses;
  var nombres = M.nombres_consulta;
  // alfabético y no el orden oficial, así se buscan
  var todas = D.localidades.map(function (l) { return l.localidad; })
    .sort(function (a, b) { return a.localeCompare(b, 'es'); });

  selLoc.innerHTML = '<option value="">Todas</option>' +
    todas.map(function (l) { return '<option>' + l + '</option>'; }).join('');
  var opciones = nombres.map(function (n, i) {
    return '<option value="' + (i + 1) + '">' + mayuscula(n) + '</option>';
  }).join('');
  selDesde.innerHTML = opciones;
  selHasta.innerHTML = opciones;
  // el valor es el rótulo que trae la sesión, no el texto de la opción
  selTipo.innerHTML = '<option value="">Todas</option>' +
    '<option value="Ordinaria">Ordinarias</option>' +
    '<option value="Extraordinaria">Extraordinarias</option>';
  // la lista y el clic en los títulos comparten el mismo orden
  // nombres y fechas arrancan de menor a mayor, cifras de mayor a menor
  var COLUMNAS = [
    {id: 'localidad', rot: 'Localidad', asc: 'A a Z', desc: 'Z a A'},
    {id: 'numero', rot: 'Sesión', corto: 'N.º', asc: 'primera a última',
     desc: 'última a primera'},
    {id: 'fecha', rot: 'Fecha', asc: 'más antigua primero',
     desc: 'más reciente primero'},
    {id: 'tipo', rot: 'Tipo', asc: 'ordinarias primero',
     desc: 'extraordinarias primero'},
    {id: 'asistencias', rot: 'Asistentes', corto: 'Asist.', cifra: true,
     asc: 'de menos a más', desc: 'de más a menos'},
    {id: 'jovenes', rot: 'Jóvenes', corto: 'Jóv.', cifra: true,
     asc: 'de menos a más', desc: 'de más a menos'}
  ];
  selOrden.innerHTML = COLUMNAS.map(function (c) {
    var sentidos = c.cifra ? ['desc', 'asc'] : ['asc', 'desc'];
    return sentidos.map(function (s) {
      return '<option value="' + c.id + '-' + s + '">' + c.rot + ' (' + c[s] +
        ')</option>';
    }).join('');
  }).join('');
  function esCifra(id) {
    return COLUMNAS.some(function (c) { return c.id === id && c.cifra; });
  }
  var RANGO_TIPO = {'Ordinaria': 0, 'Extraordinaria': 1};
  var TIPO_CORTO = {'Ordinaria': 'Ord.', 'Extraordinaria': 'Extra.'};
  function conCorto(largo, corto) {
    return corto ? '<span class="largo">' + largo + '</span>' +
      '<span class="corto">' + corto + '</span>' : largo;
  }
  function comparar(id, a, b) {
    if (id === 'localidad') return a.localidad.localeCompare(b.localidad, 'es');
    if (id === 'tipo') return (RANGO_TIPO[a.tipo] === undefined ? 2 : RANGO_TIPO[a.tipo]) -
      (RANGO_TIPO[b.tipo] === undefined ? 2 : RANGO_TIPO[b.tipo]);
    if (id === 'fecha') return (a.mes * 100 + a.dia) - (b.mes * 100 + b.dia);
    return a[id] - b[id];
  }
  // flechas en SVG, el iPhone pinta la flecha doble como emoji
  var TRAZOS_FLECHA = {
    asc: 'M4 11V1.5M1 4.5l3-3 3 3',
    desc: 'M4 1v9.5M1 7.5l3 3 3-3',
    ambas: 'M4 1.5v9M1.5 4l2.5-2.5L6.5 4M1.5 8l2.5 2.5L6.5 8'
  };
  function flechaOrden(sentido) {
    return '<svg class="flecha" viewBox="0 0 8 12" aria-hidden="true">' +
      '<path d="' + TRAZOS_FLECHA[sentido] + '" fill="none"' +
      ' stroke="currentColor" stroke-width="1.5" stroke-linecap="round"' +
      ' stroke-linejoin="round"/></svg>';
  }
  var orden;

  function valoresIniciales() {
    selLoc.value = '';
    selDesde.value = '1';
    selHasta.value = String(nombres.length);
    selTipo.value = '';
    orden = {id: 'localidad', asc: true};
  }

  function actualizar(cambio) {
    var desde = +selDesde.value, hasta = +selHasta.value;
    if (desde > hasta) {
      if (cambio === selHasta) { desde = hasta; selDesde.value = desde; }
      else { hasta = desde; selHasta.value = hasta; }
    }
    var loc = selLoc.value, tipo = selTipo.value;
    var lista = M.sesiones.filter(function (s) {
      return s.mes >= desde && s.mes <= hasta && (!loc || s.localidad === loc) &&
        (!tipo || s.tipo === tipo);
    });
    function deTipo(cuantas) {
      if (!tipo) return '';
      return ' ' + tipo.toLowerCase() + (cuantas === 1 ? '' : 's');
    }

    var tA = 0, tJ = 0, conSesion = {};
    lista.forEach(function (s) {
      tA += s.asistencias; tJ += s.jovenes; conSesion[s.localidad] = true;
    });
    var n = lista.length;
    var periodo = desde === hasta ? 'en ' + nombres[desde - 1]
      : 'de ' + nombres[desde - 1] + ' a ' + nombres[hasta - 1];
    var sesiones = '<b>' + n + (n === 1 ? ' sesión' : ' sesiones') +
      deTipo(n) + '</b>';
    // promedio y no total, el total suma participaciones y se lee como personas distintas
    var pA = n ? Math.round(tA / n) : 0, pJ = n ? Math.round(tJ / n) : 0;
    var deJovenes = pJ ? pJ + (pJ === 1 ? ' de ellos joven.' : ' de ellos jóvenes.')
      : (tJ ? 'menos de uno de ellos joven.' : 'ninguno joven.');
    var cifras = n === 1
      ? ', con ' + tA + ' asistentes, ' + deJovenes
      : ', con un promedio de ' + pA + ' asistentes por sesión, ' + deJovenes;
    var texto;
    if (loc) {
      texto = n ? loc + ' tuvo ' + sesiones + ' ' + periodo + cifras
                : loc + ' no tuvo sesiones' + deTipo(2) + ' ' + periodo + '.';
    } else if (!n) {
      texto = mayuscula(periodo) + ' no hubo sesiones' + deTipo(2) + '.';
    } else {
      var nLoc = Object.keys(conSesion).length;
      var faltan = todas.filter(function (l) { return !conSesion[l]; });
      texto = mayuscula(periodo) + ' hubo ' + sesiones + ' en <b>' + nLoc +
        (nLoc === 1 ? ' localidad' : ' localidades') + '</b>' + cifras +
        '<span class="sin-sesion">' + (faltan.length
          ? 'Sin sesión' + deTipo(1) + ' en ese periodo: ' + enumerar(faltan) + '.'
          : tipo
            ? 'Las ' + todas.length + ' localidades tuvieron sesión' + deTipo(1) +
              ' en ese periodo.'
            : 'Las ' + todas.length + ' localidades sesionaron en ese periodo.') +
        '</span>';
    }
    document.getElementById('resumen-consulta').innerHTML = texto;

    if (cambio === selOrden) {
      var partes = selOrden.value.split('-');
      orden = {id: partes[0], asc: partes[1] === 'asc'};
    }
    selOrden.value = orden.id + '-' + (orden.asc ? 'asc' : 'desc');

    var cambiado = loc || tipo || desde !== 1 || hasta !== nombres.length ||
      orden.id !== 'localidad' || !orden.asc;
    quitar.style.visibility = cambiado ? 'visible' : 'hidden';

    var conLoc = !loc, conTipo = !tipo;
    lista.sort(function (a, b) {
      var d = comparar(orden.id, a, b);
      if (!orden.asc) d = -d;
      return d || comparar('localidad', a, b) || comparar('fecha', a, b);
    });
    var visibles = COLUMNAS.filter(function (c) {
      return (conLoc || c.id !== 'localidad') && (conTipo || c.id !== 'tipo');
    });
    var cab = visibles.map(function (c) {
      var activa = c.id === orden.id;
      var flecha = flechaOrden(activa ? (orden.asc ? 'asc' : 'desc') : 'ambas');
      return '<th' + (activa ? ' aria-sort="' +
          (orden.asc ? 'ascending' : 'descending') + '"' : '') + '>' +
        '<button type="button" class="ordenar' + (activa ? ' activa' : '') +
        '" data-col="' + c.id + '" aria-label="' + c.rot + '">' +
        conCorto(c.rot, c.corto) + flecha + '</button></th>';
    }).join('');
    var filas = lista.map(function (s) {
      return '<tr>' + (conLoc ? '<td>' + s.localidad + '</td>' : '') +
        '<td>' + s.numero + '</td>' +
        '<td class="sin-corte">' + s.dia +
        conCorto(' de ' + nombres[s.mes - 1], ' ' + nombres[s.mes - 1].slice(0, 3)) +
        (s.sin_quorum ? '<sup>*</sup>' : '') + '</td>' +
        (conTipo ? '<td class="sin-corte">' + conCorto(s.tipo, TIPO_CORTO[s.tipo]) +
          '</td>' : '') +
        '<td>' + miles(s.asistencias) + '</td>' +
        '<td>' + miles(s.jovenes) + '</td></tr>';
    }).join('');
    var vacias = new Array(visibles.length - 2).join('<td></td>');
    tabla.className = conLoc ? '' : 'una-localidad';
    tabla.innerHTML = '<thead><tr>' + cab + '</tr></thead><tbody>' + filas +
      '<tr class="total"><td>Promedio</td>' + vacias +
      '<td>' + (n ? pA : '') + '</td>' +
      '<td>' + (n ? pJ : '') + '</td></tr>' +
      '</tbody>';
    tabla.parentNode.style.display = n ? '' : 'none';
    document.getElementById('nota-consulta-quorum').innerHTML =
      lista.some(function (s) { return s.sin_quorum; })
        ? '* Sesión convocada que no se realizó por falta de quórum, según su acta.'
        : '';
  }

  [selLoc, selDesde, selHasta, selTipo, selOrden].forEach(function (s) {
    s.addEventListener('change', function () { actualizar(s); });
  });
  tabla.addEventListener('click', function (e) {
    var boton = e.target.closest('button.ordenar');
    if (!boton) return;
    var id = boton.getAttribute('data-col');
    orden = orden.id === id ? {id: id, asc: !orden.asc}
                            : {id: id, asc: !esCifra(id)};
    actualizar(null);
    // al repintar se pierde el foco, vuelve al título para quien usa teclado
    var nuevo = tabla.querySelector('button[data-col="' + id + '"]');
    if (nuevo) nuevo.focus();
  });
  quitar.addEventListener('click', function () {
    valoresIniciales();
    actualizar(null);
  });
  valoresIniciales();
  actualizar(null);
}

"""


# -------------------------------------------------------------- plantillas

ESQUELETO = """<!DOCTYPE html>
<html lang="es-CO">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>%(pestana)s</title>
<link rel="stylesheet" href="%(raiz)srecursos/tablero.css">
</head>
<body>

<img class="banner" src="%(raiz)s%(banner)s"
     alt="Juventud en acción. Innovación para el seguimiento y la participación.
          Distrito Joven, Secretaría Distrital de Integración Social, Bogotá">

%(cabecera)s%(contenedor)s

<img class="marca-pie" src="%(raiz)s%(marca)s"
     alt="Distrito Joven, Secretaría Distrital de Integración Social">

<script src="%(raiz)sdatos/datos_colj.js"></script>
<script src="%(raiz)srecursos/tablero.js"></script>
<script>pintarCorte();%(llamada)s</script>
</body>
</html>
"""


REDIRECCION_PERIODICIDAD = """<!DOCTYPE html>
<html lang="es-CO">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="refresh" content="0; url=zoom.html">
<title>Periodicidad de las sesiones · COLJ</title>
</head>
<body>
<p>La periodicidad de las sesiones ahora está en
   <a href="zoom.html">la página del año</a>.</p>
</body>
</html>
"""


def envoltura(pestana, pagina, llamada, es_portada=False, con_corte=False):
    """la portada va en la raíz y las demás en html/, por eso el ../"""
    raiz = "" if es_portada else "../"
    volver = ("" if es_portada else
              '  <a class="volver" href="../index.html">&larr; Inicio</a>\n')
    if es_portada:
        cabecera = pagina["titulo"]
    else:
        # vacío a propósito, lo llena tablero.js con la fecha de corte
        aviso = ('  <p class="corte-aviso" id="corte-aviso"></p>\n'
                 if con_corte else "")
        cabecera = ('<div class="titulo-zona">\n%s%s%s</div>\n'
                    % (volver, pagina["titulo"], aviso))
    # sin cuerpo no va el contenedor, vacío deja un espacio muerto antes del pie
    contenedor = ("" if not pagina["cuerpo"].strip()
                  else '\n<div class="container">%s</div>\n' % pagina["cuerpo"])
    return ESQUELETO % {"pestana": pestana, "banner": BANNER, "raiz": raiz,
                        "marca": MARCA_PIE, "cabecera": cabecera,
                        "contenedor": contenedor, "llamada": llamada}


def anios_guardados():
    if not ABIERTO:
        return []
    return sorted(int(n) for n in os.listdir(RAIZ_TABLERO)
                  if re.fullmatch(r"20\d\d", n) and int(n) < ANIO
                  and os.path.exists(os.path.join(RAIZ_TABLERO, n,
                                                  "index.html")))


def pagina_portada(ultima_carga, ultima_sesion):
    anteriores = anios_guardados()
    enlaces = ("" if not anteriores else
               "\n      <span>Años anteriores: %s</span>"
               % ", ".join('<a href="%d/index.html">%d</a>' % (a, a)
                           for a in anteriores))
    titulo = """<div class="portada">
  <div class="col-izq">
    <h1>COLJ</h1>
    <p class="nombre-largo">Comités Operativos Locales de Juventud</p>
    <p class="seguimiento">Seguimiento</p>
    <p class="ultimo-registro">
      <span>Última acta cargada al formulario: <b>%s</b></span>
      <span>Último comité registrado: <b>%s</b></span>%s
    </p>
  </div>

  <div class="col-der">
    <p class="instruccion">Haz clic en un campo para entrar</p>
    <div class="campos" id="campos"></div>
  </div>
</div>
""" % (ultima_carga, ultima_sesion, enlaces)
    return {"titulo": titulo, "cuerpo": ""}


def pagina_estadisticas():
    titulo = """  <h1>Estadísticas generales</h1>
  <p class="intro">Actas archivadas en las %s vigencias.</p>
""" % EN_LETRA.get(len(ANIOS_SERIE), str(len(ANIOS_SERIE)))
    cabecera = "".join("\n          <th>Actas %d%s</th>"
                       % (a, "*" if a == ANIO and ABIERTO else "")
                       for a in ANIOS_SERIE)
    cuerpo = """
  <div class="franja" id="franja-anios"></div>

  <p class="nota-general"><strong>Nota:</strong> En 2025 se pasó de sesiones
     mensuales a ordinarias bimensuales, así que el mínimo esperado bajó de
     doce a seis al año.</p>

  <div class="rotulo-seccion">
    <h2>Por localidad</h2>
    <p>Número de sesiones con sus actas de asistencia.</p>
  </div>
  <div class="tarjeta tabla-ancha">
    <table>
      <thead>
        <tr>
          <th>Localidad</th>CABECERA_ANIOS
        </tr>
      </thead>
      <tbody id="tabla-serie"></tbody>
    </table>
  </div>
"""
    cuerpo = cuerpo.replace("CABECERA_ANIOS", cabecera)
    return {"titulo": titulo, "cuerpo": cuerpo}


def pagina_zoom():
    titulo = """  <h1>%s</h1>
  <p class="intro">Cómo va cada localidad en %d.</p>
""" % (TITULO_ZOOM, ANIO)
    cuerpo = """
  <div class="rotulo-seccion">
    <h2>El panorama general</h2>
  </div>
  <div class="franja" id="franja-general"></div>
""" + seccion_periodicidad()
    return {"titulo": titulo, "cuerpo": cuerpo}


def pagina_enlaces():
    titulo = """  <h1>Enlaces</h1>
"""
    cuerpo = """
  <div class="rotulo-seccion">
    <h2>Enlaces públicos</h2>
  </div>
  <div class="rejilla" id="enlaces-publicos"></div>
  <div class="rotulo-seccion">
    <h2>Enlaces con acceso restringido</h2>
  </div>
  <div class="rejilla" id="enlaces-restringidos"></div>
"""
    return {"titulo": titulo, "cuerpo": cuerpo}


def seccion_periodicidad():
    rotulo = """
  <div class="rotulo-seccion">
    <h2>Periodicidad de las sesiones</h2>
    <p>El reglamento fija sesiones ordinarias cada dos meses, así que al corte
       se le piden %s a cada localidad. Las extraordinarias son adicionales y
       no cuentan para ese mínimo.</p>
  </div>
""" % EN_LETRA.get(ORDINARIAS_EXIGIDAS, ORDINARIAS_EXIGIDAS)
    cuerpo = """
  <p class="nota-general"><strong>Bimestre fijo o móvil.</strong> El Decreto
     647 de 2025 (artículo 137) dice que los COLJ se reúnen de manera
     ordinaria "una (1) vez cada dos (2) meses", sin partir el año en
     bimestres de calendario. La columna de sesiones ordinarias muestra si se
     cumplió; los cuadros, en qué bimestres hubo sesión ordinaria.</p>

  <div class="leyenda">
    <div><span class="punto bien"></span>Bimestre con sesión ordinaria</div>
    <div><span class="punto sin"></span>Bimestre sin sesión ordinaria</div>
    <div><span class="punto pendiente"></span>Bimestre en curso o por venir</div>
    <div>Días sin reunirse al corte, contando las extraordinarias. Se marca al
      pasar de dos meses. <span id="resumen-silencio"></span></div>
  </div>
  <div class="tarjeta tabla-ancha">
    <table>
      <thead>
        <tr>
          <th>Localidad</th>
          <th>Ritmo en el año<br>""" + " · ".join(
              ABREV_BIMESTRE[b] for b in range(1, 7)) + """</th>
          <th>Sesiones<br>ordinarias</th>
          <th>Sesiones<br>extraordinarias</th>
          <th>Total<br>sesiones</th>
          <th>Días sin<br>reunirse al corte</th>
        </tr>
      </thead>
      <tbody id="tabla-periodicidad"></tbody>
    </table>
  </div>
  <p class="nota-tabla" id="nota-sin-quorum"></p>

  <div class="rotulo-seccion">
    <h2>Consulta por mes y localidad</h2>
    <p>Filtra por localidad, rango de meses o tipo de sesión, solos o
       combinados, y elige cómo ordenar la tabla (también con un clic en el
       título de cada columna). Las cifras
       de asistentes son las de la última carga de cada sesión, y el promedio
       es por sesión. El número de sesión va por fecha en cada localidad durante
       el año y no cambia al filtrar.</p>
  </div>
  <div class="filtros">
    <label>Localidad <select id="filtro-localidad"></select></label>
    <label>Desde <select id="filtro-desde"></select></label>
    <label>Hasta <select id="filtro-hasta"></select></label>
    <label class="tipo">Tipo de sesión <select id="filtro-tipo"></select></label>
    <label>Ordenar por <select id="filtro-orden"></select></label>
    <button type="button" class="quitar" id="quitar-filtros">Quitar filtros</button>
  </div>
  <p class="resumen-consulta" id="resumen-consulta"></p>
  <div class="tarjeta tabla-ancha tabla-consulta">
    <table id="tabla-consulta"></table>
  </div>
  <p class="nota-tabla" id="nota-consulta-quorum"></p>
"""
    return rotulo + cuerpo


# ------------------------------------------------------------------ salida

def css_de_fuentes():
    """fuentes en base64 dentro del CSS, el navegador bloquea por CORS las fuentes desde file://"""
    reglas = []
    for familia, peso, estilo, archivo in FUENTES:
        ruta = os.path.join(CARPETA_FUENTES, archivo)
        if not os.path.exists(ruta):
            print("  aviso: falta la fuente %s, el tablero usará la del "
                  "sistema" % archivo, file=sys.stderr)
            continue
        with open(ruta, "rb") as f:
            datos = base64.b64encode(f.read()).decode("ascii")
        reglas.append(
            "@font-face{font-family:'%s';font-style:%s;font-weight:%s;"
            "font-display:swap;"
            "src:url(data:font/woff2;base64,%s) format('woff2');}"
            % (familia, estilo, peso, datos))
    return "\n".join(reglas)


SITIO = ["index.html", "html", "recursos", "datos", "imagenes"]


def copiar_sitio(destino):
    """los programas y lo que se edita a mano no se copian, son uno solo para todos los años"""
    os.makedirs(destino, exist_ok=True)
    for nombre in SITIO:
        origen = os.path.join(RAIZ_TABLERO, nombre)
        if os.path.isdir(origen):
            shutil.copytree(origen, os.path.join(destino, nombre),
                            dirs_exist_ok=True)
        elif os.path.exists(origen):
            shutil.copy2(origen, os.path.join(destino, nombre))


def guardar_anios_cerrados():
    """copia el año que cerró a su carpeta y lo regenera como año completo, una sola vez"""
    for anio in range(PRIMER_ANIO, ANIO):
        carpeta = os.path.join(RAIZ_TABLERO, str(anio))
        if not os.path.exists(json_completo(anio)) or os.path.isdir(carpeta):
            continue
        print("El tablero pasa a %d. Se guarda el de %d en %s\n"
              % (ANIO, anio, carpeta))
        copiar_sitio(carpeta)
        sys.stdout.flush()
        subprocess.run([sys.executable, os.path.abspath(__file__),
                        "--anio", str(anio), "--cerrado"], cwd=RAIZ_TABLERO,
                       check=True)
        print("\nSigue el tablero de %d.\n" % ANIO)


# lista de lo que sí se publica, así una cifra nueva no llega al sitio por descuido
RESUMEN_PUBLICO = ["sesiones_formulario", "sin_quorum", "ordinarias",
                   "extraordinarias", "al_dia_sesiones", "en_silencio",
                   "dias_alerta", "ordinarias_exigidas"]
LOCALIDAD_PUBLICA = ["localidad", "sesiones_formulario", "sin_quorum",
                     "ordinarias",
                     "extraordinarias", "bimestres_con_ordinaria",
                     "bimestres_exigidos", "ordinarias_exigidas",
                     "faltan_ordinarias", "dias_sin_sesionar"]
MESES_PUBLICO = ["sesiones", "nombres_consulta"]

# se borran del sitio para que no sigan en línea
PAGINAS_RETIRADAS = ["documentos.html", "pendientes.html", "ajustes.html",
                     "detalle.html"]


def datos_publicos(datos):
    return {
        "anio": datos["anio"], "abierto": datos["abierto"],
        "anios_serie": datos["anios_serie"], "corte": datos["corte"],
        "resumen": {k: datos["resumen"][k] for k in RESUMEN_PUBLICO},
        "localidades": [{k: loc[k] for k in LOCALIDAD_PUBLICA}
                        for loc in datos["localidades"]],
        "serie": datos["serie"], "totales_serie": datos["totales_serie"],
        "meses": {k: datos["meses"][k] for k in MESES_PUBLICO},
        "enlaces": datos["enlaces"],
    }


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    print("Año del tablero: %d (%s)\n"
          % (ANIO, "pedido con --anio" if anio_pedido() else
             "el de la sesión más reciente del formulario"))
    if ABIERTO:
        guardar_anios_cerrados()
    elif not os.path.isdir(RAIZ_SITIO):
        copiar_sitio(RAIZ_SITIO)
    datos = construir()
    r = datos["resumen"]

    for carpeta in (CARPETA_DATOS, CARPETA_RECURSOS):
        os.makedirs(carpeta, exist_ok=True)

    # ---- datos completos, con ajustes y pendientes, fuera del sitio
    with open(json_completo(ANIO), "w", encoding="utf-8") as f:
        json.dump(datos, f, ensure_ascii=False, indent=2)
    # ---- datos públicos, para el navegador
    with open(os.path.join(CARPETA_DATOS, "datos_colj.js"),
              "w", encoding="utf-8") as f:
        f.write("/* Datos del tablero COLJ %d. Se entrega como .js y no como\n"
                % ANIO)
        f.write("   .json porque el navegador bloquea fetch sobre file://, y\n"
                "   este tablero se abre con doble clic desde el disco.\n"
                "   Lo genera programas/generar_tablero_calidad_colj.py:\n"
                "   no editar a mano. */\n")
        f.write("window.DATOS_COLJ = ")
        json.dump(datos_publicos(datos), f, ensure_ascii=False)
        f.write(";\n")

    # ---- recursos comunes
    with open(os.path.join(CARPETA_RECURSOS, "tablero.css"),
              "w", encoding="utf-8") as f:
        f.write(css_de_fuentes())
        f.write("\n")
        f.write(CSS)
    with open(os.path.join(CARPETA_RECURSOS, "tablero.js"),
              "w", encoding="utf-8") as f:
        f.write(JS_COMUN)

    # ---- las cuatro páginas
    paginas = [
        ("index.html", "Revisión COLJ %d" % ANIO,
         pagina_portada(datos["ultima_carga"], datos["ultima_sesion"]),
         "pintarCampos();", True),
        ("estadisticas.html", "Estadísticas generales · COLJ",
         pagina_estadisticas(),
         "pintarFranjaAnios();pintarSerie();", False),
        ("zoom.html", "%s · COLJ %d" % (TITULO_ZOOM, ANIO),
         pagina_zoom(),
         "pintarPanorama();pintarPeriodicidad();pintarConsulta();", False),
        ("enlaces.html", "Enlaces · COLJ", pagina_enlaces(),
         "pintarEnlaces();", False),
    ]
    con_corte = {"estadisticas.html", "zoom.html"}
    os.makedirs(CARPETA_HTML, exist_ok=True)
    for archivo, pestana, pagina, llamada, portada in paginas:
        destino = RAIZ_SITIO if portada else CARPETA_HTML
        with open(os.path.join(destino, archivo), "w", encoding="utf-8") as f:
            f.write(envoltura(pestana, pagina, llamada, portada,
                              archivo in con_corte))

    # se conserva la dirección vieja para no romper enlaces guardados
    with open(os.path.join(CARPETA_HTML, "periodicidad.html"), "w",
              encoding="utf-8") as f:
        f.write(REDIRECCION_PERIODICIDAD)

    # páginas que quedaron en la raíz de versiones anteriores
    for archivo, _, _, _, portada in paginas:
        if portada:
            continue
        sobrante = os.path.join(RAIZ_SITIO, archivo)
        if os.path.exists(sobrante):
            os.remove(sobrante)

    # el archivo completo de cifras no se publica, vive en COLJ/programas/
    retirados = [os.path.join(CARPETA_HTML, p) for p in PAGINAS_RETIRADAS]
    retirados.append(os.path.join(CARPETA_DATOS,
                                  "calidad_colj_%d.json" % ANIO))
    for sobrante in retirados:
        if os.path.exists(sobrante):
            os.remove(sobrante)

    print("Tablero %d generado en %s" % (ANIO, RAIZ_SITIO))
    for archivo, _, _, _, portada in paginas:
        ruta = os.path.join(RAIZ_SITIO if portada else CARPETA_HTML, archivo)
        etiqueta = archivo if portada else "html/" + archivo
        print("  %-26s %4d KB"
              % (etiqueta, max(1, os.path.getsize(ruta) // 1024)))
    for ruta, etiqueta in ((os.path.join(CARPETA_RECURSOS, "tablero.css"),
                            "recursos/tablero.css"),
                           (os.path.join(CARPETA_RECURSOS, "tablero.js"),
                            "recursos/tablero.js"),
                           (os.path.join(CARPETA_DATOS, "datos_colj.js"),
                            "datos/datos_colj.js"),
                           (EXCEL_ENLACES, "actualizacion/enlaces.xlsx")):
        print("  %-26s %4d KB" % (etiqueta, max(1, os.path.getsize(ruta) // 1024)))
    print()
    # la guía anota estas cifras en su registro de actualizaciones
    print("Tablero | sesiones %d | actas %d | al día en sesiones %d de 20"
          % (r["sesiones_formulario"], r["actas"], r["al_dia_sesiones"]))
    print("No se publica | sin nada pendiente %d de 20" % r["sin_pendientes"])
    print("Datos completos, con ajustes y pendientes (no se publican): %s"
          % json_completo(ANIO))
    print("Ajustes | ya listas %d | numeración %d | recuadro %d | cifras %d"
          % (r["limpias"], r["num_problema"], r["rec_problema"],
             r["cifras_difieren"]))


if __name__ == "__main__":
    main()
