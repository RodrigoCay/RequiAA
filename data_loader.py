# -*- coding: utf-8 -*-
"""
Created on Thu Jul  9 12:44:39 2026

@author: rcayuleo
"""

"""
=========================================================
Dashboard de Compras
Carga y preparación de datos
=========================================================
"""

import difflib
import re
import unicodedata

import pandas as pd
import streamlit as st
from pathlib import Path

from config import (
    EXCEL_FILE,
    SHEET_NAME,
    COLUMNAS,
    CACHE_SECONDS,
    DETALLE_OC_FILE,
    DETALLE_OC_SHEET,
    COLUMNAS_DETALLE_OC,
    REQUISICIONES_SHEET,
    COLUMNAS_REQUISICIONES,
    COTIZACIONES_SHEET,
    COLUMNAS_COTIZACIONES,
    INFO_SHEET,
    COMITE_SHEET
)


# =====================================================
# LECTURA RÁPIDA DE EXCEL
# =====================================================
# Problema detectado (oct-2026): la hoja "Tabla Control" de
# Prueba.xlsx quedó registrada hasta la fila 1.048.576 (máximo
# de Excel) por celdas vacías con formato en las columnas
# B, F, T-W. pd.read_excel recorría el millón de filas y
# demoraba ~40 s en cada carga, aunque los datos reales son
# menos de 1.000 filas.
#
# Solución: primero se busca la última fila con datos
# (lectura en streaming que se detiene al encontrar un bloque
# largo de filas vacías) y luego se lee solo hasta ahí.

FILAS_VACIAS_PARA_CORTAR = 200


def ultima_fila_con_datos(ruta, hoja):

    from openpyxl import load_workbook

    wb = load_workbook(ruta, read_only=True, data_only=True)

    try:

        ws = wb[hoja] if isinstance(hoja, str) else wb.worksheets[hoja]

        ultima = 0

        vacias = 0

        for i, fila in enumerate(ws.iter_rows(values_only=True), start=1):

            if any(v is not None and str(v).strip() != "" for v in fila):

                ultima = i

                vacias = 0

            else:

                vacias += 1

                if vacias >= FILAS_VACIAS_PARA_CORTAR:

                    break

        return ultima

    finally:

        wb.close()


def leer_excel(ruta, hoja):

    ultima = ultima_fila_con_datos(ruta, hoja)

    # nrows no cuenta la fila de encabezado
    return pd.read_excel(

        ruta,

        sheet_name=hoja,

        nrows=max(ultima - 1, 0)

    )


# =====================================================
# FIRMA DEL ARCHIVO (para el caché)
# =====================================================
# Antes el caché expiraba cada 60 segundos y se volvía a leer
# el Excel aunque no hubiera cambiado. Ahora el caché depende
# de la fecha de modificación y tamaño del archivo: se recarga
# solo cuando se sube un Excel nuevo al repositorio.

def firma_archivo(ruta):

    ruta = Path(ruta)

    if not ruta.exists():

        return None

    info = ruta.stat()

    return (info.st_mtime_ns, info.st_size)



# =====================================================
# VALIDACIÓN DE ARCHIVO
# =====================================================

def validar_archivo():

    if not Path(EXCEL_FILE).exists():

        st.error(
            f"No se encontró **{Path(EXCEL_FILE).name}** en el repositorio. "
            "Genérelo en su PC con *actualizar_base.bat* (carpeta 'proceso') "
            "y súbalo a GitHub."
        )

        st.stop()


# =====================================================
# VALIDACIÓN COLUMNAS
# =====================================================

def validar_columnas(df):

    faltantes = []

    for columna in COLUMNAS.values():

        if columna not in df.columns:

            faltantes.append(columna)

    if faltantes:

        st.error("Faltan las siguientes columnas:")

        for c in faltantes:

            st.write(f"• {c}")

        st.stop()


# =====================================================
# LIMPIAR TEXTO
# =====================================================

def limpiar_texto(df):

    for c in df.select_dtypes(include="object").columns:

        df[c] = (

            df[c]

            .astype(str)

            .str.strip()

            .replace("nan", "")

        )

    return df


# =====================================================
# CONVERTIR FECHAS
# =====================================================

def convertir_fechas(df):

    columnas_fecha = [

        COLUMNAS["fecha_req"],

        COLUMNAS["fecha_cot"],

        COLUMNAS["fecha_oc"],

        COLUMNAS["fecha_pago"],

        COLUMNAS["fecha_entrega"]

    ]

    for c in columnas_fecha:

        df[c] = pd.to_datetime(

            df[c],

            errors="coerce"

        )

    return df


# =====================================================
# CONVERTIR MONTOS
# =====================================================

# =====================================================
# LIMPIAR MONTOS EN FORMATO MONEDA (CLP)
# =====================================================
# Si la columna ya viene como número desde Excel (float),
# NO se debe tratar como texto: astype(str) sobre 99000.0
# produce "99000.0", y al limpiar el "." pensando que es
# separador de miles se borra en realidad el punto decimal,
# dejando "990000" -- de ahí el bug del monto multiplicado
# por 10. Solo se limpia como texto si realmente viene en
# formato moneda (ej. "$99.000").

def limpiar_moneda(serie):

    # 1) Intento directo: si el valor ya es numérico -aunque la
    #    columna completa sea dtype "object" por tener alguna
    #    celda vacía o de texto en otra fila-, to_numeric lo
    #    interpreta bien tal cual, sin tocarlo como texto.

    directo = pd.to_numeric(serie, errors="coerce")

    # 2) Solo para los valores que NO se pudieron convertir
    #    directo (vienen realmente como texto con formato
    #    moneda, ej. "$99.000"), se limpia el texto y se
    #    reintenta la conversión solo para esos.

    pendientes = directo.isna() & serie.notna()

    if pendientes.any():

        limpio = (

            serie[pendientes]

            .astype(str)

            .str.replace("$", "", regex=False)

            .str.replace(" ", "", regex=False)

            .str.replace(".", "", regex=False)

            .str.replace(",", ".", regex=False)

        )

        directo.loc[pendientes] = pd.to_numeric(limpio, errors="coerce")

    return directo


def convertir_montos(df):

    monto = COLUMNAS["monto"]

    df[monto] = limpiar_moneda(df[monto])

    return df


# =====================================================
# CONVERTIR TIEMPO CICLO
# =====================================================

def convertir_tiempo(df):

    tiempo = COLUMNAS["tiempo"]

    df[tiempo] = pd.to_numeric(

        df[tiempo],

        errors="coerce"

    )

    return df


# =====================================================
# COLUMNAS AUXILIARES
# =====================================================

def crear_columnas(df):

    df["Año"] = df[COLUMNAS["fecha_req"]].dt.year

    df["Mes"] = df[COLUMNAS["fecha_req"]].dt.month_name()

    df["Mes Número"] = df[COLUMNAS["fecha_req"]].dt.month

    df["Tiene Pago"] = df[COLUMNAS["fecha_pago"]].notna()

    df["Tiene Entrega"] = df[COLUMNAS["fecha_entrega"]].notna()

    df["Monto MM"] = df[COLUMNAS["monto"]] / 1_000_000

    return df


# =====================================================
# KPIs BASE
# =====================================================

def calcular_resumen(df):

    resumen = {

        "requisiciones":

            df[COLUMNAS["requisiciones"]].nunique(),

        "cotizaciones":

            df[COLUMNAS["cotizaciones"]].nunique(),

        "oc":

            df[COLUMNAS["oc"]].nunique(),

        "monto":

            df[COLUMNAS["monto"]].sum(),

        "tiempo":

            round(

                df[COLUMNAS["tiempo"]].mean(),

                1

            ),

        "pendientes":

            len(

                df[

                    df[COLUMNAS["estado"]]

                    .isin(["Proceso Completo", "Anulado"]) == False

                ]

            ),

        "completadas":

            len(

                df[

                    df[COLUMNAS["estado"]]

                    == "Proceso Completo"

                ]

            )

    }

    return resumen


# =====================================================
# CARGA PRINCIPAL
# =====================================================

@st.cache_data(show_spinner="Cargando datos...", max_entries=2)

def _cargar_datos(firma):

    validar_archivo()

    df = leer_excel(EXCEL_FILE, SHEET_NAME)

    df.columns = (

        df.columns

        .str.strip()

    )

    validar_columnas(df)

    df = limpiar_texto(df)

    df = convertir_fechas(df)

    df = convertir_montos(df)

    df = convertir_tiempo(df)

    df = completar_entregas(df)

    df = aplicar_ajustes(df)

    df[COLUMNAS["tipo_pago"]] = df[COLUMNAS["tipo_pago"]].map(normalizar_pago)

    df = crear_columnas(df)

    return df


# =====================================================
# CARGA DETALLE DE ÍTEMS POR OC
# =====================================================
# Archivo separado en el mismo repositorio: "Detalle
# solicitudes OC.xlsx", hoja "Detalle". Se cruza con la
# tabla principal mediante la llave "N° de requisición".

@st.cache_data(show_spinner="Cargando datos...", max_entries=2)

def _cargar_detalle_oc(firma):

    if not Path(DETALLE_OC_FILE).exists():

        st.error(f"No se encontró el archivo:\n\n{DETALLE_OC_FILE}")

        st.stop()

    detalle = leer_excel(DETALLE_OC_FILE, DETALLE_OC_SHEET)

    detalle.columns = (

        detalle.columns

        .str.strip()

    )

    faltantes = [

        c for c in COLUMNAS_DETALLE_OC.values()

        if c not in detalle.columns

    ]

    if faltantes:

        st.error("Faltan las siguientes columnas en 'Detalle solicitudes OC.xlsx':")

        for c in faltantes:

            st.write(f"• {c}")

        st.stop()

    detalle = limpiar_texto(detalle)

    for col in [

        COLUMNAS_DETALLE_OC["valor_unitario"],

        COLUMNAS_DETALLE_OC["valor_neto"]

    ]:

        detalle[col] = limpiar_moneda(detalle[col])

    detalle[COLUMNAS_DETALLE_OC["cantidad"]] = pd.to_numeric(

        detalle[COLUMNAS_DETALLE_OC["cantidad"]],

        errors="coerce"

    )

    return detalle


# =====================================================
# CARGA DE ÍTEMS POR REQUISICIÓN
# =====================================================
# Mismo archivo "Detalle solicitudes OC.xlsx", hoja
# "Requisiciones". Se cruza con la tabla principal
# mediante la llave "LLave" == "Requisiciones".

@st.cache_data(show_spinner="Cargando datos...", max_entries=2)

def _cargar_requisiciones(firma):

    if not Path(DETALLE_OC_FILE).exists():

        st.error(f"No se encontró el archivo:\n\n{DETALLE_OC_FILE}")

        st.stop()

    requisiciones = leer_excel(DETALLE_OC_FILE, REQUISICIONES_SHEET)

    requisiciones.columns = (

        requisiciones.columns

        .str.strip()

    )

    faltantes = [

        c for c in COLUMNAS_REQUISICIONES.values()

        if c not in requisiciones.columns

    ]

    if faltantes:

        st.error("Faltan las siguientes columnas en la hoja 'Requisiciones':")

        for c in faltantes:

            st.write(f"• {c}")

        st.stop()

    requisiciones = requisiciones[list(COLUMNAS_REQUISICIONES.values())]

    requisiciones = limpiar_texto(requisiciones)

    requisiciones[COLUMNAS_REQUISICIONES["cantidad"]] = pd.to_numeric(

        requisiciones[COLUMNAS_REQUISICIONES["cantidad"]],

        errors="coerce"

    )

    return requisiciones


# =====================================================
# CARGA DE COTIZACIONES
# =====================================================
# Mismo archivo "Detalle solicitudes OC.xlsx", hoja
# "Cotizaciones". Se cruza con la tabla principal mediante
# la llave "LLave" == "Ordenes" (igual que el detalle de OC).

@st.cache_data(show_spinner="Cargando datos...", max_entries=2)

def _cargar_cotizaciones(firma):

    if not Path(DETALLE_OC_FILE).exists():

        st.error(f"No se encontró el archivo:\n\n{DETALLE_OC_FILE}")

        st.stop()

    cotizaciones = leer_excel(DETALLE_OC_FILE, COTIZACIONES_SHEET)

    cotizaciones.columns = (

        cotizaciones.columns

        .str.strip()

    )

    # Nota: los nombres de columna con espacios al inicio o
    # final en el Excel (ej. "tipo pago ") quedan sin ese
    # espacio tras el .str.strip() de arriba, por eso
    # COLUMNAS_COTIZACIONES en config.py los tiene sin espacio.

    faltantes = [

        c for c in COLUMNAS_COTIZACIONES.values()

        if c not in cotizaciones.columns

    ]

    if faltantes:

        st.error("Faltan las siguientes columnas en la hoja 'Cotizaciones':")

        for c in faltantes:

            st.write(f"• {c}")

        st.stop()

    cotizaciones = cotizaciones[list(COLUMNAS_COTIZACIONES.values())]

    cotizaciones = limpiar_texto(cotizaciones)

    for col in [

        COLUMNAS_COTIZACIONES["valor_un_neto"],

        COLUMNAS_COTIZACIONES["subtotal"],

        COLUMNAS_COTIZACIONES["iva"],

        COLUMNAS_COTIZACIONES["totales"]

    ]:

        cotizaciones[col] = limpiar_moneda(cotizaciones[col])

    cotizaciones[COLUMNAS_COTIZACIONES["un"]] = pd.to_numeric(

        cotizaciones[COLUMNAS_COTIZACIONES["un"]],

        errors="coerce"

    )

    c_pago = COLUMNAS_COTIZACIONES["tipo_pago"]

    if c_pago in cotizaciones:
        cotizaciones[c_pago] = cotizaciones[c_pago].map(normalizar_pago)

    return cotizaciones


# =====================================================
# FILTROS
# =====================================================

def aplicar_filtros(

        df,

        zona=None,

        contrato=None,

        empresa=None,

        empresa_compra=None,

        estado=None,

        tipo_pago=None

):

    if zona:

        df = df[df[COLUMNAS["zona"]].isin(zona)]

    if contrato:

        df = df[df[COLUMNAS["contrato"]].isin(contrato)]

    if empresa:

        df = df[df[COLUMNAS["empresa_sol"]].isin(empresa)]

    if empresa_compra:

        df = df[df[COLUMNAS["empresa_compra"]].isin(empresa_compra)]

    if estado:

        df = df[df[COLUMNAS["estado"]].isin(estado)]

    if tipo_pago:

        df = df[df[COLUMNAS["tipo_pago"]].isin(tipo_pago)]

    return df

# =====================================================
# FUNCIONES PÚBLICAS (las que usa app.py)
# =====================================================

def cargar_info():

    """Hoja "Info" de la base (fecha de actualización, totales)."""

    try:

        info = pd.read_excel(EXCEL_FILE, sheet_name=INFO_SHEET)

        return dict(zip(info.iloc[:, 0].astype(str), info.iloc[:, 1]))

    except Exception:

        return {}


def _firma_codigo():

    """
    Firma del código que calcula los datos. Va en la clave de la caché para
    que, al publicar un cambio de reglas, la app no siga mostrando estados
    calculados con la versión anterior.
    """

    carpeta = Path(__file__).resolve().parent

    return tuple(firma_archivo(carpeta / n) for n in ("data_loader.py", "config.py"))


def cargar_datos():

    # el estado depende de la base, de las fuentes de recepción, de los
    # archivos auxiliares (.csv) y del código: si cambia cualquiera, se recalcula
    from config import RECEPCION_FUENTES

    carpeta = Path(__file__).resolve().parent

    firma = (

        firma_archivo(EXCEL_FILE),

        tuple(firma_archivo(r) for r, _ in RECEPCION_FUENTES),

        tuple((f.name, firma_archivo(f)) for f in sorted(carpeta.glob("*.csv"))),

        _firma_codigo(),

    )

    return _cargar_datos(firma)


def cargar_detalle_oc():

    return _cargar_detalle_oc(firma_archivo(DETALLE_OC_FILE))


def cargar_requisiciones():

    return _cargar_requisiciones(firma_archivo(DETALLE_OC_FILE))


@st.cache_data(show_spinner=False, max_entries=2)

def _cargar_comite(firma):

    try:

        comite = pd.read_excel(EXCEL_FILE, sheet_name=COMITE_SHEET)

    except Exception:

        return pd.DataFrame()

    if "Fecha comité" in comite:

        comite["Fecha comité"] = pd.to_datetime(comite["Fecha comité"], errors="coerce")

    return comite


def cargar_comite():

    """Historial del comité de compras (una fila por requisición y comité)."""

    return _cargar_comite(firma_archivo(EXCEL_FILE))


def cargar_cotizaciones():

    return _cargar_cotizaciones(firma_archivo(DETALLE_OC_FILE))


# =====================================================
# FECHAS DE RECEPCIÓN (planilla de Antonella, hoja 2)
# =====================================================

def _hoja(xl, candidatos):

    """Primer nombre de hoja que exista (sin distinguir mayúsculas) o índice."""

    nombres = {n.strip().lower(): n for n in xl.sheet_names}

    for c in candidatos:

        if isinstance(c, int):

            if c < len(xl.sheet_names):

                return xl.sheet_names[c]

        elif c.strip().lower() in nombres:

            return nombres[c.strip().lower()]

    return None


def _fuentes_recepcion():

    """[(ruta, hoja)] de todas las fuentes que existan, en orden de prioridad."""

    from config import RECEPCION_FUENTES

    out = []

    for ruta, hojas in RECEPCION_FUENTES:

        ruta = Path(ruta)

        if not ruta.exists():

            continue

        try:

            hoja = _hoja(pd.ExcelFile(ruta), hojas)

        except Exception:

            continue

        if hoja is not None:

            out.append((ruta, hoja))

    return out


def _fecha_mixta(v):

    """Fecha que puede venir como fecha, número de serie de Excel o texto."""

    if v is None or (not isinstance(v, str) and pd.isna(v)):

        return pd.NaT

    if isinstance(v, (int, float)) and not isinstance(v, bool):

        if 20000 < v < 80000:

            return pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v))

        return pd.NaT

    if isinstance(v, str):

        return pd.to_datetime(v.strip(), errors="coerce", dayfirst=True)

    return pd.to_datetime(v, errors="coerce")


def _estado_fila(v):

    if pd.notna(_fecha_mixta(v)):

        return "Recibido"

    txt = str(v).strip().lower() if isinstance(v, str) else ""

    if "anul" in txt:

        return "Anulado"

    if "pend" in txt:

        return "Pendiente"

    return "Sin registro"


@st.cache_data(show_spinner=False, max_entries=2)

def _cargar_recepciones(ruta, hoja, firma):

    if ruta is None:

        return pd.DataFrame()

    try:

        crudo = pd.read_excel(ruta, sheet_name=hoja, header=None)

    except Exception:

        return pd.DataFrame()

    # fila de encabezados: la primera que tenga "solicitud" y "recepci"
    fila = None

    for i in range(min(20, len(crudo))):

        txt = " ".join(str(v).lower() for v in crudo.iloc[i].tolist())

        if "solicitud" in txt and "recepci" in txt:

            fila = i

            break

    if fila is None:

        return pd.DataFrame()

    d = crudo.iloc[fila + 1:].copy()

    d.columns = [str(c).strip() if pd.notna(c) else f"Unnamed_{k}" for k, c in enumerate(crudo.iloc[fila])]

    d = d.dropna(how="all")

    d = d.loc[:, ~d.columns.str.startswith("Unnamed")]

    def col(*claves, excluir=()):

        for c in d.columns:

            n = c.lower()

            if all(k in n for k in claves) and not any(e in n for e in excluir):

                return c

        return None

    c_sol = col("solicitud", excluir=("fecha",))

    # Fecha de recepción REAL: solo la columna "Fecha Recepcion". No se usan la
    # fecha esperada / probable / estimada ni las columnas de cálculo de días
    # ("de la OC a la recepcion real (K-F)"), que también dicen "recepción".
    NO_REAL = ("probable", "esperad", "estimad", "prevista", "tiempo", "de la ", "del ", "(", "dias", "días")

    c_rec = col("fecha", "recepci", excluir=NO_REAL) or col("recepci", excluir=NO_REAL)

    c_prob = next((c for c in d.columns

                   if "recepci" in c.lower() and any(k in c.lower() for k in ("probable", "esperad", "estimad", "prevista"))

                   and not any(k in c.lower() for k in ("de la ", "del ", "(", "tiempo"))), None)

    if c_sol is None or c_rec is None:

        return pd.DataFrame()

    # en SEGUIMIENTO la columna del N° de OC se titula solo "N°"
    c_oc = next((c for c in d.columns if c.lower().replace(" ", "") in ("n°", "nº", "n°oc", "nºoc")), None) \
        or col("oc", excluir=("fecha", "envío", "envio", "recepci"))

    out = pd.DataFrame({

        "N° requisición": pd.to_numeric(

            d[c_sol].astype(str).str.extract(r"^\s*(\d+)")[0], errors="coerce"),

        "Solicitud (planilla recepción)": d[c_sol].astype(str).str.strip(),

        "OC (planilla recepción)": d[c_oc] if c_oc else pd.NA,

        "Fecha despacho": d[col("despacho")].map(_fecha_mixta) if col("despacho") else pd.NaT,

        "Fecha probable recepción": d[c_prob].map(_fecha_mixta) if c_prob else pd.NaT,

        "Fecha recepción": d[c_rec].map(_fecha_mixta),

        "Estado recepción": d[c_rec].map(_estado_fila),

        "Estado comité (SEGUIMIENTO)": d[col("estado", "comit")].astype("string").str.strip() if col("estado", "comit") else pd.NA,

        "Texto recepción": d[c_rec].map(lambda v: v.strip() if isinstance(v, str) else pd.NA),

        "Comentario seguimiento": d[col("coment")].astype("string").str.strip() if col("coment") else pd.NA,

    })

    out = out[out["N° requisición"].notna()].copy()

    out["N° requisición"] = out["N° requisición"].astype(int)

    for c in ["Fecha despacho", "Fecha probable recepción", "Fecha recepción"]:

        out[c] = pd.to_datetime(out[c], errors="coerce")

    return out.reset_index(drop=True)


def cargar_recepciones():

    """
    Fechas de despacho / recepción por requisición (una fila por OC o entrega).

    Se combinan las fuentes: para cada N° de requisición se usan solo las filas
    de la fuente de mayor prioridad que la tenga (la hoja SEGUIMIENTO manda,
    aunque la fila venga sin fecha; las planillas antiguas solo completan las
    requisiciones que no aparecen en SEGUIMIENTO).
    """

    fuentes = []

    for ruta, hoja in _fuentes_recepcion():

        d = _cargar_recepciones(str(ruta), hoja, (firma_archivo(ruta), _firma_codigo()))

        if not d.empty:

            fuentes.append((f"{ruta.name} › {hoja}", d))

    # Para cada requisición manda la PRIMERA fuente que la tenga, aunque venga
    # sin fecha: si SEGUIMIENTO la lista sin "Fecha Recepcion", no está
    # recibida (no se rellena con la planilla antigua). Las planillas
    # antiguas solo cubren requisiciones que SEGUIMIENTO no trae.
    elegida = {}

    for k, (nombre, d) in enumerate(fuentes):

        for n in d["N° requisición"].unique():

            elegida.setdefault(n, k)

    partes, usadas = [], []

    for k, (nombre, d) in enumerate(fuentes):

        sel = d[d["N° requisición"].map(elegida) == k]

        if len(sel):

            partes.append(sel)

            usadas.append(f"{nombre} ({sel['N° requisición'].nunique()} requisiciones)")

    if not partes:

        return pd.DataFrame()

    df = pd.concat(partes, ignore_index=True)

    df.attrs["fuente"] = " + ".join(usadas)

    return df


# =====================================================
# FECHA DE ENTREGA DE LA BASE
# =====================================================

def _entregas_historicas():

    """Entregas antiguas que no están en SEGUIMIENTO: {N° requisición: fecha}."""

    from config import ENTREGAS_HISTORICAS_FILE

    if not Path(ENTREGAS_HISTORICAS_FILE).exists():
        return {}

    h = pd.read_csv(ENTREGAS_HISTORICAS_FILE, sep=";", encoding="utf-8-sig", dtype=str)

    fechas = pd.to_datetime(h["Fecha de entrega"], format="%d-%m-%Y", errors="coerce")

    return {int(n): f for n, f in zip(h["N° requisición"], fechas) if pd.notna(f)}


def completar_entregas(df):

    """
    Llena "Fecha de entrega" cuando la base no la trae, con la fecha de
    recepción de la hoja SEGUIMIENTO (y, para las antiguas, el histórico).

    - Se usa la fila de la misma OC; si el N° no calza, la última recepción
      de la requisición, salvo que tenga otra fila todavía sin recibir.
    - Con fecha de entrega el estado pasa a "Proceso Completo", excepto
      "Anulado" y "Aprobación parcial" (misma regla de actualizar_base.py).
    """

    import re

    import numpy as np

    c_ent, c_est = COLUMNAS["fecha_entrega"], COLUMNAS["estado"]
    c_req, c_tie = COLUMNAS["fecha_req"], COLUMNAS["tiempo"]

    rec = cargar_recepciones()
    hist = _entregas_historicas()
    hoy = pd.Timestamp.today().normalize() + pd.Timedelta(days=1)

    filas = {}
    if not rec.empty:
        for n, oc, f, est in zip(rec["N° requisición"], rec["OC (planilla recepción)"],
                                 rec["Fecha recepción"], rec["Estado recepción"]):
            texto_oc = "" if pd.isna(oc) else re.sub(r"\.0$", "", str(oc))
            ocs = {int(x) for x in re.findall(r"\d+", texto_oc)} - {0}
            filas.setdefault(int(n), []).append((ocs, f if pd.notna(f) and f <= hoy else pd.NaT, est))

    def buscar(n, oc):
        if pd.isna(n):
            return pd.NaT
        todas = filas.get(int(n), [])
        propias = [x for x in todas if pd.notna(oc) and int(oc) in x[0]]
        usar = [x for x in (propias or todas) if x[2] != "Anulado"]
        fechas = [x[1] for x in usar if pd.notna(x[1])]
        if fechas and len(fechas) == len(usar):
            return max(fechas)
        if not any(x[2] in ("Recibido", "Anulado") for x in todas):
            return hist.get(int(n), pd.NaT)
        return pd.NaT

    numeros = pd.to_numeric(df[COLUMNAS["nro_orden"]], errors="coerce")
    ocs = (pd.to_numeric(df["N° OC"], errors="coerce") if "N° OC" in df
           else pd.Series(np.nan, index=df.index))

    nuevas = pd.to_datetime(pd.Series([buscar(n, o) for n, o in zip(numeros, ocs)], index=df.index))
    falta = df[c_ent].isna() & nuevas.notna()

    df[c_ent] = pd.to_datetime(df[c_ent]).fillna(nuevas)

    df.loc[falta & ~df[c_est].isin(["Anulado", "Aprobación parcial", "Proceso Completo"]), c_est] = "Proceso Completo"

    # Aprobación parcial: se muestra la PRIMERA entrega de la requisición y el
    # ciclo queda abierto (todavía faltan cosas por aprobar, comprar o recibir)
    parcial = df[c_est] == "Aprobación parcial"

    def primera(n):
        fechas = [x[1] for x in filas.get(int(n), []) if pd.notna(x[1])] if pd.notna(n) else []
        return min(fechas) if fechas else pd.NaT

    prim = pd.to_datetime(pd.Series([primera(n) if p else pd.NaT for n, p in zip(numeros, parcial)],
                                    index=df.index))
    df[c_ent] = prim.fillna(df[c_ent])
    df[c_tie] = df[c_tie].astype(float)
    df.loc[parcial, c_tie] = np.nan

    # si la planilla de recepción dice "anulada" y no hay ninguna entrega: Anulado
    anuladas = {n for n, x in filas.items() if x and all(e == "Anulado" for _, _, e in x)}
    df.loc[numeros.isin(anuladas) & df[c_ent].isna(), c_est] = "Anulado"
    falta = falta & ~parcial

    # tiempo de ciclo en días hábiles, igual que actualizar_base.py
    ok = falta & df[c_tie].isna() & df[c_req].notna() & (df[c_ent] >= df[c_req])
    if ok.any():
        dias = np.busday_count(
            df.loc[ok, c_req].values.astype("datetime64[D]"),
            (df.loc[ok, c_ent] + pd.Timedelta(days=1)).values.astype("datetime64[D]"))
        df[c_tie] = df[c_tie].astype(float)
        df.loc[ok, c_tie] = dias.astype(float)

    return df


def faltantes_parciales():

    """
    {LLave: texto} con lo que falta en cada "Aprobación parcial":
    OC sin recepción, ítems solicitados sin OC, saldo aprobado sin OC y la
    nota registrada en el acta. Se compara por cantidades y N° de OC, no ítem
    a ítem (los nombres cambian entre la requisición y la OC).
    """

    import re

    df = cargar_datos()
    p = df[df[COLUMNAS["estado"]] == "Aprobación parcial"]

    if p.empty:
        return {}

    rec, items, det, com = cargar_recepciones(), cargar_requisiciones(), cargar_detalle_oc(), cargar_comite()
    n_req = items.groupby(COLUMNAS_REQUISICIONES["llave"]).size()
    n_oc = det.groupby(COLUMNAS_DETALLE_OC["llave"]).size()

    def unidades(d, cols):
        return pd.to_numeric(d[cols["cantidad"]], errors="coerce").groupby(d[cols["llave"]]).sum()

    uni_req = unidades(items, COLUMNAS_REQUISICIONES)
    uni_oc = unidades(det, COLUMNAS_DETALLE_OC)

    out = {}

    for llave, g in p.groupby(COLUMNAS["ordenes"]):

        partes = []
        nro = int(g[COLUMNAS["nro_orden"]].iloc[0])
        ocs = {int(x) for x in pd.to_numeric(g["N° OC"], errors="coerce").dropna()} if "N° OC" in g else set()

        # --- OC sin recepción en SEGUIMIENTO
        r = rec[(rec["N° requisición"] == nro) & rec["Fecha recepción"].notna()] if not rec.empty else rec
        recibidas = set()
        for v in (r["OC (planilla recepción)"].dropna() if len(r) else []):
            recibidas |= {int(x) for x in re.findall(r"\d+", re.sub(r"\.0$", "", str(v)))} - {0}

        if not ocs:
            partes.append("Falta emitir OC")
        elif not len(r):
            partes.append("Sin entregas registradas")
        elif recibidas & ocs and ocs - recibidas:
            partes.append("OC sin recepción: " + ", ".join(map(str, sorted(ocs - recibidas))))
        elif recibidas and not recibidas & ocs:
            partes.append(f"La OC recibida en SEGUIMIENTO ({', '.join(map(str, sorted(recibidas)))}) "
                          f"no calza con la base ({', '.join(map(str, sorted(ocs)))})")

        # --- ítems solicitados que no están en ninguna OC (por cantidad)
        a, b = int(n_req.get(llave, 0)), int(n_oc.get(llave, 0))
        if ocs and a > b:
            partes.append(f"{b} de {a} ítems solicitados tienen OC (faltan {a - b})")
        elif ocs:
            # mismos ítems, pero quizás se aprobaron menos unidades
            u_req, u_oc = float(uni_req.get(llave, 0)), float(uni_oc.get(llave, 0))
            if u_req > u_oc > 0:
                partes.append(f"{u_oc:g} de {u_req:g} unidades solicitadas tienen OC (faltan {u_req - u_oc:g})")

        # --- saldo aprobado sin OC (último monto aprobado en el acta)
        if ocs and not com.empty and "LLave" in com:
            c = com[(com["LLave"] == llave)
                    & com["Resultado comité"].astype(str).str.lower().str.startswith("aprob")
                    & com["Monto neto comité"].notna()].sort_values("Fecha comité")
            if len(c) and "Monto Neto OC" in g:
                saldo = c["Monto neto comité"].iloc[-1] - g["Monto Neto OC"].sum()
                if saldo > 1000:
                    partes.append("Saldo aprobado sin OC: $ " + f"{saldo:,.0f}".replace(",", "."))

        if not partes:
            partes.append("Sin faltantes detectados en OC ni recepción: revisar si se puede cerrar")

        nota = g["Comentario resumen"].iloc[0] if "Comentario resumen" in g else ""
        if isinstance(nota, str) and nota.strip():
            partes.append("Nota del acta: " + " ".join(nota.split()))

        out[llave] = " · ".join(partes)

    return out


# =====================================================
# TIPO DE PAGO
# =====================================================

def normalizar_pago(v):
    """
    Unifica el tipo de pago: 'creedito' -> CREDITO; 'contada' y
    'transferencia' -> CONTADO. Lo que no se reconoce queda como viene.
    """
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return v
    t = unicodedata.normalize("NFD", str(v).lower())
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    tipos = set()
    for p in re.findall(r"[a-z]+", t):
        for modelo, tipo in (("credito", "CREDITO"), ("contado", "CONTADO"), ("transferencia", "CONTADO")):
            if difflib.SequenceMatcher(None, p, modelo).ratio() >= 0.85:
                tipos.add(tipo)
    return tipos.pop() if len(tipos) == 1 else v


# =====================================================
# AJUSTES MANUALES DE ESTADO
# =====================================================

def aplicar_ajustes(df):

    """
    Aplica ajustes_manuales.csv (N° requisición; Estado; Fecha; Nota).

    El estado del archivo manda sobre el calculado. La fecha se usa según el
    estado: "Rechazada por comité" -> fecha del último comité;
    "Proceso Completo" -> fecha de entrega. Si va vacía, no se inventa fecha.
    """

    from config import AJUSTES_FILE

    df["Ajuste manual"] = None

    if not Path(AJUSTES_FILE).exists():
        return df

    a = pd.read_csv(AJUSTES_FILE, sep=";", encoding="utf-8-sig", dtype=str)
    fechas = pd.to_datetime(a["Fecha"], format="%d-%m-%Y", errors="coerce")
    numeros = pd.to_numeric(df[COLUMNAS["nro_orden"]], errors="coerce")

    for n, estado, f, nota in zip(pd.to_numeric(a["N° requisición"], errors="coerce"),
                                  a["Estado"], fechas, a["Nota"]):

        fila = numeros == n

        if pd.isna(n) or pd.isna(estado) or not fila.any():
            continue

        estado = estado.strip()
        df.loc[fila, COLUMNAS["estado"]] = estado
        df.loc[fila, "Ajuste manual"] = "" if pd.isna(nota) else nota

        if estado == "Rechazada por comité":
            df.loc[fila, "Resultado comité"] = "Rechazado"
            if pd.notna(f):
                df.loc[fila, "Fecha último comité"] = f

        elif estado == "Proceso Completo" and pd.notna(f):
            df.loc[fila, COLUMNAS["fecha_entrega"]] = f

            # tiempo de ciclo en días hábiles, igual que el resto de la base
            for i in df.index[fila]:
                req = df.at[i, COLUMNAS["fecha_req"]]
                if pd.notna(req) and f >= req:
                    df.at[i, COLUMNAS["tiempo"]] = float(len(pd.bdate_range(req, f)))

    return df
