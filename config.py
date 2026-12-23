# -*- coding: utf-8 -*-

"""
=========================================================
Dashboard de Compras
Archivo de configuración
=========================================================
"""

from pathlib import Path

# =========================================================
# ARCHIVO EXC
# =========================================================

BASE_DIR = Path(__file__).parent
 
# Base generada por "proceso/actualizar_base.py" a partir de las
# carpetas 01 Requisiciones, 02 Cotizaciones, 03 OC y el Excel de
# estados. Reemplaza a "Prueba.xlsx" y "Detalle solicitudes OC.xlsx".
EXCEL_FILE = BASE_DIR / "base_compras.xlsx"
 
SHEET_NAME = "Control"

INFO_SHEET = "Info"

# Historial del comité de compras (desde "Acta comité compras.xlsx")
COMITE_SHEET = "Comité"

# =========================================================
# FECHAS DE RECEPCIÓN (hoja "SEGUIMIENTO" del acta de comité)
# =========================================================
# Se usa la primera fuente que exista y tenga la hoja:
#   1) base_compras.xlsx, hoja "Seguimiento" (la copia actualizar_base.py
#      desde la hoja SEGUIMIENTO de "Acta comité compras.xlsx")
#   2) "Acta comité compras.xlsx" subido al repo, hoja "SEGUIMIENTO"
#   3) planillas antiguas de prueba (hoja 2)
# Columnas usadas: N° solicitud, Fechas despacho, Fecha probable
# recepcion, Fecha Recepcion (y N°OC si viene).

ARCHIVO_ACTA_COMITE = BASE_DIR / "Acta comité compras.xlsx"

RECEPCION_FUENTES = [
    (EXCEL_FILE, ["Seguimiento", "SEGUIMIENTO"]),
    (ARCHIVO_ACTA_COMITE, ["SEGUIMIENTO", "Seguimiento"]),
    (BASE_DIR / "Fechas recepcion.xlsx", ["SEGUIMIENTO", "Hoja2", 1]),
    (BASE_DIR / "Prueba fechas antonella.xlsx", ["SEGUIMIENTO", "Hoja2", 1]),
]

# Entregas de solicitudes antiguas que no están en SEGUIMIENTO
ENTREGAS_HISTORICAS_FILE = BASE_DIR / "entregas_historicas.csv"

# Estados corregidos a mano: mandan sobre la base (que se sobrescribe en cada
# actualización). Para agregar o quitar uno, editar este archivo.
AJUSTES_FILE = BASE_DIR / "ajustes_manuales.csv"

# =========================================================
# ARCHIVO DE DETALLE DE OC (ítems por solicitud)
# =========================================================

DETALLE_OC_FILE = EXCEL_FILE

DETALLE_OC_SHEET = "Detalle OC"

REQUISICIONES_SHEET = "Requisiciones"

# =========================================================
# COLORES
# =========================================================

BACKGROUND = "#FFFFFF"

CARD = "#F4F6F9"

SIDEBAR = "#F4F6F9"

TEXT = "#111111"

ACCENT = "#0B4F8A"

SUCCESS = "#1E8449"

WARNING = "#D68910"

DANGER = "#C0392B"

INFO = "#2471A3"

# =========================================================
# ESTADOS
# =========================================================

COLOR_ESTADOS = {

    "Proceso Completo": SUCCESS,

    "Falta entrega": WARNING,

    "Falta OC": DANGER,

    "Falta cotización": INFO,

    "Falta cotizacion": INFO,

    "Anulado": "#7B8794",

    "Aprobación parcial": "#8E44AD",

    "Aprobado Comité": "#17A589",

    "Rechazada por comité": "#C0392B"

}

# =========================================================
# COLUMNAS DEL EXCEL
# =========================================================

COLUMNAS = {

    "ordenes": "Ordenes",

    "requisiciones": "Requisiciones",

    "cotizaciones": "Cotizaciones",

    "oc": "OC",

    "nro_orden": "Nro de Orden",

    "fecha_req": "Fecha Requisición",

    "fecha_cot": "Fecha Cotización",

    "fecha_oc": "Fecha OC",

    "tipo_pago": "Tipo de Pago",

    "monto": "Monto Orden",

    "empresa_sol": "Empresa solicitante",

    "empresa_compra": "Empresa compra",

    "proveedor": "Proveedor",

    "n_oc": "N° OC",

    "solicitante": "Nombre Solicitante",

    "contrato": "Contrato Solicitante",

    "zona": "Zona requisición",

    "tipo_compra": "Tipo de compra",

    "estado": "Estado",

    "periodo": "Periodo Requisición",

    "fecha_pago": "Fecha de pago",

    "fecha_entrega": "Fecha de entrega",

    "tiempo": "Tiempo Ciclo",

    "folio": "Folio Factura",

    "semana": "semana"

}

# =========================================================
# COLUMNAS DEL DETALLE DE OC ("Detalle solicitudes OC.xlsx")
# =========================================================

COLUMNAS_DETALLE_OC = {

    "llave": "LLave",

    "requisicion": "N° de requisición",

    "oc": "OC",

    "proveedor": "Proveedor",

    "descripcion": "Descripción",

    "cantidad": "Cantidad",

    "valor_unitario": "Valor unitario",

    "valor_neto": "Valor Neto",

    "empresa_sol": "Empresa solicitante",

    "solicitante": "Nombre Solicitante",

    "contrato": "Contrato Solicitante",

    "zona": "Zona requisición",

    "estado_gestion": "Estado Gestión",

    "comentario": "Comentario"

}

# =========================================================
# COLUMNAS DE LA HOJA "Requisiciones"
# =========================================================
# (mismo archivo "Detalle solicitudes OC.xlsx", hoja aparte)
# No se incluyen las columnas de referencia de la planilla
# (listas desplegables tipo "Column8", "BackOffice (BBOO)",
# "04 Coquimbo", "Litros", etc.) porque no son datos de la
# requisición, sino listas auxiliares de la hoja de origen.

COLUMNAS_REQUISICIONES = {

    "llave": "LLave",

    "producto": "Producto",

    "descripcion": "Descripción producto",

    "cantidad": "Cantidad",

    "unidad": "Unidad medida",

    "especificaciones": "Especificaciones técnicas",

    "link": "Link (Imagen o Especificaciones técnicas)"

}

# =========================================================
# COLUMNAS DE LA HOJA "Cotizaciones"
# =========================================================
# (mismo archivo "Detalle solicitudes OC.xlsx", hoja aparte)

COTIZACIONES_SHEET = "Cotizaciones"

COLUMNAS_COTIZACIONES = {

    "llave": "LLave",

    "articulo": "articulo",

    "un": "UN",

    "proveedor": "proveedor",

    "tipo_pago": "tipo pago",

    "valor_un_neto": "valor un neto",

    "subtotal": "subtotal",

    "iva": "iva",

    "totales": "totales",

    "estado": "Estado"

}

# =========================================================
# FORMATO DE FECHAS
# =========================================================

DATE_FORMAT = "%d-%m-%Y"

# =========================================================
# ALTURA TABLAS
# =========================================================

TABLE_HEIGHT = 600

# =========================================================
# CACHE
# =========================================================

CACHE_SECONDS = 60
