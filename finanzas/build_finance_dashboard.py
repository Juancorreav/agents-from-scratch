#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador del workbook "Finanzas Personales Chile".

Crea un sistema de control financiero personal (CLP) con:
  Config -> Importacion -> Mapeo -> Reglas -> Transacciones (motor)
  -> Presupuesto, Metas, Inversiones, Deudas, Saldos
  -> Dashboard, Analisis, Checks, Guia + Portada.

Toda la logica vive en formulas de Excel. Este script solo arma la estructura,
el estilo, las tablas, validaciones, formato condicional y graficos.
"""

import datetime as dt
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule, DataBarRule, ColorScaleRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import BarChart, LineChart, PieChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.drawing.line import LineProperties

# --------------------------------------------------------------------------- #
# Paleta sobria (FP&A / banca / consultoria)
# --------------------------------------------------------------------------- #
INK       = "1B2A3A"   # texto principal
NAVY      = "1F3B4D"   # encabezados principales
NAVY2     = "2E5A6B"   # encabezados secundarios
TEAL      = "2C7A7B"   # acento
TEAL_DK   = "21595A"
SLATE     = "5B6B79"   # texto tenue
BAND      = "EEF3F6"   # banda de seccion clara
CARD      = "F7FAFB"   # relleno tarjetas KPI
LINE      = "C9D4DB"   # bordes suaves
WHITE     = "FFFFFF"
INPUT     = "FFF8E1"   # inputs (amarillo palido)
INPUT2    = "EAF2F8"   # inputs alternativos (azul claro)
CALC      = "F4F6F7"   # outputs / formulas
GOOD_F    = "D4EFDF"; GOOD_T = "1E7E45"
WARN_F    = "FCF3CF"; WARN_T = "9A6A0A"
BAD_F     = "FADDD8"; BAD_T  = "B03A2E"
ACCENT_BG = "E8F0F1"

# Formatos numericos
CLP   = '"$"#,##0;[Red]"-$"#,##0'
CLP0  = '"$"#,##0'
PCT   = '0.0%'
PCT0  = '0%'
NUM   = '#,##0'
DATEF = 'dd-mm-yyyy'

CHART_COLORS = ["1F3B4D", "2C7A7B", "C99B3B", "7E9AA6", "8E6C8A",
                "5B8C5A", "B05B4A", "415A6B", "9FB7C0", "C7B07B"]

# Bordes
thin   = Side(style="thin",   color=LINE)
med    = Side(style="medium", color=NAVY)
hair   = Side(style="hair",   color=LINE)
box_thin = Border(left=thin, right=thin, top=thin, bottom=thin)

# --------------------------------------------------------------------------- #
# Helpers de estilo
# --------------------------------------------------------------------------- #
def C(ws, coord, value=None, *, bold=False, size=11, color=INK, fill=None,
      fmt=None, ha=None, va="center", wrap=False, italic=False, border=None,
      name="Calibri"):
    cell = ws[coord]
    if value is not None:
        cell.value = value
    cell.font = Font(name=name, size=size, bold=bold, color=color, italic=italic)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    if fmt:
        cell.number_format = fmt
    cell.alignment = Alignment(horizontal=ha, vertical=va, wrap_text=wrap)
    if border:
        cell.border = border
    return cell


def merge(ws, rng):
    ws.merge_cells(rng)
    return ws[rng.split(":")[0]]


def outline(ws, rng, side=thin):
    """Aplica un recuadro exterior a un rango."""
    cells = ws[rng]
    rows = list(cells)
    for r_i, row in enumerate(rows):
        for c_i, cell in enumerate(row):
            b = {}
            if r_i == 0:            b["top"] = side
            if r_i == len(rows) - 1: b["bottom"] = side
            if c_i == 0:            b["left"] = side
            if c_i == len(row) - 1:  b["right"] = side
            existing = cell.border
            cell.border = Border(
                left=b.get("left", existing.left),
                right=b.get("right", existing.right),
                top=b.get("top", existing.top),
                bottom=b.get("bottom", existing.bottom))


def sheet_title(ws, code, name, subtitle=""):
    """Banda de titulo estandar en la parte superior de cada hoja."""
    ws.sheet_view.showGridLines = False
    merge(ws, "B2:N2")
    C(ws, "B2", f"{code}   {name}", bold=True, size=18, color=WHITE, fill=NAVY, ha="left")
    ws.row_dimensions[2].height = 30
    if subtitle:
        merge(ws, "B3:N3")
        C(ws, "B3", subtitle, size=10, color=SLATE, ha="left", italic=True)
    ws.column_dimensions["A"].width = 2.5


def add_table(ws, ref, name, banded=True):
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(
        name="TableStyleLight1", showRowStripes=banded,
        showColumnStripes=False, showFirstColumn=False, showLastColumn=False)
    ws.add_table(t)
    return t


def qn(sheet):
    return f"'{sheet}'"


# --------------------------------------------------------------------------- #
# Datos de configuracion (semilla)
# --------------------------------------------------------------------------- #
CUENTAS = [
    # Cuenta, Tipo, Moneda, Saldo inicial, Incluir patrimonio, Liquido
    ("Santander",     "Cuenta corriente", "CLP", 500000, 1, 1),
    ("Mercado Pago",  "Billetera",        "CLP", 50000,  1, 1),
    ("MACH",          "Billetera",        "CLP", 20000,  1, 1),
    ("Efectivo",      "Efectivo",         "CLP", 30000,  1, 1),
    ("Inversiones",   "Inversion",        "CLP", 800000, 1, 0),
    ("Metas",         "Ahorro",           "CLP", 300000, 1, 0),
    ("Otros",         "Otro",             "CLP", 0,      1, 0),
]

CATEGORIAS = [
    # Categoria, Grupo, Naturaleza, Esencial, Orden
    ("Ingresos",                "Ingreso",        "-",        0, 1),
    ("Vivienda",                "Esencial",       "Fijo",     1, 2),
    ("Servicios",               "Esencial",       "Fijo",     1, 3),
    ("Supermercado",            "Esencial",       "Variable", 1, 4),
    ("Transporte",              "Esencial",       "Variable", 1, 5),
    ("Salud",                   "Esencial",       "Variable", 1, 6),
    ("Delivery",                "Discrecional",   "Variable", 0, 7),
    ("Cafeteria",               "Discrecional",   "Variable", 0, 8),
    ("Suscripciones",           "Discrecional",   "Fijo",     0, 9),
    ("Ocio",                    "Discrecional",   "Variable", 0, 10),
    ("Ropa",                    "Discrecional",   "Variable", 0, 11),
    ("Deudas",                  "Deuda",          "Fijo",     0, 12),
    ("Ahorro",                  "Ahorro",         "-",        0, 13),
    ("Inversion",               "Inversion",      "-",        0, 14),
    ("Transferencias internas", "Interno",        "-",        0, 15),
    ("Otros",                   "Otros",          "Variable", 0, 16),
]

SUBCAT = ["Sueldo", "Bono", "Arriendo", "Gastos comunes", "Electricidad", "Agua",
          "Internet", "Alimentos", "Apps movilidad", "Bencina", "Farmacia",
          "Medico", "Comida", "Snacks", "Streaming", "Musica", "Cine",
          "Ropa", "Tarjeta credito", "Credito consumo", "Fondo emergencia",
          "Fondo mutuo", "Deposito a plazo", "Transferencia interna", "Otros"]

TIPOMOV = [
    ("Ingreso",                "Plata que entra de un tercero (sueldo, bono).", "+"),
    ("Gasto",                  "Pago real a un tercero. Unico que cuenta como gasto.", "-"),
    ("Transferencia interna",  "Movimiento entre tus propias cuentas. NO es gasto.", "0"),
    ("Ahorro",                 "Plata que apartas para un fondo o meta.", "0"),
    ("Inversion",              "Plata que destinas a instrumentos de inversion.", "0"),
    ("Pago deuda",             "Abono a una deuda ya registrada. NO duplica gasto.", "0"),
    ("Ajuste",                 "Correccion o cuadratura manual.", "0"),
]

MEDIOS = ["Transferencia", "Debito", "Credito", "Efectivo", "Mercado Pago",
          "MACH", "App", "Otro"]

# Reglas: Prioridad, Activo, Fuente, Cuenta, PalabraClave, Categoria, Subcat,
#         Tipo, Esencial, Recurrente, Hormiga, Meta, Comentario
REGLAS = [
    (1,  1, "Todas", "Todas", "ABONO SUELDO",            "Ingresos",      "Sueldo",          "Ingreso",               0, 1, 0, "", "Sueldo liquido mensual"),
    (2,  1, "Todas", "Todas", "BONO",                    "Ingresos",      "Bono",            "Ingreso",               0, 0, 0, "", ""),
    (5,  1, "Todas", "Todas", "TRANSFERENCIA A MERCADO", "Transferencias internas", "Transferencia interna", "Transferencia interna", 0, 0, 0, "", "Santander -> Mercado Pago"),
    (6,  1, "Todas", "Todas", "TRANSFERENCIA A MACH",    "Transferencias internas", "Transferencia interna", "Transferencia interna", 0, 0, 0, "", "Santander -> MACH"),
    (7,  1, "Todas", "Todas", "MACH CARGA",              "Transferencias internas", "Transferencia interna", "Transferencia interna", 0, 0, 0, "", ""),
    (10, 1, "Todas", "Todas", "APORTE FONDO EMERGENCIA", "Ahorro",        "Fondo emergencia","Ahorro",                0, 1, 0, "Fondo de emergencia", ""),
    (11, 1, "Todas", "Todas", "FONDO MUTUO",             "Inversion",     "Fondo mutuo",     "Inversion",             0, 1, 0, "", ""),
    (12, 1, "Todas", "Todas", "DEPOSITO A PLAZO",        "Inversion",     "Deposito a plazo","Inversion",             0, 0, 0, "", ""),
    (15, 1, "Todas", "Todas", "PAGO TARJETA",            "Deudas",        "Tarjeta credito", "Pago deuda",            0, 1, 0, "", ""),
    (20, 1, "Todas", "Todas", "ARRIENDO",                "Vivienda",      "Arriendo",        "Gasto",                 1, 1, 0, "", ""),
    (21, 1, "Todas", "Todas", "GASTOS COMUNES",          "Vivienda",      "Gastos comunes",  "Gasto",                 1, 1, 0, "", ""),
    (22, 1, "Todas", "Todas", "ENEL",                    "Servicios",     "Electricidad",    "Gasto",                 1, 1, 0, "", "Cuenta de luz"),
    (23, 1, "Todas", "Todas", "AGUAS",                   "Servicios",     "Agua",            "Gasto",                 1, 1, 0, "", ""),
    (24, 1, "Todas", "Todas", "INTERNET",                "Servicios",     "Internet",        "Gasto",                 1, 1, 0, "", ""),
    (30, 1, "Todas", "Todas", "LIDER",                   "Supermercado",  "Alimentos",       "Gasto",                 1, 0, 0, "", ""),
    (31, 1, "Todas", "Todas", "JUMBO",                   "Supermercado",  "Alimentos",       "Gasto",                 1, 0, 0, "", ""),
    (32, 1, "Todas", "Todas", "SANTA ISABEL",            "Supermercado",  "Alimentos",       "Gasto",                 1, 0, 0, "", ""),
    (33, 1, "Todas", "Todas", "UNIMARC",                 "Supermercado",  "Alimentos",       "Gasto",                 1, 0, 0, "", ""),
    (40, 1, "Todas", "Todas", "UBER EATS",               "Delivery",      "Comida",          "Gasto",                 0, 0, 1, "", "Delivery, discrecional"),
    (41, 1, "Todas", "Todas", "PEDIDOSYA",               "Delivery",      "Comida",          "Gasto",                 0, 0, 1, "", ""),
    (42, 1, "Todas", "Todas", "RAPPI",                   "Delivery",      "Comida",          "Gasto",                 0, 0, 1, "", ""),
    (50, 1, "Todas", "Todas", "UBER",                    "Transporte",    "Apps movilidad",  "Gasto",                 1, 0, 0, "", ""),
    (51, 1, "Todas", "Todas", "CABIFY",                  "Transporte",    "Apps movilidad",  "Gasto",                 1, 0, 0, "", ""),
    (52, 1, "Todas", "Todas", "DIDI",                    "Transporte",    "Apps movilidad",  "Gasto",                 1, 0, 0, "", ""),
    (53, 1, "Todas", "Todas", "COPEC",                   "Transporte",    "Bencina",         "Gasto",                 1, 0, 0, "", ""),
    (60, 1, "Todas", "Todas", "CRUZ VERDE",              "Salud",         "Farmacia",        "Gasto",                 1, 0, 0, "", ""),
    (61, 1, "Todas", "Todas", "SALCOBRAND",              "Salud",         "Farmacia",        "Gasto",                 1, 0, 0, "", ""),
    (62, 1, "Todas", "Todas", "AHUMADA",                 "Salud",         "Farmacia",        "Gasto",                 1, 0, 0, "", ""),
    (70, 1, "Todas", "Todas", "NETFLIX",                 "Suscripciones", "Streaming",       "Gasto",                 0, 1, 0, "", ""),
    (71, 1, "Todas", "Todas", "SPOTIFY",                 "Suscripciones", "Musica",          "Gasto",                 0, 1, 1, "", ""),
    (72, 1, "Todas", "Todas", "DISNEY",                  "Suscripciones", "Streaming",       "Gasto",                 0, 1, 0, "", ""),
    (73, 1, "Todas", "Todas", "PRIME",                   "Suscripciones", "Streaming",       "Gasto",                 0, 1, 0, "", ""),
    (80, 1, "Todas", "Todas", "STARBUCKS",               "Cafeteria",     "Snacks",          "Gasto",                 0, 0, 1, "", "Gasto hormiga"),
    (81, 1, "Todas", "Todas", "CAFE",                    "Cafeteria",     "Snacks",          "Gasto",                 0, 0, 1, "", "Gasto hormiga"),
    (82, 1, "Todas", "Todas", "KIOSCO",                  "Cafeteria",     "Snacks",          "Gasto",                 0, 0, 1, "", "Gasto hormiga"),
    (90, 1, "Todas", "Todas", "CINE",                    "Ocio",          "Cine",            "Gasto",                 0, 0, 0, "", ""),
    (95, 1, "Todas", "Todas", "FALABELLA",               "Ropa",          "Ropa",            "Gasto",                 0, 0, 0, "", ""),
    (96, 1, "Todas", "Todas", "ZARA",                    "Ropa",          "Ropa",            "Gasto",                 0, 0, 0, "", ""),
    (99, 1, "Todas", "Todas", "TRANSFERENCIA A",         "Transferencias internas", "Transferencia interna", "Transferencia interna", 0, 0, 0, "", "Regla generica de transferencia (baja prioridad)"),
]

# Presupuesto mensual por categoria (CLP)
PRESUPUESTO = [
    ("Vivienda", 450000), ("Servicios", 75000), ("Supermercado", 220000),
    ("Transporte", 70000), ("Salud", 40000), ("Delivery", 45000),
    ("Cafeteria", 20000), ("Suscripciones", 25000), ("Ocio", 60000),
    ("Ropa", 40000), ("Otros", 30000),
]

# Comercios / palabras clave a vigilar (Top 10)
COMERCIOS = [
    ("Arriendo", "ARRIENDO"), ("Lider", "LIDER"), ("Jumbo", "JUMBO"),
    ("Uber", "UBER"), ("PedidosYa", "PEDIDOSYA"), ("Uber Eats", "UBER EATS"),
    ("Netflix", "NETFLIX"), ("Spotify", "SPOTIFY"), ("Cruz Verde", "CRUZ VERDE"),
    ("Starbucks", "STARBUCKS"), ("Cafe", "CAFE"), ("Enel", "ENEL"),
    ("Copec", "COPEC"), ("Falabella", "FALABELLA"), ("Cine", "CINE"),
]

# Periodos del modelo (2026)
PERIODOS = [(dt.date(2026, m, 1), f"2026-{m:02d}",
             ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago",
              "sep", "oct", "nov", "dic"][m - 1] + "-26") for m in range(1, 13)]

MES_ACTUAL = "2026-05"
MES_INICIO = "2026-01"
SUELDO_BRUTO = 1800000
SUELDO_LIQ = 1500000

# --------------------------------------------------------------------------- #
# Transacciones de ejemplo (5 meses: 2026-01 .. 2026-05)
# --------------------------------------------------------------------------- #
def build_sample_tx():
    rows = []

    def add(d, fuente, o, dest, desc, monto, tipo, com="", medio="", meta=""):
        rows.append(dict(fecha=d, fuente=fuente, cta_o=o, cta_d=dest, desc_o=desc,
                         monto=monto, tipo_m=tipo, com_m=com, medio=medio, meta=meta,
                         cat_m="", subcat_m="", comentario=""))

    import random
    random.seed(7)
    for m in range(1, 6):
        y = 2026
        # Ingreso sueldo
        add(dt.date(y, m, 30 if m != 2 else 28), "Santander", "Santander", "",
            "ABONO SUELDO EMPRESA SPA", SUELDO_LIQ, "", com="Empleador", medio="Transferencia")
        # Transferencias internas (no son gasto)
        add(dt.date(y, m, 1), "Santander", "Santander", "Mercado Pago",
            "TRANSFERENCIA A MERCADO PAGO", 380000 + m * 5000, "", medio="Transferencia")
        add(dt.date(y, m, 1), "Santander", "Santander", "MACH",
            "TRANSFERENCIA A MACH", 150000, "", medio="Transferencia")
        # Ahorro e inversion
        add(dt.date(y, m, 2), "Santander", "Santander", "Metas",
            "APORTE FONDO EMERGENCIA", 150000, "", medio="Transferencia", meta="Fondo de emergencia")
        add(dt.date(y, m, 2), "Santander", "Santander", "Inversiones",
            "INVERSION FONDO MUTUO CONSERVADOR", 150000, "", medio="Transferencia")
        # Vivienda / servicios (gasto fijo)
        add(dt.date(y, m, 5), "Santander", "Santander", "",
            "PAGO ARRIENDO DEPTO", 450000, "", com="Arrendador", medio="Transferencia")
        add(dt.date(y, m, 8), "Santander", "Santander", "",
            "ENEL DISTRIBUCION CUENTA LUZ", 28000 + m * 1500, "", medio="Debito")
        add(dt.date(y, m, 8), "Santander", "Santander", "",
            "INTERNET HOGAR FIBRA", 24990, "", medio="Debito")
        # Supermercado
        add(dt.date(y, m, 6), "Mercado Pago", "Mercado Pago", "",
            "LIDER COMPRA SUPERMERCADO", 95000 + m * 4000, "", medio="Mercado Pago")
        add(dt.date(y, m, 18), "Mercado Pago", "Mercado Pago", "",
            "JUMBO COMPRA SUPERMERCADO", 62000 + m * 3000, "", medio="Mercado Pago")
        # Transporte
        for d in (4, 11, 19, 26):
            add(dt.date(y, m, d), "MACH", "MACH", "", "UBER TRIP SANTIAGO",
                4500 + random.randint(0, 2500), "", medio="MACH")
        # Delivery (sube en mayo para generar insight)
        n_del = 2 + (2 if m == 5 else 0)
        for i in range(n_del):
            add(dt.date(y, m, 12 + i * 3), "Mercado Pago", "Mercado Pago", "",
                "PEDIDOSYA DELIVERY", 12000 + random.randint(0, 6000), "", medio="Mercado Pago")
        # Suscripciones
        add(dt.date(y, m, 3), "Santander", "Santander", "", "NETFLIX.COM", 9990, "", medio="Credito")
        add(dt.date(y, m, 3), "Santander", "Santander", "", "SPOTIFY AB", 5990, "", medio="Credito")
        # Salud
        add(dt.date(y, m, 14), "MACH", "MACH", "", "CRUZ VERDE FARMACIA",
            9000 + random.randint(0, 6000), "", medio="MACH")
        # Cafeteria / hormiga
        for d in (2, 7, 13, 21, 27):
            add(dt.date(y, m, d), "MACH", "MACH", "", "CAFE SACADO ESQUINA",
                2500 + random.randint(0, 1500), "", medio="MACH")
        add(dt.date(y, m, 9), "Mercado Pago", "Mercado Pago", "", "STARBUCKS COFFEE",
            4900, "", medio="Mercado Pago")
        # Ocio / ropa (variable)
        if m in (2, 5):
            add(dt.date(y, m, 16), "Santander", "Santander", "", "CINE HOYTS",
                12000, "", medio="Credito")
        if m in (3,):
            add(dt.date(y, m, 22), "Santander", "Santander", "", "FALABELLA TIENDA",
                45000, "", medio="Credito")
        # Pago tarjeta
        add(dt.date(y, m, 25), "Santander", "Santander", "", "PAGO TARJETA CREDITO",
            90000 + m * 3000, "", medio="Transferencia")
    return rows


# --------------------------------------------------------------------------- #
# Definicion de columnas de la tabla maestra tblTx
# --------------------------------------------------------------------------- #
# (key, header, kind[input/calc/calc_hidden], width, numfmt, formula_template)
TX_COLS = [
    ("id",        "ID",                       "calc",  9,  None, '=IF({fecha}="","","TX-"&TEXT(ROW()-1,"0000"))'),
    ("fecha",     "Fecha",                    "input", 11, DATEF, None),
    ("anomes",    "AñoMes",                   "calc",  9,  None, '=IF({fecha}="","",TEXT({fecha},"yyyy-mm"))'),
    ("anio",      "Año",                      "calc",  7,  "0",  '=IF({fecha}="","",YEAR({fecha}))'),
    ("mes",       "Mes",                      "calc",  6,  "0",  '=IF({fecha}="","",MONTH({fecha}))'),
    ("semana",    "Semana",                   "calc",  8,  "0",  '=IF({fecha}="","",ISOWEEKNUM({fecha}))'),
    ("dia",       "Dia",                      "calc",  8,  None, '=IF({fecha}="","",TEXT({fecha},"ddd"))'),
    ("fuente",    "Fuente",                   "input", 14, None, None),
    ("cta_o",     "Cuenta origen",            "input", 15, None, None),
    ("cta_d",     "Cuenta destino",           "input", 15, None, None),
    ("desc_o",    "Descripción original",     "input", 34, None, None),
    ("desc_l",    "Descripción limpia",       "calc",  30, None, '=IF({desc_o}="","",TRIM({desc_o}))'),
    ("com_m",     "Comercio (manual)",        "input", 16, None, None),
    ("comercio",  "Comercio",                 "calc",  16, None, '=IF({com_m}<>"",{com_m},{desc_l})'),
    ("monto",     "Monto",                    "input", 13, CLP,  None),
    ("monto_abs", "Monto absoluto",           "calc",  13, CLP0, '=IF({monto}="","",ABS({monto}))'),
    ("filaregla", "Fila regla",               "calc_hidden", 9, "0",
     '=IF({desc_o}="",0,IFERROR(MATCH(1,INDEX((ISNUMBER(SEARCH(tblReglas[Palabra clave],{desc_o})))*(tblReglas[Activo]=1)*(LEN(tblReglas[Palabra clave])>0),0),0),0))'),
    ("tipo_m",    "Tipo (manual)",            "input", 16, None, None),
    ("tipo_a",    "Tipo auto",                "calc_hidden", 16, None, '=IF({filaregla}=0,"",INDEX(tblReglas[Tipo movimiento],{filaregla}))'),
    ("tipo",      "Tipo de movimiento",       "calc",  18, None, '=IF({tipo_m}<>"",{tipo_m},{tipo_a})'),
    ("cat_m",     "Categoría (manual)",       "input", 16, None, None),
    ("cat_a",     "Categoría auto",           "calc_hidden", 16, None, '=IF({filaregla}=0,"",INDEX(tblReglas[Categoría],{filaregla}))'),
    ("categoria", "Categoría",                "calc",  16, None, '=IF({cat_m}<>"",{cat_m},{cat_a})'),
    ("subcat_m",  "Subcategoría (manual)",    "input", 16, None, None),
    ("subcat_a",  "Subcategoría auto",        "calc_hidden", 16, None, '=IF({filaregla}=0,"",INDEX(tblReglas[Subcategoría],{filaregla}))'),
    ("subcategoria","Subcategoría",           "calc",  16, None, '=IF({subcat_m}<>"",{subcat_m},{subcat_a})'),
    ("medio",     "Medio de pago",            "input", 14, None, None),
    ("meta",      "Meta asociada",            "input", 16, None, None),
    ("es_ing",    "Es ingreso",               "calc",  8,  "0",  '=IF({tipo}="Ingreso",1,0)'),
    ("es_gas",    "Es gasto",                 "calc",  8,  "0",  '=IF({tipo}="Gasto",1,0)'),
    ("es_int",    "Es transferencia interna", "calc",  9,  "0",  '=IF({tipo}="Transferencia interna",1,0)'),
    ("es_aho",    "Es ahorro",                "calc",  8,  "0",  '=IF({tipo}="Ahorro",1,0)'),
    ("es_inv",    "Es inversión",             "calc",  8,  "0",  '=IF({tipo}="Inversion",1,0)'),
    ("es_deu",    "Es deuda",                 "calc",  8,  "0",  '=IF({tipo}="Pago deuda",1,0)'),
    ("es_ese",    "Es esencial",              "calc",  8,  "0",  '=IF({es_gas}=1,IFERROR(VLOOKUP({categoria},tblCategorias,4,0),0),0)'),
    ("es_fijo",   "Es gasto fijo",            "calc",  8,  "0",  '=IF({es_gas}=1,IF(IFERROR(VLOOKUP({categoria},tblCategorias,3,0),"")="Fijo",1,0),0)'),
    ("es_rec",    "Es recurrente",            "calc",  8,  "0",  '=IF({filaregla}=0,0,IFERROR(INDEX(tblReglas[Recurrente],{filaregla}),0))'),
    ("es_hor",    "Es gasto hormiga",         "calc",  8,  "0",  '=IF({es_gas}=1,IF({filaregla}=0,0,IFERROR(INDEX(tblReglas[Hormiga],{filaregla}),0)),0)'),
    ("es_dis",    "Es discrecional",          "calc",  8,  "0",  '=IF({es_gas}=1,IF({es_ese}=1,0,1),0)'),
    ("signo",     "Signo",                    "calc",  7,  "0",  '=IF({es_ing}=1,1,IF(OR({es_gas}=1,{es_deu}=1),-1,0))'),
    ("regla",     "Regla aplicada",           "calc",  16, None, '=IF({filaregla}=0,"(sin regla)",INDEX(tblReglas[Palabra clave],{filaregla}))'),
    ("estado",    "Estado de clasificación",  "calc",  16, None, '=IF({fecha}="","",IF({categoria}="","Sin clasificar",IF(OR({cat_m}<>"",{tipo_m}<>""),"Manual","Automatica")))'),
    ("validacion","Validación",               "calc",  12, None, '=IF({fecha}="","",IF(OR({monto}="",{tipo}="",{categoria}=""),"Revisar","OK"))'),
    ("dup",       "Duplicado potencial",      "calc",  14, None,
     '=IF({fecha}="","",IF(COUNTIFS(tblTx[Fecha],{fecha},tblTx[Monto],{monto},tblTx[Descripción original],{desc_o})>1,"Posible dup",""))'),
    ("comentario","Comentario",               "input", 24, None, None),
]
TX_FIRST_ROW = 6        # fila del encabezado de la tabla
TX_HEADER_ROW = TX_FIRST_ROW
TX_DATA_ROW = TX_FIRST_ROW + 1
TX_ROWS = 320           # capacidad
INPUT_KEYS_DROPDOWN = {
    "fuente": "lstCuentas", "cta_o": "lstCuentas", "cta_d": "lstCuentas",
    "tipo_m": "lstTipoMov", "cat_m": "lstCategorias", "subcat_m": "lstSubcat",
    "medio": "lstMedios", "meta": "lstMetas",
}

COL_LETTER = {k: get_column_letter(i + 2) for i, (k, *_rest) in enumerate(TX_COLS)}  # start col B


def tx_ref(key):
    """Referencia estructurada a una columna de tblTx por su key."""
    header = next(h for k, h, *_ in TX_COLS if k == key)
    return f"tblTx[{header}]"


def dn(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


# --------------------------------------------------------------------------- #
# Escritor generico de bloques (titulo + tabla)
# --------------------------------------------------------------------------- #
def write_block(ws, r0, c0, title, headers, data, *, name=None,
                input_cols=None, fmts=None, widths=None, banded=True,
                note=None):
    input_cols = input_cols or set()
    fmts = fmts or {}
    widths = widths or {}
    ncol = len(headers)
    last_c = c0 + ncol - 1
    L0 = get_column_letter(c0)
    Llast = get_column_letter(last_c)

    # Titulo de seccion
    merge(ws, f"{L0}{r0}:{Llast}{r0}")
    C(ws, f"{L0}{r0}", title, bold=True, size=11, color=WHITE, fill=NAVY2, ha="left")
    ws.row_dimensions[r0].height = 20
    if note:
        merge(ws, f"{L0}{r0+1}:{Llast}{r0+1}")
        C(ws, f"{L0}{r0+1}", note, size=9, color=SLATE, italic=True, ha="left", wrap=True)
        hr = r0 + 2
    else:
        hr = r0 + 1

    # Encabezados
    for j, h in enumerate(headers):
        cell = C(ws, f"{get_column_letter(c0+j)}{hr}", h, bold=True, size=10,
                 color=WHITE, fill=NAVY, ha="center", wrap=True, border=box_thin)
    ws.row_dimensions[hr].height = 26

    # Datos
    first = hr + 1
    for i, row in enumerate(data):
        rr = first + i
        for j, val in enumerate(row):
            fill = INPUT if j in input_cols else WHITE
            C(ws, f"{get_column_letter(c0+j)}{rr}", val, fill=fill,
              fmt=fmts.get(j), border=box_thin,
              ha="center" if fmts.get(j) in (NUM, "0", PCT, PCT0) else None,
              size=10)
    last = first + len(data) - 1 if data else hr

    # Anchos
    for j in range(ncol):
        w = widths.get(j, 14)
        ws.column_dimensions[get_column_letter(c0 + j)].width = w

    # Tabla estructurada
    if name and data:
        add_table(ws, f"{L0}{hr}:{Llast}{last}", name, banded=banded)

    return dict(header=hr, first=first, last=last, c0=c0, last_c=last_c,
                col_letter=lambda j: get_column_letter(c0 + j))


# --------------------------------------------------------------------------- #
# 01_Config
# --------------------------------------------------------------------------- #
def build_config(wb):
    ws = wb["01_Config"]
    sheet_title(ws, "01", "Configuración",
                "Único lugar editable del modelo. Celdas amarillas = inputs. El resto se calcula solo.")
    ws.freeze_panes = "A5"

    # ---- Parametros generales (clave / valor) ----
    r = 5
    merge(ws, f"B{r}:E{r}")
    C(ws, f"B{r}", "Parámetros generales", bold=True, size=11, color=WHITE, fill=NAVY2, ha="left")
    ws.row_dimensions[r].height = 20
    params = [
        ("Mes actual (selecciona)", MES_ACTUAL, "cfg_MesActual", None, True, "lstPeriodos"),
        ("Mes de inicio del modelo", MES_INICIO, "cfg_MesInicio", None, True, None),
        ("Sueldo bruto mensual", SUELDO_BRUTO, "cfg_SueldoBruto", CLP0, True, None),
        ("Sueldo líquido mensual", SUELDO_LIQ, "cfg_SueldoLiquido", CLP0, True, None),
        ("Tasa objetivo de ahorro", 0.20, "cfg_TasaAhorroObj", PCT, True, None),
        ("Fondo de emergencia objetivo", 4500000, "cfg_FondoEmergObj", CLP0, True, None),
        ("Umbral de alerta de presupuesto", 0.10, "cfg_UmbralPpto", PCT, True, None),
        ("Distribución: esenciales", 0.45, "cfg_PctEsencial", PCT, True, None),
        ("Distribución: variables / vida diaria", 0.25, "cfg_PctVariable", PCT, True, None),
        ("Distribución: ahorro e inversión", 0.20, "cfg_PctAhorro", PCT, True, None),
        ("Distribución: metas / sinking funds", 0.10, "cfg_PctMetas", PCT, True, None),
    ]
    r += 1
    for label, val, nm, fmt, is_in, lst in params:
        merge(ws, f"B{r}:D{r}")
        C(ws, f"B{r}", label, size=10, color=INK, ha="left", border=box_thin, fill=BAND)
        cell = C(ws, f"E{r}", val, fmt=fmt, fill=INPUT if is_in else WHITE,
                 border=box_thin, ha="center", bold=True)
        dn(wb, nm, f"'01_Config'!$E${r}")
        if lst:
            dv = DataValidation(type="list", formula1=f"={lst}", allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"E{r}")
        r += 1
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 16

    # ---- Cuentas ----
    rb = 5
    cuentas_data = [(c[0], c[1], c[2], c[3], c[4], c[5]) for c in CUENTAS]
    b_cta = write_block(
        ws, rb, 7, "Cuentas / billeteras",
        ["Cuenta", "Tipo", "Moneda", "Saldo inicial", "Incluir patrimonio", "Líquido"],
        cuentas_data, name="tblCuentas",
        input_cols={0, 1, 2, 3, 4, 5}, fmts={3: CLP0, 4: "0", 5: "0"},
        widths={0: 16, 1: 16, 2: 8, 3: 14, 4: 14, 5: 9})
    dn(wb, "lstCuentas", f"'01_Config'!$G${b_cta['first']}:$G${b_cta['last']}")

    # ---- Categorias ----
    rb = b_cta['last'] + 2
    b_cat = write_block(
        ws, rb, 7, "Categorías",
        ["Categoría", "Grupo", "Naturaleza", "Esencial", "Orden"],
        CATEGORIAS, name="tblCategorias",
        input_cols={0, 1, 2, 3, 4}, fmts={3: "0", 4: "0"},
        widths={0: 22, 1: 14, 2: 11, 3: 9, 4: 7})
    dn(wb, "lstCategorias", f"'01_Config'!$G${b_cat['first']}:$G${b_cat['last']}")

    # ---- Subcategorias ----
    rb = b_cat['last'] + 2
    b_sub = write_block(
        ws, rb, 7, "Subcategorías", ["Subcategoría"],
        [(s,) for s in SUBCAT], name="tblSubcat",
        input_cols={0}, widths={0: 22})
    dn(wb, "lstSubcat", f"'01_Config'!$G${b_sub['first']}:$G${b_sub['last']}")

    # ---- Tipos de movimiento ---- (columna N en adelante para no chocar con cuentas)
    rb = 5
    b_tipo = write_block(
        ws, rb, 14, "Tipos de movimiento (motor anti-doble-conteo)",
        ["Tipo movimiento", "Qué significa", "Signo"],
        TIPOMOV, name="tblTipoMov",
        input_cols={0}, widths={0: 20, 1: 52, 2: 7})
    dn(wb, "lstTipoMov", f"'01_Config'!$N${b_tipo['first']}:$N${b_tipo['last']}")

    # ---- Medios de pago ----
    rb = b_tipo['last'] + 2
    b_med = write_block(
        ws, rb, 14, "Medios de pago", ["Medio de pago"],
        [(m,) for m in MEDIOS], name="tblMedios",
        input_cols={0}, widths={0: 20})
    dn(wb, "lstMedios", f"'01_Config'!$N${b_med['first']}:$N${b_med['last']}")

    # ---- Presupuesto por categoria ----
    rb = b_med['last'] + 2
    pres_data = [(c, p) for c, p in PRESUPUESTO]
    b_pre = write_block(
        ws, rb, 14, "Presupuesto mensual base por categoría",
        ["Categoría", "Presupuesto mensual"], pres_data, name="tblPresupuesto",
        input_cols={1}, fmts={1: CLP0}, widths={0: 20, 1: 18})

    # ---- Comercios / palabras clave a vigilar ----
    rb = b_pre['last'] + 2
    b_com = write_block(
        ws, rb, 14, "Comercios / palabras clave a vigilar (Top 10)",
        ["Nombre", "Palabra clave"], COMERCIOS, name="tblComercios",
        input_cols={0, 1}, widths={0: 16, 1: 16})

    return ws


# --------------------------------------------------------------------------- #
# ZZ_Datos (hoja oculta de apoyo para KPIs y graficos)
# --------------------------------------------------------------------------- #
def build_datos(wb):
    ws = wb["ZZ_Datos"]
    ws.sheet_view.showGridLines = False
    C(ws, "A1", "Hoja de apoyo (cálculos para Dashboard y Análisis). No editar.",
      bold=True, size=11, color=NAVY)

    abs_ = tx_ref("monto_abs"); am = tx_ref("anomes"); fch = tx_ref("fecha")
    ing = tx_ref("es_ing"); gas = tx_ref("es_gas"); aho = tx_ref("es_aho")
    inv = tx_ref("es_inv"); hor = tx_ref("es_hor"); ese = tx_ref("es_ese")
    dis = tx_ref("es_dis"); rec = tx_ref("es_rec"); cat = tx_ref("categoria")
    cto = tx_ref("cta_o"); cdt = tx_ref("cta_d"); desc = tx_ref("desc_o")

    # ---- Parametros derivados ----
    C(ws, "A3", "Parámetros derivados", bold=True, color=WHITE, fill=NAVY2)
    C(ws, "A4", "Fecha del mes actual")
    C(ws, "B4", '=DATE(VALUE(LEFT(cfg_MesActual,4)),VALUE(MID(cfg_MesActual,6,2)),1)', fmt=DATEF)
    dn(wb, "cfg_FechaActual", "'ZZ_Datos'!$B$4")
    C(ws, "A5", "Mes anterior")
    C(ws, "B5", '=TEXT(EDATE(cfg_FechaActual,-1),"yyyy-mm")')
    dn(wb, "cfg_MesAnterior", "'ZZ_Datos'!$B$5")
    C(ws, "A6", "Patrimonio neto inicial")
    C(ws, "B6", '=SUMIFS(tblCuentas[Saldo inicial],tblCuentas[Incluir patrimonio],1)-SUM(tblDeudas[Saldo pendiente])', fmt=CLP0)
    dn(wb, "nw_inicial", "'ZZ_Datos'!$B$6")

    # ---- Periodos (12 meses) ----
    pr0 = 9  # header row
    C(ws, f"A{pr0-1}", "Serie mensual", bold=True, color=WHITE, fill=NAVY2)
    headers = ["Fecha", "AñoMes", "Etiqueta", "Ingreso", "Gasto", "Ahorro",
               "Inversión", "Patrimonio neto", "Tasa ahorro", "Hormiga",
               "Esencial", "Discrecional", "Recurrente"]
    for j, h in enumerate(headers):
        C(ws, f"{get_column_letter(1+j)}{pr0}", h, bold=True, size=9, color=WHITE,
          fill=NAVY, ha="center", border=box_thin)
    first = pr0 + 1
    for i, (fecha, ym, etq) in enumerate(PERIODOS):
        rr = first + i
        C(ws, f"A{rr}", fecha, fmt=DATEF, border=box_thin)
        C(ws, f"B{rr}", ym, border=box_thin)
        C(ws, f"C{rr}", etq, border=box_thin, ha="center")
        amc = f"$B${rr}"
        C(ws, f"D{rr}", f'=SUMIFS({abs_},{am},{amc},{ing},1)', fmt=CLP0, border=box_thin)
        C(ws, f"E{rr}", f'=SUMIFS({abs_},{am},{amc},{gas},1)', fmt=CLP0, border=box_thin)
        C(ws, f"F{rr}", f'=SUMIFS({abs_},{am},{amc},{aho},1)', fmt=CLP0, border=box_thin)
        C(ws, f"G{rr}", f'=SUMIFS({abs_},{am},{amc},{inv},1)', fmt=CLP0, border=box_thin)
        C(ws, f"H{rr}", f'=nw_inicial+SUMIFS({abs_},{fch},"<="&EOMONTH($A{rr},0),{ing},1)-SUMIFS({abs_},{fch},"<="&EOMONTH($A{rr},0),{gas},1)', fmt=CLP0, border=box_thin)
        C(ws, f"I{rr}", f'=IF(D{rr}=0,0,(F{rr}+G{rr})/D{rr})', fmt=PCT, border=box_thin)
        C(ws, f"J{rr}", f'=SUMIFS({abs_},{am},{amc},{hor},1)', fmt=CLP0, border=box_thin)
        C(ws, f"K{rr}", f'=SUMIFS({abs_},{am},{amc},{ese},1)', fmt=CLP0, border=box_thin)
        C(ws, f"L{rr}", f'=SUMIFS({abs_},{am},{amc},{dis},1)', fmt=CLP0, border=box_thin)
        C(ws, f"M{rr}", f'=SUMIFS({abs_},{am},{amc},{rec},1,{gas},1)', fmt=CLP0, border=box_thin)
    last = first + len(PERIODOS) - 1
    dn(wb, "lstPeriodos", f"'ZZ_Datos'!$B${first}:$B${last}")
    P = dict(first=first, last=last)

    # promedios 3m / 6m (gasto total), referencia al mes actual
    C(ws, "A24", "Gasto prom. 3m", )
    idx = f'MATCH(cfg_MesActual,$B${first}:$B${last},0)'
    C(ws, "B24", f'=IFERROR(AVERAGE(INDEX($E${first}:$E${last},MAX(1,{idx}-2)):INDEX($E${first}:$E${last},{idx})),0)', fmt=CLP0)
    dn(wb, "gasto_prom3", "'ZZ_Datos'!$B$24")
    C(ws, "A25", "Gasto prom. 6m")
    C(ws, "B25", f'=IFERROR(AVERAGE(INDEX($E${first}:$E${last},MAX(1,{idx}-5)):INDEX($E${first}:$E${last},{idx})),0)', fmt=CLP0)
    dn(wb, "gasto_prom6", "'ZZ_Datos'!$B$25")

    # ---- Gasto por categoria (mes actual) ----
    cc0 = 16  # col P
    C(ws, f"{get_column_letter(cc0)}{pr0-1}", "Gasto por categoría (mes actual)",
      bold=True, color=WHITE, fill=NAVY2)
    for j, h in enumerate(["Categoría", "Gasto", "Presupuesto"]):
        C(ws, f"{get_column_letter(cc0+j)}{pr0}", h, bold=True, size=9, color=WHITE,
          fill=NAVY, ha="center", border=box_thin)
    cat_first = pr0 + 1
    cat_list = [c for c, _ in PRESUPUESTO]
    for i, cn in enumerate(cat_list):
        rr = cat_first + i
        C(ws, f"{get_column_letter(cc0)}{rr}", cn, border=box_thin)
        C(ws, f"{get_column_letter(cc0+1)}{rr}",
          f'=SUMIFS({abs_},{am},cfg_MesActual,{cat},$%s{rr},{gas},1)' % get_column_letter(cc0),
          fmt=CLP0, border=box_thin)
        C(ws, f"{get_column_letter(cc0+2)}{rr}",
          f'=IFERROR(VLOOKUP($%s{rr},tblPresupuesto,2,0),0)' % get_column_letter(cc0),
          fmt=CLP0, border=box_thin)
    cat_last = cat_first + len(cat_list) - 1
    CAT = dict(first=cat_first, last=cat_last, c=cc0)

    # ---- Gasto por cuenta (mes actual) ----
    ac0 = 20  # col T
    C(ws, f"{get_column_letter(ac0)}{pr0-1}", "Gasto por cuenta (mes actual)",
      bold=True, color=WHITE, fill=NAVY2)
    for j, h in enumerate(["Cuenta", "Gasto"]):
        C(ws, f"{get_column_letter(ac0+j)}{pr0}", h, bold=True, size=9, color=WHITE,
          fill=NAVY, ha="center", border=box_thin)
    acc_first = pr0 + 1
    acc_list = ["Santander", "Mercado Pago", "MACH", "Efectivo", "Otros"]
    for i, an in enumerate(acc_list):
        rr = acc_first + i
        C(ws, f"{get_column_letter(ac0)}{rr}", an, border=box_thin)
        C(ws, f"{get_column_letter(ac0+1)}{rr}",
          f'=SUMIFS({abs_},{am},cfg_MesActual,{cto},$%s{rr},{gas},1)' % get_column_letter(ac0),
          fmt=CLP0, border=box_thin)
    acc_last = acc_first + len(acc_list) - 1
    ACC = dict(first=acc_first, last=acc_last, c=ac0)

    # ---- Comercios (mes actual) + Top 10 ----
    mc0 = 23  # col W
    C(ws, f"{get_column_letter(mc0)}{pr0-1}", "Comercios (mes actual)",
      bold=True, color=WHITE, fill=NAVY2)
    for j, h in enumerate(["Nombre", "Clave", "Gasto"]):
        C(ws, f"{get_column_letter(mc0+j)}{pr0}", h, bold=True, size=9, color=WHITE,
          fill=NAVY, ha="center", border=box_thin)
    com_first = pr0 + 1
    for i, (nombre, clave) in enumerate(COMERCIOS):
        rr = com_first + i
        C(ws, f"{get_column_letter(mc0)}{rr}", nombre, border=box_thin)
        C(ws, f"{get_column_letter(mc0+1)}{rr}", clave, border=box_thin)
        C(ws, f"{get_column_letter(mc0+2)}{rr}",
          f'=SUMIFS({abs_},{desc},"*"&$%s{rr}&"*",{am},cfg_MesActual,{gas},1)' % get_column_letter(mc0+1),
          fmt=CLP0, border=box_thin)
    com_last = com_first + len(COMERCIOS) - 1
    name_rng = f"${get_column_letter(mc0)}${com_first}:${get_column_letter(mc0)}${com_last}"
    val_rng = f"${get_column_letter(mc0+2)}${com_first}:${get_column_letter(mc0+2)}${com_last}"

    # Top 10
    tc0 = 27  # col AA
    C(ws, f"{get_column_letter(tc0)}{pr0-1}", "Top 10 comercios",
      bold=True, color=WHITE, fill=NAVY2)
    for j, h in enumerate(["Comercio", "Gasto"]):
        C(ws, f"{get_column_letter(tc0+j)}{pr0}", h, bold=True, size=9, color=WHITE,
          fill=NAVY, ha="center", border=box_thin)
    top_first = pr0 + 1
    for k in range(10):
        rr = top_first + k
        vcell = f"{get_column_letter(tc0+1)}{rr}"
        C(ws, vcell, f'=IFERROR(LARGE({val_rng},{k+1}),0)', fmt=CLP0, border=box_thin)
        C(ws, f"{get_column_letter(tc0)}{rr}",
          f'=IFERROR(INDEX({name_rng},MATCH({vcell},{val_rng},0)),"")', border=box_thin)
    top_last = top_first + 9
    TOP = dict(first=top_first, last=top_last, c=tc0)

    for col in "ABCDEFGHIJKLM":
        ws.column_dimensions[col].width = 11
    for c in [cc0, ac0, mc0, tc0]:
        ws.column_dimensions[get_column_letter(c)].width = 16

    ws.sheet_state = "hidden"
    return dict(P=P, CAT=CAT, ACC=ACC, TOP=TOP)


# --------------------------------------------------------------------------- #
# 05_Transacciones (tabla maestra tblTx)
# --------------------------------------------------------------------------- #
def build_transacciones(wb, sample):
    ws = wb["05_Transacciones"]
    sheet_title(ws, "05", "Transacciones",
                "Base maestra. Pega/edita solo columnas amarillas. Las grises se calculan. "
                "El gasto real es solo Tipo = 'Gasto'.")
    hdr = TX_HEADER_ROW

    # Leyenda
    C(ws, "B4", "Inputs", fill=INPUT, ha="center", border=box_thin, size=9, bold=True)
    C(ws, "C4", "= editar aquí", size=9, italic=True, color=SLATE, ha="left")
    C(ws, "E4", "Calculado", fill=CALC, ha="center", border=box_thin, size=9, bold=True)
    C(ws, "F4", "= no tocar (fórmula)", size=9, italic=True, color=SLATE, ha="left")

    # Encabezados
    for j, (key, h, kind, w, fmt, f) in enumerate(TX_COLS):
        cidx = j + 2
        cl = get_column_letter(cidx)
        C(ws, f"{cl}{hdr}", h, bold=True, size=9, color=WHITE, fill=NAVY,
          ha="center", wrap=True, border=box_thin)
        ws.column_dimensions[cl].width = w
        if kind == "calc_hidden":
            ws.column_dimensions[cl].hidden = True
    ws.row_dimensions[hdr].height = 30

    # Datos (capacidad TX_ROWS); rellena ejemplos en las primeras filas
    data_first = hdr + 1
    for i in range(TX_ROWS):
        rr = data_first + i
        sample_row = sample[i] if i < len(sample) else None
        mapping = {k: f"{get_column_letter(j+2)}{rr}" for j, (k, *_x) in enumerate(TX_COLS)}
        for j, (key, h, kind, w, fmt, f) in enumerate(TX_COLS):
            cl = get_column_letter(j + 2)
            coord = f"{cl}{rr}"
            if kind in ("calc", "calc_hidden"):
                C(ws, coord, f.format(**mapping), fmt=fmt, size=9,
                  fill=CALC if kind == "calc" else None,
                  border=box_thin if kind == "calc" else None,
                  ha="center" if fmt in (NUM, "0", PCT, CLP0) else None,
                  color=SLATE if kind == "calc_hidden" else INK)
            else:
                val = sample_row.get(key) if sample_row else None
                C(ws, coord, val, fmt=fmt, size=9, fill=INPUT, border=box_thin,
                  ha="center" if fmt in (DATEF, CLP) else None)
    data_last = data_first + TX_ROWS - 1

    # Tabla
    last_col = get_column_letter(len(TX_COLS) + 1)
    add_table(ws, f"B{hdr}:{last_col}{data_last}", "tblTx", banded=False)
    ws.freeze_panes = f"D{data_first}"

    # Validaciones (dropdowns)
    for key, lst in INPUT_KEYS_DROPDOWN.items():
        cl = COL_LETTER[key]
        dv = DataValidation(type="list", formula1=f"={lst}", allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{cl}{data_first}:{cl}{data_last}")

    # Formato condicional
    est = COL_LETTER["estado"]; val = COL_LETTER["validacion"]; dup = COL_LETTER["dup"]
    rng_est = f"{est}{data_first}:{est}{data_last}"
    rng_val = f"{val}{data_first}:{val}{data_last}"
    rng_dup = f"{dup}{data_first}:{dup}{data_last}"
    ws.conditional_formatting.add(rng_est, CellIsRule(
        operator="equal", formula=['"Sin clasificar"'],
        fill=PatternFill("solid", fgColor=BAD_F), font=Font(color=BAD_T, bold=True)))
    ws.conditional_formatting.add(rng_val, CellIsRule(
        operator="equal", formula=['"Revisar"'],
        fill=PatternFill("solid", fgColor=WARN_F), font=Font(color=WARN_T, bold=True)))
    ws.conditional_formatting.add(rng_dup, CellIsRule(
        operator="equal", formula=['"Posible dup"'],
        fill=PatternFill("solid", fgColor=BAD_F), font=Font(color=BAD_T, bold=True)))
    return ws


# --------------------------------------------------------------------------- #
# 04_Reglas_Categorizacion
# --------------------------------------------------------------------------- #
def build_reglas(wb):
    ws = wb["04_Reglas_Categorizacion"]
    sheet_title(ws, "04", "Reglas de categorización",
                "Motor de auto-clasificación. Si la descripción contiene la palabra clave, "
                "se sugiere categoría/tipo. Menor prioridad = se evalúa primero. Ordena por prioridad.")
    ws.freeze_panes = "A7"
    headers = ["Prioridad", "Activo", "Fuente", "Cuenta", "Palabra clave",
               "Categoría", "Subcategoría", "Tipo movimiento", "Esencial",
               "Recurrente", "Hormiga", "Meta", "Comentario"]
    b = write_block(
        ws, 5, 2, "Reglas (motor de clasificación)", headers, REGLAS,
        name="tblReglas",
        input_cols=set(range(13)),
        fmts={0: "0", 1: "0", 8: "0", 9: "0", 10: "0"},
        widths={0: 9, 1: 7, 2: 10, 3: 10, 4: 22, 5: 16, 6: 16, 7: 18, 8: 9,
                9: 10, 10: 9, 11: 16, 12: 30})
    # dropdowns en reglas
    for j, lst in [(5, "lstCategorias"), (6, "lstSubcat"), (7, "lstTipoMov")]:
        cl = get_column_letter(2 + j)
        dv = DataValidation(type="list", formula1=f"={lst}", allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{cl}{b['first']}:{cl}{b['last']}")
    # resaltar reglas inactivas
    ws.conditional_formatting.add(
        f"B{b['first']}:N{b['last']}",
        FormulaRule(formula=[f"$C{b['first']}=0"],
                    fill=PatternFill("solid", fgColor="EFEFEF"),
                    font=Font(color="9AA4AC")))
    return ws


# --------------------------------------------------------------------------- #
# 02_Importacion_Bancos
# --------------------------------------------------------------------------- #
def build_importacion(wb):
    ws = wb["02_Importacion_Bancos"]
    sheet_title(ws, "02", "Importación de bancos (staging)",
                "Pega aquí movimientos crudos de Santander / Mercado Pago / MACH / otros. "
                "Limpia y revisa, luego copia a 05_Transacciones.")
    # Instrucciones
    pasos = [
        "1. Exporta el movimiento desde el banco/app (CSV o XLSX).",
        "2. Pega los datos crudos en las columnas amarillas (una fila por movimiento).",
        "3. Usa 03_Mapeo_Columnas si los nombres de columna difieren.",
        "4. Revisa Fecha/Monto normalizados y la marca de duplicado.",
        "5. Cuando estén OK, copia las filas a 05_Transacciones.",
    ]
    for i, p in enumerate(pasos):
        merge(ws, f"B{4+i}:H{4+i}")
        C(ws, f"B{4+i}", p, size=10, color=INK, ha="left")

    headers = ["ID importación", "Fuente", "Cuenta", "Fecha original",
               "Fecha normalizada", "Descripción original", "Descripción limpia",
               "Monto original", "Monto normalizado", "Cargo/Abono", "Moneda",
               "Saldo", "Archivo origen", "Fecha de carga", "Estado",
               "Observación", "Duplicado potencial", "Validación"]
    r0 = 10
    # ejemplos
    ej = [
        ("IMP-0001", "Santander", "Santander", "05-05-2026", None,
         "PAGO ARRIENDO DEPTO", None, -450000, None, "Cargo", "CLP", 50000,
         "santander_may.csv", None, "Pendiente", "", None, None),
        ("IMP-0002", "Mercado Pago", "Mercado Pago", "06/05/2026", None,
         "LIDER COMPRA SUPERMERCADO", None, -95000, None, "Cargo", "CLP", None,
         "mp_may.xlsx", None, "Pendiente", "", None, None),
    ]
    NBLANK = 60
    data = []
    for row in ej:
        data.append(row)
    for _ in range(NBLANK):
        data.append(tuple([None] * len(headers)))

    b = write_block(ws, r0, 2, "Movimientos importados (zona de pegado)", headers, data,
                    name="tblImport",
                    input_cols={0, 1, 2, 3, 5, 7, 9, 10, 11, 12},
                    fmts={7: CLP, 11: CLP},
                    widths={0: 12, 1: 13, 2: 13, 3: 13, 4: 14, 5: 30, 6: 28,
                            7: 13, 8: 14, 9: 11, 10: 8, 11: 12, 12: 16, 13: 13,
                            14: 11, 15: 18, 16: 14, 17: 11})
    # formulas en columnas calculadas
    fcol = {h: get_column_letter(2 + i) for i, h in enumerate(headers)}
    for rr in range(b['first'], b['last'] + 1):
        fo = f"{fcol['Fecha original']}{rr}"
        do = f"{fcol['Descripción original']}{rr}"
        mo = f"{fcol['Monto original']}{rr}"
        C(ws, f"{fcol['Fecha normalizada']}{rr}",
          f'=IF({fo}="","",IFERROR(DATEVALUE(SUBSTITUTE({fo},"/","-")),{fo}))',
          fmt=DATEF, size=10, fill=CALC, border=box_thin)
        C(ws, f"{fcol['Descripción limpia']}{rr}",
          f'=IF({do}="","",TRIM(UPPER({do})))', size=10, fill=CALC, border=box_thin)
        C(ws, f"{fcol['Monto normalizado']}{rr}",
          f'=IF({mo}="","",ABS({mo}))', fmt=CLP0, size=10, fill=CALC, border=box_thin)
        C(ws, f"{fcol['Fecha de carga']}{rr}",
          f'=IF({fcol["ID importación"]}{rr}="","",TODAY())', fmt=DATEF, size=10, fill=CALC, border=box_thin)
        C(ws, f"{fcol['Duplicado potencial']}{rr}",
          f'=IF({fo}="","",IF(COUNTIFS({fcol["Fecha original"]}{b["first"]}:{fcol["Fecha original"]}{b["last"]},{fo},'
          f'{fcol["Monto original"]}{b["first"]}:{fcol["Monto original"]}{b["last"]},{mo})>1,"Posible dup",""))',
          size=10, fill=CALC, border=box_thin)
        C(ws, f"{fcol['Validación']}{rr}",
          f'=IF({fcol["ID importación"]}{rr}="","",IF(OR({fo}="",{mo}=""),"Revisar","OK"))',
          size=10, fill=CALC, border=box_thin)
    ws.freeze_panes = f"B{b['first']}"
    return ws


# --------------------------------------------------------------------------- #
# 03_Mapeo_Columnas
# --------------------------------------------------------------------------- #
def build_mapeo(wb):
    ws = wb["03_Mapeo_Columnas"]
    sheet_title(ws, "03", "Mapeo de columnas",
                "Estandariza los nombres de columna de cada banco/app a un formato único. "
                "Lo usa Power Query (Nivel 2) o tú al pegar manualmente.")
    ws.freeze_panes = "A7"
    headers = ["Fuente", "Nombre columna original", "Nombre columna estándar",
               "Tipo de dato", "Transformación requerida", "Ejemplo", "Comentario"]
    data = [
        ("Santander", "Fecha", "Fecha original", "Fecha", "dd-mm-yyyy", "05-05-2026", ""),
        ("Santander", "Descripción", "Descripción original", "Texto", "TRIM/UPPER", "PAGO ARRIENDO", ""),
        ("Santander", "Cargo", "Monto original", "Número", "negativo = gasto", "-450000", ""),
        ("Santander", "Abono", "Monto original", "Número", "positivo = ingreso", "1500000", ""),
        ("Mercado Pago", "Fecha de operación", "Fecha original", "Fecha", "dd/mm/yyyy -> fecha", "06/05/2026", ""),
        ("Mercado Pago", "Detalle", "Descripción original", "Texto", "TRIM/UPPER", "LIDER", ""),
        ("Mercado Pago", "Valor", "Monto original", "Número", "signo según tipo", "-95000", ""),
        ("MACH", "Fecha", "Fecha original", "Fecha", "dd-mm-yyyy", "04-05-2026", ""),
        ("MACH", "Glosa", "Descripción original", "Texto", "TRIM/UPPER", "UBER TRIP", ""),
        ("MACH", "Monto", "Monto original", "Número", "negativo = gasto", "-4500", ""),
    ]
    NBLANK = 15
    data = data + [tuple([None] * len(headers)) for _ in range(NBLANK)]
    write_block(ws, 5, 2, "Diccionario de mapeo", headers, data, name="tblMapeo",
                input_cols=set(range(7)),
                widths={0: 14, 1: 22, 2: 22, 3: 12, 4: 26, 5: 16, 6: 26})
    return ws


# short refs reutilizados
_ABS = tx_ref("monto_abs"); _AM = tx_ref("anomes"); _ING = tx_ref("es_ing")
_GAS = tx_ref("es_gas"); _AHO = tx_ref("es_aho"); _INV = tx_ref("es_inv")
_HOR = tx_ref("es_hor"); _REC = tx_ref("es_rec"); _DIS = tx_ref("es_dis")
_CAT = tx_ref("categoria"); _META = tx_ref("meta")


# --------------------------------------------------------------------------- #
# 06_Presupuesto_Mensual
# --------------------------------------------------------------------------- #
def build_presupuesto(wb):
    ws = wb["06_Presupuesto_Mensual"]
    sheet_title(ws, "06", "Presupuesto mensual",
                "Planificado vs real del mes actual (zero-based). Edita el presupuesto en "
                "01_Config. Cambia el mes en 01_Config.")
    # caja de mes
    C(ws, "B5", "Mes:", bold=True, ha="right")
    C(ws, "C5", "=cfg_MesActual", bold=True, fill=ACCENT_BG, border=box_thin, ha="center")
    C(ws, "E5", "Distribución sugerida (sobre líquido):", italic=True, color=SLATE, ha="left")
    merge(ws, "E5:I5")

    headers = ["Categoría", "Presupuesto", "Real mes", "Diferencia", "Dif %",
               "Estado", "Real mes ant.", "Acción sugerida"]
    cats = [c for c, _ in PRESUPUESTO]
    r0 = 7
    data = []
    for cn in cats:
        data.append((cn, None, None, None, None, None, None, None))
    b = write_block(ws, r0, 2, "Presupuesto vs real por categoría", headers, data,
                    name="tblPptoMes",
                    input_cols=set(),
                    fmts={1: CLP0, 2: CLP0, 3: CLP, 4: PCT, 6: CLP0},
                    widths={0: 20, 1: 14, 2: 14, 3: 14, 4: 9, 5: 14, 6: 14, 7: 40})
    col = {h: get_column_letter(2 + i) for i, h in enumerate(headers)}
    for i, cn in enumerate(cats):
        rr = b['first'] + i
        cat_c = f"{col['Categoría']}{rr}"
        pre_c = f"{col['Presupuesto']}{rr}"
        real_c = f"{col['Real mes']}{rr}"
        dif_c = f"{col['Diferencia']}{rr}"
        C(ws, pre_c, f'=IFERROR(VLOOKUP({cat_c},tblPresupuesto,2,0),0)', fmt=CLP0, border=box_thin, fill=CALC, size=10)
        C(ws, real_c, f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_CAT},{cat_c},{_GAS},1)', fmt=CLP0, border=box_thin, fill=CALC, size=10)
        C(ws, dif_c, f'={pre_c}-{real_c}', fmt=CLP, border=box_thin, fill=CALC, size=10)
        C(ws, f"{col['Dif %']}{rr}", f'=IFERROR({real_c}/{pre_c},0)', fmt=PCT, border=box_thin, fill=CALC, size=10, ha="center")
        C(ws, f"{col['Estado']}{rr}",
          f'=IF({real_c}<={pre_c},"En línea",IF({real_c}<={pre_c}*(1+cfg_UmbralPpto),"Atención","Excedido"))',
          border=box_thin, fill=CALC, size=10, ha="center")
        C(ws, f"{col['Real mes ant.']}{rr}",
          f'=SUMIFS({_ABS},{_AM},cfg_MesAnterior,{_CAT},{cat_c},{_GAS},1)', fmt=CLP0, border=box_thin, fill=CALC, size=10)
        C(ws, f"{col['Acción sugerida']}{rr}",
          f'=IF({real_c}<={pre_c},"OK, dentro de presupuesto.",'
          f'IF({real_c}<={pre_c}*(1+cfg_UmbralPpto),"Cerca del límite: vigilar la categoría.",'
          f'"Excedido en "&TEXT({real_c}-{pre_c},"$#,##0")&": revisar y recortar."))',
          border=box_thin, fill=CALC, size=10, ha="left")
    # Totales
    tr = b['last'] + 1
    C(ws, f"{col['Categoría']}{tr}", "TOTAL", bold=True, fill=ACCENT_BG, border=box_thin)
    C(ws, f"{col['Presupuesto']}{tr}", f'=SUM({col["Presupuesto"]}{b["first"]}:{col["Presupuesto"]}{b["last"]})', fmt=CLP0, bold=True, fill=ACCENT_BG, border=box_thin)
    C(ws, f"{col['Real mes']}{tr}", f'=SUM({col["Real mes"]}{b["first"]}:{col["Real mes"]}{b["last"]})', fmt=CLP0, bold=True, fill=ACCENT_BG, border=box_thin)
    C(ws, f"{col['Diferencia']}{tr}", f'=SUM({col["Diferencia"]}{b["first"]}:{col["Diferencia"]}{b["last"]})', fmt=CLP, bold=True, fill=ACCENT_BG, border=box_thin)
    C(ws, f"{col['Real mes ant.']}{tr}", f'=SUM({col["Real mes ant."]}{b["first"]}:{col["Real mes ant."]}{b["last"]})', fmt=CLP0, bold=True, fill=ACCENT_BG, border=box_thin)

    # Formato condicional Estado
    rng = f"{col['Estado']}{b['first']}:{col['Estado']}{b['last']}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Excedido"'], fill=PatternFill("solid", fgColor=BAD_F), font=Font(color=BAD_T, bold=True)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Atención"'], fill=PatternFill("solid", fgColor=WARN_F), font=Font(color=WARN_T, bold=True)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"En línea"'], fill=PatternFill("solid", fgColor=GOOD_F), font=Font(color=GOOD_T, bold=True)))

    # Resumen totales (promedios)
    sr = tr + 2
    box = [
        ("Presupuesto total mensual", f'=SUM(tblPresupuesto[Presupuesto mensual])', CLP0),
        ("Gasto real del mes", f'={col["Real mes"]}{tr}', CLP0),
        ("Gasto prom. últimos 3 meses", '=gasto_prom3', CLP0),
        ("Gasto prom. últimos 6 meses", '=gasto_prom6', CLP0),
        ("Ingreso líquido del mes", f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_ING},1)', CLP0),
        ("Margen disponible (ingreso - gasto)", f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_ING},1)-{col["Real mes"]}{tr}', CLP),
    ]
    C(ws, f"B{sr}", "Resumen del mes", bold=True, color=WHITE, fill=NAVY2)
    merge(ws, f"B{sr}:D{sr}")
    for i, (lab, frm, fmt) in enumerate(box):
        rr = sr + 1 + i
        merge(ws, f"B{rr}:C{rr}")
        C(ws, f"B{rr}", lab, size=10, ha="left", border=box_thin, fill=BAND)
        C(ws, f"D{rr}", frm, fmt=fmt, bold=True, border=box_thin, ha="center")
    ws.freeze_panes = "A7"
    return ws


# --------------------------------------------------------------------------- #
# 07_Metas_Sinking_Funds
# --------------------------------------------------------------------------- #
def build_metas(wb):
    ws = wb["07_Metas_Sinking_Funds"]
    sheet_title(ws, "07", "Metas y sinking funds",
                "Fondos para compras y objetivos. Aporta etiquetando movimientos de tipo "
                "Ahorro/Inversión con la meta en 05_Transacciones.")
    headers = ["ID", "Meta", "Categoría", "Prioridad", "Monto objetivo",
               "Aporte inicial", "Aportes acumulados", "Monto actual",
               "Fecha objetivo", "Meses restantes", "Ahorro mensual requerido",
               "% avance", "Gap pendiente", "Estado", "Comentario"]
    metas_seed = [
        ("M01", "Fondo de emergencia", "Ahorro", "Alta", 4500000, 300000, None, None, dt.date(2026, 12, 31), None, None, None, None, None, "3-6 meses de gastos"),
        ("M02", "Viaje Sur de Chile",  "Ocio",   "Media", 1200000, 0, None, None, dt.date(2026, 11, 30), None, None, None, None, None, ""),
        ("M03", "Notebook",            "Tecnología", "Media", 900000, 0, None, None, dt.date(2026, 9, 30), None, None, None, None, None, ""),
        ("M04", "Ropa / temporada",    "Ropa",   "Baja",  300000, 0, None, None, dt.date(2026, 8, 31), None, None, None, None, None, ""),
    ]
    b = write_block(ws, 5, 2, "Metas", headers, metas_seed, name="tblMetas",
                    input_cols={0, 1, 2, 3, 4, 5, 8, 14},
                    fmts={4: CLP0, 5: CLP0, 6: CLP0, 7: CLP0, 8: DATEF, 9: "0",
                          10: CLP0, 11: PCT, 12: CLP0},
                    widths={0: 7, 1: 20, 2: 13, 3: 9, 4: 14, 5: 13, 6: 14, 7: 14,
                            8: 13, 9: 11, 10: 16, 11: 10, 12: 14, 13: 16, 15: 22})
    col = {h: get_column_letter(2 + i) for i, h in enumerate(headers)}
    for i in range(len(metas_seed)):
        rr = b['first'] + i
        meta_c = f"{col['Meta']}{rr}"
        obj_c = f"{col['Monto objetivo']}{rr}"
        ini_c = f"{col['Aporte inicial']}{rr}"
        acc_c = f"{col['Aportes acumulados']}{rr}"
        act_c = f"{col['Monto actual']}{rr}"
        fec_c = f"{col['Fecha objetivo']}{rr}"
        mes_c = f"{col['Meses restantes']}{rr}"
        gap_c = f"{col['Gap pendiente']}{rr}"
        C(ws, acc_c, f'=SUMIFS({_ABS},{_META},{meta_c},{_AHO},1)+SUMIFS({_ABS},{_META},{meta_c},{_INV},1)', fmt=CLP0, fill=CALC, border=box_thin)
        C(ws, act_c, f'={ini_c}+{acc_c}', fmt=CLP0, fill=CALC, border=box_thin)
        C(ws, mes_c, f'=IF({fec_c}="","",MAX(0,(YEAR({fec_c})-YEAR(TODAY()))*12+MONTH({fec_c})-MONTH(TODAY())))', fmt="0", fill=CALC, border=box_thin, ha="center")
        C(ws, gap_c, f'=MAX(0,{obj_c}-{act_c})', fmt=CLP0, fill=CALC, border=box_thin)
        C(ws, f"{col['Ahorro mensual requerido']}{rr}", f'=IF({fec_c}="",{gap_c},IF({mes_c}<=0,{gap_c},{gap_c}/{mes_c}))', fmt=CLP0, fill=CALC, border=box_thin)
        C(ws, f"{col['% avance']}{rr}", f'=IFERROR({act_c}/{obj_c},0)', fmt=PCT, fill=CALC, border=box_thin, ha="center")
        C(ws, f"{col['Estado']}{rr}",
          f'=IF({obj_c}=0,"Sin objetivo",IF({act_c}>={obj_c},"Cumplida",IF({fec_c}="","Sin fecha",IF({mes_c}<=0,"Atrasada","En curso"))))',
          fill=CALC, border=box_thin, ha="center")
    # databars en % avance
    pa = f"{col['% avance']}{b['first']}:{col['% avance']}{b['last']}"
    ws.conditional_formatting.add(pa, DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color=TEAL))
    es = f"{col['Estado']}{b['first']}:{col['Estado']}{b['last']}"
    ws.conditional_formatting.add(es, CellIsRule(operator="equal", formula=['"Cumplida"'], fill=PatternFill("solid", fgColor=GOOD_F), font=Font(color=GOOD_T, bold=True)))
    ws.conditional_formatting.add(es, CellIsRule(operator="equal", formula=['"Atrasada"'], fill=PatternFill("solid", fgColor=BAD_F), font=Font(color=BAD_T, bold=True)))

    dn(wb, "lstMetas", f"'07_Metas_Sinking_Funds'!${col['Meta']}${b['first']}:${col['Meta']}${b['last']}")

    # grafico avance de metas
    ch = BarChart(); ch.type = "bar"; ch.title = "Avance por meta (%)"
    ch.height = 6.2; ch.width = 14; ch.style = 2; ch.legend = None
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.y_axis.numFmt = '0%'
    data = Reference(ws, min_col=2 + headers.index("% avance"), min_row=b['first'], max_row=b['last'])
    cats = Reference(ws, min_col=2 + headers.index("Meta"), min_row=b['first'], max_row=b['last'])
    ch.add_data(data, titles_from_data=False); ch.set_categories(cats)
    for s in ch.series:
        s.graphicalProperties.solidFill = TEAL
    ws.add_chart(ch, f"B{b['last']+3}")
    ws.freeze_panes = "A7"
    return dict(sheet="07_Metas_Sinking_Funds", first=b['first'], last=b['last'],
                col_meta=col['Meta'], col_pct=col['% avance'])


# --------------------------------------------------------------------------- #
# 08_Inversiones
# --------------------------------------------------------------------------- #
def build_inversiones(wb):
    ws = wb["08_Inversiones"]
    sheet_title(ws, "08", "Inversiones",
                "Tracking del portafolio. El modelo NO recomienda inversiones. "
                "Actualiza 'Valor actual' manualmente (sin claves ni APIs).")
    headers = ["Fecha", "Plataforma", "Instrumento", "Tipo de activo", "Moneda",
               "Monto aportado", "Aporte acumulado", "Valor actual",
               "Ganancia/Pérdida", "Rentabilidad %", "Peso %", "Comentario"]
    seed = [
        (dt.date(2026, 1, 2), "Fintual", "Risky Norris", "Fondo mutuo", "CLP", 150000, 450000, 470000, None, None, None, ""),
        (dt.date(2026, 1, 2), "Banco", "Depósito a plazo", "Deposito a plazo", "CLP", 0, 300000, 305000, None, None, None, ""),
        (dt.date(2026, 2, 2), "Racional", "ETF Global", "ETF", "CLP", 50000, 150000, 158000, None, None, None, ""),
        (dt.date(2026, 3, 2), "Cuenta remunerada", "Caja", "Cuenta remunerada", "CLP", 0, 100000, 100800, None, None, None, ""),
    ]
    b = write_block(ws, 5, 2, "Portafolio", headers, seed, name="tblInversiones",
                    input_cols={0, 1, 2, 3, 4, 5, 6, 7, 11},
                    fmts={0: DATEF, 5: CLP0, 6: CLP0, 7: CLP0, 8: CLP, 9: PCT, 10: PCT},
                    widths={0: 12, 1: 16, 2: 18, 3: 16, 4: 8, 5: 14, 6: 15, 7: 14,
                            8: 14, 9: 11, 10: 9, 11: 22})
    col = {h: get_column_letter(2 + i) for i, h in enumerate(headers)}
    valsum = f"SUM({col['Valor actual']}{b['first']}:{col['Valor actual']}{b['last']})"
    for i in range(len(seed)):
        rr = b['first'] + i
        acc_c = f"{col['Aporte acumulado']}{rr}"; val_c = f"{col['Valor actual']}{rr}"
        gan_c = f"{col['Ganancia/Pérdida']}{rr}"
        C(ws, gan_c, f'=IF({val_c}="","",{val_c}-{acc_c})', fmt=CLP, fill=CALC, border=box_thin)
        C(ws, f"{col['Rentabilidad %']}{rr}", f'=IFERROR({gan_c}/{acc_c},0)', fmt=PCT, fill=CALC, border=box_thin, ha="center")
        C(ws, f"{col['Peso %']}{rr}", f'=IFERROR({val_c}/{valsum},0)', fmt=PCT, fill=CALC, border=box_thin, ha="center")
    tr = b['last'] + 1
    C(ws, f"{col['Instrumento']}{tr}", "TOTAL", bold=True, fill=ACCENT_BG, border=box_thin)
    C(ws, f"{col['Aporte acumulado']}{tr}", f'=SUM({col["Aporte acumulado"]}{b["first"]}:{col["Aporte acumulado"]}{b["last"]})', fmt=CLP0, bold=True, fill=ACCENT_BG, border=box_thin)
    C(ws, f"{col['Valor actual']}{tr}", f'={valsum}', fmt=CLP0, bold=True, fill=ACCENT_BG, border=box_thin)
    C(ws, f"{col['Ganancia/Pérdida']}{tr}", f'=SUM({col["Ganancia/Pérdida"]}{b["first"]}:{col["Ganancia/Pérdida"]}{b["last"]})', fmt=CLP, bold=True, fill=ACCENT_BG, border=box_thin)

    # grafico composicion del portafolio
    ch = PieChart(); ch.title = "Composición del portafolio (valor actual)"
    ch.height = 7; ch.width = 11; ch.style = 2
    data = Reference(ws, min_col=2 + headers.index("Valor actual"), min_row=b['first'], max_row=b['last'])
    cats = Reference(ws, min_col=2 + headers.index("Instrumento"), min_row=b['first'], max_row=b['last'])
    ch.add_data(data, titles_from_data=False); ch.set_categories(cats)
    ch.dataLabels = DataLabelList(); ch.dataLabels.showPercent = True
    ws.add_chart(ch, f"B{tr+3}")

    ch2 = BarChart(); ch2.type = "col"; ch2.title = "Ganancia/pérdida por instrumento"
    ch2.height = 7; ch2.width = 12; ch2.style = 2; ch2.legend = None
    ch2.x_axis.delete = False; ch2.y_axis.delete = False
    d2 = Reference(ws, min_col=2 + headers.index("Ganancia/Pérdida"), min_row=b['first'], max_row=b['last'])
    c2 = Reference(ws, min_col=2 + headers.index("Instrumento"), min_row=b['first'], max_row=b['last'])
    ch2.add_data(d2, titles_from_data=False); ch2.set_categories(c2)
    for s in ch2.series:
        s.graphicalProperties.solidFill = NAVY
    ws.add_chart(ch2, f"J{tr+3}")
    ws.freeze_panes = "A7"
    return ws


# --------------------------------------------------------------------------- #
# 09_Deudas_Cuotas
# --------------------------------------------------------------------------- #
def build_deudas(wb):
    ws = wb["09_Deudas_Cuotas"]
    sheet_title(ws, "09", "Deudas y cuotas",
                "Registra deudas y su cuota mensual. La carga se compara con tu ingreso líquido.")
    headers = ["ID", "Acreedor", "Tipo de deuda", "Monto original", "Saldo pendiente",
               "Tasa mensual", "Cuota mensual", "Fecha inicio", "Fecha vencimiento",
               "Meses restantes", "Prioridad", "Estado", "Comentario"]
    seed = [
        ("D01", "Santander", "Tarjeta de crédito", 800000, 450000, 0.025, 90000, dt.date(2025, 11, 1), dt.date(2026, 10, 1), None, "Alta", None, ""),
        ("D02", "Banco", "Crédito de consumo", 2000000, 1200000, 0.018, 80000, dt.date(2025, 6, 1), dt.date(2027, 6, 1), None, "Media", None, ""),
    ]
    b = write_block(ws, 5, 2, "Deudas", headers, seed, name="tblDeudas",
                    input_cols={0, 1, 2, 3, 4, 5, 6, 7, 8, 10, 12},
                    fmts={3: CLP0, 4: CLP0, 5: PCT, 6: CLP0, 7: DATEF, 8: DATEF, 9: "0"},
                    widths={0: 7, 1: 14, 2: 18, 3: 14, 4: 14, 5: 11, 6: 13, 7: 12,
                            8: 13, 9: 11, 10: 10, 11: 14, 12: 20})
    col = {h: get_column_letter(2 + i) for i, h in enumerate(headers)}
    for i in range(len(seed)):
        rr = b['first'] + i
        sal_c = f"{col['Saldo pendiente']}{rr}"; cuo_c = f"{col['Cuota mensual']}{rr}"
        C(ws, f"{col['Meses restantes']}{rr}", f'=IF({sal_c}<=0,0,IF({cuo_c}<=0,"",ROUNDUP({sal_c}/{cuo_c},0)))', fmt="0", fill=CALC, border=box_thin, ha="center")
        C(ws, f"{col['Estado']}{rr}", f'=IF({sal_c}<=0,"Pagada",IF({cuo_c}/cfg_SueldoLiquido>0.15,"Carga alta","En curso"))', fill=CALC, border=box_thin, ha="center")
    # Resumen
    sr = b['last'] + 2
    C(ws, f"B{sr}", "Resumen de deuda", bold=True, color=WHITE, fill=NAVY2)
    merge(ws, f"B{sr}:D{sr}")
    items = [
        ("Total deuda pendiente", f'=SUM({col["Saldo pendiente"]}{b["first"]}:{col["Saldo pendiente"]}{b["last"]})', CLP0),
        ("Cuota mensual total", f'=SUM({col["Cuota mensual"]}{b["first"]}:{col["Cuota mensual"]}{b["last"]})', CLP0),
        ("Deuda / ingreso líquido (meses)", f'=IFERROR(SUM({col["Saldo pendiente"]}{b["first"]}:{col["Saldo pendiente"]}{b["last"]})/cfg_SueldoLiquido,0)', '0.0'),
        ("Carga mensual (% del líquido)", f'=IFERROR(SUM({col["Cuota mensual"]}{b["first"]}:{col["Cuota mensual"]}{b["last"]})/cfg_SueldoLiquido,0)', PCT),
    ]
    for i, (lab, frm, fmt) in enumerate(items):
        rr = sr + 1 + i
        merge(ws, f"B{rr}:C{rr}")
        C(ws, f"B{rr}", lab, size=10, ha="left", border=box_thin, fill=BAND)
        C(ws, f"D{rr}", frm, fmt=fmt, bold=True, border=box_thin, ha="center")
    C(ws, f"B{sr+5}", "Alerta de carga", size=10, ha="left", border=box_thin, fill=BAND)
    merge(ws, f"B{sr+5}:C{sr+5}")
    C(ws, f"D{sr+5}", f'=IF(D{sr+4}>0.3,"Carga alta",IF(D{sr+4}>0.15,"Moderada","Saludable"))', bold=True, border=box_thin, ha="center")
    ws.conditional_formatting.add(f"D{sr+5}", CellIsRule(operator="equal", formula=['"Carga alta"'], fill=PatternFill("solid", fgColor=BAD_F), font=Font(color=BAD_T, bold=True)))
    ws.conditional_formatting.add(f"D{sr+5}", CellIsRule(operator="equal", formula=['"Saludable"'], fill=PatternFill("solid", fgColor=GOOD_F), font=Font(color=GOOD_T, bold=True)))
    ws.freeze_panes = "A7"
    return ws


# --------------------------------------------------------------------------- #
# 10_Saldos_Cuentas
# --------------------------------------------------------------------------- #
def build_saldos(wb):
    ws = wb["10_Saldos_Cuentas"]
    sheet_title(ws, "10", "Saldos por cuenta",
                "Reconciliación simple: compara el saldo estimado (según movimientos) con el "
                "saldo real que informas tú.")
    headers = ["Cuenta", "Saldo inicial", "Entradas", "Salidas", "Saldo estimado",
               "Saldo real", "Diferencia", "Incluir", "Líquido", "Estado"]
    seed = [(c[0], None, None, None, None, None, None, None, None, None) for c in CUENTAS]
    # saldo real de ejemplo en un par de cuentas
    real_seed = {"Santander": 520000, "Mercado Pago": None, "MACH": None}
    b = write_block(ws, 5, 2, "Cuentas", headers, seed, name="tblSaldos",
                    input_cols={5},
                    fmts={1: CLP0, 2: CLP0, 3: CLP0, 4: CLP0, 5: CLP, 6: CLP, 7: "0", 8: "0"},
                    widths={0: 16, 1: 14, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 9, 8: 9, 10: 14})
    col = {h: get_column_letter(2 + i) for i, h in enumerate(headers)}
    cto = tx_ref("cta_o"); cdt = tx_ref("cta_d")
    for i, c in enumerate(CUENTAS):
        rr = b['first'] + i
        cta_c = f"{col['Cuenta']}{rr}"
        C(ws, f"{col['Saldo inicial']}{rr}", f'=IFERROR(VLOOKUP({cta_c},tblCuentas,4,0),0)', fmt=CLP0, fill=CALC, border=box_thin)
        C(ws, f"{col['Entradas']}{rr}", f'=SUMIFS({_ABS},{_ING},1,{cto},{cta_c})+SUMIFS({_ABS},{cdt},{cta_c})', fmt=CLP0, fill=CALC, border=box_thin)
        C(ws, f"{col['Salidas']}{rr}", f'=SUMIFS({_ABS},{cto},{cta_c},{_ING},0)', fmt=CLP0, fill=CALC, border=box_thin)
        C(ws, f"{col['Saldo estimado']}{rr}", f'={col["Saldo inicial"]}{rr}+{col["Entradas"]}{rr}-{col["Salidas"]}{rr}', fmt=CLP0, fill=CALC, border=box_thin)
        # saldo real input
        rv = real_seed.get(c[0], None)
        C(ws, f"{col['Saldo real']}{rr}", rv, fmt=CLP, fill=INPUT, border=box_thin)
        C(ws, f"{col['Diferencia']}{rr}", f'=IF({col["Saldo real"]}{rr}="","",{col["Saldo real"]}{rr}-{col["Saldo estimado"]}{rr})', fmt=CLP, fill=CALC, border=box_thin)
        C(ws, f"{col['Incluir']}{rr}", f'=IFERROR(VLOOKUP({cta_c},tblCuentas,5,0),0)', fmt="0", fill=CALC, border=box_thin, ha="center")
        C(ws, f"{col['Líquido']}{rr}", f'=IFERROR(VLOOKUP({cta_c},tblCuentas,6,0),0)', fmt="0", fill=CALC, border=box_thin, ha="center")
        C(ws, f"{col['Estado']}{rr}", f'=IF({col["Saldo real"]}{rr}="","Sin dato",IF(ABS({col["Diferencia"]}{rr})>50000,"Descuadre","OK"))', fill=CALC, border=box_thin, ha="center")
    tr = b['last'] + 1
    C(ws, f"{col['Cuenta']}{tr}", "TOTAL", bold=True, fill=ACCENT_BG, border=box_thin)
    for h in ["Saldo inicial", "Entradas", "Salidas", "Saldo estimado"]:
        C(ws, f"{col[h]}{tr}", f'=SUM({col[h]}{b["first"]}:{col[h]}{b["last"]})', fmt=CLP0, bold=True, fill=ACCENT_BG, border=box_thin)
    est = f"{col['Estado']}{b['first']}:{col['Estado']}{b['last']}"
    ws.conditional_formatting.add(est, CellIsRule(operator="equal", formula=['"Descuadre"'], fill=PatternFill("solid", fgColor=BAD_F), font=Font(color=BAD_T, bold=True)))
    ws.conditional_formatting.add(est, CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", fgColor=GOOD_F), font=Font(color=GOOD_T, bold=True)))
    ws.freeze_panes = "A7"
    return ws


# --------------------------------------------------------------------------- #
# 11_Dashboard
# --------------------------------------------------------------------------- #
def build_dashboard(wb, D, M):
    from openpyxl.utils import column_index_from_string
    ws = wb["11_Dashboard"]
    ws.sheet_view.showGridLines = False
    ZZ = wb["ZZ_Datos"]
    pr_hdr = D['P']['first'] - 1
    pf, pl = D['P']['first'], D['P']['last']
    catc = D['CAT']['c']; catf, catl = D['CAT']['first'], D['CAT']['last']
    accc = D['ACC']['c']; accf, accl = D['ACC']['first'], D['ACC']['last']
    topc = D['TOP']['c']; topf, topl = D['TOP']['first'], D['TOP']['last']

    catnames = f"'ZZ_Datos'!${get_column_letter(catc)}${catf}:${get_column_letter(catc)}${catl}"
    catvals = f"'ZZ_Datos'!${get_column_letter(catc+1)}${catf}:${get_column_letter(catc+1)}${catl}"
    accnames = f"'ZZ_Datos'!${get_column_letter(accc)}${accf}:${get_column_letter(accc)}${accl}"
    accvals = f"'ZZ_Datos'!${get_column_letter(accc+1)}${accf}:${get_column_letter(accc+1)}${accl}"

    # Titulo
    merge(ws, "B2:Q2")
    C(ws, "B2", "11   Dashboard financiero", bold=True, size=20, color=WHITE, fill=NAVY, ha="left")
    ws.row_dimensions[2].height = 34
    merge(ws, "B3:K3")
    C(ws, "B3", '=CONCATENATE("Mes en revisión: ",cfg_MesActual)', size=11, color=NAVY2, bold=True, ha="left")
    ws.column_dimensions["A"].width = 2.5

    # anchos de columnas (tarjetas)
    widths = {"B": 13, "C": 11, "D": 11, "E": 2, "F": 13, "G": 11, "H": 11,
              "I": 2, "J": 13, "K": 11, "L": 11, "M": 2, "N": 13, "O": 11, "P": 11, "Q": 2}
    for c, w in widths.items():
        ws.column_dimensions[c].width = w

    coord = {}

    def kpi(lrow, c0, label, formula, fmt, key=None, accent=False):
        cl0 = get_column_letter(c0); cl2 = get_column_letter(c0 + 2)
        merge(ws, f"{cl0}{lrow}:{cl2}{lrow}")
        C(ws, f"{cl0}{lrow}", label, size=9, color=SLATE, ha="left", fill=CARD)
        merge(ws, f"{cl0}{lrow+1}:{cl2}{lrow+1}")
        vc = C(ws, f"{cl0}{lrow+1}", formula, size=16, bold=True,
               color=TEAL_DK if accent else NAVY, ha="left", fill=CARD, fmt=fmt)
        ws.row_dimensions[lrow].height = 15
        ws.row_dimensions[lrow + 1].height = 24
        outline(ws, f"{cl0}{lrow}:{cl2}{lrow+1}", side=Side(style="thin", color=LINE))
        if key:
            coord[key] = f"{cl0}{lrow+1}"
        return f"{cl0}{lrow+1}"

    ing = f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_ING},1)'
    gas = f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_GAS},1)'
    aho = f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_AHO},1)'
    inv = f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_INV},1)'

    # Nivel 1 - banda
    merge(ws, "B5:P5")
    C(ws, "B5", "NIVEL 1 · Resumen ejecutivo", bold=True, size=11, color=WHITE, fill=NAVY2, ha="left")

    # Fila 1 de KPIs
    kpi(7, 2, "Ingreso líquido del mes", ing, CLP0, key="ing")
    kpi(7, 6, "Gasto real del mes", gas, CLP0, key="gas")
    kpi(7, 10, "Ahorro del mes", aho, CLP0, key="aho", accent=True)
    kpi(7, 14, "Inversión del mes", inv, CLP0, key="inv", accent=True)
    # Fila 2
    kpi(10, 2, "Tasa de ahorro",
        f'=IFERROR(({aho[1:]}+{inv[1:]})/({ing[1:]}),0)', PCT, key="tasa", accent=True)
    kpi(10, 6, "Gasto vs presupuesto",
        f'=IFERROR(({gas[1:]})/SUM(tblPresupuesto[Presupuesto mensual]),0)', PCT, key="vsppto")
    kpi(10, 10, "Patrimonio neto",
        '=SUMIFS(tblSaldos[Saldo estimado],tblSaldos[Incluir],1)-SUM(tblDeudas[Saldo pendiente])', CLP0, key="nw")
    kpi(10, 14, "Fondo de emergencia",
        '=SUMIFS(tblMetas[Monto actual],tblMetas[Meta],"Fondo de emergencia")', CLP0, key="fe")
    # Fila 3
    kpi(13, 2, "Runway financiero (meses)",
        '=IFERROR(SUMIFS(tblSaldos[Saldo estimado],tblSaldos[Líquido],1)/gasto_prom3,0)', '0.0', key="runway")
    kpi(13, 6, "% avance metas",
        '=IFERROR(SUM(tblMetas[Monto actual])/SUM(tblMetas[Monto objetivo]),0)', PCT, key="metas")
    kpi(13, 10, "Gasto hormiga del mes",
        f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_HOR},1)', CLP0, key="hor")
    kpi(13, 14, "Gasto recurrente del mes",
        f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_REC},1,{_GAS},1)', CLP0, key="rec")
    # Fila 4
    kpi(16, 2, "Top categoría de gasto",
        f'=IFERROR(INDEX({catnames},MATCH(MAX({catvals}),{catvals},0)),"-")', None, key="topcat")
    estado_f = (f'=IF((({coord["tasa"]}>=cfg_TasaAhorroObj)+({coord["gas"]}<={coord["ing"]})+'
                f'({coord["vsppto"]}<=1+cfg_UmbralPpto))>=3,"Saludable",'
                f'IF((({coord["tasa"]}>=cfg_TasaAhorroObj)+({coord["gas"]}<={coord["ing"]})+'
                f'({coord["vsppto"]}<=1+cfg_UmbralPpto))=2,"Alerta","Problema"))')
    kpi(16, 6, "Estado financiero general", estado_f, None, key="estado")

    # Semáforo grande (banner derecha)
    merge(ws, "J16:P17")
    C(ws, "J16", f'=CONCATENATE("Semáforo: ",{coord["estado"]})', bold=True, size=14, color=WHITE, ha="center", fill=SLATE)
    ws.conditional_formatting.add("J16", FormulaRule(formula=[f'{coord["estado"]}="Saludable"'], fill=PatternFill("solid", fgColor=GOOD_T), font=Font(color=WHITE, bold=True, size=14)))
    ws.conditional_formatting.add("J16", FormulaRule(formula=[f'{coord["estado"]}="Alerta"'], fill=PatternFill("solid", fgColor="C9A227"), font=Font(color=WHITE, bold=True, size=14)))
    ws.conditional_formatting.add("J16", FormulaRule(formula=[f'{coord["estado"]}="Problema"'], fill=PatternFill("solid", fgColor=BAD_T), font=Font(color=WHITE, bold=True, size=14)))
    # formato semaforo en celda estado
    for st, fg, tx in [("Saludable", GOOD_F, GOOD_T), ("Alerta", WARN_F, WARN_T), ("Problema", BAD_F, BAD_T)]:
        ws.conditional_formatting.add(coord["estado"], CellIsRule(operator="equal", formula=[f'"{st}"'], fill=PatternFill("solid", fgColor=fg), font=Font(color=tx, bold=True)))

    # Nivel 3 - lecturas accionables
    ins_row = 19
    merge(ws, f"B{ins_row}:P{ins_row}")
    C(ws, f"B{ins_row}", "NIVEL 3 · Lecturas accionables del mes", bold=True, size=11, color=WHITE, fill=NAVY2, ha="left")
    insights = [
        '="• Tasa de ahorro "&TEXT(' + coord["tasa"] + ',"0.0%")&": "&IF(' + coord["tasa"] + '>=cfg_TasaAhorroObj,"sobre","bajo")&" el objetivo ("&TEXT(cfg_TasaAhorroObj,"0.0%")&")."',
        '="• Gasto vs presupuesto: "&TEXT(' + coord["vsppto"] + ',"0.0%")&" ("&IF(' + coord["vsppto"] + '<=1,"en línea",IF(' + coord["vsppto"] + '<=1+cfg_UmbralPpto,"atención","excedido"))&")."',
        '="• Categoría con más gasto: "&' + coord["topcat"] + '&" ("&TEXT(MAX(' + catvals + '),"$#,##0")&")."',
        '="• Cuenta con más gasto diario: "&IFERROR(INDEX(' + accnames + ',MATCH(MAX(' + accvals + '),' + accvals + ',0)),"-")&"."',
        '="• Gasto hormiga: "&TEXT(' + coord["hor"] + ',"$#,##0")&" ("&TEXT(IFERROR(' + coord["hor"] + '/' + coord["ing"] + ',0),"0.0%")&" del ingreso)."',
    ]
    for i, f in enumerate(insights):
        rr = ins_row + 1 + i
        merge(ws, f"B{rr}:P{rr}")
        C(ws, f"B{rr}", f, size=10, color=INK, ha="left", fill=BAND if i % 2 == 0 else WHITE)
        ws.row_dimensions[rr].height = 16

    # Nivel 2 - graficos
    g_row = ins_row + 7
    merge(ws, f"B{g_row}:P{g_row}")
    C(ws, f"B{g_row}", "NIVEL 2 · Explicación (gráficos para decidir)", bold=True, size=11, color=WHITE, fill=NAVY2, ha="left")

    def mk(kind, title, cat_ref, data_ref, anchor, *, stacked=False, pct=False,
           horizontal=False, pie=False, single=True):
        if pie:
            ch = PieChart()
        else:
            ch = BarChart() if kind == "bar" else LineChart()
            if kind == "bar":
                ch.type = "bar" if horizontal else "col"
                if stacked:
                    ch.grouping = "stacked"; ch.overlap = 100
            ch.x_axis.delete = False; ch.y_axis.delete = False
            ch.x_axis.majorGridlines = None
        ch.title = title
        ch.height = 6.4; ch.width = 9.2; ch.style = 2
        ch.add_data(data_ref, titles_from_data=not single)
        ch.set_categories(cat_ref)
        if pie:
            ch.dataLabels = DataLabelList(); ch.dataLabels.showPercent = True
        else:
            if pct:
                ch.y_axis.numFmt = '0%'
            if single:
                ch.legend = None
            for i, s in enumerate(ch.series):
                col = CHART_COLORS[i % len(CHART_COLORS)]
                if kind == "line":
                    s.graphicalProperties.line = LineProperties(solidFill=col, w=28000)
                    s.smooth = False
                else:
                    s.graphicalProperties.solidFill = col
        ws.add_chart(ch, anchor)

    etq = Reference(ZZ, min_col=3, min_row=pf, max_row=pl)
    # 1 ingreso/gasto/ahorro
    mk("line", "Ingreso, gasto y ahorro por mes", etq,
       Reference(ZZ, min_col=4, max_col=6, min_row=pr_hdr, max_row=pl),
       f"B{g_row+1}", single=False)
    # 2 presupuesto vs real
    mk("bar", "Presupuesto vs gasto real por categoría",
       Reference(ZZ, min_col=catc, min_row=catf, max_row=catl),
       Reference(ZZ, min_col=catc + 1, max_col=catc + 2, min_row=pr_hdr, max_row=catl),
       f"K{g_row+1}", single=False)
    # 3 gasto por categoria (pie)
    mk("bar", "Gasto por categoría (mes actual)",
       Reference(ZZ, min_col=catc, min_row=catf, max_row=catl),
       Reference(ZZ, min_col=catc + 1, min_row=catf, max_row=catl),
       f"B{g_row+15}", pie=True)
    # 4 top 10 comercios
    mk("bar", "Top 10 comercios / gastos",
       Reference(ZZ, min_col=topc, min_row=topf, max_row=topl),
       Reference(ZZ, min_col=topc + 1, min_row=topf, max_row=topl),
       f"K{g_row+15}", horizontal=True)
    # 5 avance metas
    Mws = wb[M['sheet']]
    mk("bar", "Avance de metas (%)",
       Reference(Mws, min_col=column_index_from_string(M['col_meta']), min_row=M['first'], max_row=M['last']),
       Reference(Mws, min_col=column_index_from_string(M['col_pct']), min_row=M['first'], max_row=M['last']),
       f"B{g_row+29}", horizontal=True, pct=True)
    # 6 patrimonio neto
    mk("line", "Evolución del patrimonio neto", etq,
       Reference(ZZ, min_col=8, min_row=pf, max_row=pl), f"K{g_row+29}")
    # 7 tasa de ahorro mensual
    mk("bar", "Tasa de ahorro mensual", etq,
       Reference(ZZ, min_col=9, min_row=pf, max_row=pl), f"B{g_row+43}", pct=True)
    # 8 esencial vs discrecional (stacked)
    mk("bar", "Gasto esencial vs discrecional por mes", etq,
       Reference(ZZ, min_col=11, max_col=12, min_row=pr_hdr, max_row=pl),
       f"K{g_row+43}", stacked=True, single=False)
    # 9 gasto por cuenta
    mk("bar", "Gasto por cuenta / billetera",
       Reference(ZZ, min_col=accc, min_row=accf, max_row=accl),
       Reference(ZZ, min_col=accc + 1, min_row=accf, max_row=accl),
       f"B{g_row+57}")
    # 10 gasto hormiga mensual
    mk("bar", "Gasto hormiga mensual", etq,
       Reference(ZZ, min_col=10, min_row=pf, max_row=pl), f"K{g_row+57}")

    return ws


def coord_ref(coord, key):
    return coord.get(key, "0")


# --------------------------------------------------------------------------- #
# 12_Analisis
# --------------------------------------------------------------------------- #
def build_analisis(wb, D):
    ws = wb["12_Analisis"]
    sheet_title(ws, "12", "Análisis",
                "Lecturas más profundas: variaciones, hábitos, escenarios e insights automáticos.")
    # ---- Variacion por categoria ----
    headers = ["Categoría", "Mes actual", "Mes anterior", "Variación", "Variación %"]
    cats = [c for c, _ in PRESUPUESTO]
    b = write_block(ws, 5, 2, "Variación por categoría (mes actual vs anterior)",
                    headers, [(c, None, None, None, None) for c in cats],
                    name=None, fmts={1: CLP0, 2: CLP0, 3: CLP, 4: PCT},
                    widths={0: 20, 1: 14, 2: 14, 3: 14, 4: 11})
    col = {h: get_column_letter(2 + i) for i, h in enumerate(headers)}
    for i, cn in enumerate(cats):
        rr = b['first'] + i
        cc = f"{col['Categoría']}{rr}"
        act = f"{col['Mes actual']}{rr}"; ant = f"{col['Mes anterior']}{rr}"
        C(ws, act, f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_CAT},{cc},{_GAS},1)', fmt=CLP0, fill=CALC, border=box_thin)
        C(ws, ant, f'=SUMIFS({_ABS},{_AM},cfg_MesAnterior,{_CAT},{cc},{_GAS},1)', fmt=CLP0, fill=CALC, border=box_thin)
        C(ws, f"{col['Variación']}{rr}", f'={act}-{ant}', fmt=CLP, fill=CALC, border=box_thin)
        C(ws, f"{col['Variación %']}{rr}", f'=IFERROR(({act}-{ant})/{ant},0)', fmt=PCT, fill=CALC, border=box_thin, ha="center")
    vr = f"{col['Variación']}{b['first']}:{col['Variación']}{b['last']}"
    ws.conditional_formatting.add(vr, ColorScaleRule(
        start_type="min", start_color=GOOD_F, mid_type="num", mid_value=0, mid_color=WHITE,
        end_type="max", end_color=BAD_F))

    # ---- Escenarios de reduccion ----
    sc = b['last'] + 3
    merge(ws, f"B{sc}:F{sc}")
    C(ws, f"B{sc}", "Escenarios: reducir gasto discrecional", bold=True, color=WHITE, fill=NAVY2, ha="left")
    disc = f'SUMIFS({_ABS},{_AM},cfg_MesActual,{_DIS},1)'
    rows = [("Gasto discrecional actual", f'={disc}', "Base mensual"),
            ("Reducción 10%", f'={disc}*0.1', "Ahorro extra/mes"),
            ("Reducción 20%", f'={disc}*0.2', "Ahorro extra/mes"),
            ("Reducción 30%", f'={disc}*0.3', "Ahorro extra/mes"),
            ("Ahorro anual si reduces 20%", f'={disc}*0.2*12', "Proyección 12 meses")]
    hdr = sc + 1
    for j, h in enumerate(["Escenario", "Monto", "Nota"]):
        C(ws, f"{get_column_letter(2+j)}{hdr}", h, bold=True, color=WHITE, fill=NAVY, border=box_thin, ha="center")
    for i, (lab, frm, nota) in enumerate(rows):
        rr = hdr + 1 + i
        C(ws, f"B{rr}", lab, ha="left", border=box_thin, fill=BAND, size=10)
        C(ws, f"C{rr}", frm, fmt=CLP0, border=box_thin, ha="center", size=10)
        C(ws, f"D{rr}", nota, ha="left", border=box_thin, color=SLATE, size=10)
    ws.column_dimensions["B"].width = 26; ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 22

    # ---- Insights automaticos ----
    ir = sc + len(rows) + 3
    merge(ws, f"B{ir}:H{ir}")
    C(ws, f"B{ir}", "Insights automáticos", bold=True, color=WHITE, fill=NAVY2, ha="left")
    deliv_act = f'SUMIFS({_ABS},{_AM},cfg_MesActual,{_CAT},"Delivery",{_GAS},1)'
    deliv_ant = f'SUMIFS({_ABS},{_AM},cfg_MesAnterior,{_CAT},"Delivery",{_GAS},1)'
    hor_now = f'SUMIFS({_ABS},{_AM},cfg_MesActual,{_HOR},1)'
    ing_now = f'SUMIFS({_ABS},{_AM},cfg_MesActual,{_ING},1)'
    insights = [
        '="• Tu gasto en delivery "&IF(' + deliv_act + '>=' + deliv_ant + ',"subió ","bajó ")&TEXT(IFERROR((' + deliv_act + '-' + deliv_ant + ')/' + deliv_ant + ',0),"0%")&" vs el mes anterior."',
        '="• Tus gastos hormiga representan "&TEXT(IFERROR(' + hor_now + '/' + ing_now + ',0),"0.0%")&" de tu ingreso líquido."',
        '="• Si reduces gastos discrecionales en 20%, ahorrarías "&TEXT(' + disc + '*0.2,"$#,##0")&" adicionales al mes."',
        '="• Proyección de ahorro anual al ritmo actual: "&TEXT((' + f'SUMIFS({_ABS},{_AM},cfg_MesActual,{_AHO},1)+SUMIFS({_ABS},{_AM},cfg_MesActual,{_INV},1)' + ')*12,"$#,##0")&"."',
        '="• Tu tasa de ahorro está "&IF(IFERROR((SUMIFS(' + _ABS + ',' + _AM + ',cfg_MesActual,' + _AHO + ',1)+SUMIFS(' + _ABS + ',' + _AM + ',cfg_MesActual,' + _INV + ',1))/' + ing_now + ',0)>=cfg_TasaAhorroObj,"en o sobre","bajo")&" el objetivo configurado."',
        '="• Runway financiero estimado: "&TEXT(IFERROR(SUMIFS(tblSaldos[Saldo estimado],tblSaldos[Líquido],1)/gasto_prom3,0),"0.0")&" meses de gastos cubiertos."',
        '="• Meta Fondo de emergencia: faltan "&TEXT(SUMIFS(tblMetas[Gap pendiente],tblMetas[Meta],"Fondo de emergencia"),"$#,##0")&" para completarla."',
    ]
    for i, f in enumerate(insights):
        rr = ir + 1 + i
        merge(ws, f"B{rr}:H{rr}")
        C(ws, f"B{rr}", f, size=10, ha="left", fill=BAND if i % 2 == 0 else WHITE, color=INK)
        ws.row_dimensions[rr].height = 16
    ws.freeze_panes = "A5"
    return ws


# --------------------------------------------------------------------------- #
# 13_Checks
# --------------------------------------------------------------------------- #
def build_checks(wb, D):
    ws = wb["13_Checks"]
    sheet_title(ws, "13", "Controles de calidad",
                "Si todo está en 0, el modelo está limpio. Resuelve primero los de severidad Alta.")
    pf, pl = D['P']['first'], D['P']['last']
    tx_cat = tx_ref("categoria"); tx_cto = tx_ref("cta_o"); tx_fch = tx_ref("fecha")
    tx_mon = tx_ref("monto"); tx_int = tx_ref("es_int"); tx_cdt = tx_ref("cta_d")
    tx_gas = tx_ref("es_gas"); tx_dup = tx_ref("dup")
    checks = [
        ("Transacciones sin categoría", f'=COUNTIFS({tx_fch},"<>",{tx_cat},"")', "Alta"),
        ("Transacciones sin cuenta origen", f'=COUNTIFS({tx_fch},"<>",{tx_cto},"")', "Alta"),
        ("Transacciones sin fecha (con monto)", f'=COUNTIFS({tx_fch},"",{tx_mon},"<>")', "Alta"),
        ("Montos en blanco (con fecha)", f'=COUNTIFS({tx_mon},"",{tx_fch},"<>")', "Alta"),
        ("Posibles duplicados", f'=COUNTIF({tx_dup},"Posible dup")', "Media"),
        ("Transferencias internas sin cuenta destino", f'=SUMPRODUCT(({tx_int}=1)*({tx_cdt}=""))', "Media"),
        ("Transferencias internas marcadas como gasto", f'=SUMPRODUCT(({tx_int}=1)*({tx_gas}=1))', "Alta"),
        ("Gastos con monto negativo", f'=SUMPRODUCT(({tx_gas}=1)*({tx_mon}<0))', "Media"),
        ("Meses con gasto mayor al ingreso", f"=SUMPRODUCT(('ZZ_Datos'!$E${pf}:$E${pl}>'ZZ_Datos'!$D${pf}:$D${pl})*('ZZ_Datos'!$D${pf}:$D${pl}>0))", "Media"),
        ("Metas sin monto objetivo", '=COUNTIF(tblMetas[Monto objetivo],0)+COUNTIF(tblMetas[Monto objetivo],"")', "Baja"),
        ("Metas sin fecha objetivo", '=COUNTBLANK(tblMetas[Fecha objetivo])', "Baja"),
        ("Deudas sin saldo pendiente", '=COUNTBLANK(tblDeudas[Saldo pendiente])', "Baja"),
        ("Inversiones sin valor actual", '=COUNTBLANK(tblInversiones[Valor actual])', "Baja"),
        ("Cuentas con descuadre de saldo", '=COUNTIF(tblSaldos[Estado],"Descuadre")', "Media"),
        ("Reglas con palabra clave duplicada", '=SUMPRODUCT((COUNTIF(tblReglas[Palabra clave],tblReglas[Palabra clave])>1)*(tblReglas[Palabra clave]<>""))', "Baja"),
        ("Categorías usadas no configuradas", f'=SUMPRODUCT(({tx_cat}<>"")*(ISNA(MATCH({tx_cat},tblCategorias[Categoría],0))))', "Media"),
    ]
    headers = ["Control", "Resultado", "Severidad", "Estado", "Acción sugerida"]
    b = write_block(ws, 6, 2, "Checklist del modelo", headers,
                    [(c, None, sev, None, None) for c, _, sev in checks],
                    name=None, widths={0: 40, 1: 11, 2: 11, 3: 12, 4: 40})
    col = {h: get_column_letter(2 + i) for i, h in enumerate(headers)}
    for i, (name, frm, sev) in enumerate(checks):
        rr = b['first'] + i
        res = f"{col['Resultado']}{rr}"
        C(ws, res, frm, fmt="0", fill=CALC, border=box_thin, ha="center", bold=True)
        C(ws, f"{col['Estado']}{rr}", f'=IF({res}=0,"OK","Revisar")', border=box_thin, ha="center", fill=CALC)
        C(ws, f"{col['Acción sugerida']}{rr}",
          f'=IF({res}=0,"Sin problemas.","Hay "&{res}&" caso(s): revisar en la hoja correspondiente.")',
          border=box_thin, ha="left", fill=CALC, size=10)
    rng = f"{col['Estado']}{b['first']}:{col['Estado']}{b['last']}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Revisar"'], fill=PatternFill("solid", fgColor=BAD_F), font=Font(color=BAD_T, bold=True)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", fgColor=GOOD_F), font=Font(color=GOOD_T, bold=True)))
    rngr = f"{col['Resultado']}{b['first']}:{col['Resultado']}{b['last']}"
    ws.conditional_formatting.add(rngr, CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor=BAD_F), font=Font(color=BAD_T, bold=True)))

    # salud global
    C(ws, "B4", "Salud del modelo:", bold=True, ha="right")
    merge(ws, "C4:E4")
    C(ws, "C4", f'=IF(SUM({col["Resultado"]}{b["first"]}:{col["Resultado"]}{b["last"]})=0,"Modelo limpio","Hay "&SUM({col["Resultado"]}{b["first"]}:{col["Resultado"]}{b["last"]})&" tema(s) por revisar")',
      bold=True, fill=ACCENT_BG, border=box_thin, ha="center")
    ws.freeze_panes = "A6"
    return ws


# --------------------------------------------------------------------------- #
# 00_Portada
# --------------------------------------------------------------------------- #
def build_portada(wb):
    ws = wb["00_Portada"]
    ws.sheet_view.showGridLines = False
    for c, w in {"A": 2.5, "B": 22, "C": 16, "D": 4, "E": 22, "F": 16, "G": 2}.items():
        ws.column_dimensions[c].width = w

    merge(ws, "B2:F2")
    C(ws, "B2", "Finanzas Personales · Chile", bold=True, size=22, color=WHITE, fill=NAVY, ha="left")
    ws.row_dimensions[2].height = 38
    merge(ws, "B3:F3")
    C(ws, "B3", "Centro de control personal · CLP · ingresos, gastos, ahorro, inversión y metas",
      size=11, color=NAVY2, italic=True, ha="left")
    merge(ws, "B4:F4")
    C(ws, "B4", '=CONCATENATE("Mes en revisión: ",cfg_MesActual,"   ·   Hoy: ",TEXT(TODAY(),"dd-mm-yyyy"))', size=11, bold=True, color=SLATE, ha="left")

    # Semáforo
    merge(ws, "B6:F6")
    C(ws, "B6", "Estado financiero del mes", bold=True, size=12, color=WHITE, fill=NAVY2, ha="left")

    def _sm(t):
        return f'SUMIFS({_ABS},{_AM},cfg_MesActual,{t},1)'
    score = (f'((({_sm(_AHO)}+{_sm(_INV)})/MAX(1,{_sm(_ING)}))>=cfg_TasaAhorroObj)'
             f'+({_sm(_GAS)}<={_sm(_ING)})'
             f'+({_sm(_GAS)}<=SUM(tblPresupuesto[Presupuesto mensual])*(1+cfg_UmbralPpto))')
    estado_f = (f'=IF(({score})>=3,"VERDE · Saludable",'
                f'IF(({score})=2,"AMARILLO · Alerta","ROJO · Problema"))')
    merge(ws, "B7:F8")
    C(ws, "B7", estado_f, bold=True, size=16, color=WHITE, ha="center", fill=SLATE)
    ws.conditional_formatting.add("B7", FormulaRule(formula=['LEFT(B7,5)="VERDE"'], fill=PatternFill("solid", fgColor=GOOD_T), font=Font(color=WHITE, bold=True, size=16)))
    ws.conditional_formatting.add("B7", FormulaRule(formula=['LEFT(B7,8)="AMARILLO"'], fill=PatternFill("solid", fgColor="C9A227"), font=Font(color=WHITE, bold=True, size=16)))
    ws.conditional_formatting.add("B7", FormulaRule(formula=['LEFT(B7,4)="ROJO"'], fill=PatternFill("solid", fgColor=BAD_T), font=Font(color=WHITE, bold=True, size=16)))

    # Resumen ejecutivo (mini KPIs)
    merge(ws, "B10:F10")
    C(ws, "B10", "Resumen ejecutivo", bold=True, size=12, color=WHITE, fill=NAVY2, ha="left")
    kpis = [
        ("Ingreso líquido", f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_ING},1)', CLP0),
        ("Gasto real", f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_GAS},1)', CLP0),
        ("Ahorro + inversión", f'=SUMIFS({_ABS},{_AM},cfg_MesActual,{_AHO},1)+SUMIFS({_ABS},{_AM},cfg_MesActual,{_INV},1)', CLP0),
        ("Tasa de ahorro", f'=IFERROR((SUMIFS({_ABS},{_AM},cfg_MesActual,{_AHO},1)+SUMIFS({_ABS},{_AM},cfg_MesActual,{_INV},1))/SUMIFS({_ABS},{_AM},cfg_MesActual,{_ING},1),0)', PCT),
        ("Patrimonio neto", '=SUMIFS(tblSaldos[Saldo estimado],tblSaldos[Incluir],1)-SUM(tblDeudas[Saldo pendiente])', CLP0),
        ("Fondo de emergencia", '=SUMIFS(tblMetas[Monto actual],tblMetas[Meta],"Fondo de emergencia")', CLP0),
    ]
    r = 11
    for i, (lab, frm, fmt) in enumerate(kpis):
        cc = "B" if i % 2 == 0 else "E"
        vc = "C" if i % 2 == 0 else "F"
        rr = r + i // 2
        C(ws, f"{cc}{rr}", lab, ha="left", border=box_thin, fill=BAND, size=10)
        C(ws, f"{vc}{rr}", frm, fmt=fmt, bold=True, border=box_thin, ha="center", color=NAVY)

    # Instrucciones + flujo
    merge(ws, "B16:F16")
    C(ws, "B16", "Cómo usar este archivo", bold=True, size=12, color=WHITE, fill=NAVY2, ha="left")
    pasos = [
        "1. En 01_Config define cuentas, categorías, presupuesto y el mes actual.",
        "2. Pega tus movimientos en 02_Importación y revísalos.",
        "3. Llévalos a 05_Transacciones; el modelo los clasifica con 04_Reglas.",
        "4. Corrige las marcadas 'Sin clasificar' o 'Revisar'.",
        "5. Lee 11_Dashboard y 12_Análisis para decidir.",
        "6. Cierra la semana/mes y revisa 13_Checks.",
    ]
    for i, p in enumerate(pasos):
        rr = 17 + i
        merge(ws, f"B{rr}:F{rr}")
        C(ws, f"B{rr}", p, size=10, ha="left", color=INK)

    # Flujo de actualizacion
    merge(ws, "B24:F24")
    C(ws, "B24", "Ritmo recomendado", bold=True, size=12, color=WHITE, fill=NAVY2, ha="left")
    merge(ws, "B25:F25"); C(ws, "B25", "Semanal: importar → clasificar → revisar dashboard (10 min).", size=10, ha="left")
    merge(ws, "B26:F26"); C(ws, "B26", "Mensual: presupuesto vs real → metas → inversiones → definir mes siguiente (30 min).", size=10, ha="left")

    # Links internos
    merge(ws, "B28:F28")
    C(ws, "B28", "Accesos rápidos", bold=True, size=12, color=WHITE, fill=NAVY2, ha="left")
    links = [
        ("01_Config", "Configuración"), ("02_Importacion_Bancos", "Importar movimientos"),
        ("05_Transacciones", "Transacciones"), ("06_Presupuesto_Mensual", "Presupuesto"),
        ("07_Metas_Sinking_Funds", "Metas"), ("11_Dashboard", "Dashboard"),
        ("12_Analisis", "Análisis"), ("13_Checks", "Checks"), ("14_Guia_Uso", "Guía de uso"),
    ]
    for i, (sheet, label) in enumerate(links):
        cc = "B" if i % 2 == 0 else "E"
        rr = 29 + i // 2
        cell = C(ws, f"{cc}{rr}", "▸ " + label, ha="left", color="1F6FEB", size=10, border=box_thin, fill=CARD)
        cell.hyperlink = f"#'{sheet}'!A1"
    return ws


# --------------------------------------------------------------------------- #
# 14_Guia_Uso
# --------------------------------------------------------------------------- #
def build_guia(wb):
    ws = wb["14_Guia_Uso"]
    sheet_title(ws, "14", "Guía de uso",
                "Práctica y directa. Léela una vez; después el ritmo semanal toma 10 minutos.")
    ws.column_dimensions["B"].width = 4
    merge(ws, "C2:N2")
    blocks = [
        ("1. Primera vez", [
            "Abre 01_Config y ajusta: sueldos, mes actual, cuentas, categorías y presupuesto.",
            "Revisa 04_Reglas: agrega palabras clave de los comercios que más usas.",
            "Carga tus saldos iniciales por cuenta en 01_Config (columna Saldo inicial).",
        ]),
        ("2. Qué completar en Config", [
            "Inputs = celdas amarillas. No toques las celdas calculadas (grises/blancas).",
            "Define tasa objetivo de ahorro, fondo de emergencia y umbral de alerta.",
            "La distribución 45/25/20/10 es editable; cada peso debe tener destino (zero-based).",
        ]),
        ("3. Pegar / importar movimientos", [
            "Exporta CSV/XLSX desde Santander, Mercado Pago, MACH u otros.",
            "Pega en 02_Importación (columnas amarillas). Usa 03_Mapeo si los nombres difieren.",
            "Revisa Fecha/Monto normalizados y la marca de duplicado; luego copia a 05_Transacciones.",
        ]),
        ("4. Revisar y corregir categorías", [
            "En 05_Transacciones filtra 'Estado de clasificación' = 'Sin clasificar'.",
            "Escribe la categoría/tipo en las columnas (manual); el modelo respeta tu corrección.",
            "Recuerda: Santander→Mercado Pago / MACH = 'Transferencia interna', NO gasto.",
        ]),
        ("5. Actualizar el dashboard", [
            "Cambia 'Mes actual' en 01_Config y todo el Dashboard se recalcula.",
            "Pulsa F9 si usas cálculo manual. Lee Nivel 1 → 3 en menos de 60 segundos.",
        ]),
        ("6. Cierre semanal (10 min)", [
            "Importar → clasificar pendientes → revisar dashboard → ajustar la semana siguiente.",
        ]),
        ("7. Cierre mensual (30 min)", [
            "Presupuesto vs real → tasa de ahorro → metas → gastos hormiga → inversiones.",
            "Define el presupuesto del próximo mes y ajusta reglas si aparecieron comercios nuevos.",
        ]),
        ("8. Agregar reglas", [
            "En 04_Reglas agrega una fila: prioridad, palabra clave, categoría, tipo.",
            "Menor número de prioridad se evalúa primero. Mantén la regla genérica al final.",
        ]),
        ("9. Agregar metas", [
            "En 07_Metas crea la meta con monto objetivo y fecha.",
            "Aporta etiquetando movimientos de tipo Ahorro/Inversión con la meta.",
        ]),
        ("10. Qué errores revisar", [
            "13_Checks: resuelve primero severidad Alta. Si todo es 0, el modelo está limpio.",
        ]),
        ("11. Qué NO hacer (para no romperlo)", [
            "No borres columnas calculadas ni encabezados de las tablas.",
            "No dejes filas en blanco en medio de las tablas; agrega al final.",
            "No registres una transferencia interna como 'Gasto' (duplicaría el gasto).",
            "No guardes claves, contraseñas ni tokens bancarios en este archivo.",
        ]),
        ("Automatización: 3 niveles", [
            "Nivel 1 (manual inteligente): pegar y clasificar. Funciona hoy.",
            "Nivel 2 (Power Query): crea carpetas /Movimientos_Bancarios/{Santander,MercadoPago,MACH,Otros}, "
            "usa Datos→Obtener datos→Desde carpeta, aplica el mapeo de 03_Mapeo y carga a 05_Transacciones. "
            "Actualiza con 'Actualizar todo'.",
            "Nivel 3 (Open Finance/API): solo vía API oficial con consentimiento. NUNCA scraping, "
            "NUNCA claves guardadas, NUNCA tokens sensibles en el archivo.",
        ]),
        ("Qué es manual vs automático", [
            "Manual: pegar movimientos, corregir categorías dudosas, valor actual de inversiones, saldo real.",
            "Automático (fórmulas): clasificación por reglas, KPIs, gráficos, checks, semáforo.",
            "Preparado para Power Query: importación y mapeo. No se automatiza por seguridad: acceso bancario.",
        ]),
    ]
    r = 4
    for title, items in blocks:
        merge(ws, f"C{r}:N{r}")
        C(ws, f"C{r}", title, bold=True, size=11, color=WHITE, fill=NAVY2, ha="left")
        ws.row_dimensions[r].height = 18
        r += 1
        for it in items:
            merge(ws, f"C{r}:N{r}")
            C(ws, f"C{r}", "• " + it, size=10, ha="left", color=INK, wrap=True)
            ws.row_dimensions[r].height = 15 if len(it) < 95 else 28
            r += 1
        r += 1
    ws.freeze_panes = "A4"
    return ws


# --------------------------------------------------------------------------- #
# main
# --------------------------------------------------------------------------- #
def main():
    wb = Workbook()
    wb.remove(wb.active)
    order = ["00_Portada", "01_Config", "02_Importacion_Bancos", "03_Mapeo_Columnas",
             "04_Reglas_Categorizacion", "05_Transacciones", "06_Presupuesto_Mensual",
             "07_Metas_Sinking_Funds", "08_Inversiones", "09_Deudas_Cuotas",
             "10_Saldos_Cuentas", "11_Dashboard", "12_Analisis", "13_Checks",
             "14_Guia_Uso", "ZZ_Datos"]
    for nm in order:
        wb.create_sheet(nm)

    sample = build_sample_tx()
    build_config(wb)
    build_reglas(wb)
    build_transacciones(wb, sample)
    build_importacion(wb)
    build_mapeo(wb)
    build_presupuesto(wb)
    M = build_metas(wb)
    build_inversiones(wb)
    build_deudas(wb)
    build_saldos(wb)
    D = build_datos(wb)
    build_dashboard(wb, D, M)
    build_analisis(wb, D)
    build_checks(wb, D)
    build_portada(wb)
    build_guia(wb)

    # recalcular al abrir
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass

    wb.active = wb.sheetnames.index("00_Portada")
    out = "Finanzas_Personales_Chile.xlsx"
    wb.save(out)
    print("OK ->", out)


if __name__ == "__main__":
    main()
