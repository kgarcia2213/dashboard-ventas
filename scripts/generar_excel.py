"""Construye dashboard_ventas.xlsx a partir de data/ventas.csv.

El dashboard usa fórmulas (SUMIFS / COUNTIFS) y listas desplegables:
al cambiar Año, Región o Categoría en la hoja Dashboard, todo se recalcula.
Uso: python3 scripts/generar_excel.py
"""
import csv, pathlib
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

RAIZ = pathlib.Path(__file__).resolve().parent.parent
AZUL, GRIS, OSCURO, TEXTO2 = "257DE0", "A3A3A3", "1F2937", "666666"
FONDO, TARJETA, LINEA = "F4F5F7", "FFFFFF", "E7E7E7"

with open(RAIZ / "data" / "ventas.csv", encoding="utf-8") as f:
    filas = list(csv.DictReader(f))

wb = Workbook()
dash = wb.active
dash.title = "Dashboard"
datos = wb.create_sheet("Datos")
listas = wb.create_sheet("Listas")

# ---------- Hoja Datos ----------
enc = ["Pedido", "Fecha", "Año", "Mes", "Región", "Vendedor", "Categoría", "Producto", "Unidades", "Precio", "Descuento", "Total"]
datos.append(enc)
import datetime
for r in filas:
    fecha = datetime.date.fromisoformat(r["Fecha"])
    datos.append([int(r["Pedido"]), fecha, fecha.year, fecha.month, r["Región"], r["Vendedor"], r["Categoría"],
                  r["Producto"], int(r["Unidades"]), float(r["Precio"]), float(r["Descuento"]), float(r["Total"])])
n = len(filas) + 1
tabla = Table(displayName="TablaVentas", ref=f"A1:L{n}")
tabla.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
datos.add_table(tabla)
for col, w in zip("ABCDEFGHIJKL", [9, 12, 7, 6, 12, 16, 13, 24, 10, 10, 11, 12]):
    datos.column_dimensions[col].width = w
for row in datos.iter_rows(min_row=2, max_row=n):
    row[1].number_format = "dd/mm/yyyy"
    row[9].number_format = row[11].number_format = '"$"#,##0.00'
    row[10].number_format = "0%"
datos.freeze_panes = "A2"

def rango(col):
    return f"Datos!${col}$2:${col}${n}"
TOTAL, ANIO, MES, REG, CAT, UNI, VEND = (rango(c) for c in "LCDEGIF")

# ---------- Hoja Listas (para desplegables) ----------
anios = sorted({int(r["Fecha"][:4]) for r in filas}, reverse=True)
regiones = sorted({r["Región"] for r in filas})
cats = sorted({r["Categoría"] for r in filas})
vendedores = sorted({r["Vendedor"] for r in filas})
listas["A1"], listas["B1"], listas["C1"] = "Años", "Regiones", "Categorías"
for i, a in enumerate(anios, 2): listas.cell(i, 1, a)
for i, v in enumerate(["Todas"] + regiones, 2): listas.cell(i, 2, v)
for i, v in enumerate(["Todas"] + cats, 2): listas.cell(i, 3, v)
listas.sheet_state = "hidden"

# ---------- Hoja Dashboard ----------
ws = dash
ws.sheet_view.showGridLines = False
fondo = PatternFill("solid", fgColor=FONDO)
tarjeta = PatternFill("solid", fgColor=TARJETA)
for row in ws.iter_rows(min_row=1, max_row=80, min_col=1, max_col=20):
    for c in row: c.fill = fondo
anchos = {"A": 2, "B": 14, "C": 16, "D": 16, "E": 3, "F": 14, "G": 16, "H": 3, "I": 14, "J": 16, "K": 3, "L": 14, "M": 16, "N": 2}
for k, v in anchos.items(): ws.column_dimensions[k].width = v

# Encabezado
for c in range(1, 15):
    ws.cell(1, c).fill = ws.cell(2, c).fill = PatternFill("solid", fgColor=OSCURO)
ws["B1"] = "Dashboard de Ventas"
ws["B1"].font = Font(size=20, bold=True, color="FFFFFF")
ws["B2"] = "Datos ficticios · ventas en pesos (MXN) · cambia los filtros de abajo y todo se actualiza"
ws["B2"].font = Font(size=10, color="D1D5DB")
ws.row_dimensions[1].height = 34
ws.row_dimensions[2].height = 20

# Filtros
etq = Font(size=9, color=TEXTO2)
sel_fill = PatternFill("solid", fgColor="EAF2FD")
sel_borde = Border(*(Side(style="thin", color=AZUL),) * 4)
for col, (label, valor) in zip(["B", "F", "I"], [("Año", anios[0]), ("Región", "Todas"), ("Categoría", "Todas")]):
    ws[f"{col}4"] = label; ws[f"{col}4"].font = etq
    ws[f"{col}5"] = valor
    ws[f"{col}5"].font = Font(size=12, bold=True)
    ws[f"{col}5"].fill = sel_fill; ws[f"{col}5"].border = sel_borde
    ws[f"{col}5"].alignment = Alignment(horizontal="left")
ws["L5"] = "▼ Elige en las celdas azules"; ws["L5"].font = Font(size=9, italic=True, color=TEXTO2)
for celda, lista in [("B5", f"=Listas!$A$2:$A${len(anios)+1}"), ("F5", f"=Listas!$B$2:$B${len(regiones)+2}"), ("I5", f"=Listas!$C$2:$C${len(cats)+2}")]:
    dv = DataValidation(type="list", formula1=lista, allow_blank=False)
    ws.add_data_validation(dv); dv.add(celda)

# Criterios reutilizables
R = 'IF($F$5="Todas","*",$F$5)'
C = 'IF($I$5="Todas","*",$I$5)'
def suma(anio="$B$5", extra=""):
    return f"SUMIFS({TOTAL},{ANIO},{anio},{REG},{R},{CAT},{C}{extra})"
def conteo(anio="$B$5"):
    return f"COUNTIFS({ANIO},{anio},{REG},{R},{CAT},{C})"
def unidades(anio="$B$5"):
    return f"SUMIFS({UNI},{ANIO},{anio},{REG},{R},{CAT},{C})"

# Tarjetas KPI (filas 7-10)
kpis = [
    ("B", "C", "Ventas totales", f"={suma()}", f"={suma('$B$5-1')}", '"$"#,##0'),
    ("F", "G", "Pedidos", f"={conteo()}", f"={conteo('$B$5-1')}", "#,##0"),
    ("I", "J", "Unidades vendidas", f"={unidades()}", f"={unidades('$B$5-1')}", "#,##0"),
    ("L", "M", "Ticket promedio", f"=IFERROR({suma()}/{conteo()},0)", f"=IFERROR({suma('$B$5-1')}/{conteo('$B$5-1')},0)", '"$"#,##0'),
]
borde_card = Border(*(Side(style="thin", color=LINEA),) * 4)
for c1, c2, titulo, f_act, f_prev, fmt in kpis:
    for r in range(7, 11):
        for col in (c1, c2):
            ws[f"{col}{r}"].fill = tarjeta
    ws[f"{c1}7"] = titulo; ws[f"{c1}7"].font = Font(size=10, color=TEXTO2)
    ws.merge_cells(f"{c1}8:{c2}8")
    ws[f"{c1}8"] = f_act; ws[f"{c1}8"].number_format = fmt
    ws[f"{c1}8"].font = Font(size=22, bold=True, color="191919")
    ws[f"{c1}8"].alignment = Alignment(horizontal="left")
    # Valor del año anterior (oculto en la fila 10, col derecha) y variación
    ws[f"{c2}10"] = f_prev; ws[f"{c2}10"].number_format = fmt; ws[f"{c2}10"].font = Font(size=9, color=TEXTO2)
    ws[f"{c1}9"] = f'=IF({c2}10=0,"Sin año anterior",IF({c1}8/{c2}10-1>=0,"▲ ","▼ ")&TEXT(ABS({c1}8/{c2}10-1),"0.0%")&" vs "&($B$5-1))'
    ws[f"{c1}9"].font = Font(size=10, bold=True, color="006C10")
    ws[f"{c1}10"] = "Año anterior:"; ws[f"{c1}10"].font = Font(size=9, color=TEXTO2)
ws.row_dimensions[8].height = 32

# Formato condicional: variación negativa en rojo
from openpyxl.formatting.rule import FormulaRule
for c1, c2, *_ in kpis:
    ws.conditional_formatting.add(f"{c1}9", FormulaRule(formula=[f'LEFT({c1}9,1)="▼"'], font=Font(color="C62F30", bold=True)))

# ---------- Tablas de cálculo (alimentan las gráficas) ----------
cab = Font(bold=True, color="FFFFFF"); cab_fill = PatternFill("solid", fgColor=OSCURO)
def encabezado(fila, col, textos):
    for i, t in enumerate(textos):
        c = ws.cell(fila, col + i, t); c.font = cab; c.fill = cab_fill; c.alignment = Alignment(horizontal="center")

# Ventas por mes (P:R) – a la derecha, fuera del área visible principal
base = 4
ws.column_dimensions["P"].width = 8; ws.column_dimensions["Q"].width = 14; ws.column_dimensions["R"].width = 14; ws.column_dimensions["S"].width = 11
ws.cell(base - 1, 16, "Tablas de cálculo (alimentan las gráficas)").font = Font(bold=True, color=TEXTO2)
encabezado(base, 16, ["Mes", "Año actual", "Año anterior", "Variación"])
ws.cell(base, 17).value = '=""&$B$5'; ws.cell(base, 18).value = '=""&($B$5-1)'
MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
for i, mes in enumerate(MESES, 1):
    r = base + i
    ws.cell(r, 16, mes)
    ws.cell(r, 17, f"={suma(extra=f',{MES},{i}')}").number_format = '"$"#,##0'
    ws.cell(r, 18, f"={suma('$B$5-1', extra=f',{MES},{i}')}").number_format = '"$"#,##0'
    ws.cell(r, 19, f'=IFERROR(Q{r}/R{r}-1,"—")').number_format = "0.0%"
    for c in range(16, 20): ws.cell(r, c).fill = tarjeta

# Ventas por categoría (P:Q) y región
fc = base + 15
encabezado(fc, 16, ["Categoría", "Ventas"])
for i, cat in enumerate(cats, 1):
    ws.cell(fc + i, 16, cat).fill = tarjeta
    c = ws.cell(fc + i, 17, f"=IF(OR($I$5=\"Todas\",$I$5=P{fc+i}),SUMIFS({TOTAL},{ANIO},$B$5,{REG},{R},{CAT},P{fc+i}),0)")
    c.number_format = '"$"#,##0'; c.fill = tarjeta
fr = fc + len(cats) + 2
encabezado(fr, 16, ["Región", "Ventas"])
for i, reg in enumerate(regiones, 1):
    ws.cell(fr + i, 16, reg).fill = tarjeta
    c = ws.cell(fr + i, 17, f"=IF(OR($F$5=\"Todas\",$F$5=P{fr+i}),SUMIFS({TOTAL},{ANIO},$B$5,{REG},P{fr+i},{CAT},{C}),0)")
    c.number_format = '"$"#,##0'; c.fill = tarjeta

# Ranking de vendedores (en el dashboard, filas 46+)
fv = fr + len(regiones) + 2
encabezado(fv, 16, ["Vendedor", "Ventas", "Pedidos"])
for i, v in enumerate(vendedores, 1):
    r = fv + i
    ws.cell(r, 16, v).fill = tarjeta
    ws.cell(r, 17, f"=SUMIFS({TOTAL},{ANIO},$B$5,{REG},{R},{CAT},{C},{VEND},P{r})").number_format = '"$"#,##0'
    ws.cell(r, 18, f"=COUNTIFS({ANIO},$B$5,{REG},{R},{CAT},{C},{VEND},P{r})").number_format = "#,##0"
ws.column_dimensions["P"].width = 16

# ---------- Gráficas ----------
def estilo(ch, titulo):
    ch.title = titulo
    ch.style = 2
    ch.legend.position = "b" if ch.legend else None
    return ch

lc = LineChart()
estilo(lc, "Ventas por mes: año actual vs año anterior")
lc.add_data(Reference(ws, min_col=17, max_col=18, min_row=base, max_row=base + 12), titles_from_data=True)
lc.set_categories(Reference(ws, min_col=16, min_row=base + 1, max_row=base + 12))
lc.y_axis.numFmt = '"$"#,##0'; lc.y_axis.majorGridlines.spPr = None
lc.y_axis.delete = False; lc.x_axis.delete = False
for s, color in zip(lc.series, [AZUL, GRIS]):
    s.graphicalProperties.line.solidFill = color
    s.graphicalProperties.line.width = 28575  # 2.25 pt
    s.smooth = False
lc.height, lc.width = 8.5, 26.5
ws.add_chart(lc, "B12")

def barras(titulo, fila_ini, cantidad, ancla):
    bc = BarChart(); bc.type = "bar"
    estilo(bc, titulo)
    bc.add_data(Reference(ws, min_col=17, min_row=fila_ini + 1, max_row=fila_ini + cantidad), titles_from_data=False)
    bc.set_categories(Reference(ws, min_col=16, min_row=fila_ini + 1, max_row=fila_ini + cantidad))
    bc.legend = None
    bc.series[0].graphicalProperties.solidFill = AZUL
    bc.series[0].graphicalProperties.line.noFill = True
    bc.gapWidth = 60
    bc.dataLabels = DataLabelList(); bc.dataLabels.showVal = True; bc.dataLabels.showSerName = bc.dataLabels.showCatName = bc.dataLabels.showLegendKey = False; bc.dataLabels.numFmt = '"$"#,##0'
    bc.x_axis.delete = False; bc.y_axis.delete = True
    bc.x_axis.scaling.orientation = "maxMin"; bc.y_axis.majorGridlines = None
    bc.height, bc.width = 7.5, 12.3
    ws.add_chart(bc, ancla)
barras("Ventas por categoría", fc, len(cats), "B30")
barras("Ventas por región", fr, len(regiones), "I30")

bv = BarChart(); bv.type = "bar"
estilo(bv, "Ventas por vendedor")
bv.add_data(Reference(ws, min_col=17, min_row=fv + 1, max_row=fv + len(vendedores)), titles_from_data=False)
bv.set_categories(Reference(ws, min_col=16, min_row=fv + 1, max_row=fv + len(vendedores)))
bv.legend = None
bv.series[0].graphicalProperties.solidFill = AZUL
bv.gapWidth = 60
bv.dataLabels = DataLabelList(); bv.dataLabels.showVal = True; bv.dataLabels.showSerName = bv.dataLabels.showCatName = bv.dataLabels.showLegendKey = False; bv.dataLabels.numFmt = '"$"#,##0'
bv.x_axis.delete = False; bv.y_axis.delete = True
bv.x_axis.scaling.orientation = "maxMin"; bv.y_axis.majorGridlines = None
bv.height, bv.width = 9, 26.5
ws.add_chart(bv, "B46")

ws.freeze_panes = "A6"
ws.print_area = "A1:N66"
ws.page_setup.orientation = "portrait"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
salida = RAIZ / "dashboard_ventas.xlsx"
wb.save(salida)
print("Guardado:", salida)
