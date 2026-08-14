#!/usr/bin/env python3
"""Genera Sistema_Pedidos_RojoMalbec.xlsx"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

FONT = "Arial"

productos = [
    ("Pimientas", "Pimienta Roja y Pimienta Larga", 20000.00),
    ("Pimientas", "Pimienta Verde de Autor", 8500.00),
    ("Tés", "Rooibos: Ambar Africano", 7500.00),
    ("Tés", "Te Karak", 7500.00),
    ("Tés", "Te Pu-Erh Rojo Malbec", 7500.00),
    ("Vital", "VITAL TIPO QUESO · Perfil Parmesano Reserva", 7500.00),
    ("Vital", "Vital Caldo", 7500.00),
    ("Blends", "AJO A LAS HIERBAS GOURMET", 5500.00),
    ("Blends", "BBQ", 5500.00),
    ("Blends", "Curry Colombo", 5500.00),
    ("Blends", "España Profunda", 7500.00),
    ("Blends", "Glühwein", 7500.00),
    ("Blends", "Mole Mexicano", 5500.00),
    ("Blends", "Nanami Togarashi", 5500.00),
    ("Blends", "Panch Phoron", 7500.00),
    ("Blends", "Sloopy Joe", 5500.00),
    ("Blends", "ZA'ATAR", 5500.00),
    ("Sales", "Sal British", 6000.00),
    ("Sales", "Sal Esvanetian", 6000.00),
    ("Sales", "Sal Negra Tipo Hawaiana", 6000.00),
    ("Sales", "Sal al Malbec", 6000.00),
    ("Sales", "Sal de Limon y Chile (Suave)", 6000.00),
    ("Sales", "Sal de Rosas y Romero", 6000.00),
    ("Sales", "Sal del Desierto", 11500.00),
]
N = len(productos)
LAST_ROW_PRECIOS = 1 + N  # header in row1

wb = openpyxl.Workbook()

# ---------- Hoja Precios ----------
ws = wb.active
ws.title = "Precios"

bold = Font(name=FONT, bold=True, color="FFFFFF")
header_fill = PatternFill("solid", fgColor="8B0000")
input_fill = PatternFill("solid", fgColor="FFFF00")
normal_font = Font(name=FONT)
blue_font = Font(name=FONT, color="0000FF")
thin = Side(style="thin", color="CCCCCC")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
money_fmt = '$#,##0.00'
pct_fmt = '0.0%'

headers = ["Categoría", "Producto", "Precio Venta", "Precio Ref (Proveedor)", "Ganancia $ (unit)", "Ganancia % (unit)"]
for col, h in enumerate(headers, start=1):
    c = ws.cell(row=1, column=col, value=h)
    c.font = bold
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = border

for i, (cat, prod, precio) in enumerate(productos):
    r = i + 2
    ws.cell(row=r, column=1, value=cat).font = normal_font
    ws.cell(row=r, column=2, value=prod).font = normal_font
    pv = ws.cell(row=r, column=3, value=precio)
    pv.font = normal_font
    pv.number_format = money_fmt
    ref = ws.cell(row=r, column=4)
    ref.font = blue_font
    ref.fill = input_fill
    ref.number_format = money_fmt
    gan = ws.cell(row=r, column=5, value=f"=IFERROR(C{r}-D{r},\"\")")
    gan.number_format = money_fmt
    gan.font = normal_font
    ganp = ws.cell(row=r, column=6, value=f"=IFERROR((C{r}-D{r})/C{r},\"\")")
    ganp.number_format = pct_fmt
    ganp.font = normal_font
    for col in range(1, 7):
        ws.cell(row=r, column=col).border = border

ws.column_dimensions['A'].width = 14
ws.column_dimensions['B'].width = 40
ws.column_dimensions['C'].width = 14
ws.column_dimensions['D'].width = 20
ws.column_dimensions['E'].width = 16
ws.column_dimensions['F'].width = 16
ws.freeze_panes = "A2"

# Leyenda
leg_row = LAST_ROW_PRECIOS + 2
ws.cell(row=leg_row, column=1, value="Leyenda:").font = Font(name=FONT, bold=True)
ws.cell(row=leg_row + 1, column=1, value="Celdas amarillas (columna D): completar con el precio 'Ref' del proveedor (preventa-rojomalbec.streamlit.app).").font = Font(name=FONT, italic=True, size=9)
ws.cell(row=leg_row + 2, column=1, value="Las columnas E y F se calculan solas cuando cargás el precio Ref.").font = Font(name=FONT, italic=True, size=9)
ws.cell(row=leg_row + 3, column=1, value="Fuente Precio Venta: Catálogo Rojo Malbec (PDF provisto por el usuario).").font = Font(name=FONT, italic=True, size=9)

# ---------- Hoja Pedido ----------
wp = wb.create_sheet("Pedido")
headers2 = ["Producto", "Cantidad", "Precio Venta (unit)", "Precio Ref (unit)", "Subtotal Venta", "Subtotal Proveedor", "Ganancia $", "Ganancia %"]
for col, h in enumerate(headers2, start=1):
    c = wp.cell(row=1, column=col, value=h)
    c.font = bold
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = border

ORDER_ROWS = 30  # filas de pedido disponibles (2..31)
first_row = 2
last_row = first_row + ORDER_ROWS - 1

for r in range(first_row, last_row + 1):
    prod = wp.cell(row=r, column=1)
    prod.font = blue_font if r == first_row else normal_font
    prod.fill = input_fill if r > first_row or True else input_fill
    prod.border = border

    cant = wp.cell(row=r, column=2)
    cant.font = blue_font
    cant.fill = input_fill
    cant.border = border
    cant.number_format = '0'

    pv = wp.cell(row=r, column=3, value=f'=IFERROR(INDEX(Precios!$C$2:$C${LAST_ROW_PRECIOS},MATCH(A{r},Precios!$B$2:$B${LAST_ROW_PRECIOS},0)),"")')
    pv.number_format = money_fmt
    pv.font = normal_font
    pv.border = border

    pr = wp.cell(row=r, column=4, value=f'=IFERROR(INDEX(Precios!$D$2:$D${LAST_ROW_PRECIOS},MATCH(A{r},Precios!$B$2:$B${LAST_ROW_PRECIOS},0)),"")')
    pr.number_format = money_fmt
    pr.font = normal_font
    pr.border = border

    subv = wp.cell(row=r, column=5, value=f'=IFERROR(B{r}*C{r},"")')
    subv.number_format = money_fmt
    subv.font = normal_font
    subv.border = border

    subp = wp.cell(row=r, column=6, value=f'=IFERROR(B{r}*D{r},"")')
    subp.number_format = money_fmt
    subp.font = normal_font
    subp.border = border

    ganr = wp.cell(row=r, column=7, value=f'=IFERROR(E{r}-F{r},"")')
    ganr.number_format = money_fmt
    ganr.font = normal_font
    ganr.border = border

    ganpr = wp.cell(row=r, column=8, value=f'=IFERROR((E{r}-F{r})/E{r},"")')
    ganpr.number_format = pct_fmt
    ganpr.font = normal_font
    ganpr.border = border

# Ejemplo en la primera fila
wp.cell(row=first_row, column=1, value="Sal British")
wp.cell(row=first_row, column=2, value=3)

# Data validation: dropdown de productos
dv = DataValidation(type="list", formula1=f"=Precios!$B$2:$B${LAST_ROW_PRECIOS}", allow_blank=True, showDropDown=False)
wp.add_data_validation(dv)
dv.add(f"A{first_row}:A{last_row}")

# Totales
total_row = last_row + 2
wp.cell(row=total_row, column=1, value="TOTALES").font = Font(name=FONT, bold=True)
wp.cell(row=total_row, column=5, value=f"=SUM(E{first_row}:E{last_row})").number_format = money_fmt
wp.cell(row=total_row, column=6, value=f"=SUM(F{first_row}:F{last_row})").number_format = money_fmt
wp.cell(row=total_row, column=7, value=f"=SUM(G{first_row}:G{last_row})").number_format = money_fmt
wp.cell(row=total_row, column=8, value=f'=IFERROR(G{total_row}/E{total_row},"")').number_format = pct_fmt
for col in range(1, 9):
    wp.cell(row=total_row, column=col).font = Font(name=FONT, bold=True)
    wp.cell(row=total_row, column=col).border = border

labels_row = total_row + 2
wp.cell(row=labels_row, column=1, value="Total a cobrar (venta):").font = Font(name=FONT, bold=True)
wp.cell(row=labels_row, column=3, value=f"=E{total_row}").number_format = money_fmt
wp.cell(row=labels_row + 1, column=1, value="Total a pagar al proveedor:").font = Font(name=FONT, bold=True)
wp.cell(row=labels_row + 1, column=3, value=f"=F{total_row}").number_format = money_fmt
wp.cell(row=labels_row + 2, column=1, value="Ganancia total ($):").font = Font(name=FONT, bold=True)
wp.cell(row=labels_row + 2, column=3, value=f"=G{total_row}").number_format = money_fmt
wp.cell(row=labels_row + 3, column=1, value="Ganancia total (%):").font = Font(name=FONT, bold=True)
wp.cell(row=labels_row + 3, column=3, value=f"=H{total_row}").number_format = pct_fmt

wp.column_dimensions['A'].width = 40
wp.column_dimensions['B'].width = 11
wp.column_dimensions['C'].width = 15
wp.column_dimensions['D'].width = 15
wp.column_dimensions['E'].width = 15
wp.column_dimensions['F'].width = 17
wp.column_dimensions['G'].width = 13
wp.column_dimensions['H'].width = 13
wp.freeze_panes = "A2"

leg_row2 = labels_row + 5
wp.cell(row=leg_row2, column=1, value="Leyenda:").font = Font(name=FONT, bold=True)
wp.cell(row=leg_row2 + 1, column=1, value="Celdas amarillas: elegí el Producto (columna A, desplegable) y cargá la Cantidad (columna B). Todo lo demás se calcula solo.").font = Font(name=FONT, italic=True, size=9)
wp.cell(row=leg_row2 + 2, column=1, value="Fila de ejemplo: Sal British x 3 unidades.").font = Font(name=FONT, italic=True, size=9)
wp.cell(row=leg_row2 + 3, column=1, value="Los precios Ref del proveedor se traen automáticamente de la hoja 'Precios' (completar ahí primero).").font = Font(name=FONT, italic=True, size=9)

wb.save("Sistema_Pedidos_RojoMalbec.xlsx")
print("OK")
