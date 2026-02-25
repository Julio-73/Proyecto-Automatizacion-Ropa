# ================================================
# IMPORTAR CONFIGURACION DESDE datos.py
# ================================================
from datos import NOMBRE_TIENDA, ARCHIVO_ENTRADA, ARCHIVO_SALIDA, MONEDA

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter

# ================================================
# LEER Y LIMPIAR EL EXCEL DEL CLIENTE
# ================================================
df = pd.read_excel(ARCHIVO_ENTRADA, header=None)

for i, row in df.iterrows():
    if 'ID' in row.values or 'Prenda' in row.values:
        header_row = i
        break

df = pd.read_excel(ARCHIVO_ENTRADA, header=header_row)
df.columns = ['ID', 'Prenda', 'Precio_Costo', 'Precio_Venta', 'Stock_Vendido', 'Categoria']
df = df[df['ID'] != 'ID'].dropna(subset=['Prenda'])
df['Categoria'] = df['Categoria'].fillna('Sin Categoría')
df = df.reset_index(drop=True)

for col in ['Precio_Costo', 'Precio_Venta', 'Stock_Vendido']:
    df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

# ================================================
# CALCULOS AUTOMATICOS
# ================================================
df['Ganancia_Unitaria'] = df['Precio_Venta'] - df['Precio_Costo']
df['Inversion_Total']   = df['Precio_Costo'] * df['Stock_Vendido']
df['Ingreso_Total']     = df['Precio_Venta'] * df['Stock_Vendido']
df['Ganancia_Total']    = df['Ganancia_Unitaria'] * df['Stock_Vendido']
df['Estado']            = df['Ganancia_Unitaria'].apply(lambda x: 'GANANCIA' if x > 0 else 'PERDIDA')

total_invertido = df['Inversion_Total'].sum()
total_ingresos  = df['Ingreso_Total'].sum()
total_ganancias = df['Ganancia_Total'].sum()
n_perdidas      = df[df['Ganancia_Unitaria'] <= 0].shape[0]
n_ganancias     = df[df['Ganancia_Unitaria'] > 0].shape[0]

# ================================================
# CREAR EXCEL PROFESIONAL
# ================================================
wb = Workbook()
ws = wb.active
ws.title = 'Reporte Principal'

def fill(color): return PatternFill('solid', fgColor=color)
def align(h='center', v='center', wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
def border():
    s = Side(style='thin', color='CCCCCC')
    return Border(left=s, right=s, top=s, bottom=s)

COLOR_AZUL_OSC  = '1B3A5C'
COLOR_AZUL_MED  = '2E6DA4'
COLOR_AZUL_CLAR = 'D6E4F0'
COLOR_VERDE     = '1A7A4A'
COLOR_ROJO      = 'C0392B'
COLOR_BLANCO    = 'FFFFFF'

# --- TITULO ---
ws.merge_cells('A1:J2')
ws['A1'] = f'👗  REPORTE DE INVENTARIO — {NOMBRE_TIENDA.upper()}'
ws['A1'].font      = Font(name='Arial', bold=True, size=18, color=COLOR_BLANCO)
ws['A1'].fill      = fill(COLOR_AZUL_OSC)
ws['A1'].alignment = align()
ws.row_dimensions[1].height = 22
ws.row_dimensions[2].height = 22

ws.merge_cells('A3:J3')
ws['A3'] = 'Análisis completo de ganancias, pérdidas y rendimiento por producto'
ws['A3'].font      = Font(name='Arial', italic=True, size=10, color='555555')
ws['A3'].fill      = fill('EAF2FB')
ws['A3'].alignment = align()
ws.row_dimensions[3].height = 16
ws.row_dimensions[4].height = 6

# --- TARJETAS DE RESUMEN ---
ws.merge_cells('A5:B5')
ws.merge_cells('C5:D5')
ws.merge_cells('E5:F5')
ws.merge_cells('G5:H5')
ws.merge_cells('I5:J5')

tarjetas = [
    ('A5', '💰 TOTAL INVERTIDO',        f'{MONEDA}{total_invertido:,.2f}',  COLOR_AZUL_MED, 'FFFFFF'),
    ('C5', '📈 TOTAL INGRESOS',         f'{MONEDA}{total_ingresos:,.2f}',   '117A8B',       'FFFFFF'),
    ('E5', '✅ TOTAL GANANCIAS',        f'{MONEDA}{total_ganancias:,.2f}',  COLOR_VERDE,    'FFFFFF'),
    ('G5', '❌ PRODUCTOS CON PÉRDIDA',  str(n_perdidas),                    COLOR_ROJO,     'FFFFFF'),
    ('I5', '🏆 PRODUCTOS CON GANANCIA', str(n_ganancias),                   '6C3483',       'FFFFFF'),
]

for celda, label, valor, bg, fg in tarjetas:
    ws[celda] = f'{label}\n{valor}'
    ws[celda].font      = Font(name='Arial', bold=True, size=10, color=fg)
    ws[celda].fill      = fill(bg)
    ws[celda].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws.row_dimensions[5].height = 40
ws.row_dimensions[6].height = 8

# --- HEADERS TABLA ---
headers = [
    'ID', 'Prenda', 'Categoría', 'Precio Costo', 'Precio Venta',
    'Stock Vendido', 'Ganancia Unit.', 'Inversión Total', 'Ingreso Total',
    'Ganancia Total', 'Estado'
]
col_map = [
    'ID','Prenda','Categoria','Precio_Costo','Precio_Venta',
    'Stock_Vendido','Ganancia_Unitaria','Inversion_Total','Ingreso_Total',
    'Ganancia_Total','Estado'
]

for col_i, h in enumerate(headers, 1):
    c = ws.cell(row=7, column=col_i, value=h)
    c.font      = Font(name='Arial', bold=True, color='FFFFFF', size=10)
    c.fill      = fill(COLOR_AZUL_OSC)
    c.alignment = align()
    c.border    = border()
ws.row_dimensions[7].height = 20

# --- FILAS DE DATOS ---
for row_i, (_, row) in enumerate(df.iterrows(), start=8):
    bg_row = COLOR_AZUL_CLAR if row_i % 2 == 0 else COLOR_BLANCO
    for col_i, campo in enumerate(col_map, 1):
        valor = row[campo]
        c = ws.cell(row=row_i, column=col_i, value=valor)
        c.font      = Font(name='Arial', size=10)
        c.alignment = align()
        c.border    = border()
        if campo in ['Precio_Costo','Precio_Venta','Inversion_Total','Ingreso_Total']:
            c.number_format = f'"{MONEDA}"#,##0.00'
            c.fill = fill(bg_row)
        elif campo in ['Ganancia_Unitaria','Ganancia_Total']:
            c.number_format = f'"{MONEDA}"#,##0.00'
            if valor >= 0:
                c.font = Font(name='Arial', bold=True, color=COLOR_VERDE, size=10)
                c.fill = fill('D5F5E3')
            else:
                c.font = Font(name='Arial', bold=True, color=COLOR_ROJO, size=10)
                c.fill = fill('FADBD8')
        elif campo == 'Estado':
            if valor == 'GANANCIA':
                c.font = Font(name='Arial', bold=True, color=COLOR_VERDE, size=10)
                c.fill = fill('D5F5E3')
            else:
                c.font = Font(name='Arial', bold=True, color=COLOR_ROJO, size=10)
                c.fill = fill('FADBD8')
        else:
            c.fill = fill(bg_row)
    ws.row_dimensions[row_i].height = 18

# --- FILA TOTALES ---
total_row = 7 + len(df) + 1
ws.row_dimensions[total_row].height = 20
ws.merge_cells(f'A{total_row}:F{total_row}')
ws[f'A{total_row}'] = 'TOTALES'
ws[f'A{total_row}'].font      = Font(name='Arial', bold=True, color='FFFFFF', size=11)
ws[f'A{total_row}'].fill      = fill(COLOR_AZUL_OSC)
ws[f'A{total_row}'].alignment = align()

for col_i, campo in {7:'Ganancia_Unitaria',8:'Inversion_Total',9:'Ingreso_Total',10:'Ganancia_Total'}.items():
    c = ws.cell(row=total_row, column=col_i, value=df[campo].sum())
    c.number_format = f'"{MONEDA}"#,##0.00'
    c.font      = Font(name='Arial', bold=True, color='FFFFFF', size=11)
    c.fill      = fill(COLOR_AZUL_MED)
    c.alignment = align()
    c.border    = border()
ws.cell(row=total_row, column=11).fill = fill(COLOR_AZUL_MED)

for i, ancho in enumerate([6,18,14,13,13,13,14,15,14,14,12], 1):
    ws.column_dimensions[get_column_letter(i)].width = ancho

# ================================================
# HOJA 2 - ANALISIS POR CATEGORIA
# ================================================
ws2 = wb.create_sheet('Por Categoría')

ws2.merge_cells('A1:D1')
ws2['A1'] = '📊 ANÁLISIS POR CATEGORÍA'
ws2['A1'].font      = Font(name='Arial', bold=True, size=14, color='FFFFFF')
ws2['A1'].fill      = fill(COLOR_AZUL_OSC)
ws2['A1'].alignment = align()
ws2.row_dimensions[1].height = 28

for ci, h in enumerate(['Categoría','Productos','Ganancia Total','% del Total'], 1):
    c = ws2.cell(row=2, column=ci, value=h)
    c.font      = Font(name='Arial', bold=True, color='FFFFFF', size=10)
    c.fill      = fill(COLOR_AZUL_MED)
    c.alignment = align()
    c.border    = border()
ws2.row_dimensions[2].height = 18

df_cat = df.groupby('Categoria').agg(
    Productos=('Prenda','count'),
    Ganancia_Total=('Ganancia_Total','sum')
).reset_index()
df_cat['Pct'] = df_cat['Ganancia_Total'] / df_cat['Ganancia_Total'].sum() * 100

for ri, (_, row) in enumerate(df_cat.iterrows(), start=3):
    bg = COLOR_AZUL_CLAR if ri % 2 == 0 else COLOR_BLANCO
    for ci, val in enumerate([row['Categoria'],row['Productos'],row['Ganancia_Total'],row['Pct']], 1):
        c = ws2.cell(row=ri, column=ci, value=val)
        c.font = Font(name='Arial', size=10)
        c.fill = fill(bg)
        c.alignment = align()
        c.border = border()
        if ci == 3: c.number_format = f'"{MONEDA}"#,##0.00'
        if ci == 4: c.number_format = '0.0"%"'
    ws2.row_dimensions[ri].height = 17

for ci, ancho in enumerate([18,12,16,14], 1):
    ws2.column_dimensions[get_column_letter(ci)].width = ancho

cat_end = 2 + len(df_cat)
bar = BarChart()
bar.type = 'col'
bar.title = 'Ganancia Total por Categoría'
bar.y_axis.title = f'Ganancia ({MONEDA})'
bar.x_axis.title = 'Categoría'
bar.style = 10
bar.width = 18
bar.height = 12
bar.add_data(Reference(ws2, min_col=3, min_row=2, max_row=cat_end), titles_from_data=True)
bar.set_categories(Reference(ws2, min_col=1, min_row=3, max_row=cat_end))
bar.series[0].graphicalProperties.solidFill = '2E6DA4'
ws2.add_chart(bar, 'F2')

pie = PieChart()
pie.title = 'Participación por Categoría'
pie.style = 10
pie.width = 16
pie.height = 12
pie.add_data(Reference(ws2, min_col=3, min_row=2, max_row=cat_end), titles_from_data=True)
pie.set_categories(Reference(ws2, min_col=1, min_row=3, max_row=cat_end))
ws2.add_chart(pie, 'F22')

# ================================================
# HOJA 3 - GRAFICO POR PRODUCTO
# ================================================
ws3 = wb.create_sheet('Gráficos')

for ci, h in enumerate(['Producto','Ganancia Total'], 1):
    c = ws3.cell(row=1, column=ci, value=h)
    c.font = Font(bold=True, color='FFFFFF', name='Arial')
    c.fill = fill(COLOR_AZUL_OSC)
    c.alignment = align()

for ri, (_, row) in enumerate(df.iterrows(), start=2):
    ws3.cell(row=ri, column=1, value=row['Prenda'])
    c = ws3.cell(row=ri, column=2, value=row['Ganancia_Total'])
    c.number_format = f'"{MONEDA}"#,##0.00'

n = len(df)
bar2 = BarChart()
bar2.type = 'bar'
bar2.title = 'Ganancia Total por Producto'
bar2.y_axis.title = 'Producto'
bar2.x_axis.title = f'Ganancia ({MONEDA})'
bar2.style = 10
bar2.width = 22
bar2.height = 14
bar2.add_data(Reference(ws3, min_col=2, min_row=1, max_row=n+1), titles_from_data=True)
bar2.set_categories(Reference(ws3, min_col=1, min_row=2, max_row=n+1))
bar2.series[0].graphicalProperties.solidFill = '1A7A4A'
ws3.add_chart(bar2, 'D2')

# ================================================
# GUARDAR
# ================================================
wb.save(ARCHIVO_SALIDA)
print(f'✅ Reporte generado exitosamente: {ARCHIVO_SALIDA}')