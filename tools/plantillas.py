"""Genera una plantilla de cargue masivo por sucursal a partir de los datos del aplicativo (vencimientos.html)."""
import json, os, re, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment

t = open('vencimientos.html').read()
D = json.JSONDecoder().raw_decode(t[t.index('const D = ') + 10:])[0]
OUT = 'plantillas'; os.makedirs(OUT, exist_ok=True)
N_ROWS = 400            # filas de captura
F = 'Arial'
YEL = PatternFill('solid', fgColor='FFF2A8')      # editable: el colaborador escribe
SEL = PatternFill('solid', fgColor='FFE07A')      # editable: el colaborador elige de la lista
GRY = PatternFill('solid', fgColor='EFEFEF')      # automático
INS = PatternFill('solid', fgColor='FDE6E7')      # fila de instrucciones
HDR = PatternFill('solid', fgColor='D4161E')
thin = Side(style='thin', color='D9D9D9'); box = Border(left=thin, right=thin, top=thin, bottom=thin)
sLabel = lambda n: re.sub(r'^[^|]+\| ', '', n)
zLabel = lambda z: re.sub(r'^(AGRO|P&G|PM) \| ', '', z)

def build(si):
  u, z, suc = D['s'][si]
  a = D['i'][si]
  items = [(a[k], a[k + 1]) for k in range(0, len(a), 2)]
  by = {}
  for pi, inv in items:
    cod, desc, casa, sec, m = D['p'][pi]
    by.setdefault(D['m'][m], []).append((f'{desc} · {cod}', cod, inv))
  brands = sorted(by, key=str.lower)
  for b in brands: by[b].sort()

  wb = Workbook(); ws = wb.active; ws.title = 'Cargue'
  ls = wb.create_sheet('Listas'); pr = wb.create_sheet('Productos')

  # ----- Listas: marcas (A) + nombre de rango (B); productos de cada marca en una columna desde D
  ls['A1'] = 'Marca'; ls['B1'] = 'Rango'
  for i, b in enumerate(brands):
    col = 4 + i; L = ls.cell(1, col).column_letter
    ls.cell(1, col, b)
    for r, (lab, _, _) in enumerate(by[b], 2): ls.cell(r, col, lab)
    name = f'MARCA_{i + 1}'
    wb.defined_names[name] = DefinedName(name, attr_text=f"Listas!${L}$2:${L}${len(by[b]) + 1}")
    ls.cell(i + 2, 1, b); ls.cell(i + 2, 2, name)
  for k in range(4):
    ls.cell(2 + k, 3, f'=RIGHT("0"&MONTH(EDATE(TODAY(),{k})),2)&"/"&YEAR(EDATE(TODAY(),{k}))')
  ls['C1'] = 'Meses'
  wb.defined_names['MESES'] = DefinedName('MESES', attr_text="Listas!$C$2:$C$5")
  wb.defined_names['MARCAS'] = DefinedName('MARCAS', attr_text=f"Listas!$A$2:$A${len(brands) + 1}")
  ls['A1'].font = Font(name=F, bold=True)
  # ----- Productos: tabla de búsqueda etiqueta → código, inventario
  pr.append(['Producto', 'Código', 'Inventario (u)', 'Marca'])
  for b in brands:
    for lab, cod, inv in by[b]: pr.append([lab, cod, inv, b])
  pr.append([]); pr.append(['Sucursal', suc]); pr.append(['Índice', si]); pr.append(['Inventario al', D['f']])
  last = 1 + sum(len(v) for v in by.values())
  ls.sheet_state = 'hidden'; pr.sheet_state = 'hidden'

  # ----- Cargue
  cols = [
    ('Marca', 'Elige la MARCA de la lista desplegable.', SEL, 24),
    ('Producto', 'Elige el PRODUCTO de la lista. Solo salen los de la marca elegida en la columna A.', SEL, 52),
    ('Código', 'Se llena solo. No escribas aquí.', GRY, 15),
    ('Inventario en sistema (u)', 'Se llena solo con lo que tiene tu tienda en sistema. No escribas aquí.', GRY, 14),
    ('Unidades por vencer', 'ESCRIBE cuántas unidades vencen en esa fecha (número entero). No más de lo que hay en sistema.', YEL, 14),
    ('Día de vencimiento', 'ESCRIBE solo el DÍA de vencimiento (número del 1 al 31).', YEL, 12),
    ('Mes / año de vencimiento', 'ELIGE el MES y AÑO de la lista (mm/aaaa). Solo salen el mes actual y los 3 siguientes.', SEL, 15),
    ('Fecha de vencimiento', 'Se llena sola con día/mes/año. Revisa que sea la fecha correcta.', GRY, 15),
  ]
  for c, (h, ins, fill, w) in enumerate(cols, 1):
    x = ws.cell(1, c, ins); x.font = Font(name=F, size=9, italic=True, color='5A4F50'); x.fill = INS
    x.alignment = Alignment(wrap_text=True, vertical='top'); x.border = box
    y = ws.cell(2, c, h); y.font = Font(name=F, bold=True, color='FFFFFF'); y.fill = HDR
    y.alignment = Alignment(wrap_text=True, vertical='center'); y.border = box
    ws.column_dimensions[y.column_letter].width = w
  g = ws.cell(1, 10, f'Plantilla de {sLabel(suc)} ({u} · {zLabel(z)}). Un renglón por lote: si un producto tiene 2 fechas, ponlo en 2 renglones. '
                    'Columnas amarillas = las llenas tú (la fecha va en Día + Mes/año). Grises = se llenan solas. Al terminar, guarda y súbela en el aplicativo con "Subir plantilla llena".')
  g.font = Font(name=F, size=10, bold=True, color='D4161E'); g.alignment = Alignment(wrap_text=True, vertical='top')
  ws.column_dimensions['J'].width = 58
  ws.column_dimensions['I'].width = 3
  ws.cell(2, 10, 'Leyenda').font = Font(name=F, bold=True)
  for r, (fill, txt) in enumerate([(SEL, 'Elige de la lista'), (YEL, 'Escribe el dato'), (GRY, 'Automático, no tocar')], 3):
    ws.cell(r, 10, txt).fill = fill; ws.cell(r, 10).font = Font(name=F, size=10); ws.cell(r, 10).border = box
  ws.row_dimensions[1].height = 62; ws.row_dimensions[2].height = 32
  base = Font(name=F, size=10)
  for r in range(3, 3 + N_ROWS):
    for c, (_, _, fill, _) in enumerate(cols, 1):
      x = ws.cell(r, c); x.fill = fill; x.font = base; x.border = box
      if fill is not GRY: x.protection = Protection(locked=False)
    ws.cell(r, 3, f'=IFERROR(INDEX(Productos!$B$2:$B${last},MATCH(B{r},Productos!$A$2:$A${last},0)),"")').number_format = '@'
    ws.cell(r, 4, f'=IFERROR(INDEX(Productos!$C$2:$C${last},MATCH(B{r},Productos!$A$2:$A${last},0)),"")')
    ws.cell(r, 5).number_format = '0'; ws.cell(r, 6).number_format = '0'
    ws.cell(r, 8, f'=IF(AND(ISNUMBER(F{r}),G{r}<>""),IF(F{r}>DAY(EOMONTH(DATE(VALUE(RIGHT(G{r},4)),VALUE(LEFT(G{r},2)),1),0)),"Ese día no existe en el mes",DATE(VALUE(RIGHT(G{r},4)),VALUE(LEFT(G{r},2)),F{r})),"")').number_format = 'dd/mm/yyyy'
    ws.row_dimensions[r].height = 18
  R = f'3:{2 + N_ROWS}'
  dvA = DataValidation(type='list', formula1='=MARCAS', allow_blank=True, showErrorMessage=True,
                       errorTitle='Marca no válida', error='Elige una marca de la lista.')
  dvB = DataValidation(type='list', formula1='=INDIRECT(VLOOKUP($A3,Listas!$A$2:$B$200,2,FALSE))', allow_blank=True, showErrorMessage=True,
                       errorTitle='Producto no válido', error='Primero elige la marca en la columna A y luego un producto de la lista.')
  dvE = DataValidation(type='whole', operator='greaterThanOrEqual', formula1='1', allow_blank=True, showErrorMessage=True,
                       errorTitle='Cantidad no válida', error='Escribe un número entero mayor que 0.')
  dvF = DataValidation(type='whole', operator='between', formula1='1', formula2='31', allow_blank=True, showErrorMessage=True,
                       errorTitle='Día no válido', error='Escribe solo el día: un número del 1 al 31.')
  dvG = DataValidation(type='list', formula1='=MESES', allow_blank=True, showErrorMessage=True,
                       errorTitle='Mes no válido', error='Elige el mes y año de la lista: solo el mes actual y los 3 siguientes.')
  for dv, col in [(dvA, 'A'), (dvB, 'B'), (dvE, 'E'), (dvF, 'F'), (dvG, 'G')]:
    ws.add_data_validation(dv); dv.add(f'{col}3:{col}{2 + N_ROWS}')
  ws.freeze_panes = 'A3'
  ws.protection.sheet = True; ws.protection.formatColumns = False; ws.protection.formatRows = False; ws.protection.autoFilter = False
  name = f'{OUT}/{si}.xlsx'; wb.save(name); return name

if __name__ == '__main__':
  idx = range(len(D['s'])) if len(sys.argv) < 2 else [int(x) for x in sys.argv[1:]]
  tot = 0
  for si in idx: tot += os.path.getsize(build(si))
  print(len(idx), 'plantillas', round(tot / 1e6, 2), 'MB')
