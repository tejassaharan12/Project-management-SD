import sys, openpyxl
from openpyxl.worksheet.formula import ArrayFormula

TEMPLATE, WS_FILE, CODE_FILE, OUT = sys.argv[1:5]
LAST = 800

def rows_of(path, sheet, cols):
    ws = openpyxl.load_workbook(path)[sheet]
    out = []
    for r in range(3, 1000):
        if ws[f'A{r}'].value is None:
            continue
        out.append({c: ws[f'{c}{r}'].value for c in cols})
    return out

WCOLS = list('ABCDEFGHIJLNO')
SCOLS = list('ABCDEFGHIKMN')
ws_rows = rows_of(WS_FILE, 'Wild Stone Log', WCOLS)
code_rows = rows_of(CODE_FILE, 'Wild Stone Log', WCOLS)
st_rows = rows_of(CODE_FILE, 'Secret Temptation Log', SCOLS)

for r in ws_rows:
    r['B'] = 'Wild Stone'
for r in code_rows:
    r['B'] = 'CODE'

wb = openpyxl.load_workbook(TEMPLATE)

# extend named ranges, array formulas and dropdowns to LAST rows
for name, dn in list(wb.defined_names.items()):
    dn.attr_text = dn.attr_text.replace('$500', f'${LAST}')
lists = wb['Lists']
if 'Wild Stone' not in [lists.cell(r, 3).value for r in range(2, 8)]:
    lists['C6'] = 'Wild Stone'

w = wb['Wild Stone Log']
w['K3'] = ArrayFormula(f'K3:K{LAST}', f'=IF(J3:J{LAST}>0,I3:I{LAST}/J3:J{LAST},"")')
w['M3'] = ArrayFormula(f'M3:M{LAST}', f'=IF(J3:J{LAST}>0,L3:L{LAST}/J3:J{LAST},"")')
for dv in w.data_validations.dataValidation:
    rng = str(dv.sqref)
    col = rng[0]
    dv.sqref = openpyxl.worksheet.cell_range.MultiCellRange(f'{col}3:{col}{LAST}')
s = wb['Secret Temptation Log']
s['J3'] = ArrayFormula(f'J3:J{LAST}', f'=IF(I3:I{LAST}>0,H3:H{LAST}/I3:I{LAST},"")')
s['L3'] = ArrayFormula(f'L3:L{LAST}', f'=IF(I3:I{LAST}>0,K3:K{LAST}/I3:I{LAST},"")')

# clear template example rows
for r in range(3, 9):
    for c in WCOLS:
        w[f'{c}{r}'].value = None
    for c in SCOLS:
        s[f'{c}{r}'].value = None

# copy cell style of row 3 down for new rows past 500
def style_down(sheet, cols):
    from copy import copy
    for c in cols:
        src = sheet[f'{c}3']
        for r in range(501, LAST + 1):
            dst = sheet[f'{c}{r}']
            dst.font, dst.fill, dst.border = copy(src.font), copy(src.fill), copy(src.border)
            dst.alignment, dst.number_format = copy(src.alignment), src.number_format

style_down(w, [chr(c) for c in range(ord('A'), ord('P'))])
style_down(s, [chr(c) for c in range(ord('A'), ord('O'))])

row = 3
for r in ws_rows + code_rows:
    for c in WCOLS:
        w[f'{c}{row}'] = r[c]
    row += 1
w_total = row - 3
row = 3
for r in st_rows:
    for c in SCOLS:
        s[f'{c}{row}'] = r[c]
    row += 1

wb.save(OUT)
print(f'Wild Stone Log: {len(ws_rows)} Wild Stone + {len(code_rows)} CODE = {w_total}; Secret Temptation Log: {len(st_rows)}')
