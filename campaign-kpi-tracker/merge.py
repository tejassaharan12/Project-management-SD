import openpyxl, re, copy
from openpyxl.styles import Font, PatternFill, Alignment
D = '/home/user/Project-management-SD/campaign-kpi-tracker/'
wb = openpyxl.load_workbook(D + 'Campaign_KPI_Tracker_All_Brands.xlsx')
ws = wb['Wild Stone Log']
s2 = openpyxl.load_workbook(D + 'WS_Sheet2_Campaigns_KPI.xlsx')
ipl = openpyxl.load_workbook(D + 'WS_IPL_x_Sagarcasm_KPI.xlsx')['Wild Stone Log']
COLS = 'ABCDEFGHIJLNO'
import json
RES = json.load(open('/tmp/claude-0/-home-user-Project-management-SD/0fb55814-563c-5ce0-9100-d17133f99727/scratchpad/kpi/li_resolved.json'))
def rows(sh):
    return [r for r in range(3, sh.max_row + 1) if sh[f'C{r}'].value]
# 1. fill the 8 blank Piyush LinkedIn rows in place (match on post id)
piy = s2['Piyush LinkedIn']
def pid(u): return re.findall(r'(\d{19})', u or '')
done = 0
for r in rows(ws):
    if ws[f'C{r}'].value == 'Piyush x Wild Stone' and ws[f'L{r}'].value is None:
        g = RES.get(ws[f'G{r}'].value, ws[f'G{r}'].value)
        for pr in rows(piy):
            pu = piy[f'G{pr}'].value
            if g == pu:
                for c in COLS: ws[f'{c}{r}'] = piy[f'{c}{pr}'].value
                done += 1; break
print('piyush filled', done)
# 2. append Sheet2 campaigns + IPL x Sagarcasm
src = [(s2['Wild Stone Log'], r) for r in rows(s2['Wild Stone Log'])] + [(ipl, r) for r in rows(ipl)]
nxt = max(rows(ws)) + 1
for sh, r in src:
    for c in COLS:
        ws[f'{c}{nxt}'] = sh[f'{c}{r}'].value
        ws[f'{c}{nxt}']._style = copy.copy(ws[f'{c}3']._style)
    nxt += 1
print('WS log rows', len(rows(ws)), 'last', nxt - 1)
L = wb['Lists']
fv = [L.cell(r, 6).value for r in range(2, 12)]
if 'LinkedIn' not in fv: L.cell(2 + fv.index(None), 6).value = 'LinkedIn'
# 3. brand-wise top/bottom 5 (videos ranked by views)
items = []
for r in rows(ws):
    items.append(dict(brand='CODE' if ws[f'B{r}'].value == 'CODE' else 'Wild Stone', camp=ws[f'C{r}'].value,
        plat=ws[f'F{r}'].value, link=ws[f'G{r}'].value, views=ws[f'J{r}'].value, eng=ws[f'L{r}'].value,
        sh=ws[f'N{r}'].value, notes=ws[f'O{r}'].value or ''))
st = wb['Secret Temptation Log']
for r in rows(st):
    n = st[f'N{r}'].value or ''
    m = re.search(r'https?://\S+', n)
    items.append(dict(brand='Secret Temptation', camp=st[f'C{r}'].value, plat=st[f'F{r}'].value,
        link=m.group(0).rstrip('.') if m else None, views=st[f'I{r}'].value, eng=st[f'K{r}'].value, sh=st[f'M{r}'].value, notes=n))
for i in items:
    m = re.search(r'Posted by ([^.]+?)(?: on (\d{4}-\d{2}-\d{2}))?\.', i['notes'])
    i['by'] = m.group(1) if m else None; i['date'] = m.group(2) if m else None
    i['er'] = (i['eng'] / i['views']) if i['views'] and i['eng'] else None
T = wb.create_sheet('Brand Top & Bottom 5', wb.sheetnames.index('Top & Bottom 5'))
navy = PatternFill('solid', fgColor='1F2A44'); grey = PatternFill('solid', fgColor='E8EAF0')
hdr = ['Rank', 'Campaign', 'Platform', 'Posted by', 'Posted on', 'Views', 'Engagement', 'ER %', 'Shares', 'Link']
widths = [7, 34, 11, 26, 12, 13, 13, 9, 10, 60]
for i, w in enumerate(widths): T.column_dimensions[chr(65 + i)].width = w
T['A1'] = 'Top 5 and bottom 5 videos by brand'; T['A1'].font = Font(bold=True, size=14)
T['A2'] = 'Ranked by views. Only posts with public views are ranked (statics, carousels, LinkedIn and posts with no data are left out). Public counts as of 10 to 11 Dec 2026.'
T['A2'].font = Font(italic=True, size=9, color='666666')
row = 4
for b in ('Wild Stone', 'CODE', 'Secret Temptation'):
    pool = sorted([i for i in items if i['brand'] == b and i['views']], key=lambda i: -i['views'])
    tot = sum(1 for i in items if i['brand'] == b)
    T[f'A{row}'] = f'{b}  ({len(pool)} of {tot} posts ranked)'; T[f'A{row}'].font = Font(bold=True, size=12, color='1F2A44'); row += 1
    for label, lst in (('Top 5', pool[:5]), ('Bottom 5', pool[-5:][::-1])):
        T[f'A{row}'] = label; T[f'A{row}'].font = Font(bold=True); T[f'A{row}'].fill = grey
        for c in range(2, 11): T.cell(row, c).fill = grey
        row += 1
        for c, h in enumerate(hdr, 1):
            x = T.cell(row, c, h); x.font = Font(bold=True, color='FFFFFF'); x.fill = navy
        row += 1
        for k, i in enumerate(lst, 1):
            vals = [k, i['camp'], i['plat'], i['by'], i['date'], i['views'], i['eng'], i['er'], i['sh'], i['link']]
            for c, v in enumerate(vals, 1): T.cell(row, c, v)
            T.cell(row, 6).number_format = T.cell(row, 7).number_format = T.cell(row, 9).number_format = '#,##0'
            T.cell(row, 8).number_format = '0.0%'
            if i['link']: T.cell(row, 10).hyperlink = i['link']; T.cell(row, 10).font = Font(color='1155CC', underline='single')
            row += 1
        row += 1
    row += 1
T.freeze_panes = 'A4'
wb.save(D + 'Campaign_KPI_Tracker_Merged.xlsx')
for b in ('Wild Stone', 'CODE', 'Secret Temptation'):
    pool = sorted([i for i in items if i['brand'] == b and i['views']], key=lambda i: -i['views'])
    print(b, [(i['camp'][:20], int(i['views'])) for i in pool[:5]], '|', [(i['camp'][:20], int(i['views'])) for i in pool[-5:][::-1]])
