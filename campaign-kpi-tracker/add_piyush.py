import json, openpyxl
from openpyxl.worksheet.formula import ArrayFormula
K = '/tmp/claude-0/-home-user-Project-management-SD/0fb55814-563c-5ce0-9100-d17133f99727/scratchpad/kpi'
F = '/home/user/Project-management-SD/campaign-kpi-tracker/WS_Sheet2_Campaigns_KPI.xlsx'
res = json.load(open(f'{K}/li_resolved.json'))
data = json.load(open(f'{K}/data/linkedin2.json'))
rows = [r for r in json.load(open(f'{K}/urls_ws.json')) if r['platform'] == 'LinkedIn']
wb = openpyxl.load_workbook(F)
src = wb['Wild Stone Log']
ws = wb.copy_worksheet(src); ws.title = 'Piyush LinkedIn'
wb.move_sheet(ws, offset=-(len(wb.sheetnames) - 1 - wb.sheetnames.index('Wild Stone Log') - 1))
for rr in range(3, ws.max_row + 1):
    for c in 'ABCDEFGHIJLNO': ws[f'{c}{rr}'].value = None
for c in 'KM':
    f = src[f'{c}3'].value
    ws[f'{c}3'] = ArrayFormula(f.ref, f.text)
for dv in src.data_validations.dataValidation: ws.add_data_validation(__import__('copy').copy(dv))
row = 3
for r in rows:
    url = res[r['url']]
    x = next(d for d in data if d['post']['urn']['activity_urn'] in url or d['post']['urn']['ugcPost_urn'] in url)
    st = x['stats']; eng = st['total_reactions'] + st['comments']; sh = st.get('shares') or 0
    ws[f'A{row}'] = 2026; ws[f'B{row}'] = 'Wild Stone'; ws[f'C{row}'] = r['campaign']; ws[f'F{row}'] = 'LinkedIn'
    ws[f'G{row}'] = url; ws[f'H{row}'] = 1; ws[f'L{row}'] = eng; ws[f'N{row}'] = sh
    ws[f'O{row}'] = (f"Posted by {x['author']['name']} on {x['post']['created_at']['date'][:10]}. Reactions {st['total_reactions']:,} + comments {st['comments']:,}; "
                     f"shares = reposts {sh:,}. LinkedIn does not show views publicly, so views and ER% are blank. Public counts as of 11 Dec 2026.")
    print(r['campaign'], x['author']['name'], eng, sh); row += 1
wb.save(F); print(wb.sheetnames)
