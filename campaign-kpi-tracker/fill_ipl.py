import json, datetime, openpyxl
K = '/tmp/claude-0/-home-user-Project-management-SD/0fb55814-563c-5ce0-9100-d17133f99727/scratchpad/kpi'
T = '/root/.claude/uploads/0fb55814-563c-5ce0-9100-d17133f99727/e0510d2e-Copy_of_Digital_Brand_Plan_2027___Campaign_KPI_Tracker.xlsx'
OUT = '/home/user/Project-management-SD/campaign-kpi-tracker/WS_IPL_x_Sagarcasm_KPI.xlsx'
x = json.load(open(f'{K}/data/ipl_sag.json'))[0]
wb = openpyxl.load_workbook(T)
L = wb['Lists']
for col, val in ((3, 'Wild Stone'),):
    vals = [L.cell(r, col).value for r in range(2, 12)]
    if val not in vals: L.cell(2 + vals.index(None), col).value = val
ws = wb['Wild Stone Log']
for rr in range(3, 9):
    for c in 'ABCDEFGHIJLNO': ws[f'{c}{rr}'].value = None
st = wb['Secret Temptation Log']
for rr in range(3, 9):
    for c in 'ABCDEFGHIKMN': st[f'{c}{rr}'].value = None
d = datetime.datetime.fromtimestamp(x['taken_at'], datetime.UTC).strftime('%Y-%m-%d')
vals = dict(A=2026, B='Wild Stone', C='IPL x Sagarcasm', F='Instagram',
            G='https://www.instagram.com/p/DY_4D7WjARp/', H=1, J=None,
            L=x['like_count'] + x['comment_count'], N=x['repost_count'],
            O=f"Posted by sagarcasm on {d}. Carousel post ({x['carousel_media_count']} slides): no views. "
              f"Likes {x['like_count']:,} + comments {x['comment_count']:,}. Reposts only ({x['repost_count']:,}); share count hidden. "
              "Public counts as of 11 Dec 2026.")
for c, v in vals.items(): ws[f'{c}3'] = v
wb.save(OUT); print(vals)
