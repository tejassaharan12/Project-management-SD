import json, sys, datetime, openpyxl
K = '/tmp/claude-0/-home-user-Project-management-SD/0fb55814-563c-5ce0-9100-d17133f99727/scratchpad/kpi'
TEMPLATE, OUT = sys.argv[1], sys.argv[2]
AS_OF = '11 Dec 2026'
urls = json.load(open(f'{K}/urls_ws2.json'))
ig = {x['code']: x for x in json.load(open(f'{K}/data/ws2_det.json')) if x.get('code')}
res = json.load(open(f'{K}/li_resolved.json'))
li = {x['post']['urn']['ugcPost_urn']: x for x in json.load(open(f'{K}/data/linkedin2.json'))}
li.update({x['post']['urn']['activity_urn']: x for x in json.load(open(f'{K}/data/linkedin2.json'))})
def num(v):
    try: v = float(v); return None if v < 0 else v
    except (TypeError, ValueError): return None
wb = openpyxl.load_workbook(TEMPLATE)
L = wb['Lists']
print('Lists', [L.cell(r, 3).value for r in range(1, 10)], [L.cell(r, 6).value for r in range(1, 10)])
for col, val in ((3, 'Wild Stone'), (6, 'LinkedIn')):
    vals = [L.cell(r, col).value for r in range(2, 12)]
    if val not in vals:
        L.cell(2 + next(i for i, v in enumerate(vals) if v is None), col).value = val
ws = wb['Wild Stone Log']
for rr in range(3, 9):
    for c in 'ABCDEFGHIJLNO': ws[f'{c}{rr}'].value = None
row = 3
for r in urls:
    n, views, eng, sh, url = [], None, None, None, r['url']
    if r['platform'] == 'Instagram':
        x = ig.get(r['code'])
        views = num(x.get('play_count')) or num(x.get('view_count'))
        likes = None if x.get('like_and_view_counts_disabled') else num(x.get('like_count'))
        com = num(x.get('comment_count')); s, rp = num(x.get('share_count')), num(x.get('repost_count'))
        ts = x.get('taken_at')
        n.append(f"Posted by {(x.get('user') or {}).get('username')}" + (f" on {datetime.datetime.utcfromtimestamp(ts):%Y-%m-%d}" if isinstance(ts, (int, float)) else ''))
        eng = ((likes or 0) + (com or 0)) or None
        if likes is None: n.append('Likes hidden; engagement is comments only')
        sh = (s or 0) + (rp or 0); n.append(f'Shares {int(s or 0):,} + reposts {int(rp or 0):,}')
    else:
        url = res[r['url']]
        pid = next(p for p in li if p in url)
        x = li[pid]; st = x['stats']
        n.append(f"Posted by {x['author']['name']} on {x['post']['created_at']['date'][:10]}")
        eng = (st.get('total_reactions') or 0) + (st.get('comments') or 0)
        sh = st.get('shares') or 0
        n.append(f"Reactions {st.get('total_reactions'):,} + comments {st.get('comments'):,}; shares = reposts {sh:,}")
        n.append('LinkedIn does not show views publicly, so views and ER% are blank')
    n.append(f'Public counts as of {AS_OF}')
    ws[f'A{row}'] = 2026; ws[f'B{row}'] = 'Wild Stone'; ws[f'C{row}'] = r['campaign']
    ws[f'F{row}'] = r['platform']; ws[f'G{row}'] = url; ws[f'H{row}'] = 1
    ws[f'J{row}'] = views; ws[f'L{row}'] = eng; ws[f'N{row}'] = sh; ws[f'O{row}'] = '. '.join(n) + '.'
    print(f"{r['campaign'][:22]:22} {r['platform']:9} views {int(views or 0):>9,} eng {int(eng or 0):>6,} shares {int(sh or 0):>5,}")
    row += 1
st = wb['Secret Temptation Log']
for rr in range(3, 9):
    for c in 'ABCDEFGHIKMN': st[f'{c}{rr}'].value = None
wb.save(OUT)
print('K3', ws['K3'].value, 'M3', ws['M3'].value)
