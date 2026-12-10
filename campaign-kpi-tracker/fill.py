import json, sys, collections, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

K = '/tmp/claude-0/-home-user-Project-management-SD/0fb55814-563c-5ce0-9100-d17133f99727/scratchpad/kpi'
TEMPLATE = sys.argv[1]
OUT = sys.argv[2]
AS_OF = '10 Dec 2026'

urls = json.load(open(f'{K}/urls.json'))
ig = {}
for x in json.load(open(f'{K}/data/ig_posts.json')):
    c = x.get('shortCode')
    if c:
        ig[c] = x
yt = {}
for x in json.load(open(f'{K}/data/yt_videos.json')):
    if x.get('id'):
        yt[x['id']] = x

def num(v):
    try:
        v = float(v)
        return None if v < 0 else v
    except (TypeError, ValueError):
        return None

detail = []
for r in urls:
    d = dict(r)
    d.update(views=None, likes=None, comments=None, owner=None, posted=None, kind=None, status='not returned')
    if r['platform'] == 'Instagram':
        x = ig.get(r['code'])
        if x and not x.get('error'):
            d['views'] = num(x.get('videoPlayCount')) or num(x.get('videoViewCount'))
            d['likes'] = num(x.get('likesCount'))
            d['comments'] = num(x.get('commentsCount'))
            d['owner'] = x.get('ownerUsername')
            d['posted'] = (x.get('timestamp') or '')[:10]
            d['kind'] = x.get('type')
            d['status'] = 'ok'
    else:
        x = yt.get(r['code'])
        if x:
            d['views'] = num(x.get('viewCount'))
            d['likes'] = num(x.get('likes'))
            d['comments'] = num(x.get('commentsCount'))
            d['owner'] = x.get('channelName')
            d['posted'] = (x.get('date') or '')[:10]
            d['kind'] = 'Video'
            d['status'] = 'ok'
    detail.append(d)

def activation(camp):
    import re
    c = camp.lower()
    words = set(re.findall(r'[a-z]+', c))
    types = []
    if 'always on' in c or 'ao' in words:
        types.append('Always-on Campaign')
    if 'mega' in words:
        types.append('Mega / macro creators')
    if 'cat' in words:
        types.append('Cat A & B creators')
    if 'vox' in words:
        types.append('vox')
    return types[0] if len(types) == 1 and types[0] != 'vox' else None

groups = collections.OrderedDict()
for d in detail:
    groups.setdefault((d['sheet'], d['campaign'], d['platform']), []).append(d)

def agg(items):
    vol = len(items)
    ok = [i for i in items if i['status'] == 'ok']
    vid = [i for i in ok if i['views']]
    views = sum(i['views'] for i in vid)
    eng = sum((i['likes'] or 0) + (i['comments'] or 0) for i in vid)
    static = [i for i in ok if not i['views']]
    static_eng = sum((i['likes'] or 0) + (i['comments'] or 0) for i in static)
    hidden = sum(1 for i in ok if i['likes'] is None)
    missing = vol - len(ok)
    notes = [f'Public counts as of {AS_OF}; engagement = likes + comments']
    if missing:
        notes.append(f'{missing} of {vol} links returned no data (deleted, private or wrong link)')
    if static:
        notes.append(f'{len(static)} static posts have no views; their engagement ({int(static_eng):,}) is left out of Engagement')
    if hidden:
        notes.append(f'{hidden} posts hide like counts (comments only)')
    return vol, (views or None), (eng or None), '. '.join(notes) + '.'

wb = openpyxl.load_workbook(TEMPLATE)

# --- Wild Stone Log (CODE) ---
ws = wb['Wild Stone Log']
for r in range(3, 9):
    for col in 'ABCDEFGHIJLNO':
        ws[f'{col}{r}'].value = None
row = 3
for (sheet, camp, plat), items in groups.items():
    if sheet != 'CODE':
        continue
    vol, views, eng, note = agg(items)
    ws[f'A{row}'] = 2026
    ws[f'B{row}'] = 'CODE'
    ws[f'C{row}'] = camp
    ws[f'D{row}'] = activation(camp)
    ws[f'F{row}'] = plat
    ws[f'G{row}'] = items[0]['url'] if vol == 1 else f"{vol} links: see 'Link-level data' tab"
    ws[f'H{row}'] = vol
    ws[f'J{row}'] = views
    ws[f'L{row}'] = eng
    ws[f'O{row}'] = note
    row += 1
ws_rows = row - 3

# --- Secret Temptation Log ---
st = wb['Secret Temptation Log']
for r in range(3, 9):
    for col in 'ABCDEFGHIKMN':
        st[f'{col}{r}'].value = None
row = 3
for (sheet, camp, plat), items in groups.items():
    if sheet != 'ST':
        continue
    vol, views, eng, note = agg(items)
    st[f'A{row}'] = 2026
    st[f'C{row}'] = camp
    st[f'D{row}'] = activation(camp)
    st[f'F{row}'] = plat
    st[f'G{row}'] = vol
    st[f'I{row}'] = views
    st[f'K{row}'] = eng
    st[f'N{row}'] = note
    row += 1
st_rows = row - 3

# --- Link-level data tab ---
if 'Link-level data' in wb.sheetnames:
    del wb['Link-level data']
lk = wb.create_sheet('Link-level data')
hdr = ['Brand', 'Campaign', 'Platform', 'Link', 'Posted by', 'Posted on', 'Type', 'Views', 'Likes', 'Comments', 'Engagement', 'ER %', 'Status']
lk.append([f'Every link from the campaign sheet with its public numbers as of {AS_OF}. Shares are not public on Instagram or YouTube.'])
lk.append(hdr)
for c in lk[2]:
    c.font = Font(bold=True)
for d in detail:
    e = (d['likes'] or 0) + (d['comments'] or 0) if d['status'] == 'ok' else None
    er = (e / d['views']) if (e is not None and d['views']) else None
    lk.append(['CODE' if d['sheet'] == 'CODE' else 'Secret Temptation', d['campaign'], d['platform'], d['url'], d['owner'], d['posted'], d['kind'],
               d['views'], d['likes'], d['comments'], e, er, d['status']])
for row_ in lk.iter_rows(min_row=3, min_col=12, max_col=12):
    for c in row_:
        c.number_format = '0.00%'
for col, w in zip('ABCDEFGHIJKLM', [18, 34, 11, 48, 22, 12, 10, 12, 10, 10, 12, 8, 14]):
    lk.column_dimensions[col].width = w

wb.save(OUT)
ok = sum(1 for d in detail if d['status'] == 'ok')
print(f'rows: CODE {ws_rows}, ST {st_rows}; links ok {ok}/{len(detail)}')
for (sheet, camp, plat), items in groups.items():
    vol, views, eng, note = agg(items)
    er = f'{eng / views:.2%}' if views and eng else '-'
    print(f'{sheet:4} | {camp[:42]:42} | {plat:9} | vol {vol:3} | views {int(views or 0):>11,} | eng {int(eng or 0):>9,} | ER {er}')
