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

det = {}
for x in json.load(open(f'{K}/data/ig_details.json')):
    if x.get('code'):
        det[x['code']] = x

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
    d['shares'] = None
    d['reposts'] = None
    d['share_note'] = None
    if r['platform'] == 'Instagram':
        x2 = det.get(r['code'])
        if x2:
            if d['status'] != 'ok':
                d['views'] = num(x2.get('play_count')) or num(x2.get('view_count'))
                d['comments'] = num(x2.get('comment_count'))
                d['owner'] = (x2.get('user') or {}).get('username')
                d['status'] = 'ok'
            if d['likes'] is None and not x2.get('like_and_view_counts_disabled'):
                d['likes'] = num(x2.get('like_count'))
            d['shares'] = num(x2.get('share_count'))
            d['reposts'] = num(x2.get('repost_count'))
            if d['shares'] is None:
                d['share_note'] = 'Creator has turned off the share count' if x2.get('share_count_disabled') else 'Share count not available'
        else:
            d['share_note'] = 'Share count not returned'
    else:
        d['share_note'] = 'YouTube does not show shares publicly'
    sh, rp = d['shares'], d['reposts']
    if sh is not None or rp is not None:
        d['shares_total'] = (sh or 0) + (rp or 0)
        if sh is not None and rp is not None:
            d['share_break'] = f'Shares {int(sh):,} + reposts {int(rp):,}'
        elif sh is None:
            d['share_break'] = f'Reposts only ({int(rp):,}); share count hidden'
        else:
            d['share_break'] = f'Shares only ({int(sh):,}); no repost count'
    else:
        d['shares_total'] = None
        d['share_break'] = None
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

def per_video(d):
    ok = d['status'] == 'ok'
    views = d['views'] if ok and d['views'] else None
    eng = ((d['likes'] or 0) + (d['comments'] or 0)) if ok else None
    notes = []
    if d['owner']:
        notes.append(f"Posted by {d['owner']}" + (f" on {d['posted']}" if d['posted'] else ''))
    if not ok:
        notes.append('No data returned: post may be deleted, private or the link is wrong')
    else:
        if d['likes'] is None:
            notes.append('Likes hidden; engagement is comments only')
        if not d['views']:
            notes.append('Static post: no views')
        if d['share_break']:
            notes.append(d['share_break'])
        elif d['share_note']:
            notes.append(d['share_note'])
    notes.append(f'Public counts as of {AS_OF}')
    return views, (eng or None) if ok else None, '. '.join(notes) + '.'

wb = openpyxl.load_workbook(TEMPLATE)

ws = wb['Wild Stone Log']
for r in range(3, 9):
    for col in 'ABCDEFGHIJLNO':
        ws[f'{col}{r}'].value = None
row = 3
for d in detail:
    if d['sheet'] != 'CODE':
        continue
    views, eng, note = per_video(d)
    ws[f'A{row}'] = 2026
    ws[f'B{row}'] = 'CODE'
    ws[f'C{row}'] = d['campaign']
    ws[f'D{row}'] = activation(d['campaign'])
    ws[f'F{row}'] = d['platform']
    ws[f'G{row}'] = d['url']
    ws[f'H{row}'] = 1
    ws[f'J{row}'] = views
    ws[f'L{row}'] = eng
    ws[f'N{row}'] = d['shares_total']
    ws[f'O{row}'] = note
    row += 1
ws_rows = row - 3

st = wb['Secret Temptation Log']
for r in range(3, 9):
    for col in 'ABCDEFGHIKMN':
        st[f'{col}{r}'].value = None
row = 3
for d in detail:
    if d['sheet'] != 'ST':
        continue
    views, eng, note = per_video(d)
    st[f'A{row}'] = 2026
    st[f'C{row}'] = d['campaign']
    st[f'D{row}'] = activation(d['campaign'])
    st[f'F{row}'] = d['platform']
    st[f'G{row}'] = 1
    st[f'I{row}'] = views
    st[f'K{row}'] = eng
    st[f'M{row}'] = d['shares_total']
    st[f'N{row}'] = d['url'] + ' | ' + note
    row += 1
st_rows = row - 3

wb.save(OUT)
print(f'rows: CODE {ws_rows}, ST {st_rows}')
