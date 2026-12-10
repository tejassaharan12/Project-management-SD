import json, sys, re, glob, collections, openpyxl

K = '/tmp/claude-0/-home-user-Project-management-SD/0fb55814-563c-5ce0-9100-d17133f99727/scratchpad/kpi'
TEMPLATE, OUT = sys.argv[1], sys.argv[2]
AS_OF = '10 Dec 2026'

urls = json.load(open(f'{K}/urls_ws.json'))
det = {}
for f in sorted(glob.glob(f'{K}/data/ws_det_*.json')):
    for x in json.load(open(f)):
        if x.get('code'):
            det[x['code']] = x
yt = {x['id']: x for x in json.load(open(f'{K}/data/ws_yt.json')) if x.get('id')}

def num(v):
    try:
        v = float(v)
        return None if v < 0 else v
    except (TypeError, ValueError):
        return None

where = collections.defaultdict(list)
for r in urls:
    if r['code']:
        where[r['code']].append(r['campaign'])

def activation(camp):
    c = camp.lower()
    words = set(re.findall(r'[a-z]+', c))
    types = []
    if 'ao' in words or 'always on' in c:
        types.append('Always-on Campaign')
    if 'cat' in words:
        types.append('Cat A & B creators')
    return types[0] if len(types) == 1 else None

def sub_brand(camp):
    return 'Privé' if 'prive' in camp.lower() or 'privé' in camp.lower() else None

rows = []
for r in urls:
    d = dict(views=None, eng=None, shares=None, notes=[])
    p = r['platform']
    if p == 'Instagram':
        x = det.get(r['code'])
        if x:
            views = num(x.get('play_count')) or num(x.get('view_count'))
            likes = None if x.get('like_and_view_counts_disabled') else num(x.get('like_count'))
            com = num(x.get('comment_count'))
            sh, rp = num(x.get('share_count')), num(x.get('repost_count'))
            owner = (x.get('user') or {}).get('username')
            ts = x.get('taken_at') or x.get('taken_at_timestamp')
            posted = ''
            if isinstance(ts, (int, float)):
                import datetime
                posted = datetime.datetime.utcfromtimestamp(ts).strftime('%Y-%m-%d')
            if owner:
                d['notes'].append(f'Posted by {owner}' + (f' on {posted}' if posted else ''))
            d['views'] = views
            d['eng'] = ((likes or 0) + (com or 0)) or None
            if likes is None:
                d['notes'].append('Likes hidden; engagement is comments only')
            if not views:
                d['notes'].append('Static post: no views')
            if sh is not None or rp is not None:
                d['shares'] = (sh or 0) + (rp or 0)
                if sh is not None and rp is not None:
                    d['notes'].append(f'Shares {int(sh):,} + reposts {int(rp):,}')
                elif sh is None:
                    d['notes'].append(f'Reposts only ({int(rp):,}); share count hidden')
                else:
                    d['notes'].append(f'Shares only ({int(sh):,}); no repost count')
            elif x.get('share_count_disabled'):
                d['notes'].append('Creator has turned off the share count')
        else:
            d['notes'].append('No data returned: post may be deleted, private or the link is wrong')
    elif p == 'YouTube':
        x = yt.get(r['code'])
        if x:
            d['views'] = num(x.get('viewCount'))
            d['eng'] = ((num(x.get('likes')) or 0) + (num(x.get('commentsCount')) or 0)) or None
            d['notes'].append(f"Posted by {x.get('channelName')}" + (f" on {(x.get('date') or '')[:10]}" if x.get('date') else ''))
            d['notes'].append('YouTube does not show shares publicly')
        else:
            d['notes'].append('No data returned: video may be deleted, private or the link is wrong')
    elif p == 'LinkedIn':
        d['notes'].append('LinkedIn post: views are not public, not pulled')
    else:
        d['notes'].append('Profile link, not a video: replace with the post link')
    others = [c for c in where.get(r['code'], []) if c != r['campaign']]
    if others:
        d['notes'].append('Same video also listed under ' + ', '.join(sorted(set(others))))
    elif r['code'] and len(where[r['code']]) > 1:
        d['notes'].append('Same video listed twice in this campaign')
    d['notes'].append(f'Public counts as of {AS_OF}')
    rows.append((r, d))

wb = openpyxl.load_workbook(TEMPLATE)
ws = wb['Wild Stone Log']
for rr in range(3, 9):
    for col in 'ABCDEFGHIJLNO':
        ws[f'{col}{rr}'].value = None
row = 3
for r, d in rows:
    ws[f'A{row}'] = 2026
    ws[f'B{row}'] = sub_brand(r['campaign'])
    ws[f'C{row}'] = r['campaign']
    ws[f'D{row}'] = activation(r['campaign'])
    ws[f'F{row}'] = r['platform'] if r['platform'] in ('Instagram', 'YouTube') else ('Instagram' if 'instagram' in r['url'] else None)
    ws[f'G{row}'] = r['url']
    ws[f'H{row}'] = 1
    ws[f'J{row}'] = d['views']
    ws[f'L{row}'] = d['eng']
    ws[f'N{row}'] = d['shares']
    ws[f'O{row}'] = '. '.join(d['notes']) + '.'
    row += 1
st = wb['Secret Temptation Log']
for rr in range(3, 9):
    for col in 'ABCDEFGHIKMN':
        st[f'{col}{rr}'].value = None
wb.save(OUT)

ok = sum(1 for _, d in rows if d['views'] or d['eng'])
print(f'rows {len(rows)}; with data {ok}')
agg = collections.OrderedDict()
for r, d in rows:
    a = agg.setdefault((r['campaign'], r['platform']), [0, 0, 0, 0])
    a[0] += 1; a[1] += d['views'] or 0; a[2] += d['eng'] or 0; a[3] += d['shares'] or 0
for (c, p), (n, v, e, s) in agg.items():
    print(f'{c[:32]:32} | {p:17} | {n:3} | views {int(v):>11,} | eng {int(e):>9,} | shares {int(s):>7,}')
