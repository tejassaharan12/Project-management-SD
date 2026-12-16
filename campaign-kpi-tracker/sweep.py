import json, re, collections
K = '/tmp/claude-0/-home-user-Project-management-SD/0fb55814-563c-5ce0-9100-d17133f99727/scratchpad/kpi'
BRAND = {'wildstoneofficial'}
PIY_TAGS = {'logtohnoticekarenge', 'logtonoticekarenge', 'wildstonexpiyush'}
sheet = {r['code'] for r in json.load(open(f'{K}/urls_ws.json')) if r['campaign'] == 'Piyush x Wild Stone' and r['code']}
posts = {}
def add(x, src):
    c = x.get('shortCode')
    if not c or (x.get('timestamp') or '') < '2026-11-01': return
    p = posts.setdefault(c, dict(x=x, src=set()))
    p['src'].add(src)
    for k, v in x.items():
        if p['x'].get(k) in (None, [], '') and v not in (None, [], ''): p['x'][k] = v
for x in json.load(open(f'{K}/data/tagged_full.json')): add(x, 'tagged')
for n in ('hashtag_posts', 'hashtag_reels', 'hashtag_posts2', 'hashtag_reels2'):
    for x in json.load(open(f'{K}/data/{n}.json')): add(x, 'hashtag:' + (x.get('inputUrl') or '').rstrip('/').split('/')[-1])
for x in json.load(open(f'{K}/data/ws_profile.json')): add(x, 'own')
rows = []
for c, p in posts.items():
    x = p['x']; cap = x.get('caption') or ''
    hs = {h.lower() for h in (x.get('hashtags') or [])} | {h.lower() for h in re.findall(r'#(\w+)', cap)}
    ms = {m.lower() for m in (x.get('mentions') or [])} | {m.lower().rstrip('.') for m in re.findall(r'@([\w.]+)', cap)}
    tu = {(t.get('username') or '').lower() for t in (x.get('taggedUsers') or [])}
    co = {(t.get('username') or '').lower() for t in (x.get('coauthorProducers') or [])}
    owner = (x.get('ownerUsername') or '').lower()
    how = []
    if owner in BRAND: how.append('Wild Stone own post')
    if co & BRAND: how.append('Collab with @wildstoneofficial')
    if 'tagged' in p['src'] or tu & BRAND: how.append('Tagged @wildstoneofficial in post')
    if ms & BRAND: how.append('@wildstoneofficial in caption')
    wsh = sorted(h for h in hs if 'wildstone' in h or 'wild_stone' in h or h in PIY_TAGS)
    if wsh: how.append('Hashtags: ' + ' '.join('#' + h for h in wsh))
    piy = bool(hs & PIY_TAGS) or 'piyush' in cap.lower() or 'piyush_beingsarcastic' in ms | tu | co or c in sheet
    rows.append(dict(code=c, url=f'https://www.instagram.com/p/{c}/', date=x['timestamp'][:10], owner=x.get('ownerUsername'),
        type='Reel' if x.get('productType') == 'clips' or x.get('type') == 'Video' else ('Carousel' if x.get('type') == 'Sidecar' else 'Static'),
        how='; '.join(how) or 'Hashtag search only', piy=piy, insheet=c in sheet, paid=bool(x.get('paidPartnership')),
        views=x.get('videoPlayCount') or x.get('videoViewCount'), likes=x.get('likesCount') if (x.get('likesCount') or 0) >= 0 else None,
        comments=x.get('commentsCount'), cap=re.sub(r'\s+', ' ', cap)[:300], only_generic=(not how) ))
json.dump(rows, open(f'{K}/data/sweep_rows.json', 'w'))
print('posts since 1 Nov', len(rows))
print('piyush-related', sum(r['piy'] for r in rows), '| in sheet', sum(r['insheet'] for r in rows), 'of', len(sheet))
cnt = collections.Counter()
for r in rows:
    for h in r['how'].split('; '): cnt[h.split(':')[0]] += 1
print(cnt)
print('no-signal', [ (r['owner'], r['cap'][:60]) for r in rows if r['only_generic']][:10])
