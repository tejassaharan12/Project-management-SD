import json, re, glob, datetime, collections, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
K = '/tmp/claude-0/-home-user-Project-management-SD/0fb55814-563c-5ce0-9100-d17133f99727/scratchpad/kpi'
OUT = '/home/user/Project-management-SD/campaign-kpi-tracker/Wild_Stone_IG_Mentions_Nov_Dec_2026.xlsx'
rows = json.load(open(f'{K}/data/sweep_rows.json'))
have = {r['code'] for r in rows}
sheet = {r['code'] for r in json.load(open(f'{K}/urls_ws.json')) if r['campaign'] == 'Piyush x Wild Stone' and r['code']}
det = {}
for f in glob.glob(f'{K}/data/ws_det_*.json'):
    for x in json.load(open(f)):
        if x.get('code') in sheet - have: det[x['code']] = x
for c, x in det.items():
    cap = (x.get('caption') or {}).get('text', '') if isinstance(x.get('caption'), dict) else ''
    hs = sorted({h.lower() for h in re.findall(r'#(\w+)', cap) if 'wildstone' in h.lower() or 'notice' in h.lower()})
    how = []
    if re.search(r'@wildstoneofficial', cap, re.I): how.append('@wildstoneofficial in caption')
    if hs: how.append('Hashtags: ' + ' '.join('#' + h for h in hs))
    if re.search(r'wild\s?stone', cap, re.I) and not how: how.append('Wild Stone named in caption (no tag)')
    rows.append(dict(code=c, url=f'https://www.instagram.com/p/{c}/', date=datetime.datetime.fromtimestamp(x['taken_at'], datetime.UTC).strftime('%Y-%m-%d'),
        owner=(x.get('user') or {}).get('username'), type='Reel' if x.get('product_type') == 'clips' else 'Static', how='; '.join(how) or 'No visible tag or hashtag (from campaign sheet)',
        piy=True, insheet=True, paid=bool(x.get('is_paid_partnership')), views=x.get('play_count'), likes=x.get('like_count'), comments=x.get('comment_count'),
        cap=re.sub(r'\s+', ' ', cap)[:300], only_generic=False))
M = json.load(open(f'{K}/piy_class.json'))
for x in rows:
    if x['insheet']: x['pc'], x['why'] = 'Confirmed', 'In campaign sheet'
    elif x['code'] in M: x['pc'], x['why'] = M[x['code']]
    else: x['pc'], x['why'] = 'No', ''
    x['piy'] = x['pc'] != 'No'
conf = sorted([r for r in rows if not r['only_generic']], key=lambda r: r['date'], reverse=True)
unc = sorted([r for r in rows if r['only_generic']], key=lambda r: r['date'], reverse=True)
navy = PatternFill('solid', fgColor='1F2A44'); white = Font(bold=True, color='FFFFFF')
HDR = ['Date', 'Account', 'Link', 'Format', 'How Wild Stone appears', 'Piyush campaign', 'Why it counts as Piyush', 'In campaign sheet', 'Paid partnership', 'Views', 'Likes', 'Comments', 'Caption (first 300 chars)']
W = [11, 24, 44, 9, 48, 11, 40, 10, 10, 12, 10, 10, 70]
def table(ws, data, start=1):
    for i, h in enumerate(HDR, 1):
        c = ws.cell(start, i, h); c.font = white; c.fill = navy; c.alignment = Alignment(wrap_text=True, vertical='center')
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = W[i - 1]
    for n, r in enumerate(data, start + 1):
        v = [r['date'], r['owner'], r['url'], r['type'], r['how'], r['pc'], r['why'], 'Yes' if r['insheet'] else 'No', 'Yes' if r['paid'] else '',
             r['views'], r['likes'] if (r['likes'] or 0) >= 0 else None, r['comments'], r['cap']]
        for i, val in enumerate(v, 1): ws.cell(n, i, val)
        ws.cell(n, 3).hyperlink = r['url']; ws.cell(n, 3).font = Font(color='1155CC', underline='single')
        for i in (10, 11, 12): ws.cell(n, i).number_format = '#,##0'
    ws.freeze_panes = ws.cell(start + 1, 3); ws.auto_filter.ref = f'A{start}:M{start + len(data)}'
wb = openpyxl.Workbook(); S = wb.active; S.title = 'Summary'
S.column_dimensions['A'].width = 46; S.column_dimensions['B'].width = 14; S.column_dimensions['C'].width = 14
r = 1
def line(a, b=None, c=None, bold=False, size=11):
    global r
    S.cell(r, 1, a).font = Font(bold=bold, size=size)
    if b is not None: S.cell(r, 2, b).number_format = '#,##0'
    if c is not None: S.cell(r, 3, c).number_format = '#,##0'
    r += 1
line('Wild Stone on Instagram: tags, mentions and hashtags', bold=True, size=14)
line('1 Nov to 16 Dec 2026. Public data pulled 16 Dec 2026.'); r += 1
line('Posts that mention Wild Stone', 'All', 'Piyush campaign', bold=True)
line('Total posts', len(conf), sum(x['piy'] for x in conf))
line('  Piyush: confirmed', None, sum(x['pc'] == 'Confirmed' for x in conf))
line('    of which in campaign sheet', None, sum(x['insheet'] for x in conf))
line('    of which found organically (not in sheet)', None, sum(x['pc'] == 'Confirmed' and not x['insheet'] for x in conf))
line('  Piyush: likely (Piyush not named)', None, sum(x['pc'] == 'Likely' for x in conf))
line('Mention type', bold=True)
for k in ['Tagged @wildstoneofficial in post', '@wildstoneofficial in caption', 'Hashtags', 'Collab with @wildstoneofficial', 'Wild Stone own post']:
    line('  ' + k, sum(k in x['how'] for x in conf), sum(k in x['how'] and x['piy'] for x in conf))
line('  Paid partnership label on', sum(x['paid'] for x in conf), sum(x['paid'] and x['piy'] for x in conf))
line('Unique accounts', len({x['owner'] for x in conf}), len({x['owner'] for x in conf if x['piy']})); r += 1
line('Hashtag use (posts)', bold=True)
hc = collections.Counter()
for x in conf:
    m = re.search(r'Hashtags: ([^;]+)', x['how'])
    if m: hc.update(m.group(1).split())
for h, n in hc.most_common(10): line('  ' + h, n)
r += 1; line('Posts by week', 'All', 'Piyush campaign', bold=True)
wk = collections.OrderedDict()
for x in sorted(conf, key=lambda x: x['date']):
    d = datetime.date.fromisoformat(x['date']); k = max(d - datetime.timedelta(days=d.weekday()), datetime.date(2026, 11, 1)).strftime('Week of %d %b')
    a = wk.setdefault(k, [0, 0]); a[0] += 1; a[1] += x['piy']
for k, (a, b) in wk.items(): line('  ' + k, a, b)
r += 1; line('Top 15 accounts by number of posts', 'Posts', 'Piyush posts', bold=True)
for o, n in collections.Counter(x['owner'] for x in conf).most_common(15): line('  @' + str(o), n, sum(1 for x in conf if x['owner'] == o and x['piy']))
r += 1; line('Campaign sheet check (Piyush x Wild Stone, 89 Instagram links)', bold=True)
line('  Found by this sweep', len(sheet & have)); line('  Not found by sweep, added from the sheet', len(det))
line('  Piyush posts found that are NOT in the campaign sheet (confirmed + likely)', sum(1 for x in conf if x['piy'] and not x['insheet']))
r += 1; line('How to read this', bold=True)
for t in ['Piyush campaign: every post was checked by hand. #LogTohNoticeKarenge alone does not count: it is Wild Stone\'s brand tagline and also sits on Prive, Diwali and gift-box posts.',
          'Confirmed = in the campaign sheet, names Piyush, uses #WildStonexPiyush, or is a contest entry. Likely = same meme-page wave or a recreation of the Piyush transition trend, without naming him.',
          'Tagged = @wildstoneofficial tagged on the photo or video. Covers every tagged post since 1 Nov.',
          'Hashtag results: Instagram only shows part of each hashtag feed, so some hashtag-only posts may be missing.',
          'Stories are not included: they expire after 24 hours and cannot be pulled back.',
          "Unconfirmed tab: posts Instagram's hashtag search returned but with no Wild Stone tag, mention or hashtag visible. Not counted above."]:
    line('  ' + t)
table(wb.create_sheet('All mentions'), conf)
table(wb.create_sheet('Piyush campaign'), sorted([x for x in conf if x['piy']], key=lambda x: (x['pc'] != 'Confirmed', x['date'])))
table(wb.create_sheet('Unconfirmed'), unc)
wb.save(OUT)
print('confirmed', len(conf), 'piyush', sum(x['piy'] for x in conf), 'not in sheet', sum(1 for x in conf if x['piy'] and not x['insheet']), 'unconfirmed', len(unc), 'accounts', len({x['owner'] for x in conf}))
print(hc.most_common(6)); print(list(wk.items())); print(collections.Counter(x['owner'] for x in conf).most_common(8))
print('paid', sum(x['paid'] for x in conf), 'tagged', sum('Tagged' in x['how'] for x in conf), 'caption', sum('in caption' in x['how'] for x in conf), 'hashtags', sum('Hashtags' in x['how'] for x in conf))
