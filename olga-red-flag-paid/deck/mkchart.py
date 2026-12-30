import json,datetime as dt
K='/tmp/claude-0/-home-user-Project-management-SD/0fb55814-563c-5ce0-9100-d17133f99727/scratchpad'
o=json.load(open(f'{K}/kpi/data/olga_corr.json'))
W=o['weeks'];S=o['search']['olga red flag'];A=o['live'];C=o['creator'];n=len(W)
L,T=128,372; X0,X1=170,1640; step=(X1-X0)/n
x=lambda i:X0+i*step
sy0,sy1=40,230
ay0,ay1=290,360
cy0,cy1=420,490
ys=lambda v:sy1-v/100*(sy1-sy0)
maxA,maxC=max(A),max(C)
pts=' '.join(f"{'M' if i==0 else 'L'}{x(i)+step/2:.1f} {ys(v):.1f}" for i,v in enumerate(S))
bars=[]
for i,v in enumerate(A):
    if v: h=v/maxA*(ay1-ay0); bars.append(f'<rect x="{x(i)+1:.1f}" y="{ay1-h:.1f}" width="{step-2:.1f}" height="{h:.1f}" fill="#B9B3A8"/>')
for i,v in enumerate(C):
    if v: h=max(v/maxC*(cy1-cy0),1.5); bars.append(f'<rect x="{x(i)+1:.1f}" y="{cy1-h:.1f}" width="{step-2:.1f}" height="{h:.1f}" fill="#8E8A82"/>')
last=max(i for i,v in enumerate(A) if v>10); off=x(last+1)
svg=(f'<svg viewBox="0 0 1664 540" width="1664" height="540" style="position:absolute;left:{L}px;top:{T}px" aria-label="Weekly chart, Dec 2025 to Dec 2026: search interest for Olga Red Flag stays near zero while about 300 Olga Google ads run each week, then climbs to 100 in mid-December after the ads stop on 1 September, rising with creator Instagram posts.">'
 f'<line x1="{X0}" x2="{X1}" y1="{sy1}" y2="{sy1}" stroke="#16213A" stroke-width="2"/>'
 f'<line x1="{X0}" x2="{X1}" y1="{ay1}" y2="{ay1}" stroke="#16213A" stroke-width="2"/>'
 f'<line x1="{X0}" x2="{X1}" y1="{cy1}" y2="{cy1}" stroke="#16213A" stroke-width="2"/>'
 f'<line x1="{off:.1f}" x2="{off:.1f}" y1="{sy0-10}" y2="{cy1}" stroke="#4A5160" stroke-width="2" stroke-dasharray="8 6"/>'
 + ''.join(bars) +
 f'<path d="{pts}" fill="none" stroke="#B3202E" stroke-width="5" stroke-linejoin="round"/></svg>')
labels=[]
def p(cls,left,top,txt,extra=''): labels.append(f'<p class="{cls}" style="left:{L+left:.0f}px;top:{T+top:.0f}px{extra}">{txt}</p>')
p('cl-red',0,sy0-44,'Searches for “olga red flag” (peak = 100)')
p('cl',X0-40,sy1-16,'0'); p('cl',X0-64,sy0-14,'100')
pi=S.index(max(S)); p('cl-red',x(pi)-300,sy0-44,'Peak: week of 13 Dec')
p('cl-h',0,ay0-50,'Olga Google ads live per week'); p('cl',X1-130,ay0-48,'r = −0.55',';color:#16213A')
p('cl',X0-64,ay0-14,str(maxA))
p('cl',off+14,(ay0+ay1)/2-16,'Ads off, 1 Sep',';color:#16213A;font-weight:600')
p('cl-h',0,cy0-50,'Creator Instagram posts about Red Flag per week'); p('cl',X1-120,cy0-48,'r = 0.95',';color:#16213A')
p('cl',X0-64,cy0-14,str(maxC))
prev=None
for i,w in enumerate(W):
    m=w[5:7]
    if m!=prev and i>0: p('cl',x(i),cy1+8,dt.date.fromisoformat(w).strftime('%b'))
    prev=m
html=('<section id="chart" data-transition="fade">\n<p class="eyebrow">Paid against search</p>\n<h2>Olga’s ads and Red Flag searches moved in opposite directions</h2>\n'
 + svg + '\n' + '\n'.join(labels) +
 '\n<p class="footer">India, weekly, 28 Dec 2025 to 27 Dec 2026. r = correlation with search in the same week. Sources: Google Trends, Google Ads Transparency Center, Instagram.</p>\n'
 '<aside>About 300 Olga ads ran every week from January to August and search stayed between 0 and 5. The ads stopped on 1 September; search started climbing in October and peaked in mid-December. Creator posts rose in the same weeks (r = 0.95, and they lead search by a week at r = 0.80). The 0.95 is inflated because Instagram only shows recent posts, so read it as direction, not size.</aside>\n</section>\n')
open(f'{K}/deck/project/slides/chart.html','w').write(html)
print(len(html), off, x(pi))
