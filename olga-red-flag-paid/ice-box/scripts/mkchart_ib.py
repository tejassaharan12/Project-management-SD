import json,datetime as dt
K='/tmp/claude-0/s/252423643162/scratchpad/ib'
o=json.load(open(f'{K}/data/ib_corr.json'))
W=o['weeks'];S=o['search'];A=o['live'];C=o['creator'];n=len(W)
L,T=128,372; X0,X1=170,1640; step=(X1-X0)/n
x=lambda i:X0+i*step
sy0,sy1=40,230; ay0,ay1=290,360; cy0,cy1=420,490
ys=lambda v:sy1-v/100*(sy1-sy0)
maxA,maxC=max(A),max(C)
def cr(a,b):
    m=len(a);ma=sum(a)/m;mb=sum(b)/m;c=sum((u-ma)*(v-mb) for u,v in zip(a,b));return c/(sum((u-ma)**2 for u in a)**.5*sum((v-mb)**2 for v in b)**.5)
pts=' '.join(f"{'M' if i==0 else 'L'}{x(i)+step/2:.1f} {ys(v):.1f}" for i,v in enumerate(S))
bars=[]
for i,v in enumerate(A):
    if v: h=v/maxA*(ay1-ay0); bars.append(f'<rect x="{x(i)+1:.1f}" y="{ay1-h:.1f}" width="{step-2:.1f}" height="{h:.1f}" fill="#B9B3A8"/>')
for i,v in enumerate(C):
    if v: h=max(v/maxC*(cy1-cy0),1.5); bars.append(f'<rect x="{x(i)+1:.1f}" y="{cy1-h:.1f}" width="{step-2:.1f}" height="{h:.1f}" fill="#8E8A82"/>')
on=x(next(i for i,v in enumerate(A) if v>0)); last=max(i for i,v in enumerate(A) if v>0); off=x(last+1)
svg=(f'<svg viewBox="0 0 1664 540" width="1664" height="540" style="position:absolute;left:{L}px;top:{T}px" aria-label="Weekly chart, Dec 2025 to Dec 2026: searches for ice box perfume are zero until Olga’s Ice Box ads start in mid-April, hold at 20 to 50 while the ads run, then rise to 100 in late September after the ads stop, alongside creator posts.">'
 f'<rect x="{on:.1f}" y="{sy0-10}" width="{off-on:.1f}" height="{cy1-sy0+10}" fill="#1D5FA8" fill-opacity="0.06"/>'
 + ''.join(f'<line x1="{X0}" x2="{X1}" y1="{y}" y2="{y}" stroke="#16213A" stroke-width="2"/>' for y in (sy1,ay1,cy1))
 + f'<line x1="{on:.1f}" x2="{on:.1f}" y1="{sy0-10}" y2="{cy1}" stroke="#4A5160" stroke-width="2" stroke-dasharray="8 6"/>'
 f'<line x1="{off:.1f}" x2="{off:.1f}" y1="{sy0-10}" y2="{cy1}" stroke="#4A5160" stroke-width="2" stroke-dasharray="8 6"/>'
 + ''.join(bars) + f'<path d="{pts}" fill="none" stroke="#1D5FA8" stroke-width="5" stroke-linejoin="round"/></svg>')
lab=[]
def p(cls,left,top,txt,extra=''): lab.append(f'<p class="{cls}" style="left:{L+left:.0f}px;top:{T+top:.0f}px{extra}">{txt}</p>')
p('cl-red',0,sy0-44,'Searches for “ice box perfume” (peak = 100)')
p('cl',X0-40,sy1-16,'0'); p('cl',X0-64,sy0-14,'100')
pi=S.index(max(S)); p('cl-red',x(pi)-130,sy0-44,'Peak: week of 27 Sep')
p('cl',on-190,sy0+40,'Ads on, 12 Apr',';color:#16213A;font-weight:600'); p('cl',off+14,ay0+20,'Ads off, 1 Sep',';color:#16213A;font-weight:600')
p('cl-h',0,ay0-50,'Ice Box Google ads live per week (YouTube, Search, Display)'); p('cl',X1-110,ay0-48,'r = '+('%.2f'%cr(A,S)).replace('-','−'),';color:#16213A')
p('cl',X0-64,ay0-14,str(maxA))
p('cl-h',0,cy0-50,'Creator Instagram posts about Ice Box per week'); p('cl',X1-110,cy0-48,'r = %.2f'%cr(C,S),';color:#16213A')
p('cl',X0-64,cy0-14,str(maxC))
prev=None
for i,w in enumerate(W):
    m=w[5:7]
    if m!=prev and i>0: p('cl',x(i),cy1+8,dt.date.fromisoformat(w).strftime('%b'))
    prev=m
html=('<section id="chart" data-transition="fade">\n<p class="eyebrow">Ice Box: paid against search</p>\n<h2>Ice Box’s launch ads switched search on; it climbed higher after they stopped</h2>\n'
 + svg + '\n' + '\n'.join(lab) +
 '\n<p class="footer">India, weekly, 28 Dec 2025 to 27 Dec 2026. Shaded: weeks with Ice Box ads live. r = correlation with search in the same week. Sources: Google Trends, Google Ads Transparency Center, Instagram.</p>\n'
 '<aside>“Ice box perfume” had zero searches until the week Olga’s Ice Box ads went live (12 April), then jumped to 40 and held between 20 and 50 for the whole ad run, averaging 32. After the ads stopped on 1 September, search climbed to its peak in late September and averaged 56. So ads created the demand, and creators kept it growing. The weekly correlation with ad count is flat (0.05) because the ads were on or off, not ramped. The Ice Box search term may include a few non-Olga searches, but it was zero before the launch.</aside>\n</section>\n')
open(f'{K}/deck/project/slides/chart.html','w').write(html); print('ok',maxA,maxC,round(cr(A,S),2),round(cr(C,S),2))
