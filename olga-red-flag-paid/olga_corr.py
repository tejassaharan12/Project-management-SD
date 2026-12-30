import json,re,collections,datetime as dt
K='/tmp/claude-0/-home-user-Project-management-SD/0fb55814-563c-5ce0-9100-d17133f99727/scratchpad/kpi'
tr={t['searchTerm']:t for t in json.load(open(f'{K}/data/olga_trends.json'))}
weeks=[dt.date.fromtimestamp(int(x['time'])) for x in tr['olga red flag']['interestOverTime_timelineData']]
weeks=[dt.datetime.utcfromtimestamp(int(x['time'])).date() for x in tr['olga red flag']['interestOverTime_timelineData']]
S={k:[x['value'][0] for x in t['interestOverTime_timelineData']] for k,t in tr.items()}
g={x['creativeId']:x for f in ('olga_g_name','olga_gads','olga_g_all','olga_g_youtube') for x in json.load(open(f'{K}/data/{f}.json')) if x.get('advertiserName')=='Olga Toys & Perfumes'}
G=list(g.values())
live=[sum(1 for x in G if x['firstShown']<=(w+dt.timedelta(6)).isoformat() and x['lastShown']>=w.isoformat()) for w in weeks]
new=[sum(1 for x in G if w.isoformat()<=x['firstShown']<=(w+dt.timedelta(6)).isoformat()) for w in weeks]
posts={}
for f in ('olga_tagged','olga_hashtags'):
    for x in json.load(open(f'{K}/data/{f}.json')):
        if x.get('shortCode') and x.get('timestamp'): posts.setdefault(x['shortCode'],x)
rf=[x for x in posts.values() if re.search(r'red ?flag',(x.get('caption') or '')+' '.join(x.get('hashtags') or []),re.I) and x.get('ownerUsername')!='olga_perfumee']
cp=[sum(1 for x in rf if w.isoformat()<=x['timestamp'][:10]<=(w+dt.timedelta(6)).isoformat()) for w in weeks]
def corr(a,b):
    n=len(a); ma=sum(a)/n; mb=sum(b)/n
    c=sum((x-ma)*(y-mb) for x,y in zip(a,b)); va=sum((x-ma)**2 for x in a)**.5; vb=sum((y-mb)**2 for y in b)**.5
    return round(c/(va*vb),2) if va and vb else None
def lag(a,b,k): return corr(a[:len(a)-k] if k else a, b[k:]) # a leads b by k weeks
s=S['olga red flag']
out=dict(weeks=[w.isoformat() for w in weeks],search=S,live=live,new=new,creator=cp,n_creatives=len(G),
 corr={'google_live':[lag(live,s,k) for k in range(4)],'google_new':[lag(new,s,k) for k in range(4)],'creator':[lag(cp,s,k) for k in range(4)]})
json.dump(out,open(f'{K}/data/olga_corr.json','w'))
print(out['corr']); print(list(zip(out['weeks'][-16:],live[-16:],cp[-16:],s[-16:])))
print('creatives total',len(G),collections.Counter(x['adFormat'] for x in G))
