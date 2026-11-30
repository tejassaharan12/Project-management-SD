import json,urllib.request,urllib.parse,sys
UID='17841401712216851'; START='2026-08-30'
MF='id,caption,timestamp,media_type,media_product_type,like_count,comments_count,permalink,media_url,thumbnail_url'
def get(fields):
    u=f'https://graph.facebook.com/v26.0/{UID}?'+urllib.parse.urlencode({'fields':fields})
    try: return json.load(urllib.request.urlopen(u,timeout=60))
    except urllib.error.HTTPError as e: return {'error':json.load(e)}
out={}
for h in sys.argv[1:]:
    posts=[];after=None;info=None
    while True:
        m=f'media.limit(50){{{MF}}}' if not after else f'media.limit(50).after({after}){{{MF}}}'
        r=get(f'business_discovery.username({h}){{username,name,followers_count,media_count,biography,{m}}}')
        if 'error' in r: print(h,'ERROR',r['error']); break
        bd=r['business_discovery']; info=info or {k:bd.get(k) for k in ['username','name','followers_count','media_count','biography']}
        md=bd.get('media',{}); data=md.get('data',[]); posts+=data
        after=md.get('paging',{}).get('cursors',{}).get('after')
        if not data or data[-1]['timestamp']<START or not after: break
    out[h]={'info':info,'posts':[p for p in posts if p['timestamp']>=START]}
    print(h,info and info['followers_count'],len(out[h]['posts']))
json.dump(out,open('data/ig.json','w'))
