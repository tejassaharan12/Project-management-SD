import json,re,html,os,sys
from pptx import Presentation
from pptx.util import Emu,Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN,MSO_ANCHOR,MSO_AUTO_SIZE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
D=os.path.dirname(os.path.abspath(__file__)); OUT=sys.argv[1]; LINK=sys.argv[2]
L=json.load(open(f'{D}/layout.json')); M=json.load(open(f'{D}/meta.json')); E=6350
emu=lambda v:Emu(int(round(v*E)))
def rgb(s):
    m=re.findall(r'[\d.]+',s or '')
    if len(m)<3: return None,1
    return RGBColor(int(float(m[0])),int(float(m[1])),int(float(m[2]))),(float(m[3]) if len(m)>3 else 1)
font=lambda f:(f or 'Inter').split(',')[0].strip().strip('"\'')
prs=Presentation(); prs.slide_width=Emu(1920*E); prs.slide_height=Emu(1080*E)
for lay,m in zip(L,M):
    s=prs.slides.add_slide(prs.slide_layouts[6]); c,_=rgb(lay['bg']); f=s.background.fill; f.solid(); f.fore_color.rgb=c
    for it in lay['items']:
        t=it['t']
        if t=='box':
            if it['bg']:
                col,a=rgb(it['bg'])
                if a>0:
                    sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if it['rad']>0 else MSO_SHAPE.RECTANGLE,emu(it['x']),emu(it['y']),emu(it['w']),emu(it['h']))
                    if it['rad']>0: sh.adjustments[0]=min(0.5,it['rad']/max(1,min(it['w'],it['h'])))
                    sh.fill.solid(); sh.fill.fore_color.rgb=col; sh.line.fill.background(); sh.shadow.inherit=False
            for side,b in it['brd'].items():
                w=b['w']; x,y,ww,hh=it['x'],it['y'],it['w'],it['h']
                g={'Top':(x,y,ww,w),'Bottom':(x,y+hh-w,ww,w),'Left':(x,y,w,hh),'Right':(x+ww-w,y,w,hh)}[side]; col,a=rgb(b['c'])
                if a==0: continue
                sh=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,*[emu(v) for v in g]); sh.fill.solid(); sh.fill.fore_color.rgb=col; sh.line.fill.background(); sh.shadow.inherit=False
        elif t in ('img','shot'):
            p=it.get('path') or it['src'].replace('file://','')
            if t=='img' and it['fit']=='contain':
                sc=min(it['w']/it['nw'],it['h']/it['nh']); w,h=it['nw']*sc,it['nh']*sc
                s.shapes.add_picture(p,emu(it['x']+(it['w']-w)/2),emu(it['y']+(it['h']-h)/2),emu(w),emu(h))
            else:
                pic=s.shapes.add_picture(p,emu(it['x']),emu(it['y']),emu(it['w']),emu(it['h']))
                if t=='img' and it['fit']=='cover' and it['nw']:
                    sc=max(it['w']/it['nw'],it['h']/it['nh']); vw,vh=it['w']/sc/it['nw'],it['h']/sc/it['nh']
                    pic.crop_left=pic.crop_right=(1-vw)/2; pic.crop_top=pic.crop_bottom=(1-vh)/2
        elif t=='text':
            runs=it['runs']
            if not any(r.get('text','').strip() for r in runs): continue
            tb=s.shapes.add_textbox(emu(it['x']),emu(it['y']),emu(min(it['w']*1.05+10,1920-it['x']-16)),emu(max(it['h'],10)))
            tf=tb.text_frame; tf.word_wrap=True; tf.auto_size=MSO_AUTO_SIZE.NONE
            tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0; tf.vertical_anchor=MSO_ANCHOR.TOP
            al={'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT,'end':PP_ALIGN.RIGHT}.get(it['align'],PP_ALIGN.LEFT)
            def setp(p): p.alignment=al; p.line_spacing=max(0.8,it['lh']/1.2)
            para=tf.paragraphs[0]; setp(para)
            if it['li'] and runs and runs[0].get('text') is not None: runs=[dict(runs[0],text='• ',href=None)]+runs
            for r in runs:
                if r.get('br'): para=tf.add_paragraph(); setp(para); continue
                txt=r['text'].upper() if it['tt']=='uppercase' else r['text']
                run=para.add_run(); run.text=txt; f=run.font; f.size=Pt(r['size']*0.5); f.bold=r['bold']; f.italic=r['ital']; f.name=font(r['font'])
                col,_=rgb(r['color'])
                if col: f.color.rgb=col
                if r.get('u'): f.underline=True
                if it['ls']: run._r.get_or_add_rPr().set('spc',str(int(it['ls']*50)))
                if r.get('href'): run.hyperlink.address=r['href']; f.color.rgb=col
    s.notes_slide.notes_text_frame.text=html.unescape(re.sub(r'<[^>]+>','',m['notes']))
for rel in prs.slide_masters[0].part.rels.values():
    if rel.reltype==RT.THEME:
        tp=rel.target_part; x=tp.blob.decode('utf8')
        for tag in ('hlink','folHlink'): x=re.sub(rf'<a:{tag}>.*?</a:{tag}>',f'<a:{tag}><a:srgbClr val="{LINK}"/></a:{tag}>',x,flags=re.S)
        tp._blob=x.encode('utf8')
prs.save(OUT); print(OUT,round(os.path.getsize(OUT)/1e6,1),'MB')
