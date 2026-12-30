const {chromium}=require('playwright');const fs=require('fs');
const D=process.argv[2];const meta=JSON.parse(fs.readFileSync(D+'/meta.json'));
(async()=>{const b=await chromium.launch();const pg=await b.newPage({viewport:{width:1920,height:1080}});const all=[];
for(let i=0;i<meta.length;i++){
 await pg.goto('file://'+D+`/s${i}.html`,{waitUntil:'networkidle'});await pg.evaluate(()=>document.fonts.ready);
 const items=await pg.evaluate(()=>{
  const out=[];const sec=document.querySelector('section');const cs=e=>getComputedStyle(e);
  const R=e=>{const r=e.getBoundingClientRect();return {x:r.x,y:r.y,w:r.width,h:r.height}};
  const INL=new Set(['B','STRONG','I','EM','U','A','SPAN','BR','SUP','SUB']);
  const isBT=e=>{ if(INL.has(e.tagName))return false; for(const n of e.childNodes){ if(n.nodeType===3&&n.textContent.trim())return true; if(n.nodeType===1&&INL.has(n.tagName)&&n.textContent.trim())return true;} return false;};
  let k=0;
  const walk=e=>{ const s=cs(e); if(s.display==='none'||s.visibility==='hidden')return; const r=R(e);
   if(e.tagName==='svg'||(s.clipPath&&s.clipPath!=='none')){ e.setAttribute('data-shot','k'+k); out.push({t:'shot',id:'k'+(k++),...r}); return;}
   if(e.tagName==='IMG'){ out.push({t:'img',src:e.getAttribute('src'),fit:s.objectFit,nw:e.naturalWidth,nh:e.naturalHeight,...r}); return;}
   if(e!==sec){ const bg=s.backgroundColor; const painted=bg&&bg!=='rgba(0, 0, 0, 0)'&&bg!=='transparent';
     const brd={};for(const sd of ['Top','Left','Bottom','Right']){const w=parseFloat(s['border'+sd+'Width']);if(w>0&&s['border'+sd+'Style']!=='none')brd[sd]={w,c:s['border'+sd+'Color']};}
     if(painted||Object.keys(brd).length) out.push({t:'box',bg:painted?bg:null,brd,rad:parseFloat(s.borderTopLeftRadius)||0,...r}); }
   if(e!==sec&&isBT(e)){ const runs=[];
     const rw=(n,st)=>{ if(n.nodeType===3){const t=n.textContent.replace(/\s+/g,' '); if(t) runs.push({text:t,...st}); return;} if(n.nodeType!==1)return; if(n.tagName==='BR'){runs.push({br:1});return;}
       const c=cs(n); const st2={bold:parseInt(c.fontWeight)>=600,ital:c.fontStyle==='italic',color:c.color,size:parseFloat(c.fontSize),font:c.fontFamily,href:n.tagName==='A'?n.href:st.href,u:c.textDecorationLine.includes('underline')||st.u}; for(const kk of n.childNodes) rw(kk,st2);};
     const c=cs(e); const st={bold:parseInt(c.fontWeight)>=600,ital:c.fontStyle==='italic',color:c.color,size:parseFloat(c.fontSize),font:c.fontFamily,href:null,u:false};
     for(const kk of e.childNodes) rw(kk,st);
     if(runs.length&&runs[0].text) runs[0].text=runs[0].text.replace(/^ /,''); const l=runs[runs.length-1]; if(l&&l.text) l.text=l.text.replace(/ $/,'');
     const pf=v=>parseFloat(v)||0; const pl=pf(c.paddingLeft),pt=pf(c.paddingTop),pr=pf(c.paddingRight),pb=pf(c.paddingBottom);
     out.push({t:'text',tag:e.tagName,runs,align:c.textAlign,lh:(c.lineHeight==='normal'?1.2:(parseFloat(c.lineHeight)/parseFloat(c.fontSize)))||1.2,tt:c.textTransform,ls:parseFloat(c.letterSpacing)||0,x:r.x+pl,y:r.y+pt,w:r.w-pl-pr,h:r.h-pt-pb,li:e.tagName==='LI'}); return; }
   for(const kk of e.children) walk(kk); };
  const sbg=cs(sec).backgroundColor; walk(sec); return {bg:sbg,items:out}; });
 await pg.addStyleTag({content:'section{background:transparent!important} p,h1,h2,h3,li,td,th,table{visibility:hidden!important}'});
 for(const it of items.items){ if(it.t==='shot'){ const el=await pg.$(`[data-shot="${it.id}"]`); await el.screenshot({path:`${D}/shot_${i}_${it.id}.png`,omitBackground:true}); it.path=`${D}/shot_${i}_${it.id}.png`; } }
 all.push(items); }
fs.writeFileSync(D+'/layout.json',JSON.stringify(all));await b.close();console.log(all.map(a=>a.items.length).join(','));})();
