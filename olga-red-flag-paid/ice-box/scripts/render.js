const {chromium}=require('playwright');const fs=require('fs');
const D=process.argv[2];const P=D+'/deck/project';const deck=JSON.parse(fs.readFileSync(P+'/deck.json'));
const map=JSON.parse(fs.readFileSync(D+'/export/blobmap.json'));let css=fs.readFileSync(P+'/deck.css','utf8');
(async()=>{const b=await chromium.launch();const pg=await b.newPage({viewport:{width:1920,height:1080}});const out=[];
for(const [i,id] of deck.order.entries()){
 let h=fs.readFileSync(`${P}/slides/${id}.html`,'utf8');
 const notes=(h.match(/<aside>([\s\S]*?)<\/aside>/)||[,''])[1]; h=h.replace(/<aside>[\s\S]*?<\/aside>/,'');
 h=h.replace(/\/_blob\/([0-9a-f]{32})/g,(m,k)=>'file://'+D+'/img/'+map[k]);
 h=h.replace(/<x-shape[^>]*style="([^"]*)"[^>]*><\/x-shape>/g,'<div style="$1"></div>');
 const html=`<!doctype html><html><head><meta charset="utf-8"><link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@300..700&family=Inter:wght@400;600&display=swap"><style>html,body{margin:0}${css}
 section{position:relative;width:1920px;height:1080px;overflow:hidden} .num,.fact,.card{animation:none!important} p{margin:0} .vbar{flex:none!important}</style></head><body>${h}</body></html>`;
 fs.writeFileSync(`${D}/export/s${i}.html`,html);
 await pg.goto('file://'+D+`/export/s${i}.html`,{waitUntil:'networkidle'});await pg.evaluate(()=>document.fonts.ready);
 await pg.screenshot({path:`${D}/export/s${i}.png`});
 out.push({id,notes:notes.trim()});
}
fs.writeFileSync(D+'/export/meta.json',JSON.stringify(out));await b.close();console.log(out.length);})();
