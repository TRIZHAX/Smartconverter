 pdfjsLib.GlobalWorkerOptions.workerSrc='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

const $=id=>document.getElementById(id);

let files=[], pages=[], outputFormat='pptx', busy=false, uploadSequence=0;

const ext=n=>(n.split('.').pop()||'').toLowerCase();

const fmtBytes=b=>b<1024?b+' B':b<1048576?(b/1024).toFixed(1)+' KB':(b/1048576).toFixed(1)+' MB';

const esc=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));


// Read a leading number from names such as 01-name.pdf, 2_name.html, or 10 name.png.
function filenameNumber(name){
 const match=String(name).trim().match(/^(\d+)\s*[-_. ]/);
 return match ? Number(match[1]) : null;
}

function autoSortFiles(){
 files.sort((a,b)=>{
  const na=filenameNumber(a.name);
  const nb=filenameNumber(b.name);
  if(na!==null && nb!==null) return na-nb || a.uploadOrder-b.uploadOrder;
  if(na!==null) return -1;
  if(nb!==null) return 1;
  return a.uploadOrder-b.uploadOrder;
 });
 rebuildPagesFromRanges();
 renderFiles();
 setMessage('Files sorted by filename number. The page sequence has been updated.','success');
}

function iconFor(t){
 return ({html:'🌐',htm:'🌐',pdf:'📕',txt:'📄',md:'📄',png:'🖼️',jpg:'🖼️',jpeg:'🖼️',webp:'🖼️',gif:'🖼️',svg:'🖼️',docx:'📝'})[t]||'📁'
}

function setMessage(s,type=''){
 $('message').textContent=s;
 $('message').className='message '+type
}

function updateStats(){
 $('fileCount').textContent=files.length;
 $('pageCount').textContent=pages.length;
 $('formatStat').textContent=outputFormat.toUpperCase();
 $('thumbCount').textContent=pages.length+' pages'
}

function renderFiles(){
 const list=$('fileList');
 list.innerHTML='';

 if(!files.length){
  list.innerHTML='<div class="empty">Your uploaded files will appear here.</div>';
  updateStats();
  renderPages();
  return
 }

 files.forEach((f,i)=>{
  const row=document.createElement('div');
  row.className='file-row';
  row.dataset.id=f.id;

  row.innerHTML=`
  <div class="drag" title="Drag to reorder">⠿</div>
  <div class="file-icon">${iconFor(f.type)}</div>
  <div style="min-width:0">
    <div class="file-name" title="${esc(f.name)}">${esc(f.name)}</div>
    <div class="file-meta">${fmtBytes(f.size)} · ${f.pages.length} page(s)${filenameNumber(f.name)!==null ? ` · Filename #${String(filenameNumber(f.name)).padStart(2,'0')}` : ''}</div>
  </div>
  <div class="range">
    <label>FROM</label>
    <input aria-label="Start page" type="number" min="1" max="${f.pages.length}" value="${f.start}" data-range="start">
    <label>TO</label>
    <input aria-label="End page" type="number" min="1" max="${f.pages.length}" value="${f.end}" data-range="end">
  </div>
  <button class="remove" title="Remove file">×</button>`;

  row.querySelectorAll('input').forEach(inp=>inp.addEventListener('change',()=>{
   let v=Math.max(1,Math.min(f.pages.length,Number(inp.value)||1));
   f[inp.dataset.range]=v;

   if(f.start>f.end){
    if(inp.dataset.range==='start')f.end=f.start;
    else f.start=f.end
   }

   rebuildPagesFromRanges();
   renderFiles()
  }));

  row.querySelector('.remove').onclick=()=>{
   files=files.filter(x=>x.id!==f.id);
   pages=pages.filter(p=>p.fileId!==f.id);
   renderFiles()
  };

  list.appendChild(row)
 });

 Sortable.create(list,{
  handle:'.drag',
  animation:150,
  onEnd:()=>{
   const ids=[...list.children].map(x=>x.dataset.id);
   files=ids.map(id=>files.find(f=>f.id===id));
   rebuildPagesFromRanges()
  }
 });

 updateStats()
}

function rebuildPagesFromRanges(){
 pages=[];
 files.forEach(f=>f.pages.slice(f.start-1,f.end).forEach(p=>pages.push(p)));
 renderPages()
}

function renderPages(){
 const grid=$('thumbGrid');
 grid.innerHTML='';

 if(!pages.length){
  grid.innerHTML='<div class="empty" style="grid-column:1/-1">Upload files to see page thumbnails.</div>';
  updateStats();
  return
 }

 pages.forEach((p,i)=>{
  const d=document.createElement('div');
  d.className='thumb';
  d.dataset.pid=p.id;

  let visual=p.image
   ?`<img src="${p.image}" alt="">`
   :`<div class="mini">${p.kind==='html'?'HTML PAGE':p.kind==='text'?'TEXT PAGE':p.kind==='pdf'?'PDF PAGE':'PAGE'}</div>`;

  d.innerHTML=`
  <span class="num">${i+1}</span>
  ${visual}
  <div class="tname">${esc(p.title||p.fileName)}</div>
  <div class="sub">${esc(p.fileName)}</div>`;

  grid.appendChild(d)
 });

 Sortable.create(grid,{
  animation:150,
  onEnd:()=>{
   const ids=[...grid.children].map(x=>x.dataset.pid);
   pages=ids.map(id=>pages.find(p=>p.id===id));
   renderPages()
  }
 });

 updateStats()
}

function makePage(file,kind,content,title,image){
 return {
  id:'p'+Math.random().toString(36).slice(2),
  fileId:file.id,
  fileName:file.name,
  kind,
  content,
  title:title||file.name,
  image:image||null
 }
}

async function parseFile(file){
 const type=ext(file.name);

 const rec={
  id:'f'+Math.random().toString(36).slice(2),
  name:file.name,
  type,
  size:file.size,
  start:1,
  end:1,
  pages:[],
  raw:file,
  uploadOrder:uploadSequence++
 };

 if(['html','htm'].includes(type)){
  const text=await file.text();
  const doc=new DOMParser().parseFromString(text,'text/html');

  const sourceStyles=[...doc.querySelectorAll('style')]
   .map(x=>x.textContent)
   .join('\n');

  // Pull same-origin / CORS-enabled linked stylesheets into the page record.
  const linkedStyles=await Promise.all([...doc.querySelectorAll('link[rel~=\"stylesheet\"][href]')].map(async link=>{
   try{const href=link.getAttribute('href');if(!/^https?:\/\//i.test(href))return '';const response=await fetch(href,{mode:'cors'});return response.ok?await response.text():'';}catch(_){return '';}
  }));
  const allStyles=[sourceStyles,...linkedStyles].filter(Boolean).join('\n');

  // Uploaded markup is converted as content, never executed as an application.
  doc.querySelectorAll('script,iframe,object,embed,base,meta[http-equiv]').forEach(n=>n.remove());
  doc.querySelectorAll('*').forEach(el=>{
   [...el.attributes].forEach(a=>{
    if(/^on/i.test(a.name))el.removeAttribute(a.name);
    if(['href','src','xlink:href','action'].includes(a.name.toLowerCase()) && /^\s*javascript:/i.test(a.value))el.removeAttribute(a.name);
   });
  });

  let blocks=[...doc.querySelectorAll('[data-slide],section,article')];

  if(!blocks.length){
   const headings=[...doc.body.querySelectorAll('h1,h2')];

   if(headings.length>1){
    blocks=headings.map((h,i)=>{
     const wrap=doc.createElement('div');
     let n=h;

     while(n&&n!==headings[i+1]){
      const next=n.nextElementSibling;
      wrap.appendChild(n.cloneNode(true));
      n=next
     }

     return wrap
    })
   }
  }

  if(!blocks.length)blocks=[doc.body];

  blocks.forEach((el,i)=>{
   const clone=el.cloneNode(true);

   rec.pages.push(
    Object.assign(
     makePage(
      rec,
      'html',
      clone.outerHTML,
      clone.querySelector('h1,h2,h3')?.textContent?.trim()||`Page ${i+1}`
     ),
     {styleText:allStyles}
    )
   )
  });

 }else if(type==='pdf'){
  const data=new Uint8Array(await file.arrayBuffer());
  rec.pdfBytes=data;

  const pdf=await pdfjsLib.getDocument({data}).promise;

  for(let n=1;n<=pdf.numPages;n++){
   const page=await pdf.getPage(n);
   const vp=page.getViewport({scale:1.25});
   const canvas=document.createElement('canvas');

   canvas.width=vp.width;
   canvas.height=vp.height;

   await page.render({
    canvasContext:canvas.getContext('2d'),
    viewport:vp
   }).promise;

   rec.pages.push(
    Object.assign(
     makePage(rec,'pdf',null,`Page ${n}`,canvas.toDataURL('image/jpeg',.88)),
     {pdfPage:n}
    )
   )
  }

 }else if(['png','jpg','jpeg','webp','gif'].includes(type)){
  const url=await readData(file);
  rec.pages.push(makePage(rec,'image',null,file.name,url));

 }else if(['txt','md'].includes(type)){
  const txt=await file.text();
  const chunks=txt.split(/\f/);

  chunks.forEach((c,i)=>{
   rec.pages.push(makePage(rec,'text',c,`Page ${i+1}`))
  });

 }else if(type==='docx'){
  if(!window.mammoth)throw new Error('DOCX reader is not available.');

  const buf=await file.arrayBuffer();
  const result=await mammoth.convertToHtml({arrayBuffer:buf});

  rec.pages.push(makePage(rec,'html',result.value,'Document content'));

 }else{
  throw new Error('This format is not supported by the browser converter yet.')
 }

 if(!rec.pages.length)rec.pages.push(makePage(rec,'text','',file.name));

 rec.end=rec.pages.length;
 return rec
}

function readData(file){
 return new Promise((res,rej)=>{
  const r=new FileReader();
  r.onload=()=>res(r.result);
  r.onerror=rej;
  r.readAsDataURL(file)
 })
}

async function addFiles(fileList){
 const incoming=[...fileList];
 if(!incoming.length)return;

 setMessage('Reading '+incoming.length+' file(s)…');

 for(const f of incoming){
  try{
   const rec=await parseFile(f);
   files.push(rec)
  }catch(e){
   setMessage(`${f.name}: ${e.message}`,'error')
  }
 }

 rebuildPagesFromRanges();
 renderFiles();
 setMessage('Files ready. Arrange pages and choose an export format.','success')
}

$('browseBtn').onclick=()=>$('fileInput').click();
$('sortFilesBtn').onclick=autoSortFiles;

$('fileInput').onchange=e=>{
 addFiles(e.target.files);
 e.target.value=''
};

const dz=$('dropzone');

['dragenter','dragover'].forEach(ev=>{
 dz.addEventListener(ev,e=>{
  e.preventDefault();
  dz.classList.add('over')
 })
});

['dragleave','drop'].forEach(ev=>{
 dz.addEventListener(ev,e=>{
  e.preventDefault();
  dz.classList.remove('over')
 })
});

dz.addEventListener('drop',e=>addFiles(e.dataTransfer.files));

$('clearBtn').onclick=()=>{
 files=[];
 pages=[];
 renderFiles();
 setMessage('Workspace cleared.')
};

document.querySelectorAll('.format').forEach(b=>b.onclick=()=>{
 document.querySelectorAll('.format').forEach(x=>x.classList.remove('active'));
 b.classList.add('active');
 outputFormat=b.dataset.format;
 updateStats()
});
function pageHtml(p){
 if(p.kind==='image'||p.kind==='pdf')
  return `<div style="width:100%;height:100%;display:flex;align-items:center;justify-content:center;background:white"><img src="${p.image}" style="max-width:100%;max-height:100%;object-fit:contain"></div>`;

 if(p.kind==='text')
  return `<div style="font-family:Arial,sans-serif;white-space:pre-wrap;padding:5%;font-size:22px;color:#172033">${esc(p.content||'')}</div>`;

 return `<div style="font-family:Arial,sans-serif;color:#172033;background:white;padding:5%;width:100%;min-height:100%;overflow:hidden">${p.content||''}</div>`;
}

async function capturePage(p,w=1280,h=720){
 const frame=document.createElement('iframe');

 frame.style.cssText=`position:fixed;left:-10000px;top:0;width:${w}px;height:${h}px;border:0;background:white`;

 document.body.appendChild(frame);

 const doc=frame.contentDocument;

 doc.open();

 doc.write(`<!doctype html>
 <html>
 <head>
 <meta charset="utf-8">
 <style>
 *{box-sizing:border-box}
 html,body{margin:0;width:100%;height:100%;overflow:hidden}
 body{font-family:Arial,sans-serif}
 img{max-width:100%}
 h1{font-size:36px}
 h2{font-size:30px}
 p,li{font-size:20px;line-height:1.4}
 </style>
 </head>
 <body>${pageHtml(p)}</body>
 </html>`);

 doc.close();

 await new Promise(r=>setTimeout(r,250));

 try{
  const c=await html2canvas(doc.body,{
   width:w,
   height:h,
   scale:1,
   backgroundColor:'#ffffff',
   useCORS:true,
   logging:false
  });

  return c.toDataURL('image/jpeg',.9)

 }finally{
  frame.remove()
 }
}


async function getPptxConstructor(){
 const findConstructor=()=>window.pptxgenjs||window.pptxgen||window.PptxGenJS;
 let Constructor=findConstructor();
 if(typeof Constructor==='function') return Constructor;
 await new Promise((resolve,reject)=>{
  const script=document.createElement('script');
  script.src='https://unpkg.com/pptxgenjs@3.12.0/dist/pptxgen.bundle.js';
  script.onload=resolve;
  script.onerror=()=>reject(new Error('PowerPoint library could not load from either CDN. Check your internet connection, then reload the page.'));
  document.head.appendChild(script);
 });
 Constructor=findConstructor();
 if(typeof Constructor!=='function') throw new Error('PowerPoint library loaded, but its constructor was not found. Reload the page and try again.');
 return Constructor;
}

function setProgress(n){
 $('progressWrap').style.display='block';
 $('progress').style.width=n+'%'
}

// Convert HTML DOM elements into native PowerPoint shapes, text and images.
// This is a best-effort CSS-to-PowerPoint mapper; unsupported effects are skipped.
const PPT_W=1280, PPT_H=720;

function cssColor(value, fallback='172033'){
 if(!value || value==='transparent' || value==='rgba(0, 0, 0, 0)') return null;
 const m=value.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
 if(m)return m.slice(1,4).map(v=>(+v).toString(16).padStart(2,'0')).join('').toUpperCase();
 const h=value.match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/i);
 if(h){let v=h[1];if(v.length===3)v=v.split('').map(c=>c+c).join('');return v.toUpperCase();}
 return fallback;
}

function cssLength(value, fallback=0){
 const n=parseFloat(value);
 return Number.isFinite(n)?n:fallback;
}

function directTextNodes(el){
 return [...el.childNodes].filter(n=>n.nodeType===3 && n.textContent.trim());
}

function pptxTextOptions(el, cs, box, slideW, slideH, virtualW, virtualH, fitContent){
 const scaleX=slideW/virtualW, scaleY=slideH/virtualH;
 const rgb=cssColor(cs.color,'172033')||'172033';
 const fontPx=cssLength(cs.fontSize,16);
 const marginLeft=cssLength(cs.paddingLeft), marginRight=cssLength(cs.paddingRight);
 const marginTop=cssLength(cs.paddingTop), marginBottom=cssLength(cs.paddingBottom);
 return {
  x:box.x+marginLeft*scaleX, y:box.y+marginTop*scaleY,
  w:Math.max(.02,box.w-(marginLeft+marginRight)*scaleX),
  h:Math.max(.02,box.h-(marginTop+marginBottom)*scaleY),
  fontFace:(cs.fontFamily.split(',')[0]||'Arial').replace(/["']/g,''),
  fontSize:Math.max(5,Math.min(72,fontPx*slideH/virtualH*72)),
  color:rgb, bold:cs.fontWeight==='bold'||Number(cs.fontWeight)>=600,
  italic:cs.fontStyle==='italic', underline:cs.textDecorationLine.includes('underline'),
  breakLine:false, margin:0, paraSpaceAfterPt:0,
  fit:fitContent?'shrink':'resize', valign:'mid',
  align:cs.textAlign==='center'?'center':cs.textAlign==='right'?'right':'left',
  transparency:0
 };
}

async function imageToDataUrl(img){
 if(img.src.startsWith('data:')) return img.src;
 // Fetch CORS-enabled remote assets as blobs so the canvas does not become tainted.
 try{
  const response=await fetch(img.src,{mode:'cors'});
  if(response.ok){
   const blob=await response.blob();
   const data=await new Promise((resolve,reject)=>{const reader=new FileReader();reader.onload=()=>resolve(reader.result);reader.onerror=reject;reader.readAsDataURL(blob);});
   return data;
  }
 }catch(_){/* try the already-loaded image below */}
 try{
  if(!img.complete) await new Promise((resolve,reject)=>{img.onload=resolve;img.onerror=reject;});
  const canvas=document.createElement('canvas');
  canvas.width=img.naturalWidth||img.width; canvas.height=img.naturalHeight||img.height;
  if(!canvas.width||!canvas.height)return null;
  canvas.getContext('2d').drawImage(img,0,0);
  return canvas.toDataURL('image/png');
 }catch(_){return null;}
}

async function addEditableHtmlPage(slide,p,slideW,slideH,fitContent=true){
 const frame=document.createElement('iframe');
 // Keep scripts disabled, but allow the parent page to inspect the rendered DOM.
 // Without allow-same-origin, contentDocument may be null in Safari/WebKit.
 frame.setAttribute('sandbox','allow-same-origin');
 const landscape=slideW>=slideH;
 const virtualW=landscape?PPT_W:PPT_H;
 const virtualH=landscape?PPT_H:PPT_W;
 frame.style.cssText=`position:fixed;left:-12000px;top:0;width:${virtualW}px;height:${virtualH}px;border:0;background:white`;
 document.body.appendChild(frame);
 try{
  const d=frame.contentDocument;
  if(!d || !frame.contentWindow){
   throw new Error('Could not access the isolated HTML rendering frame. Reload SmartConvert and try again.');
  }
  d.open();
  d.write(`<!doctype html><html><head><meta charset="utf-8"><style>
   *{box-sizing:border-box}html,body{margin:0;width:${virtualW}px;height:${virtualH}px;overflow:hidden}
   body{font-family:Arial,sans-serif;background:#fff;color:#172033}
   img,svg{max-width:100%;max-height:100%} ${p.styleText||''}
  </style></head><body><main id="ppt-root" style="position:relative;width:${virtualW}px;height:${virtualH}px;overflow:hidden">${p.content||''}</main></body></html>`);
  d.close();
  await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
  const root=d.getElementById('ppt-root');
  if(!root) throw new Error('Could not render HTML page for PowerPoint.');
  const rootRect=root.getBoundingClientRect();
  const bodyBg=cssColor(d.defaultView.getComputedStyle(d.body).backgroundColor);
  if(bodyBg)slide.background={color:bodyBg};
  const rootBg=cssColor(d.defaultView.getComputedStyle(root).backgroundColor);
  if(rootBg)slide.addShape('rect',{x:0,y:0,w:slideW,h:slideH,line:{color:rootBg,transparency:100},fill:{color:rootBg}});
  const nodes=[root,...root.querySelectorAll('*')];
  const scaleX=slideW/virtualW, scaleY=slideH/virtualH;

  // Render backgrounds, borders, images and SVGs as independent editable/replaceable objects.
  for(const el of nodes){
   if(el===root)continue;
   const cs=d.defaultView.getComputedStyle(el), r=el.getBoundingClientRect();
   if(!r.width||!r.height)continue;
   const x=Math.max(0,(r.left-rootRect.left)*scaleX), y=Math.max(0,(r.top-rootRect.top)*scaleY);
   const w=Math.max(0,Math.min(slideW-x,r.width*scaleX)), h=Math.max(0,Math.min(slideH-y,r.height*scaleY));
   if(w<=.005||h<=.005)continue;

   const bg=cssColor(cs.backgroundColor);
   if(bg){
    slide.addShape('rect',{x,y,w,h,line:{color:bg,transparency:100},fill:{color:bg}});
   }
   const borderWidth=cssLength(cs.borderTopWidth);
   const borderColor=cssColor(cs.borderTopColor);
   if(borderWidth>0&&borderColor){
    slide.addShape('rect',{x,y,w,h,line:{color:borderColor,width:Math.max(.25,borderWidth*.75)},fill:{color:'FFFFFF',transparency:100}});
   }

   if(el.tagName==='IMG'){
    const data=await imageToDataUrl(el);
    if(data){
     const fit=cs.objectFit==='cover'?'cover':'contain';
     slide.addImage({data,x,y,w,h,transparency:0});
    }
    continue;
   }
   if(el.tagName==='SVG'){
    try{
     const svg=new XMLSerializer().serializeToString(el);
     const data='data:image/svg+xml;base64,'+btoa(unescape(encodeURIComponent(svg)));
     slide.addImage({data,x,y,w,h});
    }catch(_){/* unsupported SVG is skipped */}
    continue;
   }

   // Text is emitted only for direct text nodes, avoiding duplicate parent/child text.
   const text=directTextNodes(el).map(n=>n.textContent.replace(/\s+/g,' ').trim()).filter(Boolean).join(' ');
   if(text){
    const opts=pptxTextOptions(el,cs,{x,y,w,h},slideW,slideH,virtualW,virtualH,fitContent);
    const lineHeight=cssLength(cs.lineHeight);
    if(lineHeight) opts.breakLine=false;
    slide.addText(text,opts);
   }
  }

  // A blank page still gets a useful title instead of exporting an empty slide.
  if(!root.textContent.trim()&&!root.querySelector('img,svg')){
   slide.addText(p.title||'HTML content',{x:.5,y:.5,w:slideW-1,h:1,fontFace:'Arial',fontSize:24,color:'172033'});
  }
 }finally{frame.remove();}
}

async function convert(){
 if(busy)return;

 if(!pages.length){
  setMessage('Upload at least one supported file first.','error');
  return
 }

 busy=true;
 $('convertBtn').disabled=true;
 $('convertBtn').textContent='Converting…';
 setProgress(2);

 const name=($('outputName').value.trim()||'converted-file').replace(/[\\/:*?"<>|]+/g,'-');

 try{

  if(outputFormat==='html'){

   const body=pages.map((p,i)=>
    `<section class="slide" data-slide="${i+1}">
      <h2>${esc(p.title||'Page '+(i+1))}</h2>
      ${pageHtml(p)}
    </section>`
   ).join('\n');

   const out=`<!doctype html>
   <html>
   <head>
   <meta charset="utf-8">
   <title>${esc(name)}</title>
   <style>
   body{font-family:Arial;margin:0;background:#eef2f7}
   .slide{box-sizing:border-box;width:100%;min-height:100vh;padding:0;margin:0;background:white;border:0;page-break-after:always}
   .slide img{max-width:100%}
   </style>
   </head>
   <body>${body}</body>
   </html>`;

   download(new Blob([out],{type:'text/html'}),name+'.html');

  }else if(outputFormat==='pdf'){

   const outPdf=await PDFLib.PDFDocument.create();
   const loadedPdfDocs=new Map();

   for(let i=0;i<pages.length;i++){
    const p=pages[i];
    const source=files.find(f=>f.id===p.fileId);

    if(p.kind==='pdf'&&source&&source.pdfBytes){

     let sourceDoc=loadedPdfDocs.get(source.id);

     if(!sourceDoc){
      sourceDoc=await PDFLib.PDFDocument.load(source.pdfBytes);
      loadedPdfDocs.set(source.id,sourceDoc)
     }

     const [copied]=await outPdf.copyPages(sourceDoc,[p.pdfPage-1]);
     outPdf.addPage(copied);

    }else{

     const img=await capturePage(p,1280,720);

     const bytes=Uint8Array.from(
      atob(img.split(',')[1]),
      c=>c.charCodeAt(0)
     );

     const embedded=await outPdf.embedJpg(bytes);

     const page=outPdf.addPage([842,595]);

     page.drawImage(embedded,{
      x:0,y:0,width:842,height:595
     })
    }

    setProgress(Math.round((i+1)/pages.length*95))
   }

   const bytes=await outPdf.save();

   download(
    new Blob([bytes],{type:'application/pdf'}),
    name+'.pdf'
   );

  }else{

   const PptxGen=await getPptxConstructor();
   const pptx=new PptxGen();
   const orientation=$('slideSize').value;
   const dimensions={
    wide:{width:13.333,height:7.5},
    portrait:{width:7.5,height:13.333},
    standard:{width:10,height:7.5},
    portrait43:{width:7.5,height:10}
   };
   const size=dimensions[orientation]||dimensions.wide;
   pptx.defineLayout({name:'SMART_CUSTOM',width:size.width,height:size.height});
   pptx.layout='SMART_CUSTOM';
   pptx.author='SmartConvert';
   pptx.subject='Converted presentation';
   pptx.title=name;
   pptx.company='SmartConvert';
   pptx.lang='en-US';

   const w=size.width;
   const h=size.height;

   for(let i=0;i<pages.length;i++){
    const p=pages[i];
    const slide=pptx.addSlide();

    slide.background={color:'FFFFFF'};

    if(p.kind==='html'||p.kind==='text'){
     await addEditableHtmlPage(slide,p,w,h,$('fitContent').checked);

    }else if(p.kind==='image'){
     slide.addImage({data:p.image,x:0,y:0,w,h});

    }else{
     const img=p.image||await capturePage(p,1280,720);
     slide.addImage({data:img,x:0,y:0,w,h});
    }

    setProgress(Math.round((i+1)/pages.length*95))
   }

   await pptx.writeFile({fileName:name+'.pptx'})
  }

  setProgress(100);

  setMessage('Conversion complete. Your download should begin automatically.','success');

 }catch(e){

  console.error(e);

  setMessage(
   'Conversion failed: '+(e.message||'Unknown error')+'. Check the message above before reducing file size.',
   'error'
  )

 }finally{

  busy=false;
  $('convertBtn').disabled=false;
  $('convertBtn').textContent='↗ Convert & download';

  setTimeout(()=>{
   $('progressWrap').style.display='none';
   $('progress').style.width='0'
  },2500)
 }
}

function download(blob,name){
 const a=document.createElement('a');
 const url=URL.createObjectURL(blob);

 a.href=url;
 a.download=name;
 a.click();

 setTimeout(()=>URL.revokeObjectURL(url),3000)
}

$('convertBtn').onclick=convert;

renderFiles();