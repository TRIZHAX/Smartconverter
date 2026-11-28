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
      clone.innerHTML,
      clone.querySelector('h1,h2,h3')?.textContent?.trim()||`Page ${i+1}`
     ),
     {styleText:sourceStyles}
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

// Rebuild HTML content from native PowerPoint objects.
// Text, images and simple backgrounds are editable;
// advanced CSS positioning may be approximated.

async function addEditableHtmlPage(slide,p,slideW,slideH){
 if(p.kind==='text'){
  slide.addText(p.content||'',{
   x:.45,
   y:.35,
   w:slideW-.9,
   h:slideH-.7,
   fontFace:'Arial',
   fontSize:18,
   color:'172033',
   fit:'shrink',
   valign:'top'
  });

  return
 }

 const frame=document.createElement('iframe');

 frame.style.cssText='position:fixed;left:-12000px;top:0;width:1280px;height:720px;border:0;background:white';

 document.body.appendChild(frame);

 try{
  const d=frame.contentDocument;

  d.open();

  d.write(`<!doctype html>
  <html>
  <head>
  <meta charset="utf-8">
  <style>
  *{box-sizing:border-box}
  html,body{margin:0;width:1280px;height:720px;overflow:hidden}
  body{font-family:Arial,sans-serif;background:white;color:#172033;padding:0}
  img{max-width:100%;max-height:100%;object-fit:contain}
  ${p.styleText||''}
  </style>
  </head>
  <body><main id="ppt-root" style="width:100%;height:100%;margin:0;padding:0">${p.content||''}</main></body>
  </html>`);

  d.close();

  await new Promise(r=>setTimeout(r,180));

  const root=d.getElementById('ppt-root');
  const rootRect=root.getBoundingClientRect();
  const elements=[...root.querySelectorAll('*')];

  for(const el of elements){
   const cs=d.defaultView.getComputedStyle(el);
   const r=el.getBoundingClientRect();

   if(!r.width||!r.height)continue;

   const x=Math.max(0,(r.left-rootRect.left)/1280*slideW);
   const y=Math.max(0,(r.top-rootRect.top)/720*slideH);

   const ww=Math.min(slideW-x,r.width/1280*slideW);
   const hh=Math.min(slideH-y,r.height/720*slideH);

   if(ww<=0||hh<=0)continue;

   const bg=cs.backgroundColor;
   const m=bg&&bg.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/);

   if(m&&bg!=='rgba(0, 0, 0, 0)'&&bg!=='transparent'){
    const fill=m.slice(1).map(v=>(+v).toString(16).padStart(2,'0')).join('').toUpperCase();

    slide.addShape(pptx.ShapeType.rect,{
     x,y,w:ww,h:hh,
     line:{color:fill,transparency:100},
     fill:{color:fill}
    })
   }

   if(el.tagName==='IMG'){
    try{
     const src=el.currentSrc||el.src;
     if(src.startsWith('data:'))slide.addImage({data:src,x,y,w:ww,h:hh});
    }catch(e){}

    continue
   }

   const txt=(el.childElementCount===0)?el.textContent.trim():'';

   if(!txt)continue;

   const rgb=cs.color.match(/\d+/g)||[23,32,51];

   const hex=rgb.slice(0,3).map(v=>(+v).toString(16).padStart(2,'0')).join('').toUpperCase();

   const size=Math.max(7,Math.min(42,parseFloat(cs.fontSize||'16')*slideH/720*.75));

   slide.addText(txt,{
    x,y,w:ww,h:hh,
    fontFace:(cs.fontFamily.split(',')[0]||'Arial').replace(/["']/g,''),
    fontSize:size,
    color:hex,
    bold:cs.fontWeight==='bold'||Number(cs.fontWeight)>=600,
    italic:cs.fontStyle==='italic',
    margin:0,
    fit:'shrink',
    valign:'mid',
    align:cs.textAlign==='center'?'center':cs.textAlign==='right'?'right':'left'
   })
  }

  if(!root.textContent.trim()){
   slide.addText(p.title||'HTML content',{
    x:.5,y:.5,w:slideW-1,h:1,
    fontSize:24,
    color:'172033'
   })
  }

 }finally{
  frame.remove()
 }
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
     await addEditableHtmlPage(slide,p,w,h);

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