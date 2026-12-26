const $ = id => document.getElementById(id);
let files = [];
let pages = [];
let worker = null;
const toast = msg => { $("toast").textContent=msg; $("toast").classList.add("show"); setTimeout(()=>$("toast").classList.remove("show"),3200); };

$("fileInput").addEventListener("change", e => addFiles([...e.target.files]));
const drop = $("dropzone");
["dragenter","dragover"].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.add("drag");}));
["dragleave","drop"].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.remove("drag");}));
drop.addEventListener("drop",e=>addFiles([...e.dataTransfer.files].filter(f=>f.type.startsWith("image/"))));
function addFiles(incoming){
  const valid=incoming.filter(f=>f.type.startsWith("image/"));
  files.push(...valid);
  renderQueue();
  $("startBtn").disabled=!files.length;
  if(incoming.length!==valid.length) toast("Some files were skipped because they were not images.");
}
function renderQueue(){
  $("queue").hidden=!files.length;
  $("queueCount").textContent=`${files.length} image${files.length===1?"":"s"} selected`;
  $("queueList").innerHTML="";
  files.slice(0,6).forEach(f=>{const row=document.createElement("div");row.className="queue-item";const name=document.createElement("span");name.textContent=f.name;const size=document.createElement("small");size.textContent=(f.size/1048576).toFixed(1)+" MB";row.append(name,size);$("queueList").append(row);});
  if(files.length>6){const more=document.createElement("div");more.className="queue-item";more.textContent=`…and ${files.length-6} more`; $("queueList").append(more);}
}
$("clearQueue").onclick=()=>{files=[];renderQueue();$("startBtn").disabled=true;};

function setProgress(label,pct,detail){
  $("progressArea").hidden=false;$("progressLabel").textContent=label;
  $("progressPct").textContent=Math.round(pct)+"%";$("progressFill").style.width=pct+"%";
  if(detail)$("progressDetail").textContent=detail;
}
$("startBtn").onclick=async()=>{
  if(!files.length)return;
  $("startBtn").disabled=true;pages=[];$("outputPanel").hidden=true;
  try{
    const lang=$("language").value;
    setProgress("Loading free OCR engine…",1,"First use downloads the selected language data. This can take a little while.");
    worker=await Tesseract.createWorker(lang,1,{logger:m=>{
      if(m.status==="recognizing text") setProgress(`Reading page ${pages.length+1}…`,Math.max(2,((pages.length+m.progress)/files.length)*100),`Recognizing ${lang.replace("+"," and ")} text in your browser.`);
      else if(m.status==="loading language traineddata") setProgress("Downloading language data…",5,"The language model is cached by your browser for future visits.");
    }});
    for(let i=0;i<files.length;i++){
      const f=files[i];
      setProgress(`Reading image ${i+1} of ${files.length}…`,(i/files.length)*100,`Processing ${f.name}`);
      const url=URL.createObjectURL(f);
      try{
        const result=await worker.recognize(f);
        pages.push({name:f.name,url,text:(result.data.text||"").trim(),confidence:Math.round(result.data.confidence||0)});
      }catch(err){pages.push({name:f.name,url,text:"",confidence:0,error:err.message});}
      setProgress(`Processed ${i+1} of ${files.length} images`,((i+1)/files.length)*100,`Completed ${i+1} of ${files.length}. Keep this tab open.`);
      renderResults();
    }
    await worker.terminate();worker=null;
    $("outputPanel").hidden=false;
    $("doneCount").textContent=`${pages.length} pages ready`;
    toast("Extraction finished. Review your text before exporting.");
    $("outputPanel").scrollIntoView({behavior:"smooth"});
  }catch(err){
    toast("OCR could not start: "+err.message);
    if(worker){try{await worker.terminate();}catch(e){}worker=null;}
  }finally{$("startBtn").disabled=!files.length;}
};
function renderResults(){
  $("results").innerHTML="";
  pages.forEach((p,i)=>{
    const card=document.createElement("article");card.className="result-card";
    const head=document.createElement("div");head.className="result-head";
    const title=document.createElement("span");title.textContent=`PAGE ${i+1} · ${p.name}`;
    const confidence=document.createElement("small");confidence.textContent=p.confidence?`OCR confidence: ${p.confidence}%`:"Review text";
    head.append(title,confidence);
    const body=document.createElement("div");body.className="result-body";
    const img=document.createElement("img");img.src=p.url;img.alt="Uploaded original page";
    const area=document.createElement("textarea");area.value=p.text;area.dir="auto";area.placeholder="No text was detected. You can type or paste your notes here.";area.setAttribute("aria-label",`Corrected text for page ${i+1}`);
    area.addEventListener("input",()=>pages[i].text=area.value);
    body.append(img,area);card.append(head,body);$("results").append(card);
  });
}
function requirePages(){if(!pages.length){toast("Extract some images first.");return false;}return true;}
$("wordBtn").onclick=async()=>{
  if(!requirePages())return;
  try{
    const {Document,Packer,Paragraph,TextRun,HeadingLevel}=docx;
    const children=[new Paragraph({text:"My Extracted Notes",heading:HeadingLevel.TITLE})];
    pages.forEach((p,i)=>{
      children.push(new Paragraph({text:`Page ${i+1} — ${p.name}`,heading:HeadingLevel.HEADING_2}));
      (p.text||"").split(/\r?\n/).forEach(line=>{
        const rtl=/[\u0600-\u06FF]/.test(line);
        children.push(new Paragraph({children:[new TextRun({text:line})],bidirectional:rtl}));
      });
      children.push(new Paragraph({text:""}));
    });
    const blob=await Packer.toBlob(new Document({sections:[{children}]}));
    saveBlob(blob,"notescribe-notes.docx");
  }catch(e){toast("Word export failed: "+e.message);}
};
$("imagePdfBtn").onclick=async()=>{
  if(!requirePages())return;
  try{
    const {jsPDF}=window.jspdf;const pdf=new jsPDF({orientation:"portrait",unit:"mm",format:"a4"});
    for(let i=0;i<pages.length;i++){
      if(i)pdf.addPage();
      const img=await loadImage(pages[i].url);
      const pageW=210,pageH=297,pad=8;
      const ratio=Math.min((pageW-pad*2)/img.width,(pageH-pad*2)/img.height);
      const w=img.width*ratio,h=img.height*ratio;
      const x=(pageW-w)/2,y=(pageH-h)/2;
      const canvas=document.createElement("canvas");canvas.width=img.width;canvas.height=img.height;
      canvas.getContext("2d").drawImage(img,0,0);
      pdf.addImage(canvas.toDataURL("image/jpeg",.92),"JPEG",x,y,w,h);
    }
    pdf.save("notescribe-original-pages.pdf");
  }catch(e){toast("PDF export failed: "+e.message);}
};
$("textPdfBtn").onclick=()=>{
  if(!requirePages())return;
  const w=window.open("","_blank");
  if(!w){toast("Allow pop-ups for this site to create the text PDF.");return;}
  const esc=s=>String(s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  const blocks=pages.map((p,i)=>`<section><h2>Page ${i+1} — ${esc(p.name)}</h2><div class="notes" dir="auto">${esc(p.text).replace(/\r?\n/g,"<br>")}</div></section>`).join("");
  w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>My Extracted Notes</title><style>body{font-family:Arial,'Noto Naskh Arabic',sans-serif;color:#17233b;margin:22mm;line-height:1.8}h1{text-align:center;font-size:22px}h2{font-size:14px;border-bottom:1px solid #ddd;padding-bottom:7px;margin-top:28px}.notes{font-size:12pt;white-space:normal;unicode-bidi:plaintext}@media print{section{break-after:page}section:last-child{break-after:auto}}</style></head><body><h1>My Extracted Notes</h1>${blocks}<script>window.onload=()=>window.print()<\/script></body></html>`);
  w.document.close();
};
function loadImage(src){return new Promise((resolve,reject)=>{const img=new Image();img.onload=()=>resolve(img);img.onerror=reject;img.src=src;});}
function saveBlob(blob,name){const url=URL.createObjectURL(blob);const a=document.createElement("a");a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1500);toast("Your file is ready.");}
