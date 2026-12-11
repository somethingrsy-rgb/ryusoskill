/* ---------- PDF · PPTX 열기 ---------- */
let docInfo=null,presetLines=null;
const pageCache=new WeakMap();
function snapshot(){return {items,bgCanvas,W,H,src,srcData,flat,lastHoles,lastZone,presetLines};}
function restore(s){items=s.items;bgCanvas=s.bgCanvas;W=s.W;H=s.H;src=s.src;srcData=s.srcData;flat=s.flat;lastHoles=s.lastHoles;lastZone=s.lastZone;presetLines=s.presetLines;sel=null;multi=new Set();}
function setSource(c){
 src=c;W=c.width;H=c.height;srcData=c.getContext('2d').getImageData(0,0,W,H);
 $('drop').style.display='none';stage.style.width=W+'px';stage.style.height=H+'px';fitZoom();
}
function pageUi(){
 const bar=$('pageBar');
 if(!docInfo||docInfo.pages<2){bar.style.display='none';return;}
 bar.style.display='inline-flex';
 const sel2=$('pgSel');sel2.replaceChildren();
 for(let i=1;i<=docInfo.pages;i++){const o=document.createElement('option');o.value=i;o.textContent=(docInfo.kind==='pdf'?'쪽 ':'슬라이드 ')+i+' / '+docInfo.pages;sel2.append(o);}
 sel2.value=docInfo.cur;$('pgPrev').disabled=docInfo.cur<=1;$('pgNext').disabled=docInfo.cur>=docInfo.pages;
}
async function gotoPage(n){
 if(!docInfo||busy||n<1||n>docInfo.pages||n===docInfo.cur)return;
 docInfo.cache[docInfo.cur]=snapshot();
 docInfo.cur=n;pageUi();
 const c=docInfo.cache[n];
 if(c){restore(c);$('drop').style.display='none';stage.style.width=W+'px';stage.style.height=H+'px';fitZoom();rebuildDom();renderProps();undoReset();msg(`${docInfo.kind==='pdf'?'쪽':'슬라이드'} ${n}로 이동했습니다.`);return;}
 clearItems();bgCanvas=null;await loadPage(n);
}
$('pgPrev').onclick=()=>gotoPage(docInfo.cur-1);$('pgNext').onclick=()=>gotoPage(docInfo.cur+1);$('pgSel').onchange=e=>gotoPage(Number(e.target.value));
async function loadPage(n){
 try{
  if(docInfo.kind==='pdf'){await loadPdfPage(n);await runAnalysis();}
  else await runAnalysis();
 }catch(e){console.error(e);msg('페이지를 열지 못했습니다: '+(e.message||e));}
}

/* ----- PDF ----- */
function getPdfjs(){
 if(!window.pdfjsLib)throw new Error('PDF 라이브러리를 불러오지 못했습니다');
 if(!pdfjsLib.GlobalWorkerOptions.workerSrc)pdfjsLib.GlobalWorkerOptions.workerSrc=URL.createObjectURL(new Blob([b64('b_pdfworker')],{type:'text/javascript'}));
 return pdfjsLib;
}
async function openPdf(f){
 if(busy)return;setBusy(true);
 try{
  msg('PDF를 여는 중…');
  const lib=getPdfjs(),data=new Uint8Array(await f.arrayBuffer());
  const pdf=await lib.getDocument({data,useSystemFonts:true,isEvalSupported:false}).promise;
  $('txtMode').value='auto';docInfo={kind:'pdf',pdf,pages:pdf.numPages,cur:1,cache:{},name:f.name};
  clearItems();bgCanvas=null;pageUi();
  await loadPdfPage(1);
  setBusy(false);await runAnalysis();return;
 }catch(e){console.error(e);msg('PDF를 열 수 없습니다: '+(e.message||e));docInfo=null;pageUi();}
 setBusy(false);
}
async function loadPdfPage(n){
 const page=await docInfo.pdf.getPage(n),v1=page.getViewport({scale:1}),sc=clamp(1500/v1.width,1,3),vp=page.getViewport({scale:sc});
 const c=mkCanvas(Math.round(vp.width),Math.round(vp.height)),cx=c.getContext('2d');cx.fillStyle='#fff';cx.fillRect(0,0,c.width,c.height);
 msg(`쪽 ${n}을(를) 그리는 중…`);
 await page.render({canvasContext:cx,viewport:vp}).promise;
 setSource(c);
 const tc=await page.getTextContent(),Util=pdfjsLib.Util,raw=[];
 for(const it of tc.items){
  if(!it.str||!it.str.trim())continue;
  const t=Util.transform(vp.transform,it.transform),h=Math.hypot(t[2],t[3]);if(h<4)continue;
  raw.push({x0:t[4],x1:t[4]+it.width*vp.scale,base:t[5],h,text:it.str});
 }
 raw.sort((a,b)=>a.base-b.base||a.x0-b.x0);
 const lines=[];
 for(const r of raw){
  const l=lines.find(q=>Math.abs(q.base-r.base)<.35*r.h&&r.x0-q.x1<r.h*1.2&&r.x0-q.x1>-r.h*.5);
  if(l){l.text+=(r.x0-l.x1>r.h*.15&&!/\s$/.test(l.text)?' ':'')+r.text;l.x1=Math.max(l.x1,r.x1);l.h=Math.max(l.h,r.h);}
  else lines.push({...r});
 }
 presetLines=lines.map(l=>({x0:l.x0,x1:l.x1,y0:l.base-l.h*.95,y1:l.base+l.h*.2,text:l.text.trim(),conf:100})).filter(l=>l.text);
 if(!presetLines.length)presetLines=null;   // 글자가 없는 스캔본이면 OCR 사용
}

/* ----- PPTX ----- */
async function openPptx(f){
 if(busy)return;setBusy(true);
 try{
  msg('PPTX를 여는 중…');
  if(!window.fflate)throw new Error('압축 해제 라이브러리를 불러오지 못했습니다');
  const files=fflate.unzipSync(new Uint8Array(await f.arrayBuffer()));
  const reader=makePptx(files);
  if(!reader.slides.length)throw new Error('슬라이드를 찾지 못했습니다');
  docInfo={kind:'pptx',reader,pages:reader.slides.length,cur:1,cache:{},name:f.name};
  clearItems();bgCanvas=null;pageUi();
  setBusy(false);await runAnalysis();return;
 }catch(e){console.error(e);msg('PPTX를 열 수 없습니다: '+(e.message||e));docInfo=null;pageUi();}
 setBusy(false);
}
const NSR='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
function makePptx(files){
 const dec=new TextDecoder();
 const getXml=p=>{const b=files[p];return b?new DOMParser().parseFromString(dec.decode(b),'application/xml'):null;};
 const dirOf=p=>p.slice(0,p.lastIndexOf('/')+1);
 const norm=(base,t)=>{if(t.startsWith('/'))return t.slice(1);const o=[];for(const s of (dirOf(base)+t).split('/')){if(s==='..')o.pop();else if(s!=='.')o.push(s);}return o.join('/');};
 const relsOf=p=>{const r=getXml(dirOf(p)+'_rels/'+p.slice(p.lastIndexOf('/')+1)+'.rels'),m={};if(r)for(const e of r.getElementsByTagName('Relationship'))m[e.getAttribute('Id')]={type:e.getAttribute('Type')||'',target:e.getAttribute('TargetMode')==='External'?'':norm(p,e.getAttribute('Target'))};return m;};
 const kids=(el,n)=>el?[...el.children].filter(c=>c.localName===n):[];
 const kid=(el,n)=>kids(el,n)[0]||null;
 const at=(el,n)=>el?el.getAttribute(n):null;
 const pres=getXml('ppt/presentation.xml'),prels=relsOf('ppt/presentation.xml');
 const sz=pres.getElementsByTagNameNS('*','sldSz')[0],CX=Number(at(sz,'cx'))||9144000,CY=Number(at(sz,'cy'))||6858000,f=1280/CX;
 const slides=[...pres.getElementsByTagNameNS('*','sldId')].map(e=>prels[e.getAttributeNS(NSR,'id')]?.target).filter(Boolean);
 // ---- 색
 const themeCache={};
 const themeOf=master=>{
  if(themeCache[master])return themeCache[master];
  const r=relsOf(master),t=Object.values(r).find(x=>/\/theme$/.test(x.type)),doc=t&&getXml(t.target),map={};
  const cs=doc&&doc.getElementsByTagNameNS('*','clrScheme')[0];
  if(cs)for(const c of cs.children){const v=c.firstElementChild;map[c.localName]=at(v,'val')&&v.localName==='srgbClr'?at(v,'val'):(at(v,'lastClr')||(at(v,'val')==='windowText'?'000000':'FFFFFF'));}
  return themeCache[master]=map;
 };
 const hsl=(r,g,b)=>{r/=255;g/=255;b/=255;const mx=Math.max(r,g,b),mn=Math.min(r,g,b),l=(mx+mn)/2;let h=0,s=0;if(mx!==mn){const d=mx-mn;s=l>.5?d/(2-mx-mn):d/(mx+mn);h=mx===r?(g-b)/d+(g<b?6:0):mx===g?(b-r)/d+2:(r-g)/d+4;h/=6;}return [h,s,l];};
 const rgb=(h,s,l)=>{const q=l<.5?l*(1+s):l+s-l*s,p=2*l-q,k=t=>{t=(t+1)%1;return t<1/6?p+(q-p)*6*t:t<.5?q:t<2/3?p+(q-p)*(2/3-t)*6:p;};return s===0?[l,l,l].map(v=>v*255):[k(h+1/3),k(h),k(h-1/3)].map(v=>v*255);};
 const hex2=a=>'#'+a.map(v=>clamp(Math.round(v),0,255).toString(16).padStart(2,'0')).join('');
 function colorOf(parent,ctx){
  const c=[...(parent?.children||[])].find(x=>/^(srgbClr|schemeClr|sysClr|prstClr)$/.test(x.localName));if(!c)return null;
  let h;
  if(c.localName==='srgbClr')h=at(c,'val');
  else if(c.localName==='sysClr')h=at(c,'lastClr')||(at(c,'val')==='windowText'?'000000':'FFFFFF');
  else if(c.localName==='prstClr')h={black:'000000',white:'FFFFFF',red:'FF0000',green:'008000',blue:'0000FF',yellow:'FFFF00',gray:'808080',grey:'808080'}[at(c,'val')]||'000000';
  else{let v=at(c,'val');if(v==='phClr')h=(ctx.phClr||'#000000').slice(1);else{v=ctx.clrMap?.[v]||v;h=ctx.theme?.[v]||({bg1:'FFFFFF',tx1:'000000'})[v]||'000000';}}
  let [r,g,b]=[0,2,4].map(i=>parseInt(h.slice(i,i+2),16)||0);
  for(const m of c.children){
   const v=Number(at(m,'val'))/100000;
   if(m.localName==='lumMod'||m.localName==='lumOff'||m.localName==='tint'||m.localName==='shade'){
    if(m.localName==='tint'){r=r+(255-r)*(1-v);g=g+(255-g)*(1-v);b=b+(255-b)*(1-v);continue;}
    if(m.localName==='shade'){r*=v;g*=v;b*=v;continue;}
    let [H,S,L]=hsl(r,g,b);if(m.localName==='lumMod')L*=v;else L+=v;[r,g,b]=rgb(H,S,clamp(L,0,1));
   }
  }
  return hex2([r,g,b]);
 }
 // ---- 자리표시자
 const phOf=sp=>{const nv=kid(sp,'nvSpPr')||kid(sp,'nvPicPr');return nv?kid(kid(nv,'nvPr'),'ph'):null;};
 const phKey=p=>({type:at(p,'type')||'body',idx:at(p,'idx')});
 const samePh=(a,b)=>{const x=phKey(a),y=phKey(b);if(x.idx&&y.idx&&x.idx===y.idx)return true;const t=s=>s==='ctrTitle'?'title':s;return t(x.type)===t(y.type);};
 const findPh=(doc,ph)=>doc?[...doc.getElementsByTagNameNS('*','sp')].find(sp=>{const p=phOf(sp);return p&&samePh(p,ph);}):null;
 const xfrmOf=sp=>kid(kid(sp,'spPr'),'xfrm');
 const rectOf=(xf)=>{const o=kid(xf,'off'),e=kid(xf,'ext');return o&&e?{x:Number(at(o,'x')),y:Number(at(o,'y')),cx:Number(at(e,'cx')),cy:Number(at(e,'cy'))}:null;};
 const defRPr=(sp,key)=>kid(kid(kid(kid(sp,'txBody'),'lstStyle'),'lvl1pPr'),'defRPr');
 function colorIn(el,ctx){return el?colorOf(kid(el,'solidFill'),ctx):null;}
 // ---- 슬라이드 하나 만들기
 async function build(n){
  const spath=slides[n-1],srels=relsOf(spath),sdoc=getXml(spath);
  const lpath=Object.values(srels).find(r=>/\/slideLayout$/.test(r.type))?.target,ldoc=lpath&&getXml(lpath),lrels=lpath?relsOf(lpath):{};
  const mpath=Object.values(lrels).find(r=>/\/slideMaster$/.test(r.type))?.target,mdoc=mpath&&getXml(mpath),mrels=mpath?relsOf(mpath):{};
  const theme=mpath?themeOf(mpath):{},cm=mdoc&&mdoc.getElementsByTagNameNS('*','clrMap')[0],clrMap={};
  if(cm)for(const a of cm.attributes)clrMap[a.name]=a.value;
  const ctx0={theme,clrMap},out=[];let skipped=0,simplified=0;
  const Wp=1280,Hp=Math.round(CY*f);
  // 배경
  const bgOf=async(doc,rels)=>{
   const bg=doc&&doc.getElementsByTagNameNS('*','bg')[0];if(!bg)return null;
   const pr=kid(bg,'bgPr'),ref=kid(bg,'bgRef');
   if(ref){const c=colorOf(ref,ctx0);return c?{color:c}:null;}
   if(!pr)return null;
   const sf=kid(pr,'solidFill');if(sf)return {color:colorOf(sf,ctx0)};
   const gf=kid(pr,'gradFill');
   if(gf){const gs=kids(kid(gf,'gsLst'),'gs').map(g=>({pos:Number(at(g,'pos'))/100000,color:colorOf(g,ctx0)})),lin=kid(gf,'lin');return {grad:gs,ang:lin?Number(at(lin,'ang'))/60000:90};}
   const bf=kid(pr,'blipFill');if(bf){const rid=at(kid(bf,'blip'),'embed')?kid(bf,'blip').getAttributeNS(NSR,'embed'):null;const t=rid&&rels[rid]?.target;if(t&&files[t]){try{return {img:await bitmapOf(t)};}catch(e){}}}
   return null;
  };
  const bg=(await bgOf(sdoc,srels))||(await bgOf(ldoc,lrels))||(await bgOf(mdoc,mrels))||{color:'#ffffff'};
  const bgc=mkCanvas(Wp,Hp),bx=bgc.getContext('2d');
  bx.fillStyle='#fff';bx.fillRect(0,0,Wp,Hp);
  if(bg.color){bx.fillStyle=bg.color;bx.fillRect(0,0,Wp,Hp);}
  else if(bg.grad&&bg.grad.length){const a=(bg.ang||0)*Math.PI/180,cx=Wp/2,cy=Hp/2,L=Math.abs(Wp*Math.cos(a))/2+Math.abs(Hp*Math.sin(a))/2,g=bx.createLinearGradient(cx-Math.cos(a)*L,cy-Math.sin(a)*L,cx+Math.cos(a)*L,cy+Math.sin(a)*L);for(const s of bg.grad)g.addColorStop(clamp(s.pos,0,1),s.color||'#fff');bx.fillStyle=g;bx.fillRect(0,0,Wp,Hp);}
  else if(bg.img){const r=Math.max(Wp/bg.img.width,Hp/bg.img.height);bx.drawImage(bg.img,(Wp-bg.img.width*r)/2,(Hp-bg.img.height*r)/2,bg.img.width*r,bg.img.height*r);}
  async function bitmapOf(path){
   const ext=path.split('.').pop().toLowerCase(),type={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif',webp:'image/webp',bmp:'image/bmp'}[ext];
   if(!type)throw new Error('지원하지 않는 그림 형식: '+ext);
   return createImageBitmap(new Blob([files[path]],{type}));
  }
  const mk=(o)=>({id:++uid,vis:true,...o});
  // 좌표 변환 (그룹 안의 도형)
  const mapRect=(tf,r)=>({x:tf.ox+r.x*tf.sx,y:tf.oy+r.y*tf.sy,cx:r.cx*tf.sx,cy:r.cy*tf.sy});
  async function walk(tree,doc,rels,tf,isSlide){
   for(const el of tree.children){
    const nm=el.localName;
    if(nm==='grpSp'){
     const gx=kid(kid(el,'grpSpPr'),'xfrm'),o=kid(gx,'off'),e=kid(gx,'ext'),co=kid(gx,'chOff'),ce=kid(gx,'chExt');
     if(!o||!e||!co||!ce)continue;
     const ex=Number(at(e,'cx')),ey=Number(at(e,'cy')),cex=Number(at(ce,'cx'))||ex,cey=Number(at(ce,'cy'))||ey;
     const sx=ex/cex,sy=ey/cey,nt={ox:0,oy:0,sx:tf.sx*sx,sy:tf.sy*sy};
     nt.ox=tf.ox+(Number(at(o,'x'))-Number(at(co,'x'))*sx)*tf.sx;nt.oy=tf.oy+(Number(at(o,'y'))-Number(at(co,'y'))*sy)*tf.sy;
     await walk(el,doc,rels,nt,isSlide);continue;
    }
    if(nm==='graphicFrame'){skipped++;continue;}
    if(nm!=='sp'&&nm!=='pic'&&nm!=='cxnSp')continue;
    const ph=nm==='sp'?phOf(el):null;
    if(!isSlide&&ph)continue;   // 레이아웃·마스터의 자리표시자는 그리지 않는다
    let xf=rectOf(xfrmOf(el)||kid(kid(el,'spPr'),'xfrm'));
    if(!xf&&ph){const L=findPh(ldoc,ph),M=findPh(mdoc,ph);xf=rectOf(xfrmOf(L))||rectOf(xfrmOf(M));}
    if(!xf)continue;
    const r=mapRect(tf,xf),X=r.x*f,Y=r.y*f,Wd=r.cx*f,Ht=r.cy*f;
    const spPr=kid(el,'spPr'),style=kid(el,'style');
    if(nm==='pic'){
     const bl=kid(kid(el,'blipFill'),'blip'),rid=bl&&bl.getAttributeNS(NSR,'embed'),t=rid&&rels[rid]?.target;
     if(!t){skipped++;continue;}
     try{
      const bm=await bitmapOf(t),sr=kid(kid(el,'blipFill'),'srcRect'),g=k=>(Number(at(sr,k))||0)/100000;
      const sx0=Math.round(bm.width*g('l')),sy0=Math.round(bm.height*g('t')),sw=Math.max(1,Math.round(bm.width*(1-g('l')-g('r')))),sh=Math.max(1,Math.round(bm.height*(1-g('t')-g('b'))));
      const c=mkCanvas(sw,sh);c.getContext('2d').drawImage(bm,sx0,sy0,sw,sh,0,0,sw,sh);
      out.push(mk({type:'img',x:X,y:Y,w:Wd,h:Ht,canvas:c,name:'그림 '+(out.length+1)}));
     }catch(e){skipped++;}
     continue;
    }
    // 채움·선
    const prst=at(kid(spPr,'prstGeom'),'prst')||'rect';
    if(nm==='sp'&&!/^(rect|roundRect|ellipse|flowChartProcess|flowChartAlternateProcess|round1Rect|round2SameRect|snip.*|plaque|textBox)$/.test(prst)&&(kid(spPr,'custGeom')||prst!=='rect'))simplified++;
    let fill=null,stroke=null,sw=0;const ctx={...ctx0};
    const fillEl=spPr&&[...spPr.children].find(c=>/^(solidFill|gradFill|noFill|blipFill|pattFill)$/.test(c.localName));
    if(fillEl?.localName==='solidFill')fill=colorOf(fillEl,ctx);
    else if(fillEl?.localName==='gradFill'){const g=kids(kid(fillEl,'gsLst'),'gs');fill=g.length?colorOf(g[0],ctx):null;}
    else if(fillEl?.localName==='pattFill')fill=colorOf(kid(fillEl,'fgClr'),ctx);
    else if(!fillEl&&style){const fr=kid(style,'fillRef');if(fr&&Number(at(fr,'idx'))>0)fill=colorOf(fr,ctx);}
    const ln=kid(spPr,'ln');
    if(ln&&kid(ln,'noFill')){stroke=null;}
    else{
     let sc=ln?colorOf(kid(ln,'solidFill'),ctx):null;
     if(!sc&&style){const lr=kid(style,'lnRef');if(lr&&Number(at(lr,'idx'))>0&&!ln?.firstElementChild)sc=colorOf(lr,ctx);else if(lr&&Number(at(lr,'idx'))>0&&ln&&!kid(ln,'noFill')&&!kid(ln,'solidFill'))sc=colorOf(lr,ctx);}
     if(sc){stroke=sc;sw=Math.max(1,Math.round((Number(at(ln,'w'))||12700)*f));}
    }
    if(nm==='cxnSp'){
     if(stroke){const th=Math.max(sw,1);if(Wd<=th*2||Ht<=th*2)out.push(mk({type:'rect',x:X,y:Y,w:Math.max(Wd,th),h:Math.max(Ht,th),fill:stroke,stroke,sw:0,radius:0,name:'선'}));else skipped++;}
     continue;
    }
    if(fillEl?.localName==='blipFill'){
     const bl=kid(fillEl,'blip'),rid=bl&&bl.getAttributeNS(NSR,'embed'),t=rid&&rels[rid]?.target;
     if(t){try{const bm=await bitmapOf(t),c=mkCanvas(bm.width,bm.height);c.getContext('2d').drawImage(bm,0,0);out.push(mk({type:'img',x:X,y:Y,w:Wd,h:Ht,canvas:c,name:'그림 '+(out.length+1)}));}catch(e){skipped++;}}
    }else if((fill||stroke)&&Wd>1&&Ht>1){
     let radius=0;
     if(prst==='ellipse')radius=Math.min(Wd,Ht)/2;
     else if(prst==='roundRect'){const gd=kid(kid(spPr,'prstGeom'),'avLst');const v=gd&&kid(gd,'gd')?Number((at(kid(gd,'gd'),'fmla')||'').replace(/\D/g,''))||16667:16667;radius=Math.min(Wd,Ht)*Math.min(v,50000)/100000;}
     out.push(mk({type:'rect',x:X,y:Y,w:Wd,h:Ht,fill:fill||'none',stroke:stroke||'#000000',sw:fill&&!stroke?0:sw,radius:Math.round(radius),name:'도형 '+(out.length+1)}));
    }
    // 글자
    const tb=kid(el,'txBody');if(!tb)continue;
    const paras=kids(tb,'p'),texts=[];let firstRun=null,algn=null,firstP=null;
    for(const p of paras){
     let s='';
     for(const c of p.children){
      if(c.localName==='r'||c.localName==='fld'){const t=kid(c,'t');if(t){s+=t.textContent;if(!firstRun&&t.textContent.trim()){firstRun=kid(c,'rPr')||{__none:true};firstP=p;}}}
      else if(c.localName==='br')s+='\n';
     }
     texts.push(s);
    }
    const text=texts.join('\n').replace(/\n+$/,'');
    if(!text.trim())continue;
    algn=at(kid(firstP,'pPr'),'algn');
    const L=ph?findPh(ldoc,ph):null,M=ph?findPh(mdoc,ph):null;
    const rp=firstRun&&!firstRun.__none?firstRun:null;
    let szv=rp?Number(at(rp,'sz')):0;
    const kind=ph?(/title/i.test(phKey(ph).type)?'titleStyle':phKey(ph).type==='body'||phKey(ph).type==='subTitle'?'bodyStyle':'otherStyle'):'otherStyle';
    const txs=mdoc&&mdoc.getElementsByTagNameNS('*','txStyles')[0],mlvl=txs&&kid(kid(kid(txs,kind),'lvl1pPr'),'defRPr');
    const inh=[defRPr(el),L&&defRPr(L),M&&defRPr(M),mlvl].filter(Boolean);
    if(!szv)szv=inh.map(d=>Number(at(d,'sz'))).find(Boolean)||1800;
    const bp=kid(tb,'bodyPr'),fs=at(kid(bp,'normAutofit'),'fontScale');if(fs)szv*=Number(fs)/100000;
    let col=colorIn(rp,ctx0);if(!col)for(const d of inh){col=colorIn(d,ctx0);if(col)break;}
    if(!col)col=colorOf({children:[{localName:'schemeClr',getAttribute:a=>a==='val'?'tx1':null,children:[]}]},ctx0)||'#000000';
    let bold=rp?at(rp,'b')==='1':null;if(bold===null)bold=inh.some(d=>at(d,'b')==='1');
    if(!algn)for(const d of [L,M]){const lv=d&&kid(kid(kid(d,'txBody'),'lstStyle'),'lvl1pPr');if(lv&&at(lv,'algn')){algn=at(lv,'algn');break;}}
    if(!algn&&mdoc&&txs){algn=at(kid(kid(txs,kind),'lvl1pPr'),'algn');}
    const li=Number(at(bp,'lIns')??91440),ri=Number(at(bp,'rIns')??91440),ti=Number(at(bp,'tIns')??45720),bi=Number(at(bp,'bIns')??45720);
    const size=Math.max(6,szv/100*12700*f),nl=text.split('\n').length,th=nl*size*1.25;
    let ty=Y+ti*f;const innerH=Ht-(ti+bi)*f,anchor=at(bp,'anchor');
    if(anchor==='ctr'&&th<innerH)ty+=(innerH-th)/2;else if(anchor==='b'&&th<innerH)ty+=innerH-th;
    out.push(mk({type:'text',x:X+li*f,y:ty,w:Math.max(10,Wd-(li+ri)*f),h:Math.round(th),text,size:Math.round(size*10)/10,color:col,bold,align:algn==='ctr'?'center':algn==='r'?'right':'left',name:'글자'}));
   }
  }
  const T0={ox:0,oy:0,sx:1,sy:1};
  if(mdoc)await walk(mdoc.getElementsByTagNameNS('*','spTree')[0],mdoc,mrels,T0,false);
  if(ldoc)await walk(ldoc.getElementsByTagNameNS('*','spTree')[0],ldoc,lrels,T0,false);
  await walk(sdoc.getElementsByTagNameNS('*','spTree')[0],sdoc,srels,T0,true);
  return {W:Wp,H:Hp,bgc,items:out,skipped,simplified};
 }
 return {slides,build};
}
async function loadPptxSlide(n){
 const r=await docInfo.reader.build(n);
 W=r.W;H=r.H;bgCanvas=r.bgc;items=r.items;
 src=mkCanvas(W,H);src.getContext('2d').drawImage(bgCanvas,0,0);srcData=src.getContext('2d').getImageData(0,0,W,H);
 flat=new Uint8Array(W*H);lastHoles=new Uint8Array(W*H);lastZone=null;presetLines=null;
 $('drop').style.display='none';stage.style.width=W+'px';stage.style.height=H+'px';fitZoom();
 rebuildDom();renderProps();
 const note=(r.skipped?` 표·차트 등 ${r.skipped}개는 가져오지 못했습니다.`:'')+(r.simplified?` 특수 도형 ${r.simplified}개는 사각형으로 단순화했습니다.`:'');
 msg(`슬라이드 ${n}: 네모 박스 ${items.filter(i=>i.type==='rect').length}개 · 글자 ${items.filter(i=>i.type==='text').length}개 · 그림 ${items.filter(i=>i.type==='img').length}개를 분리했습니다.`+note);
}
