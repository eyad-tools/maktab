'use strict';
const $=id=>document.getElementById(id);
const msg=t=>{const m=$('msg');m.textContent=t;m.style.display='block';clearTimeout(msg.t);msg.t=setTimeout(()=>m.style.display='none',3500)};
const ex=(c,v)=>{document.execCommand(c,false,v);$('page').focus()};
function pick(accept,cb,asText){const i=document.createElement('input');i.type='file';i.accept=accept;i.onchange=()=>{const f=i.files[0];if(f)(asText?f.text():f.arrayBuffer()).then(d=>cb(d,f))};i.click()}
function dl(blob,name){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),5000)}
function lib(x,n){if(typeof x==='undefined'){msg(n+' is still loading (needs internet once). Try again.');return false}return true}
/* ---------- tabs ---------- */
const TOP=$('top');
document.querySelectorAll('.app').forEach(b=>b.onclick=()=>{document.querySelectorAll('.app').forEach(x=>x.classList.remove('on'));b.classList.add('on');
 const v=b.dataset.v;$('v-writer').style.display=v=='writer'?'block':'none';$('v-sheets').style.display=v=='sheets'?'flex':'none';$('slides').classList.toggle('on',v=='slides');
 TOP.className=v=='sheets'?'sheet':v=='slides'?'slides':'';if(v=='sheets')S.init();if(v=='slides')P.show()});
const UI={en:{writer:'Writer',sheets:'Sheets',slides:'Slides'},ar:{writer:'المحرر',sheets:'الجداول',slides:'العروض'}};
$('ui').onchange=e=>{const l=e.target.value;document.documentElement.lang=l;document.documentElement.dir=l=='ar'?'rtl':'ltr';document.querySelectorAll('.app').forEach(b=>b.textContent=UI[l][b.dataset.i])};
/* ---------- Writer ---------- */
const W={
 dir(d){const sel=getSelection();let n=sel.anchorNode;while(n&&n!==$('page')&&!(n.nodeType==1&&/^(P|H[1-6]|LI|DIV|TD|TH)$/.test(n.tagName)))n=n.parentNode;
  if(n&&n!==$('page')){n.setAttribute('dir',d);n.style.textAlign=d=='rtl'?'right':'left'}else $('page').setAttribute('dir',d)},
 table(){const r=+prompt('Rows',3),c=+prompt('Columns',3);if(!r||!c)return;let h='<table>';for(let i=0;i<r;i++){h+='<tr>';for(let j=0;j<c;j++)h+='<td>&nbsp;</td>';h+='</tr>'}ex('insertHTML',h+'</table><p><br></p>')},
 img(){pick('image/*',(buf,f)=>{const r=new FileReader();r.onload=()=>ex('insertImage',r.result);r.readAsDataURL(f)})},
 open(){pick('.docx,.html,.htm,.txt',async(d,f)=>{const n=f.name.toLowerCase();
  if(n.endsWith('.docx')){if(!lib(window.mammoth,'Docx reader'))return;const r=await mammoth.convertToHtml({arrayBuffer:d});$('page').innerHTML=r.value;msg('Opened '+f.name)}
  else{const t=new TextDecoder().decode(d);$('page').innerHTML=n.endsWith('.txt')?t.split(/\r?\n/).map(l=>'<p>'+l.replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]))+'</p>').join(''):t.replace(/<script[\s\S]*?<\/script>/gi,'');msg('Opened '+f.name)}})},
 html(){dl(new Blob(['<!doctype html><meta charset="utf-8">'+$('page').innerHTML],{type:'text/html'}),'document.html')},
 async save(){if(!lib(window.docx,'Docx writer'))return;const D=window.docx;const kids=[];
  const heads={H1:D.HeadingLevel.HEADING_1,H2:D.HeadingLevel.HEADING_2,H3:D.HeadingLevel.HEADING_3};
  function runs(node,st,rtl,out){node.childNodes.forEach(n=>{
    if(n.nodeType==3){if(n.textContent)out.push(new D.TextRun({text:n.textContent.replace(/\s+/g,' '),bold:st.b,italics:st.i,underline:st.u?{}:undefined,strike:st.s,color:st.c,size:st.z,rightToLeft:rtl}));return}
    if(n.nodeType!=1)return;const t=n.tagName,s={...st};
    if(t=='BR'){out.push(new D.TextRun({break:1}));return}
    if(t=='IMG'){const im=n.getAttribute('src')||'';const m=im.match(/^data:image\/(png|jpe?g|gif|bmp);base64,(.*)$/);if(m){try{const bin=Uint8Array.from(atob(m[2]),c=>c.charCodeAt(0));const w=Math.min(n.naturalWidth||400,520),h=Math.round(w*(n.naturalHeight||300)/(n.naturalWidth||400));out.push(new D.ImageRun({data:bin,type:m[1]=='jpeg'?'jpg':m[1],transformation:{width:w,height:h}}))}catch(e){}}return}
    if(t=='B'||t=='STRONG')s.b=true;if(t=='I'||t=='EM')s.i=true;if(t=='U')s.u=true;if(t=='S'||t=='STRIKE'||t=='DEL')s.s=true;
    if(t=='FONT'){if(n.color)s.c=n.color.replace('#','');if(n.size)s.z=[0,20,22,24,28,36,48,64][+n.size]||24}
    const st2=n.style;if(st2){if(st2.fontWeight=='bold'||+st2.fontWeight>=600)s.b=true;if(st2.fontStyle=='italic')s.i=true;if(/underline/.test(st2.textDecoration))s.u=true;if(st2.color){const m=st2.color.match(/\d+/g);if(m)s.c=m.slice(0,3).map(x=>(+x).toString(16).padStart(2,'0')).join('')}}
    runs(n,s,rtl,out)})}
  const para=(el,extra={})=>{const rtl=(el.closest('[dir]')||{}).dir=='rtl'||getComputedStyle(el).direction=='rtl';const out=[];runs(el,{},rtl,out);
   const ta=el.style.textAlign||getComputedStyle(el).textAlign;const al={center:D.AlignmentType.CENTER,right:D.AlignmentType.RIGHT,left:D.AlignmentType.LEFT,justify:D.AlignmentType.JUSTIFIED}[ta];
   return new D.Paragraph({children:out,bidirectional:rtl,alignment:rtl&&(ta=='right'||ta=='start')?D.AlignmentType.LEFT:al,...extra})};
  function block(el){const t=el.tagName;
   if(heads[t])kids.push(para(el,{heading:heads[t]}));
   else if(t=='UL'||t=='OL'){el.querySelectorAll(':scope>li').forEach(li=>kids.push(para(li,t=='UL'?{bullet:{level:0}}:{numbering:{reference:'num',level:0}})))}
   else if(t=='TABLE'){const rows=[...el.rows].map(r=>new D.TableRow({children:[...r.cells].map(c=>new D.TableCell({children:[para(c)],width:{size:100/r.cells.length,type:D.WidthType.PERCENTAGE}}))}));kids.push(new D.Table({rows,width:{size:100,type:D.WidthType.PERCENTAGE}}))}
   else if(t=='DIV'&&el.querySelector('p,h1,h2,h3,ul,ol,table'))el.childNodes.forEach(n=>n.nodeType==1&&block(n));
   else if(el.textContent.trim()||el.querySelector('img'))kids.push(para(el))}
  const pg=$('page');pg.childNodes.forEach(n=>{if(n.nodeType==1)block(n);else if(n.nodeType==3&&n.textContent.trim())kids.push(new D.Paragraph({children:[new D.TextRun(n.textContent)]}))});
  if(!kids.length)kids.push(new D.Paragraph({}));
  const doc=new D.Document({numbering:{config:[{reference:'num',levels:[{level:0,format:'decimal',text:'%1.',alignment:D.AlignmentType.START}]}]},sections:[{children:kids}]});
  dl(await D.Packer.toBlob(doc),'document.docx');msg('Saved document.docx')}
};
/* ---------- Sheets ---------- */
const colName=i=>{let s='';i++;while(i>0){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=Math.floor((i-1)/26)}return s};
const colIdx=s=>{let n=0;for(const c of s)n=n*26+c.charCodeAt(0)-64;return n-1};
const S={rows:50,cols:12,data:{},style:{},rng:null,sel:'A1',made:false,
 init(){if(!this.made){this.made=true;this.build()}},
 build(){const g=$('grid');let h='<tr><th class="rh"></th>';for(let c=0;c<this.cols;c++)h+='<th>'+colName(c)+'</th>';h+='</tr>';
  for(let r=1;r<=this.rows;r++){h+='<tr><th class="rh">'+r+'</th>';for(let c=0;c<this.cols;c++)h+='<td data-id="'+colName(c)+r+'"><input></td>';h+='</tr>'}
  g.innerHTML=h;g.querySelectorAll('td').forEach(td=>{const i=td.firstChild,id=td.dataset.id;
   i.onmousedown=e=>{if(e.shiftKey&&this.sel){this.rng=[this.sel,id];e.preventDefault();this.mark()}else this.rng=null};i.onfocus=()=>{if(!this.rng||this.rng[1]!==id)this.rng=null;this.select(id);i.value=this.data[id]||''};i.onblur=()=>{this.data[id]=i.value;this.calc()};
   i.onkeydown=e=>{if(e.key=='Enter'){e.preventDefault();i.blur();this.go(id,0,1)}else if(e.key=='Tab'){e.preventDefault();i.blur();this.go(id,e.shiftKey?-1:1,0)}else if(e.key=='ArrowDown'&&!e.shiftKey){this.go(id,0,1)}else if(e.key=='ArrowUp'){this.go(id,0,-1)}}});
  $('fxi').onkeydown=e=>{if(e.key=='Enter'){this.data[this.sel]=$('fxi').value;this.calc()}};this.calc()},
 go(id,dx,dy){const m=id.match(/([A-Z]+)(\d+)/);const c=colIdx(m[1])+dx,r=+m[2]+dy;const t=$('grid').querySelector('[data-id="'+colName(Math.max(0,c))+Math.max(1,r)+'"] input');if(t)t.focus()},
 select(id){this.sel=id;$('fxn').textContent=id;$('fxi').value=this.data[id]||'';$('grid').querySelectorAll('td.sel').forEach(x=>x.classList.remove('sel'));const td=$('grid').querySelector('[data-id="'+id+'"]');if(td)td.classList.add('sel')},
 val(id,stack){const raw=this.data[id];if(raw===undefined||raw==='')return 0;if(typeof raw!=='string'||raw[0]!='=')return isNaN(raw)||raw.trim()===''?raw:+raw;
  if(stack.includes(id))return '#CYCLE';return this.formula(raw.slice(1),[...stack,id])},
 formula(f,stack){try{const self=this;const num=a=>a.flat(9).map(x=>typeof x=='number'?x:(x===''||isNaN(x)?NaN:+x)).filter(x=>!isNaN(x));
  const fns={SUM:(...a)=>num(a).reduce((x,y)=>x+y,0),AVERAGE:(...a)=>{const n=num(a);return n.length?n.reduce((x,y)=>x+y,0)/n.length:0},MIN:(...a)=>Math.min(...num(a)),MAX:(...a)=>Math.max(...num(a)),COUNT:(...a)=>num(a).length,IF:(c,a,b)=>c?a:b,ROUND:(x,n=0)=>Math.round(x*10**n)/10**n,ABS:Math.abs,CONCAT:(...a)=>a.flat(9).join('')};
  const parts=f.split(/("[^"]*")/);const js=parts.map(p=>{if(p[0]=='"')return p;
   return p.replace(/\$/g,'').replace(/<>/g,'!=').replace(/([^<>!=])=(?!=)/g,'$1==').replace(/\^/g,'**')
    .replace(/\b([A-Z]{1,2}\d+):([A-Z]{1,2}\d+)\b|\b([A-Z]{1,2}\d+)\b(?!\()/g,(m,a,b,c)=>c?'V("'+c+'")':'R("'+a+'","'+b+'")')}).join('');
  const R=(a,b)=>{const A=a.match(/([A-Z]+)(\d+)/),B=b.match(/([A-Z]+)(\d+)/);const out=[];for(let r=+A[2];r<=+B[2];r++)for(let c=colIdx(A[1]);c<=colIdx(B[1]);c++)out.push(self.val(colName(c)+r,stack));return out};
  const V=id=>self.val(id,stack);const names=Object.keys(fns);
  const r=new Function('R','V',...names,'return ('+js+')')(R,V,...names.map(n=>fns[n]));return typeof r=='number'&&!isFinite(r)?'#DIV/0':r}catch(e){return '#ERR'}},
 fmt(v,nf){if(!nf||typeof v!='number'||!isFinite(v))return v;const p=nf.endsWith('%');if(p)v*=100;const d=(nf.split('.')[1]||'').replace('%','').length;return v.toLocaleString('en-US',{minimumFractionDigits:d,maximumFractionDigits:d,useGrouping:nf.includes(',')})+(p?'%':'')},
 calc(){$('grid').querySelectorAll('td').forEach(td=>{const id=td.dataset.id,i=td.firstChild;const s=this.style[id]||{};
   i.style.fontWeight=s.b?'bold':'';i.style.fontStyle=s.i?'italic':'';i.style.color=s.c||'';i.style.textAlign=s.al||'';td.style.background=s.bg||'';td.style.border=s.bd?'1px solid #000':'';
   if(document.activeElement===i)return;const raw=this.data[id];let v=raw===undefined?'':(typeof raw=='string'&&raw[0]=='=')?this.val(id,[]):raw;if(typeof v=='string'&&v!==''&&!isNaN(v)&&raw[0]!='=')v=+v;i.value=this.fmt(v,s.nf)})},
 cells(){const r=this.rng;if(!r)return[this.sel];const A=r[0].match(/([A-Z]+)(\d+)/),B=r[1].match(/([A-Z]+)(\d+)/);const c1=Math.min(colIdx(A[1]),colIdx(B[1])),c2=Math.max(colIdx(A[1]),colIdx(B[1])),r1=Math.min(+A[2],+B[2]),r2=Math.max(+A[2],+B[2]);const o=[];for(let y=r1;y<=r2;y++)for(let x=c1;x<=c2;x++)o.push(colName(x)+y);return o},
 mark(){$('grid').querySelectorAll('td.sel').forEach(x=>x.classList.remove('sel'));this.cells().forEach(id=>{const td=$('grid').querySelector('[data-id="'+id+'"]');if(td)td.classList.add('sel')})},
 st(k,v){const ids=this.cells();const first=this.style[ids[0]]||{};
  ids.forEach(id=>{const s=this.style[id]=this.style[id]||{};
   if(k=='b'||k=='i'||k=='bd')s[k]=!first[k];else if(k=='nf'&&v=='clear')delete this.style[id];else if(v===''&&k=='nf')delete s.nf;else s[k]=v});this.calc();this.mark()},
 clearAll(){this.style={};this.calc()},
 fn(name){const id=this.sel;const m=id.match(/([A-Z]+)(\d+)/);const r=+m[2];if(r>1){this.data[id]='='+name+'('+m[1]+'1:'+m[1]+(r-1)+')';this.calc()}},
 add(k){if(k=='r')this.rows+=20;else this.cols+=4;this.build()},
 rtl(){const g=$('grid');g.style.direction=g.style.direction=='rtl'?'ltr':'rtl'},
 aoa(){const out=[];let mr=0,mc=0;for(const id in this.data){if(this.data[id]==='')continue;const m=id.match(/([A-Z]+)(\d+)/);mr=Math.max(mr,+m[2]);mc=Math.max(mc,colIdx(m[1])+1)}
  for(let r=1;r<=mr;r++){const row=[];for(let c=0;c<mc;c++)row.push(this.data[colName(c)+r]??'');out.push(row)}return out},
 open(){pick('.xlsx,.xls,.csv,.ods',(d)=>{if(!lib(window.XLSX,'Spreadsheet reader'))return;const wb=XLSX.read(d,{type:'array'});const ws=wb.Sheets[wb.SheetNames[0]];
  const rng=XLSX.utils.decode_range(ws['!ref']||'A1');this.data={};this.style={};this.rows=Math.max(50,rng.e.r+10);this.cols=Math.max(12,rng.e.c+3);
  for(let r=rng.s.r;r<=rng.e.r;r++)for(let c=rng.s.c;c<=rng.e.c;c++){const cell=ws[XLSX.utils.encode_cell({r,c})];if(!cell)continue;this.data[colName(c)+(r+1)]=cell.f?'='+cell.f:(cell.v??'')}
  this.build();msg('Opened '+wb.SheetNames[0])})},
 save(){if(!lib(window.XLSX,'Spreadsheet writer'))return;const ws={};let mr=0,mc=0;
  for(const id in this.data){const raw=this.data[id];if(raw===''||raw===undefined)continue;const m=id.match(/([A-Z]+)(\d+)/);const c=colIdx(m[1]),r=+m[2]-1;mr=Math.max(mr,r);mc=Math.max(mc,c);
   const a=XLSX.utils.encode_cell({r,c});if(typeof raw=='string'&&raw[0]=='='){const v=this.val(id,[]);ws[a]={f:raw.slice(1),t:typeof v=='number'?'n':'s',v}}else ws[a]=(typeof raw=='number'||(raw!==''&&!isNaN(raw)))?{t:'n',v:+raw}:{t:'s',v:String(raw)};const nf=(this.style[id]||{}).nf;if(nf&&ws[a].t=='n')ws[a].z=nf}
  ws['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:mr,c:mc}});const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Sheet1');XLSX.writeFile(wb,'spreadsheet.xlsx');msg('Saved spreadsheet.xlsx')},
 csv(){const rows=this.aoa();const q=c=>/[",\n]/.test(c)?'"'+String(c).replace(/"/g,'""')+'"':c;const t=rows.map((r,ri)=>r.map((c,ci)=>q(typeof c=='string'&&c[0]=='='?this.val(colName(ci)+(ri+1),[]):c)).join(',')).join('\n');dl(new Blob(['\ufeff'+t],{type:'text/csv;charset=utf-8'}),'spreadsheet.csv')}
};

S.chart=function(){const ids=this.cells();if(ids.length<2){msg('Select a range first: click a cell, then shift+click another');return}
 const pos=ids.map(id=>{const m=id.match(/([A-Z]+)(\d+)/);return{id,c:colIdx(m[1]),r:+m[2]}});const c1=Math.min(...pos.map(p=>p.c)),c2=Math.max(...pos.map(p=>p.c)),r1=Math.min(...pos.map(p=>p.r)),r2=Math.max(...pos.map(p=>p.r));
 const v=(c,r)=>this.val(colName(c)+r,[]);const isN=x=>x!==''&&typeof x!='boolean'&&!isNaN(x);
 const hasLab=!isN(v(c1,r1+(r2>r1?1:0)))&&c2>c1;const lc=hasLab?c1:null;const dc=[];for(let c=hasLab?c1+1:c1;c<=c2;c++)dc.push(c);
 const hdr=dc.every(c=>!isN(v(c,r1)))&&r2>r1;const rs=hdr?r1+1:r1;const labels=[];const series=dc.map(()=>[]);
 for(let r=rs;r<=r2;r++){labels.push(lc!==null?String(v(lc,r)):String(r-rs+1));dc.forEach((c,k)=>{const x=v(c,r);series[k].push(isN(x)?+x:0)})}
 const names=dc.map(c=>hdr?String(v(c,r1)):colName(c));
 this.chartData={labels,series,names};this.draw();$('cm').style.display='flex'};
S.draw=function(){const {labels,series,names}=this.chartData,t=$('ctype').value,cv=$('cv'),g=cv.getContext('2d'),W=cv.width,H=cv.height;
 g.clearRect(0,0,W,H);g.fillStyle='#fff';g.fillRect(0,0,W,H);g.font='13px sans-serif';g.textBaseline='middle';
 const pal=['#2b579a','#ed7d31','#70ad47','#ffc000','#5b9bd5','#a5a5a5','#9e480e','#7030a0'];
 if(t=='pie'){const d=series[0],tot=d.reduce((a,b)=>a+Math.max(0,b),0)||1;let a0=-Math.PI/2;const cx=W/2-90,cy=H/2,R=Math.min(W,H)/2-40;
  d.forEach((x,i)=>{const a1=a0+2*Math.PI*Math.max(0,x)/tot;g.beginPath();g.moveTo(cx,cy);g.arc(cx,cy,R,a0,a1);g.fillStyle=pal[i%pal.length];g.fill();a0=a1;
   g.fillRect(W-170,30+i*22,12,12);g.fillStyle='#222';g.textAlign='left';g.fillText(labels[i]+' ('+(100*Math.max(0,x)/tot).toFixed(1)+'%)',W-152,36+i*22)});return}
 const all=series.flat(),mx=Math.max(0,...all),mn=Math.min(0,...all),L=60,Rr=W-20,T=30,B=H-60,span=(mx-mn)||1,y=v=>B-(v-mn)/span*(B-T);
 g.strokeStyle='#ddd';g.fillStyle='#555';g.textAlign='right';for(let i=0;i<=5;i++){const val=mn+span*i/5,yy=y(val);g.beginPath();g.moveTo(L,yy);g.lineTo(Rr,yy);g.stroke();g.fillText(+val.toFixed(2)+'',L-6,yy)}
 const n=labels.length,gw=(Rr-L)/n;g.textAlign='center';labels.forEach((lb,i)=>{g.fillStyle='#333';g.fillText(lb.length>10?lb.slice(0,9)+'.':lb,L+gw*(i+.5),B+16+(n>8&&i%2?14:0))});
 if(t=='bar'){const bw=gw*.8/series.length;series.forEach((s,k)=>{g.fillStyle=pal[k%pal.length];s.forEach((v,i)=>{const x=L+gw*i+gw*.1+bw*k;g.fillRect(x,Math.min(y(v),y(0)),bw,Math.abs(y(v)-y(0)))})})}
 else series.forEach((s,k)=>{g.strokeStyle=g.fillStyle=pal[k%pal.length];g.lineWidth=2;g.beginPath();s.forEach((v,i)=>{const x=L+gw*(i+.5);i?g.lineTo(x,y(v)):g.moveTo(x,y(v))});g.stroke();s.forEach((v,i)=>{g.beginPath();g.arc(L+gw*(i+.5),y(v),3.5,0,7);g.fill()})});
 g.lineWidth=1;if(series.length>1||names[0]){g.textAlign='left';names.forEach((nm,k)=>{g.fillStyle=pal[k%pal.length];g.fillRect(L+k*110,H-20,10,10);g.fillStyle='#222';g.fillText(nm.slice(0,12),L+k*110+14,H-14)})}};
$('ctype').addEventListener('change',()=>{if(S.chartData&&$('cm').style.display=='flex')S.draw()});
S.chartPng=function(){$('cv').toBlob(b=>dl(b,'chart.png'))};
/* ---------- Slides ---------- */
const P={s:[{t:'Presentation title',b:'Click to edit.\nAdd your points here.',bg:'#ffffff',fg:'#000000',rtl:false,img:null}],i:0,
 show(){this.render()},
 cur(){return this.s[this.i]},
 store(){const c=this.cur();c.t=$('sT').innerText;c.b=$('sB').innerText},
 render(){const c=this.cur();c.sh=c.sh||[];$('sT').innerText=c.t;$('sB').innerText=c.b;const sl=$('slide');sl.style.background=c.bg;sl.style.color=c.fg;sl.dir=c.rtl?'rtl':'ltr';
  let im=sl.querySelector('img');if(im)im.remove();if(c.img){im=document.createElement('img');im.src=c.img;im.style.cssText='max-height:35%;align-self:center';sl.appendChild(im)}
  sl.querySelectorAll('.shp').forEach(e=>e.remove());c.sh.forEach((o,n)=>sl.appendChild(this.mk(o,n)));
  $('pbg').value=c.bg;$('pfg').value=c.fg;
  $('thumbs').innerHTML=this.s.map((x,n)=>'<div class="th'+(n==this.i?' on':'')+'" onclick="P.go('+n+')" style="background:'+x.bg+';color:'+x.fg+'"><b>'+esc(x.t).slice(0,40)+'</b><br>'+esc(x.b).slice(0,60)+'<small>'+(n+1)+'</small></div>').join('')},
 sel:-1,
 shape(k){this.store();const c=this.cur();c.sh=c.sh||[];const o={k,x:30,y:35,w:k=='arr'?30:24,h:k=='arr'?14:k=='txt'?12:22,f:k=='txt'?null:$('pfill').value,t:k=='txt'?'Text':''};c.sh.push(o);this.sel=c.sh.length-1;this.render()},
 fill(v){const o=this.cur().sh&&this.cur().sh[this.sel];if(o&&o.k!='txt'){o.f=v;this.render()}},
 delShape(){const c=this.cur();if(this.sel>=0&&c.sh[this.sel]){c.sh.splice(this.sel,1);this.sel=-1;this.render()}},
 mk(o,n){const d=document.createElement('div');d.className='shp '+o.k+(n==this.sel?' sel':'');const st=d.style;st.left=o.x+'%';st.top=o.y+'%';st.width=o.w+'%';st.height=o.h+'%';if(o.f)st.background=o.f;
  const t=document.createElement('div');t.className='tx';t.textContent=o.t;t.dir='auto';d.appendChild(t);const rz=document.createElement('i');rz.className='rz';d.appendChild(rz);
  const sl=$('slide');const pt=e=>{const r=sl.getBoundingClientRect();return[(e.clientX-r.left)/r.width*100,(e.clientY-r.top)/r.height*100]};
  t.ondblclick=()=>{t.contentEditable='true';t.focus()};t.onblur=()=>{t.contentEditable='false';o.t=t.innerText};
  d.onpointerdown=e=>{if(sl.classList.contains('pres')||t.isContentEditable)return;e.stopPropagation();const was=this.sel;this.sel=n;
   sl.querySelectorAll('.shp').forEach((x,i)=>x.classList.toggle('sel',i==n));if(o.f)$('pfill').value=o.f;
   const rs=e.target==rz,[sx,sy]=pt(e),ox=o.x,oy=o.y,ow=o.w,oh=o.h;d.setPointerCapture(e.pointerId);
   d.onpointermove=m=>{const[px,py]=pt(m),dx=px-sx,dy=py-sy;if(rs){o.w=Math.max(3,ow+dx);o.h=Math.max(3,oh+dy);st.width=o.w+'%';st.height=o.h+'%'}else{o.x=Math.min(100-o.w,Math.max(0,ox+dx));o.y=Math.min(100-o.h,Math.max(0,oy+dy));st.left=o.x+'%';st.top=o.y+'%'}};
   d.onpointerup=()=>{d.onpointermove=null;d.onpointerup=null}};
  return d},
 go(n){this.sel=-1;this.store();this.i=n;this.render()},
 add(){this.store();this.s.splice(this.i+1,0,{t:'New slide',b:'',bg:'#ffffff',fg:'#000000',rtl:this.cur().rtl,img:null});this.i++;this.render()},
 del(){if(this.s.length<2)return;this.s.splice(this.i,1);this.i=Math.max(0,this.i-1);this.render()},
 move(d){this.store();const j=this.i+d;if(j<0||j>=this.s.length)return;[this.s[this.i],this.s[j]]=[this.s[j],this.s[this.i]];this.i=j;this.render()},
 bg(v){this.cur().bg=v;this.store();this.render()},fg(v){this.cur().fg=v;this.store();this.render()},
 rtl(){this.cur().rtl=!this.cur().rtl;this.store();this.render()},
 img(){pick('image/*',(b,f)=>{const r=new FileReader();r.onload=()=>{this.store();this.cur().img=r.result;this.render()};r.readAsDataURL(f)})},
 present(){this.store();const sl=$('slide');sl.classList.add('pres');sl.requestFullscreen&&sl.requestFullscreen().catch(()=>{});
  const k=e=>{if(e.key=='Escape'){end()}else if(['ArrowRight','ArrowDown',' ','PageDown'].includes(e.key)){if(this.i<this.s.length-1){this.i++;this.render()}}else if(['ArrowLeft','ArrowUp','PageUp'].includes(e.key)){if(this.i>0){this.i--;this.render()}}};
  const end=()=>{sl.classList.remove('pres');document.removeEventListener('keydown',k);document.fullscreenElement&&document.exitFullscreen()};document.addEventListener('keydown',k);sl.onclick=()=>{if(sl.classList.contains('pres')&&this.i<this.s.length-1){this.i++;this.render()}}},
 save(){if(!lib(window.PptxGenJS,'Pptx writer'))return;this.store();const p=new PptxGenJS();p.layout='LAYOUT_16x9';
  this.s.forEach(c=>{const sl=p.addSlide();sl.background={color:c.bg.replace('#','')};const col=c.fg.replace('#','');
   sl.addText(c.t,{x:.5,y:.3,w:9,h:1,fontSize:32,bold:true,color:col,rtlMode:c.rtl,align:c.rtl?'right':'left'});
   sl.addText(c.b.split('\n').filter(x=>x.trim()).map(l=>({text:l,options:{breakLine:true,bullet:true}})),{x:.5,y:1.4,w:9,h:c.img?2.4:3.8,fontSize:20,color:col,valign:'top',rtlMode:c.rtl,align:c.rtl?'right':'left'});
   (c.sh||[]).forEach(o=>{const X=o.x/10,Y=o.y*.05625,W=o.w/10,H=o.h*.05625,ty=o.k=='txt'?'rect':o.k=='ell'?'ellipse':o.k=='arr'?'rightArrow':'rect';
    const op={x:X,y:Y,w:W,h:H,fill:o.f?{color:o.f.replace('#','')}:{type:'none'},line:o.f?{color:o.f.replace('#',''),width:0}:{type:'none'}};
    if(o.t){op.color=o.k=='txt'?col:'FFFFFF';op.fontSize=14;op.align='center';op.valign='middle';op.rtlMode=/[\u0600-\u06FF]/.test(o.t)}
    sl.addText(o.t||'',Object.assign(op,{shape:p.ShapeType[ty]}))});
   if(c.img)sl.addImage({data:c.img,x:3.5,y:3.9,w:3,h:1.6,sizing:{type:'contain',w:3,h:1.6}})});
  p.writeFile({fileName:'presentation.pptx'});msg('Saved presentation.pptx')},
 open(){pick('.pptx',async d=>{if(!lib(window.JSZip,'Zip reader'))return;const z=await JSZip.loadAsync(d);
  const names=Object.keys(z.files).filter(n=>/^ppt\/slides\/slide\d+\.xml$/.test(n)).sort((a,b)=>+a.match(/\d+/)-+b.match(/\d+/));const out=[];
  let SW=9144000,SH=5143500;try{const px=new DOMParser().parseFromString(await z.file('ppt/presentation.xml').async('string'),'application/xml');const sz=px.getElementsByTagName('p:sldSz')[0];if(sz){SW=+sz.getAttribute('cx')||SW;SH=+sz.getAttribute('cy')||SH}}catch(e){}
  const KM={rect:'rect',roundRect:'rect',ellipse:'ell',rightArrow:'arr'};
  for(const n of names){const x=new DOMParser().parseFromString(await z.file(n).async('string'),'application/xml');const sh=[],texts=[];
   for(const sp of [...x.getElementsByTagName('p:sp')]){const geo=sp.getElementsByTagName('a:prstGeom')[0],off=sp.getElementsByTagName('a:off')[0],ext=sp.getElementsByTagName('a:ext')[0],spPr=sp.getElementsByTagName('p:spPr')[0];
    const fillEl=spPr&&[...spPr.children].find(c=>c.tagName=='a:solidFill'),clr=fillEl&&fillEl.getElementsByTagName('a:srgbClr')[0];
    const tx=[...sp.getElementsByTagName('a:p')].map(p=>[...p.getElementsByTagName('a:t')].map(t=>t.textContent).join('')).filter(t=>t.trim());
    const k=geo&&KM[geo.getAttribute('prst')];
    if(k&&clr&&off&&ext){sh.push({k,x:+off.getAttribute('x')/SW*100,y:+off.getAttribute('y')/SH*100,w:+ext.getAttribute('cx')/SW*100,h:+ext.getAttribute('cy')/SH*100,f:'#'+clr.getAttribute('val'),t:tx.join(' ')})}
    else texts.push(...tx)}
   const paras=texts;
   out.push({t:paras[0]||'',b:paras.slice(1).join('\n'),bg:'#ffffff',fg:'#000000',rtl:/[\u0600-\u06FF]/.test(paras.join('')),img:null,sh})}
  if(out.length){this.s=out;this.i=0;this.render();msg('Opened '+out.length+' slides (text and basic shapes; images and fonts are not imported)')}else msg('No slides found')})}
};
function esc(s){return String(s).replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]))}
$('sT').addEventListener('input',()=>{P.store();});$('sB').addEventListener('blur',()=>P.render());$('sT').addEventListener('blur',()=>P.render());
