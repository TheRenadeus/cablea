'use strict';
{
const CELL=25,MW=34;
// El plano mide al menos 20 × 14 m y crece para dejar siempre 20 m libres a la derecha y abajo del último punto.
let W=1000,H=700;
function fitSize(){const xs=P.nodes.map(n=>n.x),ys=P.nodes.map(n=>n.y);W=Math.max(1000,Math.ceil((Math.max(0,...xs)+400)/100)*100);H=Math.max(700,Math.ceil((Math.max(0,...ys)+400)/100)*100)}
const H2C='https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js';
const JSPDF='https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
const XLSXJS='https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
const $=s=>document.querySelector(s);
const V=$('#view');
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const uid=()=>Math.random().toString(36).slice(2,10);
const nf=(x,d=2)=>Number(x||0).toLocaleString('es-CL',{minimumFractionDigits:d,maximumFractionDigits:d});
const money=x=>'$'+Math.round(x||0).toLocaleString('es-CL');
const r2=v=>Math.round(v*100)/100;
const today=()=>{const d=new Date();return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')};
const longDate=s=>{if(!s)return'';const[y,m,d]=s.split('-').map(Number);if(!y)return'';return new Date(y,m-1,d).toLocaleDateString('es-CL',{day:'2-digit',month:'long',year:'numeric'})};
const secTxt=s=>nf(s,s%1?(Math.round(s*10)!=s*10?2:1):0);

const GROUPS=['Conductores','Conductores de tablero (estimados)','Tuberías','Protecciones','Tableros y accesorios','Puntos eléctricos','Energía renovable','Red: cableado','Red: conectores y patch cords','Red: coaxial y TV','Red: equipos','Otros'];

/* ---------- módulos de tablero (familia + parámetros) ---------- */
const nfx=x=>String(x).replace('.',',');
const poles=p=>({'1P':1,'1P+N':2,'2P':2,'3P':3,'3P+N':4,'4P':4,'DC':2}[p]||1);
function modW(m){const n=poles(m.p);switch(m.t){
 case'mcb':case'dcb':{const b=m.p=='1P+N'?1:n;return m.a>63?Math.ceil(b*1.5):b}
 case'spd':return m.p=='DC'?3:n;
 case'pil':case'tele':return 1;
 case'con':return(m.p=='4P'?2:1)+(m.a>25?1:0);
 case'rel':return m.tp=='Análogo'?1:2;
 case'gm':case'tom':return 3;
 case'ats':return m.p=='4P'?6:4;
 case'bor':return m.p=='3P+N'?6:4;
 case'fte':return 2;
 default:return n}}
const MI={};
function mkey(m){return[m.t,...Object.keys(FPARAM).map(k=>m[k]??''),m.g?'g':''].join('|')}
function mi(m){const id=mkey(m);if(MI[id])return MI[id];const F=FAM[m.t]||FAM.mcb,d=[];
 if(m.p)d.push(m.p);if(m.c)d.push('Curva '+m.c);if(m.a!=null&&m.a!=='')d.push(nfx(m.a)+' A');if(m.ma)d.push(m.ma+' mA');if(m.cl)d.push('Clase '+m.cl);if(m.tp)d.push(m.t=='spd'?'Tipo '+m.tp:m.tp);if(m.ka)d.push(nfx(m.ka)+' kA');if(m.vdc)d.push(m.vdc+' V DC');
 const k={mcb:(m.c||'')+nfx(m.a),dcb:'DC '+nfx(m.a),rcd:m.a+' A',rcbo:(m.c||'')+nfx(m.a),spd:nfx(m.ka)+' kA',pvp:'PVP',pil:'PIL',sec:'I–0',con:'KM',tele:'TLR',rel:'RELOJ',kwh:'kWh',gm:'GM',fus:nfx(m.a)+' A',dcs:'DC I–0',ats:'R / G',tom:'16 A',bor:'BOR',fte:'FTE'}[m.t]||'';
 const p=m.p||'1P',np=p=='DC'?2:/^[34]/.test(p)?3:1,neu=p!='DC'&&/\+N|^2P|^4P/.test(p)?1:0;
 return MI[id]={n:m.g?'Interruptor automático general':F.n,d:d.join(' · '),k,w:modW(m),v:m.g?'main':F.v,np,neu,ma:m.ma,key:'mod-'+id.replace(/\|/g,'-').replace(/[^\w-]/g,'').slice(0,36)}}
function modClean(m){if(!m||!FAM[m.t])return null;const F=FAM[m.t],o={id:m.id,t:m.t};
 for(const k of Object.keys(FPARAM))if(F[k]){const v=typeof F[k][0]=='number'?+m[k]:m[k];o[k]=F[k].includes(v)?v:F.def[k]}
 if(m.t=='mcb'&&m.g)o.g=1;return o}
const modNew=(t,o={})=>modClean({...FAM[t].def,...o,t});

function blank(name){return{id:uid(),name:name||'Proyecto nuevo',up:Date.now(),esc:.5,baj:1.2,res:10,nodes:[],runs:[],
 panels:[{id:uid(),name:'Tablero 1',per:12,rails:[[{id:uid(),t:'main'}],[]]}],
 racks:[{id:uid(),name:'Rack 1',size:9,items:[]}],
 pr:{},extra:[],lab:[],dsc:0,iva:19,doc:{emp:'',tel:'',mail:'',cli:'',dir:'',fecha:today(),tit:'Presupuesto eléctrico y de red'}}}

function sample(){
 const p=blank('Casa Los Aromos');p.sample=true;
 Object.assign(p.doc,{emp:'Instalaciones Sur',tel:'+56 9 5555 0142',mail:'contacto@ejemplo.cl',cli:'Cliente de ejemplo',dir:'Los Aromos 1450'});
 const N=(t,x,y,l)=>{const n={id:uid(),t,x,y,l};p.nodes.push(n);return n.id};
 const med=N('med',75,100,'Empalme'),tab=N('tab',175,100,'Tablero'),rack=N('rack',275,175,'Rack'),fib=N('fib',75,275,'Fibra');
 const e1=N('enc',475,100,'Living'),e2=N('enc',725,100,'Comedor'),e3=N('enc',450,450,'Dormitorio'),e4=N('enc',800,450,'Cocina');
 const i1=N('int',375,250,''),l1=N('luz',550,250,'Living'),l2=N('luz',825,250,'Comedor'),l3=N('luz',300,600,'Baño');
 const r1=N('rj',700,175,'Escritorio'),r2=N('rj',575,600,'Dormitorio'),r3=N('rj',900,600,'TV');
 const a1=N('ap',625,375,'WiFi 1'),a2=N('ap',350,400,'WiFi 2'),c1=N('cam',925,75,'Acceso');
 const R=(a,b,k,s,o)=>p.runs.push({id:uid(),a,b,k,s:s||0,o:o||'h',c:CABDEF[k],...(k=='e'?{sy:'mono'}:{})});
 R(med,tab,'e',6);R(tab,e1,'e',2.5);R(e1,e2,'e',2.5);R(tab,e3,'e',2.5,'v');R(e3,e4,'e',2.5);
 R(tab,i1,'e',1.5,'v');R(i1,l1,'e',1.5);R(l1,l2,'e',1.5);R(tab,l3,'e',1.5,'v');R(tab,rack,'e',2.5,'v');
 R(rack,r1,'utp');R(rack,r2,'utp',0,'v');R(rack,r3,'utp',0,'v');R(rack,a1,'utp',0,'v');R(rack,a2,'utp',0,'v');R(rack,c1,'utp',0,'v');
 R(fib,rack,'fo');
 const M=(t,o)=>({...modNew(t,o),id:uid()}),K=(t,o)=>mi(modNew(t,o)).key;
 p.panels=[{id:uid(),name:'Tablero 1',per:12,rails:[[M('mcb',{p:'2P',a:25,g:1}),M('pvp'),M('pil'),M('spd')],[M('rcd'),M('mcb'),M('mcb'),M('mcb'),M('rcd'),M('mcb',{a:10}),M('mcb',{a:10})]]}];
 p.racks=[{id:uid(),name:'Rack 1',size:9,items:[{id:uid(),t:'ont',u:1},{id:uid(),t:'pp24',u:2},{id:uid(),t:'org',u:3},{id:uid(),t:'sw24p',u:4},{id:uid(),t:'rtr',u:5},{id:uid(),t:'pdu',u:9}]}];
 p.pr={'cf2.5':420,'cn2.5':420,'ct2.5':420,'cf1.5':290,'cn1.5':290,'ct1.5':290,pvc20:650,pvcd25:780,utp:720,it_pp24:39900,it_sw24p:289000,enc:4900,luz:3900};
 Object.assign(p.pr,{[K('mcb')]:6900,[K('mcb',{a:10})]:6500,[K('rcd')]:24900});
 p.lab=[{id:uid(),n:'Instalación eléctrica y canalización',p:380000},{id:uid(),n:'Cableado estructurado y certificación',p:220000}];
 return p}

/* ---------- state ---------- */
const LK='cablea.v1';
let projects=[],P=null,view='plan',hist=[],fut=[],stTxt='',fsnap=null;
let tool='sel',secPick=0,sel=null,pend=null,drag=null,dragEnd=0,zoom=null,gp={},fam='mcb',fp=null,dgId=null,dgDirty=false;
let pi=0,ri=0,msel=null,ki=0,isel=null;
let tmr=null;
function loadLocal(){try{const j=JSON.parse(localStorage.getItem(LK)||'null');if(j&&Array.isArray(j.p))return j}catch(e){}return null}
function saveLocal(){try{localStorage.setItem(LK,JSON.stringify({p:projects,cur:P.sample?null:P.id,view}));return true}catch(e){return false}}
function syncP(){const i=projects.findIndex(x=>x.id==P.id);if(i>=0)projects[i]=P;else projects.unshift(P)}
function setSt(s){stTxt=s;const el=$('#pname');if(el)el.textContent=P.name+' · '+stTxt}
function touch(){P.up=Date.now();if(P.sample){P.sample=false}save()}
function save(){syncP();setSt('Guardando…');clearTimeout(tmr);tmr=setTimeout(flush,600)}
function flush(){setSt(saveLocal()?'Guardado':'Sin guardar: memoria llena')}
addEventListener('pagehide',()=>{if(tmr){clearTimeout(tmr);saveLocal()}});
document.addEventListener('visibilitychange',()=>{if(document.hidden&&tmr){clearTimeout(tmr);flush()}});
function change(fn,rr=true){hist.push(JSON.stringify(P));if(hist.length>80)hist.shift();fut=[];fn();touch();if(rr)render();else hdr()}
function resetHist(){hist=[];fut=[];sel=null;pend=null;msel=null;isel=null;pi=0;ki=0;ri=0}

/* ---------- geometry ---------- */
const node=id=>P.nodes.find(n=>n.id==id);
const nodeIn=(p,id)=>p.nodes.find(n=>n.id==id);
function route(r,p=P){const a=nodeIn(p,r.a),b=nodeIn(p,r.b);if(!a||!b)return null;const m=r.o=='v'?{x:a.x,y:b.y}:{x:b.x,y:a.y};
 return [a,m,b].map(q=>({x:q.x,y:q.y})).filter((q,i,s)=>!i||q.x!=s[i-1].x||q.y!=s[i-1].y)}
function runLen(r,p=P){const a=nodeIn(p,r.a),b=nodeIn(p,r.b);if(!a||!b)return 0;
 const d=(Math.abs(a.x-b.x)+Math.abs(a.y-b.y))/CELL*(+p.esc||0);return r2((d+2*(+p.baj||0))*(1+(+p.res||0)/100))}
function off(pts,d){const sg=[];for(let i=0;i<pts.length-1;i++){const a=pts[i],b=pts[i+1],L=Math.hypot(b.x-a.x,b.y-a.y)||1;sg.push({a,b,nx:-(b.y-a.y)/L,ny:(b.x-a.x)/L})}
 const o=[];sg.forEach((s,i)=>{if(!i)o.push({x:s.a.x+s.nx*d,y:s.a.y+s.ny*d});const t=sg[i+1];if(t)o.push({x:s.b.x+(s.nx+t.nx)*d,y:s.b.y+(s.ny+t.ny)*d});else o.push({x:s.b.x+s.nx*d,y:s.b.y+s.ny*d})});return o}
const pl=pts=>pts.map(q=>q.x+','+q.y).join(' ');
function midpt(pts){let tot=0;for(let i=1;i<pts.length;i++)tot+=Math.hypot(pts[i].x-pts[i-1].x,pts[i].y-pts[i-1].y);let h=tot/2;
 for(let i=1;i<pts.length;i++){const a=pts[i-1],b=pts[i],L=Math.hypot(b.x-a.x,b.y-a.y);if(h<=L){const t=L?h/L:0;return{x:a.x+(b.x-a.x)*t,y:a.y+(b.y-a.y)*t}}h-=L}return pts[0]}
const DCSET=['pv','cdc','mppt','bat'];
function kind(x,y){const X=NT[x],Y=NT[y];if(!X||!Y)return null;
 if(X.g=='e'&&Y.g=='e')return'e';
 if(X.dist&&Y.g=='e'||Y.dist&&X.g=='e')return'e';
 const cx=t=>t=='tv'||t=='ant';
 if(cx(x)&&(cx(y)||Y.dist)||cx(y)&&X.dist)return x==y?null:'cx';
 if(x=='fib'&&Y.dist||y=='fib'&&X.dist)return'fo';
 if(X.dist&&Y.g=='d'||Y.dist&&X.g=='d')return'utp';
 return null}
// Valores iniciales de un cable nuevo según los puntos que une.
function runDefaults(a,b,k){if(k!='e')return{k,s:0,c:CABDEF[k]};const ts=[a.t,b.t],N=ts.map(t=>NT[t]);
 const dc=ts.every(t=>DCSET.includes(t)||t=='inv')&&ts.some(t=>DCSET.includes(t));
 const r={k,sy:dc?'dc':(N.find(x=>x.sy&&x.sy!='dc')||{}).sy||(ts.includes('med3')?'tri':'mono')};
 if(dc){r.v=Math.max(...N.map(x=>x.dcv||0))||48;r.c=ts.some(t=>t=='pv'||t=='cdc')?'pv':'bat'}else r.c='nya';
 const sc=N.map(x=>x.sec).filter(Boolean);r.s=secPick||(sc.length?Math.max(...sc):2.5);return r}


/* ---------- drawing ---------- */
const EC='#101418',DC='#0b7f8f';
function glyph(t){switch(t){
 case'tab':return`<rect x="-17" y="-13" width="34" height="26" rx="3" fill="#eceee9" stroke="${EC}" stroke-width="2"/><text y="4.5" text-anchor="middle" font-size="12" font-weight="800" fill="${EC}">TE</text>`;
 case'rack':return`<rect x="-14" y="-16" width="28" height="32" rx="3" fill="#22272d" stroke="${DC}" stroke-width="2"/><path d="M-8 -9h16M-8 -3h16M-8 3h16M-8 9h16" stroke="#5fd3e0" stroke-width="2"/>`;
 case'med':return`<rect x="-15" y="-15" width="30" height="30" rx="4" fill="#fff" stroke="${EC}" stroke-width="2"/><circle r="9" fill="none" stroke="${EC}" stroke-width="1.5"/><text y="3" text-anchor="middle" font-size="7.5" font-weight="800" fill="${EC}">kWh</text>`;
 case'fib':return`<circle r="14" fill="#fff4dc" stroke="#e08a00" stroke-width="2"/><text y="4.5" text-anchor="middle" font-size="11" font-weight="800" fill="#9a5c00">FO</text>`;
 case'enc':return`<circle r="13" fill="#fff" stroke="${EC}" stroke-width="2"/><path d="M-4.5 -5v10M4.5 -5v10" stroke="${EC}" stroke-width="2.4" stroke-linecap="round"/>`;
 case'luz':return`<circle r="13" fill="#fffbe6" stroke="${EC}" stroke-width="2"/><path d="M-9 -9L9 9M9 -9L-9 9" stroke="${EC}" stroke-width="2"/>`;
 case'int':return`<circle r="13" fill="#fff" stroke="${EC}" stroke-width="2"/><circle r="3.5" fill="${EC}"/><path d="M2 -2L8 -8l3 3" fill="none" stroke="${EC}" stroke-width="2"/>`;
 case'rj':return`<circle r="13" fill="#e6f7f9" stroke="${DC}" stroke-width="2"/><path d="M-6 -2h12v7h-12zM-3 -5h6v3h-6z" fill="${DC}"/>`;
 case'ap':return`<circle r="13" fill="#e6f7f9" stroke="${DC}" stroke-width="2"/><circle cy="5" r="2.2" fill="${DC}"/><path d="M-5 1a7 7 0 0 1 10 0M-8.5 -2.5a12 12 0 0 1 17 0" fill="none" stroke="${DC}" stroke-width="2" stroke-linecap="round"/>`;
 case'cam':return`<circle r="13" fill="#e6f7f9" stroke="${DC}" stroke-width="2"/><rect x="-8" y="-5" width="11" height="10" rx="2" fill="${DC}"/><path d="M3 -2l6 -3v10l-6 -3z" fill="${DC}"/>`;
 default:{const N=NT[t];if(!N)return'';const rn=N.z=='r',d=N.g=='d',st=rn?'#15803d':d?DC:EC,fi=rn?'#e7f6ec':d?'#e6f7f9':'#fff',ab=N.ab||'?',fs=ab.length>3?7.5:ab.length>2?9:11;
  return`<circle r="13" fill="${fi}" stroke="${st}" stroke-width="2"/><text y="${(fs/2.9).toFixed(1)}" text-anchor="middle" font-size="${fs}" font-weight="800" fill="${st}">${esc(ab)}</text>`}
}return''}
function gridDefs(k){return`<defs><pattern id="g1${k}" width="25" height="25" patternUnits="userSpaceOnUse"><path d="M25 0H0V25" fill="none" stroke="#e6e9e4" stroke-width="1"/></pattern><pattern id="g2${k}" width="100" height="100" patternUnits="userSpaceOnUse"><rect width="100" height="100" fill="url(#g1${k})"/><path d="M100 0H0V100" fill="none" stroke="#d5dad3" stroke-width="1.2"/></pattern></defs><rect class="gbg" width="${W}" height="${H}" fill="#f7f8f6"/><rect class="gbg" width="${W}" height="${H}" fill="url(#g2${k})"/>`}
const SEVC={3:'#c0262d',2:'#e07a00',1:'#c9a000'},SEVN={3:'Crítico',2:'Alto',1:'Medio'};
function planSVG(o={}){let s='';const EL=elec(),DG=diagSev();
 for(const r of P.runs){const pts=route(r);if(!pts||pts.length<2)continue;const S=o.sel==r.id,d=pl(pts);
  s+=`<g data-r="${r.id}" class="run"><polyline points="${d}" fill="none" stroke="transparent" stroke-width="24"/>`;
  if(r.k=='e'){const cs=COND[r.sy]||COND.mono,dc=r.sy=='dc',n=cs.length,gp=n>3?2.4:3;
   s+=`<polyline points="${d}" fill="none" stroke="${S?'#ffd84a':dc?'#f5c2c2':'#f2b880'}" stroke-width="${S?16:13}" stroke-linejoin="round" stroke-linecap="round"/>`+cs.map((c,i)=>`<polyline points="${pl(off(pts,(i-(n-1)/2)*gp))}" fill="none" stroke="${c[3]}" stroke-width="1.6"/>`).join('')}
  else if(r.k=='utp')s+=`<polyline points="${d}" fill="none" stroke="${S?'#ffd84a':'#bfc8d0'}" stroke-width="${S?13:10}" stroke-linejoin="round" stroke-linecap="round"/><polyline points="${d}" fill="none" stroke="#0e9fb3" stroke-width="2.6"/>`;
  else if(r.k=='cx')s+=`<polyline points="${d}" fill="none" stroke="${S?'#ffd84a':'#dcd6ee'}" stroke-width="${S?13:10}" stroke-linejoin="round" stroke-linecap="round"/><polyline points="${d}" fill="none" stroke="#5b4b8a" stroke-width="3"/>`;
  else s+=`<polyline points="${d}" fill="none" stroke="${S?'#ffd84a':'#f6dcae'}" stroke-width="${S?13:10}" stroke-linejoin="round" stroke-linecap="round"/><polyline points="${d}" fill="none" stroke="#e08a00" stroke-width="2.4" stroke-dasharray="7 4"/>`;
  const m=midpt(pts),x=EL.run[r.id],sv=Math.max(DG[r.id]||0,x&&x.I>x.iz?3:0),bc=sv?SEVC[sv]:'#c9ced4';
  s+=`<g transform="translate(${m.x},${m.y})"><rect x="-29" y="-10" width="58" height="20" rx="10" fill="${sv?'#fff4f0':'#fff'}" stroke="${bc}" stroke-width="${sv?2:1}"/><text y="4.2" text-anchor="middle" font-size="11.5" font-weight="700" fill="#101418">${nf(runLen(r),1)} m</text></g></g>`}
 for(const n of P.nodes){const S=o.sel==n.id||o.pend==n.id,sv=DG[n.id];
  s+=`<g data-n="${n.id}" class="nd" transform="translate(${n.x},${n.y})"><circle r="22" fill="${S?'#ffd84a':'transparent'}" opacity="${S?.6:1}"/>${glyph(n.t)}${sv?`<circle cx="13" cy="-13" r="5.5" fill="${SEVC[sv]}" stroke="#fff" stroke-width="1.5"/>`:''}<text y="32" text-anchor="middle" font-size="12.5" font-weight="700" fill="#3a434c" paint-order="stroke" stroke="#f7f8f6" stroke-width="3.5">${esc(n.l||NT[n.t].s)}</text></g>`}
 return s}
function ruler(){return`<g transform="translate(24,${H-22})"><path d="M0 0h100M0 -5v10M100 -5v10" stroke="#5b6570" stroke-width="1.6"/><text x="50" y="-8" text-anchor="middle" font-size="11" fill="#5b6570">${nf(4*P.esc,1)} m</text></g>`}
function planDoc(){if(!P.nodes.length)return'<p style="padding:20px">Sin puntos dibujados.</p>';fitSize();
 const xs=P.nodes.map(n=>n.x),ys=P.nodes.map(n=>n.y);const x0=Math.max(0,Math.min(...xs)-60),y0=Math.max(0,Math.min(...ys)-50),x1=Math.min(W,Math.max(...xs)+60),y1=Math.min(H,Math.max(...ys)+60);
 return`<svg viewBox="${x0} ${y0} ${x1-x0} ${y1-y0}" width="100%" style="display:block;max-height:540px" font-family="Manrope,Arial,sans-serif">${gridDefs('d')}${planSVG({})}</svg>`}

function modSVG(m,M,x,y,S){const w=M.w*MW-2,h=112,cx=x+1+w/2;
 let s=`<g data-m="${m.id}" class="mod"><rect x="${x+1}" y="${y}" width="${w}" height="${h}" rx="3" fill="#f7f7f4" stroke="${S?'#e0a800':'#8f969c'}" stroke-width="${S?3.5:1.2}"/>`;
 for(let p=0;p<M.w;p++){const tx=x+p*MW+MW/2;for(const ty of[y+12,y+h-12])s+=`<circle cx="${tx}" cy="${ty}" r="5.5" fill="#dfe2e5" stroke="#7c848b"/><path d="M${tx-3.5} ${ty}h7" stroke="#59616a" stroke-width="1.4"/>`}
 s+=`<text x="${cx}" y="${y+34}" text-anchor="middle" font-size="9.5" font-weight="800" fill="#2b3036">${M.k}</text>`;
 const hw=M.w>1?26:14;
 if(M.v=='mcb'||M.v=='main'||M.v=='rcd'){s+=`<rect x="${cx-hw/2-3}" y="${y+42}" width="${hw+6}" height="40" rx="3" fill="#e9ebed" stroke="#b9bfc5"/><rect x="${cx-hw/2}" y="${y+45}" width="${hw}" height="19" rx="2" fill="${M.v=='mcb'?'#1c1f23':'#1d5fd1'}"/>`;
  if(M.v=='rcd')s+=`<circle cx="${cx}" cy="${y+73}" r="4.5" fill="#ffd84a" stroke="#9a7b00"/><text x="${cx}" y="${y+92}" text-anchor="middle" font-size="7.5" font-weight="700" fill="#2b3036">${M.ma||30} mA</text>`}
 else if(M.v=='pvp')s+=`<rect x="${cx-25}" y="${y+42}" width="50" height="17" rx="2" fill="#1c1f23"/><text x="${cx}" y="${y+54.5}" text-anchor="middle" font-size="10" font-family="monospace" fill="#ff4d3d">230V</text><rect x="${cx-25}" y="${y+62}" width="50" height="17" rx="2" fill="#1c1f23"/><text x="${cx}" y="${y+74.5}" text-anchor="middle" font-size="10" font-family="monospace" fill="#ff4d3d">12.4A</text>`;
 else if(M.v=='spd')s+=`<rect x="${cx-17}" y="${y+44}" width="34" height="36" rx="3" fill="#dfe3e6" stroke="#9aa1a8"/><rect x="${cx-8}" y="${y+52}" width="16" height="10" fill="#35b85a"/><text x="${cx}" y="${y+75}" text-anchor="middle" font-size="8" font-weight="800" fill="#2b3036">SPD</text>`;
 else if(M.v=='pil')s+=`<circle cx="${cx}" cy="${y+60}" r="9" fill="#ff3b30" stroke="#a51d16" stroke-width="1.5"/><circle cx="${cx-3}" cy="${y+57}" r="2.5" fill="#ffb3ad"/>`;
 else if(M.v=='iso')s+=`<rect x="${cx-hw/2-3}" y="${y+42}" width="${hw+6}" height="40" rx="3" fill="#e9ebed" stroke="#b9bfc5"/><rect x="${cx-hw/2}" y="${y+45}" width="${hw}" height="19" rx="2" fill="#c62828"/>`;
 else if(M.v=='con')s+=`<rect x="${cx-hw/2-2}" y="${y+44}" width="${hw+4}" height="30" rx="3" fill="#dfe3e6" stroke="#9aa1a8"/><rect x="${cx-5}" y="${y+50}" width="10" height="10" fill="#1c1f23"/><text x="${cx}" y="${y+88}" text-anchor="middle" font-size="7" font-weight="700" fill="#2b3036">A1 A2</text>`;
 else if(M.v=='rel')s+=`<circle cx="${cx}" cy="${y+62}" r="${Math.min(16,w/2-3)}" fill="#fff" stroke="#59616a" stroke-width="1.5"/><path d="M${cx} ${y+62}v-9M${cx} ${y+62}h6" stroke="#1c1f23" stroke-width="1.6"/>`;
 else if(M.v=='med'){const lw=Math.min(50,w-6);s+=`<rect x="${cx-lw/2}" y="${y+46}" width="${lw}" height="16" rx="2" fill="#1c2a1c"/><text x="${cx}" y="${y+58}" text-anchor="middle" font-size="${lw<40?7:9}" font-family="monospace" fill="#7dff9a">0000.0</text>`}
 else if(M.v=='gm')s+=`<circle cx="${cx}" cy="${y+62}" r="13" fill="#2b3036"/><path d="M${cx-9} ${y+62}h18" stroke="#ffd84a" stroke-width="3" stroke-linecap="round"/>`;
 else if(M.v=='fus')for(let p=0;p<M.w;p++){const fx=x+p*MW+MW/2;s+=`<rect x="${fx-8}" y="${y+42}" width="16" height="44" rx="3" fill="#d9dde1" stroke="#9aa1a8"/><rect x="${fx-4}" y="${y+50}" width="8" height="26" rx="2" fill="#f2f2ee" stroke="#b9bfc5"/>`}
 else if(M.v=='tom')s+=`<circle cx="${cx}" cy="${y+62}" r="15" fill="#fff" stroke="#9aa1a8"/><circle cx="${cx-5}" cy="${y+62}" r="2.4" fill="#2b3036"/><circle cx="${cx+5}" cy="${y+62}" r="2.4" fill="#2b3036"/>`;
 else if(M.v=='bor')for(let i=0;i<M.w*2;i++)s+=`<rect x="${x+4+i*(w-6)/(M.w*2)}" y="${y+50}" width="${(w-6)/(M.w*2)-2}" height="20" rx="1" fill="${i%2?'#1d4ed8':'#8b5a2b'}"/>`;
 return s+'</g>'}
function panelSVG(pn,ms,big){const pad=58,RH=176,iw=pn.per*MW,w=iw+pad*2+30,h=pn.rails.length*RH+50;
 let s=`<svg viewBox="0 0 ${w} ${h}" width="${w}" style="max-width:${w}px${big?`;min-width:${Math.round(w*.9)}px`:''}" font-family="Manrope,Arial,sans-serif"><rect x="2" y="2" width="${w-4}" height="${h-4}" rx="10" fill="#c3c8cd" stroke="#868e96" stroke-width="2"/><rect x="16" y="16" width="${w-32}" height="${h-32}" rx="6" fill="#e4e7ea" stroke="#aab1b8"/>`;
 for(const[x,y]of[[9,9],[w-9,9],[9,h-9],[w-9,h-9]])s+=`<circle cx="${x}" cy="${y}" r="4" fill="#8e969e"/>`;
 const gx=pad+iw+18;s+=`<rect x="${gx}" y="40" width="12" height="${h-80}" rx="2" fill="#2f9e55"/>`;for(let y=56;y<h-46;y+=22)s+=`<circle cx="${gx+6}" cy="${y}" r="3.2" fill="#e8c547" stroke="#8a6d0f" stroke-width=".8"/>`;
 pn.rails.forEach((rail,i)=>{const y0=26+i*RH,my=y0+36,u=rail.reduce((a,m)=>a+mi(m).w,0);
  s+=`<rect x="${pad-16}" y="${my+47}" width="${iw+32}" height="18" fill="#b3b9bf" stroke="#8d949b"/><text x="${pad-16}" y="${y0+6}" font-size="10" font-weight="700" fill="#6b737b">Riel ${i+1}</text>`;
  if(u)s+=`<path d="M${pad+MW/2} ${y0+14}H${pad+u*MW-MW/2}" stroke="#d62828" stroke-width="3" stroke-linecap="round"/><path d="M${pad+MW/2} ${y0+22}H${pad+u*MW-MW/2}" stroke="#1d4ed8" stroke-width="3" stroke-linecap="round"/><path d="M${pad+u*MW} ${my+100}H${gx}" stroke="#16a34a" stroke-width="2.2"/>`;
  let x=pad;for(const m of rail){const M=mi(m);
   for(let p=0;p<M.w;p++){const cx=x+p*MW+MW/2,isN=M.neu&&M.w>1&&p==M.w-1;s+=`<path d="M${cx} ${isN?y0+22:y0+14}V${my+14}" stroke="${isN?'#1d4ed8':'#d62828'}" stroke-width="2.4"/>`}
   if(M.v=='mcb')s+=`<path d="M${x+MW/2} ${my+100}v26" stroke="#d62828" stroke-width="2.4"/>`;
   s+=modSVG(m,M,x,my,ms==m.id);x+=M.w*MW}});
 return s+'</svg>'}

function itemSVG(I,x,y,w,h){const face={pp:'#2e343b',sw:'#1d2126',rtr:'#25303b',ont:'#d5dade',odf:'#d5dade',org:'#17191c',pdu:'#17191c',nvr:'#23272c',shelf:'#5a6169',ups:'#17191c',gen:'#23272c',blank:'#1b1e22',fan:'#1b1e22'}[I.v];
 const lt=I.v=='ont'||I.v=='odf',tc=lt?'#2b3036':'#c9d1d9',ix=x+18,iw=w-36,cy=y+h/2;
 let s=`<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="2" fill="${face}" stroke="#000" stroke-opacity=".45"/><circle cx="${x+7}" cy="${cy}" r="2.3" fill="#9aa1a8"/><circle cx="${x+w-7}" cy="${cy}" r="2.3" fill="#9aa1a8"/>`;
 const T=(t,c)=>`<text x="${ix}" y="${cy+3}" font-size="7.5" font-weight="800" fill="${c||tc}">${t}</text>`;
 const ports=(n,x0,x1,c,led)=>{let o='';const rows=n>12?Math.ceil(n/12)>2&&h<30?2:Math.min(2,Math.ceil(n/12)):1,per=Math.ceil(n/rows),st=(x1-x0)/per;
  for(let r=0;r<rows;r++)for(let i=0;i<per&&r*per+i<n;i++){const px=x0+i*st+(i>=per/2&&per>8?3:0),py=rows==1?cy-3.5:y+4+r*(h/2-1);o+=`<rect x="${px}" y="${py}" width="${Math.min(7,st-1.5)}" height="${rows==1?7:Math.min(7,h/2-6)}" fill="${c||'#0b0d0f'}" stroke="#6b737b" stroke-width=".6"/>`;if(led)o+=`<circle cx="${px+2}" cy="${py-1.4}" r=".9" fill="#3ddc6a"/>`}return o};
 switch(I.v){
  case'pp':s+=T(I.lb||'Cat6')+ports(I.ports,ix+30,ix+iw,null,0);break;
  case'sw':s+=T(I.lb||(I.poe?'PoE+':'GbE'),I.poe?'#ff9f1c':tc)+ports(I.sw||8,ix+34,ix+iw-24,null,1)+`<circle cx="${ix+iw-10}" cy="${cy}" r="2.4" fill="#3ddc6a"/>`;break;
  case'rtr':s+=T(I.lb||'Router')+ports(5,ix+iw-80,ix+iw-20,null,1)+`<rect x="${ix+iw-82}" y="${cy-3.5}" width="7" height="7" fill="#e8c547"/>`;break;
  case'ont':s+=T('ONT')+`<rect x="${ix+40}" y="${cy-4}" width="9" height="8" fill="#2fbf71"/><rect x="${ix+54}" y="${cy-4}" width="9" height="8" fill="#2fbf71"/>`+[0,1,2,3].map(i=>`<circle cx="${ix+iw-50+i*10}" cy="${cy}" r="2" fill="${i==3?'#ff4d3d':'#3ddc6a'}"/>`).join('');break;
  case'odf':s+=T(I.lb||'ODF')+Array.from({length:8},(_,i)=>`<rect x="${ix+40+i*14}" y="${cy-4}" width="9" height="8" fill="${i%2?'#2f80ed':'#2fbf71'}"/>`).join('');break;
  case'org':s+=Array.from({length:5},(_,i)=>`<rect x="${ix+10+i*(iw-30)/4}" y="${y+4}" width="14" height="${h-8}" rx="3" fill="none" stroke="#454c54" stroke-width="2"/>`).join('');break;
  case'pdu':s+=T(I.lb||'PDU')+Array.from({length:8},(_,i)=>`<rect x="${ix+34+i*((iw-60)/8)}" y="${cy-5}" width="14" height="10" rx="2" fill="#2a2f35" stroke="#59616a"/>`).join('')+`<rect x="${ix+iw-16}" y="${cy-5}" width="10" height="10" rx="1" fill="#d62828"/>`;break;
  case'nvr':s+=T(I.lb||'NVR')+[0,1,2].map(i=>`<circle cx="${ix+iw-40+i*10}" cy="${cy}" r="2" fill="#4da3ff"/>`).join('');break;
  case'shelf':s+=`<path d="M${ix} ${y+h-5}H${ix+iw}" stroke="#8d949b" stroke-width="2"/>`;break;
  case'ups':s+=T(I.lb||'UPS')+`<rect x="${ix+iw-90}" y="${cy-9}" width="46" height="18" rx="2" fill="#7fd0ff"/><circle cx="${ix+iw-28}" cy="${cy}" r="5" fill="#2a2f35" stroke="#59616a"/><circle cx="${ix+iw-12}" cy="${cy}" r="3" fill="#3ddc6a"/>`;break;
  case'gen':s+=T(I.lb||'')+[0,1,2].map(i=>`<circle cx="${ix+iw-40+i*10}" cy="${cy}" r="2" fill="#3ddc6a"/>`).join('');break;
  case'blank':if(I.lb)s+=T(I.lb);break;
  case'fan':s+=[0,1,2,3].map(i=>`<circle cx="${ix+40+i*(iw-60)/3}" cy="${cy}" r="${Math.min(9,h/2-3)}" fill="#2a2f35" stroke="#59616a"/>`).join('');break}
 return s}
function rackSVG(rk,S,big){const U=26,top=28,w=380,h=rk.size*U+top*2,x=58,iw=w-116;
 let s=`<svg viewBox="0 0 ${w} ${h}" width="${w}" style="max-width:${w}px${big?`;min-width:${Math.round(w*.84)}px`:''}" font-family="Manrope,Arial,sans-serif"><rect x="8" y="2" width="${w-16}" height="${h-4}" rx="10" fill="#2b3037"/><rect x="26" y="${top-8}" width="${w-52}" height="${rk.size*U+16}" rx="4" fill="#121518"/>`;
 for(const rx of[38,w-52]){s+=`<rect x="${rx}" y="${top-4}" width="14" height="${rk.size*U+8}" fill="#4b525a"/>`;for(let i=0;i<rk.size;i++)for(const k of[6,13,20])s+=`<rect x="${rx+4}" y="${top+i*U+k-2}" width="6" height="4" fill="#1a1d21"/>`}
 for(let i=0;i<rk.size;i++)s+=`<text x="18" y="${top+i*U+17}" font-size="9" fill="#9aa3ab" text-anchor="middle">${rk.size-i}</text>`;
 for(const it of rk.items){const I=RKI[it.t],y=top+(it.u-1)*U+1,ih=I.h*U-2;
  s+=`<g data-it="${it.id}" class="rit">${itemSVG(I,x-16,y,iw+32,ih)}${S==it.id?`<rect x="${x-18}" y="${y-2}" width="${iw+36}" height="${ih+4}" rx="3" fill="none" stroke="#ffd84a" stroke-width="3.5"/>`:''}</g>`}
 return s+'</svg>'}

/* ---------- cálculo eléctrico: carga, corriente y caída de tensión ---------- */
const MAXN=['inv','bat'];
const nodeW=n=>n.w!=null?+n.w:(NT[n.t]?.w||0);
function runCalc(r,W,p=P){const sy=SYS[r.sy]||SYS.mono,C=CE[r.c]||CE.nya,s=+r.s||2.5,L=runLen(r,p),V=sy.ac?sy.v:(+r.v||48);
 const I=!W||!V?0:sy.ph==3?W/(Math.sqrt(3)*V*PF):sy.ac?W/(V*PF):W/V;
 const iz=(IZ[s]||0)*(sy.ph==3?.87:1)*(C.t>=90?1.1:1)*(C.al?.78:1);
 const dvp=V?(sy.ph==3?Math.sqrt(3):2)*L*I*(C.al?RHO_AL:RHO_CU)/s/V*100:0;
 return{W,I,iz,dvp,V}}
// Recorre los circuitos desde el empalme o el tablero y suma la potencia de todo lo que cuelga de cada tramo.
function elec(p=P){const E=p.runs.filter(r=>r.k=='e'),adj={};for(const r of E){(adj[r.a]=adj[r.a]||[]).push(r);(adj[r.b]=adj[r.b]||[]).push(r)}
 const dist={},par={},order=[];
 const bfs=st=>{const q=[st];dist[st]=0;while(q.length){const id=q.shift();order.push(id);for(const r of adj[id]||[]){const o=r.a==id?r.b:r.a;if(dist[o]==null){dist[o]=dist[id]+1;par[o]=r;q.push(o)}}}};
 const pri=n=>['med','med3','gen'].includes(n.t)?0:n.t=='tab'?1:2;
 for(const n of p.nodes.filter(n=>adj[n.id]).sort((a,b)=>pri(a)-pri(b)))if(dist[n.id]==null)bfs(n.id);
 const load={},kids={};for(const n of p.nodes)load[n.id]=nodeW(n);
 for(const id of order){const r=par[id];if(r){const up=r.a==id?r.b:r.a;(kids[up]=kids[up]||[]).push(id)}}
 for(const id of order.slice().reverse()){const ch=kids[id];if(!ch)continue;const cl=ch.map(c=>load[c]);load[id]=MAXN.includes(nodeIn(p,id)?.t)?Math.max(load[id],...cl):load[id]+cl.reduce((a,b)=>a+b,0)}
 const run={},vd={};
 for(const id of order){const r=par[id];if(!r)continue;const up=r.a==id?r.b:r.a,x=run[r.id]=runCalc(r,load[id],p),pu=par[up];vd[id]=(pu&&pu.sy==r.sy?vd[up]||0:0)+x.dvp}
 for(const r of E)if(!run[r.id])run[r.id]=runCalc(r,Math.min(load[r.a]||0,load[r.b]||0),p);
 return{run,vd,load}}

/* ---------- materials, totals, checks ---------- */
function mats(p=P){const L=[];const add=(k,g,n,d,q,u,c)=>{if(!q)return;const x=L.find(i=>i.k==k);if(x)x.q+=q;else L.push({k,g,n,d,q,u,c})};
 const T=id=>nodeIn(p,id)?.t,far=r=>NT[T(r.a)]?.dist?T(r.b):T(r.a);
 const duct=(s,n)=>s<=2.5&&n<=3?20:s<=6&&n<=3||s<=4&&n<=5||s<=2.5?25:s<=10?32:s<=25?40:s<=50?50:63;
 for(const r of p.runs){const len=runLen(r,p);if(!len)continue;
  if(r.k=='e'){const ck=CE[r.c]?r.c:'nya',C=CE[ck],sy=SYS[r.sy]?r.sy:'mono',cs=COND[sy],s=+r.s||2.5;
   if(C.uni)for(const[ro,nm,col,hex]of cs){const ss=ro=='t'?tierraDe(s):s,old=ck=='nya'&&{f:'cf',n:'cn',t:'ct'}[ro];
    add(old?old+ss:`${ck}-${ro}-${ss}`,'Conductores',`${nm} ${secTxt(ss)} mm²`,`${C.n} · ${col}`,len,'m',hex)}
   else add(`${ck}${cs.length}x${s}`,'Conductores',`Cable ${C.n} ${cs.length}×${secTxt(s)} mm²`,SYS[sy].n,len,'m','#59616a');
   const d=duct(s,cs.length);add('pvc'+d,'Tuberías','Tubería PVC Ø'+d+' mm',sy=='dc'?'Corriente continua':'Energía',len,'m')}
  else if(r.k=='utp'){const ck=CU[r.c]?r.c:'c6',C=CU[ck],N=NT[far(r)]||{},pt=N.pt||1,cat=C.cat,cc=cat=='Cat6'?'':'-'+cat;
   add(ck=='c6'?'utp':'utp-'+ck,'Red: cableado','Cable '+C.n,C.d,len*pt,'m','#0e9fb3');add('pvcd25','Tuberías','Tubería PVC Ø25 mm','Datos, separada de energía',len,'m');
   add('pc05'+cc,'Red: conectores y patch cords',`Patch cord ${cat} 0,5 m`,'Lado rack',pt,'ud.');
   if(N.dist){}else if(N.pt){add('jack'+cc,'Red: conectores y patch cords',`Jack keystone ${cat}`,'',pt,'ud.');add('tapa'+(pt>1?pt:''),'Red: conectores y patch cords',`Caja y tapa RJ45 ${pt} puerto${pt>1?'s':''}`,'',1,'ud.');add('pc2'+cc,'Red: conectores y patch cords',`Patch cord ${cat} 2 m`,'Lado usuario',pt,'ud.')}
   else add('rj45'+cc,'Red: conectores y patch cords',`Conector RJ45 ${cat}`,'',1,'ud.')}
  else if(r.k=='fo'){const ck=CF[r.c]?r.c:'drop1',C=CF[ck];
   add(ck=='drop1'?'fo':'fo-'+ck,'Red: cableado',C.n,C.d,len,'m','#e08a00');add('pvcd25','Tuberías','Tubería PVC Ø25 mm','Datos, separada de energía',len,'m');
   if(C.h==1)add('sc','Red: conectores y patch cords','Conector rápido SC/APC','',2,'ud.');
   else{add('pig-'+C.con.replace('/',''),'Red: conectores y patch cords','Pigtail '+C.con,'Uno por hilo en cada extremo',2*C.h,'ud.');add('fusion','Red: conectores y patch cords','Empalme por fusión','',2*C.h,'ud.')}}
  else if(r.k=='cx'){const ck=CX[r.c]?r.c:'rg6',C=CX[ck];add('cx-'+ck,'Red: coaxial y TV','Cable '+C.n,C.d,len,'m','#5b4b8a');add('conF','Red: coaxial y TV','Conector F de compresión','',2,'ud.');add('pvcd20','Tuberías','Tubería PVC Ø20 mm','Señal de TV',len,'m')}}
 for(const n of p.nodes){const N=NT[n.t];if(!N)continue;
  const g=N.z=='r'?'Energía renovable':N.g=='e'?'Puntos eléctricos':['ant','tv'].includes(n.t)?'Red: coaxial y TV':'Red: equipos';
  if(N.m)add(n.t,g,N.m,'',1,'ud.');if(N.dev)add('dev_'+n.t,'Red: equipos',N.dev,'',1,'ud.')}
 for(const pn of p.panels){let ph=0,ne=0;for(const m of pn.rails.flat()){const M=mi(m);add(M.key,'Protecciones',M.n,M.d,1,'ud.');ph+=M.np;ne+=M.neu}
  add('tcf','Conductores de tablero (estimados)','Fase 2,5 mm²','Café',r2(ph*.3),'m','#8b5a2b');add('tcn','Conductores de tablero (estimados)','Neutro 2,5 mm²','Azul',r2(ne*.3),'m','#1d4ed8');add('tct','Conductores de tablero (estimados)','Tierra 2,5 mm²','Verde/amarillo',.6,'m','#16a34a');
  add('caja'+pn.rails.length+'x'+pn.per,'Tableros y accesorios','Tablero eléctrico '+pn.rails.length+'×'+pn.per+' módulos','',1,'ud.');add('bdist','Tableros y accesorios','Barra de distribución','',1,'ud.');add('btierra','Tableros y accesorios','Barra de tierra 9 polos','',1,'ud.')}
 if(p.panels.length&&!p.nodes.some(n=>n.t=='pat'))add('jab','Tableros y accesorios','Jabalina de puesta a tierra','',1,'ud.');
 for(const rk of p.racks){add('rk'+rk.size,'Red: equipos',(rk.size<=22?'Rack mural ':'Rack de piso ')+rk.size+'U','19 pulgadas',1,'ud.');for(const it of rk.items)add('it_'+it.t,'Red: equipos',RKI[it.t].n,'',1,'ud.');if(rk.items.length)add('torn','Red: equipos','Tornillos y tuercas jaula','Pack de 20',1,'ud.')}
 for(const x of L)x.q=r2(x.q);
 for(const x of L.filter(x=>x.k=='utp'||x.k.startsWith('utp-'))){const c=Math.ceil(x.q/305);x.d=(x.d?x.d+' · ':'')+'≈ '+c+(c>1?' cajas':' caja')+' de 305 m'}
 for(const x of p.extra)L.push({k:'x_'+x.id,g:'Otros',n:x.n||'Material',d:'',q:+x.q||0,u:x.u||'ud.',ex:x});
 return L.sort((a,b)=>GROUPS.indexOf(a.g)-GROUPS.indexOf(b.g))}
const priceOf=(l,p=P)=>l.ex?(+l.ex.p||0):(+p.pr[l.k]||0);
const qty=l=>nf(l.q,l.u=='m'?2:(l.q%1?2:0))+' '+l.u;
function totals(p=P){const L=mats(p);let m=0,miss=0;for(const l of L){const pr=priceOf(l,p);if(pr>0)m+=pr*l.q;else miss++}
 const lab=p.lab.reduce((a,x)=>a+(+x.p||0),0),sub=m+lab,d=sub*(+p.dsc||0)/100,net=sub-d,iva=net*(+p.iva||0)/100;return{L,m,lab,d,net,iva,tot:net+iva,miss}}
function checks(p=P){const o=[],A=(l,t)=>o.push({l,t});
 const items=p.racks.flatMap(r=>r.items.map(i=>RKI[i.t]));
 const pp=items.reduce((a,I)=>a+(I.ports||0),0),sw=items.reduce((a,I)=>a+(I.sw||0),0),pb=items.reduce((a,I)=>a+(I.pb||0),0),plv=Math.max(0,...items.map(I=>I.lv||0));
 const T=id=>nodeIn(p,id)?.t,far=r=>NT[T(r.a)]?.dist?T(r.b):T(r.a);
 const utp=p.runs.filter(r=>r.k=='utp'),n=utp.reduce((a,r)=>a+(NT[far(r)]?.pt||1),0);
 const pd=utp.map(r=>NT[far(r)]).filter(N=>N&&N.poe),pw=pd.reduce((a,N)=>a+N.poe,0),need=Math.max(0,...pd.map(N=>N.lv||1));
 if(n>pp)A('err',`Hay ${n} puertos de red y ${pp?'el patch panel tiene '+pp:'ningún patch panel en el rack'}.`);
 if(n&&n+1>sw)A('err',`Los switches suman ${sw} puertos y se necesitan ${n+1}: ${n} puntos más el enlace al router.`);
 if(pd.length&&!items.some(I=>I.poe))A('err',`Hay ${pd.length} equipos PoE y ningún switch PoE.`);
 else if(pd.length){if(pw>pb)A('err',`Los equipos PoE consumen ≈${pw} W y los switches entregan ${pb} W.`);if(need>plv)A('err',need==3?'Hay equipos PoE++ (como cámaras PTZ) y ningún switch 802.3bt.':'Hay equipos PoE+ y el switch solo entrega PoE básico.')}
 if(n&&!items.some(I=>I.rtr))A('warn','Hay puntos de red y el rack no tiene router.');
 if(p.nodes.some(x=>x.t=='fib')&&!items.some(I=>I.v=='ont'||I.v=='odf'))A('warn','Llega fibra y el rack no tiene ONT ni bandeja de fibra.');
 if(p.nodes.some(x=>['cam','camb','ptz'].includes(x.t))&&!items.some(I=>I.v=='nvr'))A('warn','Hay cámaras y el rack no tiene grabador.');
 for(const rk of p.racks)if(rk.items.length&&!rk.items.some(i=>RKI[i.t].pdu))A('warn',`${rk.name}: sin regleta PDU para alimentar los equipos.`);
 for(const x of p.nodes.filter(x=>NT[x.t].dist))if(!p.runs.some(r=>r.k=='e'&&(r.a==x.id||r.b==x.id)))A('warn',`${x.l||NT[x.t].s}: no tiene circuito eléctrico desde el tablero.`);
 for(const r of p.runs){const L=runLen(r,p);
  if(r.k=='utp'){const C=CU[r.c]||CU.c6;if(L>C.max)A('err',`Un tramo ${C.n} mide ${nf(L,1)} m: no debe pasar de ${C.max} m.`)}
  else if(r.k=='fo'){const C=CF[r.c]||CF.drop1;if(C.max&&L>C.max)A('err',`Un tramo de ${C.n} mide ${nf(L,1)} m: supera los ${C.max} m.`)}
  else if(r.k=='cx'){const C=CX[r.c]||CX.rg6;if(L>C.max)A('warn',`Un tramo ${C.n} mide ${nf(L,1)} m: la señal se debilita sobre ${C.max} m.`)}}
 const EL=elec(p);let over=0,d3=0,d5=0;
 for(const r of p.runs){const x=EL.run[r.id];if(x&&x.I>x.iz)over++}
 for(const v of Object.values(EL.vd)){if(v>5)d5++;else if(v>3)d3++}
 if(over)A('err',`${over} tramo${over>1?'s llevan':' lleva'} más corriente de la que soporta su cable: aumenta la sección.`);
 if(d5)A('err',`${d5} punto${d5>1?'s tienen':' tiene'} más de 5 % de caída de tensión.`);
 if(d3)A('warn',`${d3} punto${d3>1?'s tienen':' tiene'} entre 3 % y 5 % de caída de tensión.`);
 const thin=p.runs.filter(r=>r.k=='e'&&r.s<2.5&&[r.a,r.b].some(id=>/^enc/.test(T(id)||''))).length;
 if(thin)A('warn',`${thin} tramo${thin>1?'s':''} de enchufes con menos de 2,5 mm².`);
 if(p.runs.some(r=>r.k=='e'&&CE[r.c]?.al))A('warn','Hay conductores de aluminio: revisa las uniones y considera cambiarlos por cobre.');
 for(const pn of p.panels){const M=pn.rails.flat().map(mi);
  if(!M.some(x=>x.v=='rcd'))A('err',`${pn.name}: sin protección diferencial de 30 mA.`);
  else if(!M.some(x=>x.v=='rcd'&&(x.ma||30)<=30))A('err',`${pn.name}: los diferenciales son de más de 30 mA y no protegen a las personas.`)}
 const outs=p.runs.filter(r=>r.k=='e'&&[r.a,r.b].some(id=>T(id)=='tab')&&![r.a,r.b].some(id=>['med','med3','gen'].includes(T(id)))).length;
 const prot=p.panels.flatMap(pn=>pn.rails.flat()).filter(m=>['mcb','rcbo','dcb'].includes(m.t)&&!m.g).length;
 if(outs>prot)A('warn',`Salen ${outs} circuitos del tablero y hay ${prot} automáticos.`);
 const mods=p.panels.flatMap(pn=>pn.rails.flat());
 if(p.runs.some(r=>r.k=='e'&&r.sy=='dc')&&!mods.some(m=>['dcb','dcs'].includes(m.t)||m.t=='fus'&&m.tp=='gPV'))A('warn','Hay circuitos de corriente continua y ningún tablero tiene protección DC (seccionador, automático DC o fusible gPV).');
 if(p.nodes.some(x=>x.t=='pv')){if(!mods.some(m=>m.t=='spd'&&m.p=='DC'))A('warn','Instalación solar sin supresor de transientes DC.');if(!p.nodes.some(x=>x.t=='medb'))A('warn','Para inyectar energía solar a la red se necesita medidor bidireccional (net billing).')}
 if(!o.length)A('ok','Sin observaciones: puertos, PoE, protecciones, corrientes y largos están en orden.');
 return o}

/* ---------- diagnóstico de instalaciones existentes ---------- */
function diag(p=P){const F=[],EL=elec(p),T=id=>nodeIn(p,id);
 const lbl=n=>(n.l?n.l+' · ':'')+NT[n.t].s,rl=r=>{const a=T(r.a),b=T(r.b);return KIND[r.k]+': '+(a?lbl(a):'?')+' → '+(b?lbl(b):'?')};
 const add=(s,ref,el,pr,f,x)=>F.push({s,ref,el,pr,f,x:x||''});
 const fromDg=(d,ref,el,isP)=>{if(!d)return;const m=d.m||{};
  for(const k of d.sy||[]){const Y=DSY[k];if(Y)add(Y.s,ref,el,Y.n,Y.f,Y.x)}
  if(d.st=='mal')add(2,ref,el,'Marcado en mal estado','Reemplazar o reparar antes de seguir usándolo.','');
  if(m.riso!=null){if(m.riso<.5)add(3,ref,el,`Aislación de ${nf(m.riso,2)} MΩ (mínimo 0,5 MΩ)`,'Hay fuga entre conductores o a tierra: ubicar el tramo dañado y reemplazarlo.','Tramo de cable nuevo');else if(m.riso<1)add(2,ref,el,`Aislación baja: ${nf(m.riso,2)} MΩ`,'La aislación se está degradando: programar el recableado.','')}
  if(m.rpt!=null){if(m.rpt>80)add(3,ref,el,`Puesta a tierra de ${nf(m.rpt,0)} Ω`,'Tierra deficiente: mejorarla con más barras o mejorador de suelo.','Barra Copperweld y mejorador de suelo');else if(m.rpt>25)add(1,ref,el,`Puesta a tierra de ${nf(m.rpt,0)} Ω (recomendado 25 Ω o menos)`,'Mejorar la puesta a tierra.','')}
  if(m.trcd!=null&&m.trcd>300)add(3,ref,el,`El diferencial dispara en ${nf(m.trcd,0)} ms (máximo 300 ms)`,'Reemplazar el interruptor diferencial.','Interruptor diferencial 30 mA');
  if(m.vm!=null){if(m.vm<5)add(2,ref,el,'Sin tensión','Revisar la continuidad del circuito.','');else if(m.vm<300&&Math.abs(m.vm-220)>22)add(2,ref,el,`Tensión de ${nf(m.vm,0)} V (fuera de 220 V ± 10 %)`,'Revisar conexiones, neutro y caída de tensión.','')}
  if(m.tc!=null){if(m.tc>80)add(3,ref,el,`Temperatura de ${nf(m.tc,0)} °C`,'Punto caliente: reapretar o reemplazar de inmediato.','Reemplazo de pieza dañada');else if(m.tc>60)add(2,ref,el,`Temperatura de ${nf(m.tc,0)} °C`,'Revisar el apriete de bornes y la carga.','')}
  if(d.age>=30)add(2,ref,el,`${d.age} años de antigüedad`,isP?'Renovar el tablero y sus protecciones.':'A esa edad la aislación suele estar degradada: programar su reemplazo.','');
  else if(d.age>=20)add(1,ref,el,`${d.age} años de antigüedad`,'Revisar más seguido y planificar su reemplazo.','')};
 for(const n of p.nodes)fromDg(n.dg,{k:'n',id:n.id},lbl(n));
 for(const r of p.runs){const el=rl(r),ref={k:'r',id:r.id},m=r.dg?.m||{},x=EL.run[r.id];fromDg(r.dg,ref,el);
  if(r.k=='e'&&x){const I=m.im!=null?m.im:x.I,f=x.iz/(IZ[r.s]||1);
   if(I>x.iz)add(3,ref,el,`Lleva ${nf(I,1)} A y el cable de ${secTxt(r.s)} mm² soporta ≈${nf(x.iz,0)} A`,'Aumentar la sección del conductor o repartir la carga en otro circuito.',`Cable de ${secTxt(SECS.find(s=>IZ[s]*f>=I)||240)} mm²`);
   else if(m.im!=null&&I>x.iz*.8)add(1,ref,el,`Trabaja al ${nf(I/x.iz*100,0)} % de su capacidad`,'No sumar más cargas a este circuito.','')}
  if(r.k=='e'&&CE[r.c]?.al&&!(r.dg?.sy||[]).includes('alum'))add(2,ref,el,DSY.alum.n,DSY.alum.f,DSY.alum.x)}
 for(const[id,v]of Object.entries(EL.vd)){const n=T(id);if(n&&v>5)add(2,{k:'n',id},lbl(n),`Caída de tensión de ${nf(v,1)} %`,'Aumentar la sección de los tramos que alimentan este punto.','')}
 for(const pn of p.panels){const ref={k:'p',id:pn.id},M=pn.rails.flat().map(mi);fromDg(pn.dg,ref,pn.name,1);
  if(!M.some(x=>x.v=='rcd'))add(3,ref,pn.name,'Sin protección diferencial','Instalar un diferencial de 30 mA: protege a las personas de una electrocución.','Interruptor diferencial 2P 25 A 30 mA');
  else if(!M.some(x=>x.v=='rcd'&&(x.ma||30)<=30))add(2,ref,pn.name,'Ningún diferencial de 30 mA','Los de 300 mA protegen contra incendio, no a las personas: agregar uno de 30 mA.','Interruptor diferencial 30 mA')}
 return F.sort((a,b)=>b.s-a.s)}
function diagSev(){const o={};for(const f of diag())o[f.ref.id]=Math.max(o[f.ref.id]||0,f.s);return o}
const dgTarget=id=>P.nodes.find(x=>x.id==id)||P.runs.find(x=>x.id==id)||P.panels.find(x=>x.id==id);
const dgType=x=>P.panels.includes(x)?'p':P.runs.includes(x)?'r':NT[x.t].g=='d'?'d':'n';
const hasDg=x=>!!(x&&x.dg);
function dgSheet(id){const x=dgTarget(id);if(!x)return;dgId=id;const k=dgType(x),d=x.dg||{},m=d.m||{};
 const title=k=='p'?x.name:k=='r'?KIND[x.k]:NT[x.t].n+(x.l?' · '+x.l:'');
 const fits=(kk,Y)=>k=='r'?(x.k=='e'?Y.o.includes('r')&&(kk!='mc4'||x.sy=='dc'):Y.o.includes('d')||kk=='vista'):k=='n'?Y.o.includes('n')&&(kk!='batinf'||x.t=='bat')&&(kk!='invalarma'||x.t=='inv')&&(kk!='nodc'||P.runs.some(r=>r.sy=='dc')):Y.o.includes(k)&&(kk!='nodc'||P.runs.some(r=>r.sy=='dc'));
 const ms=Object.entries(DM).filter(([,M])=>M.o.includes(k)&&!(k=='r'&&x.k!='e'));
 sheet('Diagnóstico',`<p class="mut sm">${esc(title)}. Lo que marques se guarda al instante.</p><h3>Estado general</h3><div class="chips">${Object.entries(DST).map(([v,n])=>`<button class="chip" data-act="dgst" data-v="${v}" aria-pressed="${(d.st||'')==v}">${n}</button>`).join('')}</div>
 <label class="f mt" style="max-width:220px">Antigüedad (años)<input id="dg_age" type="number" min="0" max="150" inputmode="numeric" value="${d.age||''}"></label>
 <h3>Síntomas</h3><div class="chips">${Object.entries(DSY).filter(([kk,Y])=>fits(kk,Y)).map(([kk,Y])=>`<button class="chip" data-act="dgsy" data-k="${kk}" aria-pressed="${(d.sy||[]).includes(kk)}">${esc(Y.n)}</button>`).join('')}</div>
 ${ms.length?`<h3>Mediciones</h3><div class="grid2">${ms.map(([kk,M])=>`<label class="f">${M.n} (${M.u})<input id="dgm_${kk}" type="number" step="any" min="0" inputmode="decimal" value="${m[kk]??''}"></label>`).join('')}</div>`:''}
 <div class="acts"><button class="btn" data-act="close">Listo</button>${x.dg?'<button class="btn alt" data-act="dgclr">Borrar diagnóstico</button>':''}</div>`)}
function dgSet(fn){const x=dgTarget(dgId);if(!x)return;
 change(()=>{const d=x.dg=x.dg||{st:'',age:0,sy:[],m:{}};d.sy=d.sy||[];d.m=d.m||{};fn(d);if(!d.st&&!d.age&&!d.sy.length&&!Object.keys(d.m).length)delete x.dg},false);dgDirty=true}
function addRep(list){const add=list.filter(f=>f.x&&!P.extra.some(x=>x.n==f.x+' · '+f.el));if(!add.length){toast('Esos repuestos ya están en el presupuesto.');return}
 change(()=>{for(const f of add)P.extra.push({id:uid(),n:f.x+' · '+f.el,q:1,u:'ud.',p:0})});toast(add.length+(add.length>1?' repuestos agregados':' repuesto agregado')+' al presupuesto (sección Otros materiales).')}

/* ---------- render ---------- */
function hdr(){const c=checks(),bad=c.filter(x=>x.l!='ok'),e=c.some(x=>x.l=='err');const b=$('#chkn');b.textContent=bad.length||'';b.className=e?'':'w';
 $('#pname').textContent=P.name+' · '+(stTxt||(P.sample?'Ejemplo':''));$('#undo').disabled=!hist.length;$('#redo').disabled=!fut.length;
 for(const t of document.querySelectorAll('#tabs button'))t.setAttribute('aria-current',t.dataset.v==view)}
function render(){hdr();V.className='';({plan:vPlan,tab:vTab,rack:vRack,mat:vMat,diag:vDiag,pre:vPre,doc:vDoc}[view]||vPlan)();fades()}

const ICO={sel:`<path d="M-8 -13L9 2L1.5 3L6 11.5L2 13.5L-2.5 5L-8 10Z" fill="currentColor"/>`,cab:`<path d="M-12 11V-7H11" fill="none" stroke="currentColor" stroke-width="3.2" stroke-linejoin="round"/><circle cx="-12" cy="11" r="3.5" fill="currentColor"/><circle cx="11" cy="-7" r="3.5" fill="currentColor"/>`};
function vPlan(){const old=$('#pz'),sx=old?.scrollLeft||0,sy=old?.scrollTop||0;V.className='v-plan';
 fitSize();V.innerHTML=`<div class="pwrap"><div class="pz" id="pz"><svg id="psvg" viewBox="0 0 ${W} ${H}" font-family="Manrope,Arial,sans-serif">${gridDefs('p')}<g id="rul">${ruler()}</g><g id="pg"></g></svg></div>
 <div class="pfl"><span class="pill2 cnt">${P.sample?'Ejemplo con precios de muestra · ':''}${P.nodes.length} puntos · ${P.runs.length} cables</span><span class="zb"><button class="fb" data-act="pset" aria-label="Escala y largos">${nf(P.esc,2)} m</button><button class="fb" data-act="zfit" id="zpct" aria-label="Ver todo el plano">100%</button><button class="fb ic" data-act="zout" aria-label="Alejar"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><path d="M6 12h12"/></svg></button><button class="fb ic" data-act="zin" aria-label="Acercar"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><path d="M6 12h12M12 6v12"/></svg></button></span></div>
 <div class="selbox" id="selbox"></div></div>
 <div class="tools scroll" role="toolbar" aria-label="Herramientas">${[['sel','Mover'],['cab','Cable']].map(([k,n])=>`<button class="tool" data-act="tool" data-t="${k}" aria-pressed="${tool==k}"><svg viewBox="-18 -18 36 36">${ICO[k]}</svg>${n}</button>`).join('')}<select id="sec" aria-label="Sección de cables eléctricos nuevos"><option value="0">Auto</option>${SECS.map(x=>`<option value="${x}" ${secPick==x?'selected':''}>${secTxt(x)} mm²</option>`).join('')}</select><span class="sep"></span>${TG.map(g=>{const on=g.t.includes(tool),t=on?tool:g.t.includes(gp[g.k])?gp[g.k]:g.t[0];return`<button class="tool" data-act="grp" data-g="${g.k}" aria-pressed="${on}" title="${esc(g.n)}"><svg viewBox="-18 -18 36 36">${glyph(t)}</svg>${esc(NT[t].s)}<i class="more-ic" aria-hidden="true">▾</i></button>`}).join('')}</div>`;
 const pz=$('#pz'),svg=$('#psvg');if(zoom==null)zoom=pz.clientWidth<700?1:Math.max(.62,Math.min(1.3,(pz.clientWidth-2)/1000));applyZoom();pz.scrollLeft=sx;pz.scrollTop=sy;
 pz.addEventListener('touchstart',tstart,{passive:true});pz.addEventListener('touchmove',tmove,{passive:false});pz.addEventListener('touchend',tend);pz.addEventListener('touchcancel',tend);pz.addEventListener('wheel',wheel,{passive:false});
 drawPlan();selBox();
 svg.addEventListener('pointerdown',pdown);svg.addEventListener('pointermove',pmove);svg.addEventListener('pointerup',pup);svg.addEventListener('pointercancel',pup);svg.addEventListener('click',pclick)}
function grow(){const ow=W,oh=H;fitSize();if(ow==W&&oh==H)return;const s=$('#psvg');if(!s)return;s.setAttribute('viewBox',`0 0 ${W} ${H}`);for(const r of s.querySelectorAll('.gbg')){r.setAttribute('width',W);r.setAttribute('height',H)}$('#rul').innerHTML=ruler();applyZoom()}
function applyZoom(){const s=$('#psvg');if(s){s.style.width=W*zoom+'px';s.style.height=H*zoom+'px'}const z=$('#zpct');if(z)z.textContent=Math.round(zoom*100)+'%'}
function zoomAt(nz,cx,cy){const pz=$('#pz');if(!pz)return;nz=Math.max(.35,Math.min(2.5,nz));const r=pz.getBoundingClientRect(),px=cx-r.left,py=cy-r.top,wx=(pz.scrollLeft+px)/zoom,wy=(pz.scrollTop+py)/zoom;zoom=nz;applyZoom();pz.scrollLeft=wx*zoom-px;pz.scrollTop=wy*zoom-py}
function zoomMid(f){const r=$('#pz').getBoundingClientRect();zoomAt(f,r.left+r.width/2,r.top+r.height/2)}
let pinch=null;
const tdist=t=>Math.hypot(t[0].clientX-t[1].clientX,t[0].clientY-t[1].clientY);
function tstart(e){if(e.touches.length!=2)return;if(drag){const n=node(drag.id);if(n){n.x=drag.ox;n.y=drag.oy}drag=null;drawPlan()}pinch={d:tdist(e.touches)||1,z:zoom}}
function tmove(e){if(!pinch||e.touches.length!=2)return;e.preventDefault();const t=e.touches;zoomAt(pinch.z*tdist(t)/pinch.d,(t[0].clientX+t[1].clientX)/2,(t[0].clientY+t[1].clientY)/2)}
function tend(e){if(pinch&&e.touches.length<2){pinch=null;dragEnd=Date.now()}}
function wheel(e){if(!e.ctrlKey)return;e.preventDefault();zoomAt(zoom*Math.exp(-e.deltaY*.01),e.clientX,e.clientY)}
function drawPlan(){const g=$('#pg');if(g)g.innerHTML=planSVG({sel,pend})}
const opt=(list,cur,lab)=>list.map(v=>`<option value="${esc(v)}" ${v==cur?'selected':''}>${esc(lab?lab(v):v)}</option>`).join('');
const dgBtn=x=>`<button class="chip" data-act="dgn" data-id="${x.id}">${hasDg(x)?'Diagnóstico ✓':'Diagnóstico'}</button>`;
function selBox(){const b=$('#selbox');if(!b)return;const n=node(sel),r=P.runs.find(x=>x.id==sel);let h='';
 if(tool=='cab')h=`<span class="mut">${pend?'Ahora toca el punto de destino.':'Toca el punto de origen y luego el de destino. Energía va al tablero; datos al rack o a un switch; TV a la antena o al rack.'}</span>`;
 else if(n){const N=NT[n.t],c=P.runs.filter(x=>x.a==n.id||x.b==n.id).length,vd=elec().vd[n.id];
  h=`<b>${esc(N.n)}</b><input id="nl" value="${esc(n.l)}" placeholder="Nombre" aria-label="Nombre del punto" style="width:140px">`;
  if(N.g=='e'&&!['med','med3','tab','tsec','caja','pat','inv','mppt','cdc','medb'].includes(n.t))h+=`<label class="inl">Potencia<input id="nw" type="number" min="0" step="10" inputmode="numeric" value="${nodeW(n)}" aria-label="Potencia en watts"> W</label>`;
  if(N.poe)h+=`<span class="mut">PoE ${N.poe} W${N.lv==3?' · 802.3bt':N.lv==2?' · PoE+':''}</span>`;
  if(vd)h+=`<span class="${vd>5?'err':vd>3?'warn':'mut'}">Caída ${nf(vd,1)} %</span>`;
  h+=`<span class="mut">${c} cable${c==1?'':'s'}</span>${dgBtn(n)}<button class="chip" data-act="delsel">Eliminar</button>`}
 else if(r){h=`<b>${KIND[r.k]}</b><span>${nf(runLen(r),2)} m</span>`;
  if(r.k=='e'){const x=elec().run[r.id],mx=CE[r.c]?.max;
   h+=`<select id="rs_sy" aria-label="Sistema">${opt(Object.keys(SYS),r.sy,k=>SYS[k].n+' · '+SYS[k].s)}</select>${r.sy=='dc'?`<select id="rs_v" aria-label="Tensión continua">${opt(DCV,r.v,v=>v+' V DC')}</select>`:''}<select id="rs_c" aria-label="Tipo de cable">${opt(Object.keys(CE),r.c,k=>CE[k].n)}</select><select id="rs_s" aria-label="Sección">${opt(SECS.filter(x=>!mx||x<=mx),r.s,x=>secTxt(x)+' mm² ≈ '+AWG[x]+(AWG[x].includes('MCM')?'':' AWG'))}</select>`;
   if(x)h+=`<span class="${x.I>x.iz?'err':'mut'}">${nf(x.W,0)} W · ${nf(x.I,1)} A de ≈${nf(x.iz,0)} A · caída ${nf(x.dvp,1)} %</span>`}
  else h+=`<select id="rs_c" aria-label="Tipo de cable">${opt(Object.keys(CAB[r.k]),r.c,k=>CAB[r.k][k].n)}</select><span class="mut">${esc(CAB[r.k][r.c]?.d||'')}</span>`;
  h+=`${dgBtn(r)}<button class="chip" data-act="flip">Cambiar recorrido</button><button class="chip" data-act="delsel">Eliminar</button>`}
 else if(tool!='sel'&&NT[tool])h=`<span class="mut">Toca el plano para colocar: ${esc(NT[tool].n.toLowerCase())}.</span>`;
 b.innerHTML=h}
function svgPt(e){const s=$('#psvg'),p=s.createSVGPoint();p.x=e.clientX;p.y=e.clientY;return p.matrixTransform(s.getScreenCTM().inverse())}
const snap=v=>Math.round(v/CELL)*CELL,clampX=v=>Math.max(CELL,Math.min(W-CELL,v)),clampY=v=>Math.max(CELL,Math.min(H-CELL,v));
function pdown(e){if(tool!='sel')return;const g=e.target.closest('[data-n]');if(!g)return;const n=node(g.dataset.n),pt=svgPt(e);
 drag={id:n.id,sx:pt.x,sy:pt.y,ox:n.x,oy:n.y,moved:false,snap:JSON.stringify(P)};try{e.currentTarget.setPointerCapture(e.pointerId)}catch(_){}e.preventDefault()}
function pmove(e){if(!drag)return;const pt=svgPt(e),n=node(drag.id),x=clampX(snap(drag.ox+pt.x-drag.sx)),y=clampY(snap(drag.oy+pt.y-drag.sy));if(x!=n.x||y!=n.y){n.x=x;n.y=y;drag.moved=true;sel=n.id;grow();drawPlan()}}
function pup(){if(!drag)return;if(drag.moved){hist.push(drag.snap);fut=[];touch();dragEnd=Date.now();selBox();hdr()}drag=null}
function pclick(e){if(Date.now()-dragEnd<350)return;const g=e.target.closest('[data-n]'),rg=e.target.closest('[data-r]');
 if(tool=='sel'){sel=g?g.dataset.n:rg?rg.dataset.r:null;drawPlan();selBox();return}
 if(tool=='cab'){if(!g){pend=null;drawPlan();selBox();return}const id=g.dataset.n;
  if(!pend||pend==id){pend=pend==id?null:id;drawPlan();selBox();return}
  const a=node(pend),b=node(id),k=kind(a.t,b.t);
  if(!k){toast(NT[a.t].g!=NT[b.t].g?'Los puntos de datos se unen al rack o a un switch; los eléctricos, entre sí o al tablero.':'Esa conexión no corresponde: une los puntos de datos al rack o a un switch.');pend=null;drawPlan();selBox();return}
  if(P.runs.some(r=>(r.a==a.id&&r.b==b.id)||(r.a==b.id&&r.b==a.id))){toast('Ya hay un cable entre esos puntos.');pend=null;drawPlan();selBox();return}
  const r={id:uid(),a:a.id,b:b.id,...runDefaults(a,b,k),o:'h'};pend=null;change(()=>P.runs.push(r));return}
 if(g){tool='sel';sel=g.dataset.n;render();return}
 const pt=svgPt(e),n={id:uid(),t:tool,x:clampX(snap(pt.x)),y:clampY(snap(pt.y)),l:''};
 if(P.nodes.some(q=>q.x==n.x&&q.y==n.y)){toast('Ya hay un punto ahí.');return}
 sel=n.id;change(()=>P.nodes.push(n))}

const curPanel=()=>P.panels[pi]||P.panels[0];
const curRack=()=>P.racks[ki]||P.racks[0];
const used=rail=>rail.reduce((a,m)=>a+mi(m).w,0);
function railOf(id){const pn=curPanel();if(!pn)return null;for(let i=0;i<pn.rails.length;i++){const j=pn.rails[i].findIndex(m=>m.id==id);if(j>=0)return[i,j]}return null}
function miniMod(m){const M=mi(m);return`<svg viewBox="-2 -2 ${M.w*MW+4} 116" aria-hidden="true">${modSVG({id:''},M,0,0,false)}</svg>`}
function miniItem(k){const I=RKI[k],h=I.h*26-2;return`<svg viewBox="0 0 300 ${h}" aria-hidden="true">${itemSVG(I,0,0,300,h)}</svg>`}
const pSel=(F,m,pre)=>`<div class="grid2 psel">${Object.keys(FPARAM).filter(k=>F[k]&&F[k].length>1).map(k=>`<label class="f">${FPARAM[k]}<select id="${pre}${k}">${opt(F[k],m[k],v=>nfx(v)+(FUNIT[k]||''))}</select></label>`).join('')}</div>`;
function famForm(){if(!fp||fp.t!=fam)fp=modNew(fam);const M=mi(fp);
 return`<label class="f">Equipo<select id="fam_sel">${opt(Object.keys(FAM),fam,k=>FAM[k].n)}</select></label><div class="famf"><div class="famp">${miniMod(fp)}</div>${pSel(FAM[fam],fp,'fp_')}</div><p class="mut sm">${esc(M.n)} · ${esc(M.d)} · ${M.w} módulo${M.w>1?'s':''}</p><div class="acts" style="margin-top:6px"><button class="btn" data-act="addmod">Agregar al riel ${ri+1}</button></div>`}
function vTab(){const pn=curPanel();
 if(!pn){V.innerHTML=`<div class="wrap"><h2>Tableros</h2><p class="mut">El proyecto no tiene tableros.</p><button class="btn" data-act="addpanel">Agregar tablero</button></div>`;return}
 if(ri>=pn.rails.length)ri=0;const rs=railOf(msel),m=rs&&pn.rails[rs[0]][rs[1]],M=m&&mi(m);
 V.innerHTML=`<div class="wrap"><div class="chips scroll">${P.panels.map((x,i)=>`<button class="chip" aria-pressed="${x==pn}" data-act="selpanel" data-i="${i}">${esc(x.name)}</button>`).join('')}<button class="chip" data-act="addpanel">+ Tablero</button></div>
 <div class="two"><div><div class="board">${panelSVG(pn,msel,1)}</div>
 ${m?`<div class="selm"><b>${esc(M.n)} · ${esc(M.d)}</b>${pSel(FAM[m.t],m,'mp_')}<button class="chip" data-act="mmove" data-d="-1">← Mover</button><button class="chip" data-act="mmove" data-d="1">Mover →</button>${pn.rails.length>1?'<button class="chip" data-act="mrail">Otro riel</button>':''}<button class="chip" data-act="mdel">Quitar</button></div>`:`<p class="mut sm">${pn.rails.map((r,i)=>`Riel ${i+1}: ${used(r)} de ${pn.per} módulos`).join(' · ')}. Toca un módulo para cambiarlo, moverlo o quitarlo.</p>`}
 <div class="acts"><button class="btn alt" data-act="dgnp" data-id="${pn.id}">${hasDg(pn)?'Diagnóstico del tablero ✓':'Diagnóstico del tablero'}</button></div></div>
 <div><div class="grid2"><label class="f">Nombre<input id="pn_name" value="${esc(pn.name)}"></label><label class="f">Rieles<select id="pn_rails">${opt(RAILS,pn.rails.length)}</select></label><label class="f">Módulos por riel<select id="pn_per">${opt(PERS,pn.per)}</select></label></div>
 <h3>Agregar al riel</h3><div class="chips">${pn.rails.map((r,i)=>`<button class="chip" aria-pressed="${i==ri}" data-act="rail" data-i="${i}">Riel ${i+1}</button>`).join('')}</div>
 ${famForm()}
 ${P.panels.length>1?'<div class="acts"><button class="btn alt danger" data-act="delpanel">Eliminar este tablero</button></div>':''}</div></div></div>`}
function vRack(){const rk=curRack();
 if(!rk){V.innerHTML=`<div class="wrap"><h2>Racks</h2><p class="mut">El proyecto no tiene racks.</p><button class="btn" data-act="addrack">Agregar rack</button></div>`;return}
 const it=rk.items.find(x=>x.id==isel),occ=rk.items.reduce((a,x)=>a+RKI[x.t].h,0);
 V.innerHTML=`<div class="wrap"><div class="chips scroll">${P.racks.map((x,i)=>`<button class="chip" aria-pressed="${x==rk}" data-act="selrack" data-i="${i}">${esc(x.name)}</button>`).join('')}<button class="chip" data-act="addrack">+ Rack</button></div>
 <div class="two"><div><div class="board">${rackSVG(rk,isel,1)}</div>
 ${it?`<div class="selm"><b>${esc(RKI[it.t].n)} · U${rk.size-it.u-RKI[it.t].h+2}</b><button class="chip" data-act="imove" data-d="-1">↑ Subir</button><button class="chip" data-act="imove" data-d="1">↓ Bajar</button><button class="chip" data-act="idel">Quitar</button></div>`:`<p class="mut sm">${occ} de ${rk.size}U ocupadas. Toca un equipo para moverlo o quitarlo.</p>`}</div>
 <div><div class="grid2"><label class="f">Nombre<input id="rk_name" value="${esc(rk.name)}"></label><label class="f">Altura<select id="rk_size">${opt(RSIZES,rk.size,n=>n+'U · '+(n<=22?'mural':'de piso'))}</select></label></div>
 <h3>Agregar equipo</h3>${RKC.map((c,i)=>`<details class="rkc"${i<2?' open':''}><summary>${c}</summary><div class="pal rk">${Object.entries(RKI).filter(([,I])=>I.c==c).map(([k,I])=>`<button data-act="additem" data-t="${k}">${miniItem(k)}<span>${esc(I.n)}<small>${I.h}U${I.pb?' · '+I.pb+' W PoE':''}</small></span></button>`).join('')}</div></details>`).join('')}
 ${P.racks.length>1?'<div class="acts"><button class="btn alt danger" data-act="delrack">Eliminar este rack</button></div>':''}</div></div></div>`}
function vMat(){const L=mats();let g='',s='';
 for(const l of L){if(l.g!=g){s+=(g?'</section>':'')+`<section class="grp"><h3>${esc(l.g)}</h3>`;g=l.g}s+=`<div class="row"><span>${l.c?`<span class="dot" style="background:${l.c}"></span>`:''}${esc(l.n)}${l.d?` <span class="mut">· ${esc(l.d)}</span>`:''}</span><b>${qty(l)}</b></div>`}
 if(s)s=`<div class="mcols">${s}</section></div>`;
 V.innerHTML=`<div class="wrap wide"><h2>Cubicación del proyecto</h2><p class="mut lead">Calculada desde el plano, los tableros y los racks: ${P.nodes.length} puntos y ${P.runs.length} recorridos, con ${nf(P.baj,1)} m de bajada por extremo y ${P.res}% de reserva.</p>${s||'<p>Aún no hay materiales: dibuja puntos y cables en el plano.</p>'}<p class="mut sm lead">Las tuberías cuentan un ducto por recorrido, sin descontar tramos compartidos. Datos y energía van en ductos separados.</p><div class="acts"><button class="btn" data-act="go" data-v="pre">Crear presupuesto</button><button class="btn alt" data-act="xlsx">Exportar a Excel (.xlsx)</button></div></div>`}
function vDiag(){const F=diag(),c=[3,2,1].map(s=>F.filter(f=>f.s==s).length),done=[...P.nodes,...P.runs,...P.panels].filter(hasDg).length;
 V.innerHTML=`<div class="wrap narrow"><h2>Diagnóstico</h2><p class="mut">Para revisar una instalación existente: en el plano toca un punto o un cable y presiona «Diagnóstico»; anota su estado, los síntomas y lo que midas. Los tableros se revisan con los botones de abajo. Aquí aparecen las fallas ordenadas por riesgo y qué cambiar antes de un accidente.</p>
 <div class="kp2">${[3,2,1].map((s,i)=>`<div style="border-color:${SEVC[s]}"><b style="color:${SEVC[s]}">${c[i]}</b>${SEVN[s]}</div>`).join('')}<div><b>${done}</b>Revisados</div></div>
 <div class="acts">${P.panels.map(pn=>`<button class="btn alt" data-act="dgnp" data-id="${pn.id}">Revisar ${esc(pn.name)}${hasDg(pn)?' ✓':''}</button>`).join('')}${F.some(f=>f.x)?'<button class="btn" data-act="dgall">Agregar todos los repuestos al presupuesto</button>':''}</div>
 ${F.length?F.map((f,i)=>`<div class="dgi" style="border-left-color:${SEVC[f.s]}"><div class="dgh"><span class="pill" style="color:${SEVC[f.s]}">${SEVN[f.s]}</span><b>${esc(f.el)}</b></div><p><b>${esc(f.pr)}.</b> ${esc(f.f)}</p><div class="dgx">${f.x?`<span class="mut">Cambiar: ${esc(f.x)}</span><button class="chip" data-act="dgadd" data-i="${i}">${P.extra.some(x=>x.n==f.x+' · '+f.el)?'En el presupuesto ✓':'Agregar al presupuesto'}</button>`:''}${f.ref.k!='p'?`<button class="chip" data-act="dgsee" data-id="${f.ref.id}">Ver en el plano</button>`:`<button class="chip" data-act="dgnp" data-id="${f.ref.id}">Abrir revisión</button>`}</div></div>`).join(''):'<p class="ok">Sin fallas detectadas. Registra el estado de cada elemento para un diagnóstico completo.</p>'}
 <p class="mut sm mt">Límites de referencia: aislación de 0,5 MΩ o más, disparo del diferencial en 300 ms o menos, caída de tensión de 5 % o menos y puesta a tierra de 25 Ω o menos. Verifica siempre con la norma vigente (RIC de la SEC) y un instalador autorizado.</p></div>`}
function totHTML(t){return`<div class="row"><span>Materiales</span><b>${money(t.m)}</b></div><div class="row"><span>Mano de obra</span><b>${money(t.lab)}</b></div>${t.d?`<div class="row"><span>Descuento ${nf(P.dsc,0)}%</span><b>−${money(t.d)}</b></div>`:''}<div class="row"><span>IVA ${nf(P.iva,0)}%</span><b>${money(t.iva)}</b></div><div class="row"><span><b>Total${t.miss?' parcial':''} · CLP</b></span><span class="big">${money(t.tot)}</span></div>`}
function vPre(){const t=totals(),d=P.doc,L=t.L.filter(l=>!l.ex);let g='',rows='';
 for(const l of L){if(l.g!=g){g=l.g;rows+=`<h3>${esc(g)}</h3>`}const pr=+P.pr[l.k]||0;
  rows+=`<div class="prow"><div>${l.c?`<span class="dot" style="background:${l.c}"></span>`:''}<b>${esc(l.n)}</b>${l.d?`<span class="mut"> · ${esc(l.d)}</span>`:''}</div><div class="q"><span class="qq">${qty(l)}</span><span class="mut">×</span><input inputmode="numeric" data-pr="${esc(l.k)}" value="${pr>0?pr.toLocaleString('es-CL'):''}" placeholder="$ Falta" class="${pr>0?'':'miss'}" aria-label="Precio unitario: ${esc(l.n)}"><b class="sub" id="sb_${esc(l.k)}">${money(pr*l.q)}</b></div></div>`}
 const F=(k,n,ty)=>`<label class="f">${n}<input id="d_${k}" ${ty?`type="${ty}"`:''} value="${esc(d[k])}"></label>`;
 V.innerHTML=`<div class="wrap prel"><div class="pmain"><details class="dat" ${d.cli?'':'open'}><summary>Datos del documento</summary><div class="grid2">${F('emp','Empresa')}${F('tel','Teléfono','tel')}${F('mail','Correo','email')}${F('cli','Cliente')}${F('dir','Dirección de la instalación')}${F('fecha','Fecha','date')}${F('tit','Título')}</div></details>
 <h2>Materiales del proyecto</h2><div class="chips"><span class="pill ${t.miss?'warn':'ok'}" id="misschip">${t.miss} sin precio</span><span class="pill">CLP · precio unitario</span></div>${rows||'<p class="mut">El proyecto aún no tiene materiales.</p>'}
 <h3>Otros materiales</h3>${P.extra.map(x=>`<div class="xrow"><input data-x="${x.id}" data-f="n" value="${esc(x.n)}" placeholder="Descripción" aria-label="Descripción"><input data-x="${x.id}" data-f="q" inputmode="decimal" value="${esc(x.q)}" aria-label="Cantidad"><input data-x="${x.id}" data-f="u" value="${esc(x.u)}" aria-label="Unidad"><input data-x="${x.id}" data-f="p" inputmode="numeric" value="${x.p?(+x.p).toLocaleString('es-CL'):''}" placeholder="$ Precio" aria-label="Precio unitario"><button class="ib" data-act="delx" data-id="${x.id}" aria-label="Quitar">✕</button></div>`).join('')}<button class="lnk" data-act="addx">+ Añadir material</button>
 <h3>Mano de obra</h3>${P.lab.map(x=>`<div class="lrow"><input data-l="${x.id}" data-f="n" value="${esc(x.n)}" placeholder="Descripción" aria-label="Descripción"><input data-l="${x.id}" data-f="p" inputmode="numeric" value="${x.p?(+x.p).toLocaleString('es-CL'):''}" placeholder="$ Monto" aria-label="Monto"><button class="ib" data-act="dell" data-id="${x.id}" aria-label="Quitar">✕</button></div>`).join('')}<button class="lnk" data-act="addl">+ Añadir mano de obra</button>
 <div class="grid2 mt"><label class="f">Descuento (%)<input id="dsc" inputmode="decimal" value="${P.dsc}"></label><label class="f">IVA (%)<input id="iva" inputmode="decimal" value="${P.iva}"></label></div>
 </div><aside class="pside"><div class="tot" id="totbox">${totHTML(t)}</div><button class="btn pbtn" data-act="go" data-v="doc">Preparar documento</button></aside></div>
 <div class="foot"><div><small>Total</small><b id="ftot">${money(t.tot)}</b></div><button class="btn" data-act="go" data-v="doc">Preparar documento</button></div>`}
function refreshTotals(){const t=totals(),tb=$('#totbox');if(tb)tb.innerHTML=totHTML(t);const f=$('#ftot');if(f)f.textContent=money(t.tot);const m=$('#misschip');if(m){m.textContent=t.miss+' sin precio';m.className='pill '+(t.miss?'warn':'ok')};hdr()}

function matTable(t){let g='',s=`<table><thead><tr><th>Descripción</th><th class="n">Cantidad</th><th class="n">Precio unit.</th><th class="n">Subtotal</th></tr></thead><tbody>`;
 for(const l of t.L){if(l.g!=g){g=l.g;s+=`<tr class="gr"><td colspan="4">${esc(g)}</td></tr>`}const pr=priceOf(l);
  s+=`<tr><td>${l.c?`<span class="dot" style="background:${l.c};width:8px;height:8px"></span>`:''}<b>${esc(l.n)}</b>${l.d?`<small>${esc(l.d)}</small>`:''}</td><td class="n">${qty(l)}</td><td class="n">${pr>0?money(pr):'<span class="pc">Por cotizar</span>'}</td><td class="n">${pr>0?money(pr*l.q):'—'}</td></tr>`}
 if(P.lab.length)s+=`<tr class="gr"><td colspan="4">Mano de obra</td></tr>`+P.lab.map(x=>`<tr><td><b>${esc(x.n||'Mano de obra')}</b></td><td class="n">1 gl.</td><td class="n">${money(x.p)}</td><td class="n">${money(x.p)}</td></tr>`).join('');
 return s+'</tbody></table>'}
function docPages(){const d=P.doc,t=totals(),cnt=k=>P.nodes.filter(n=>n.t==k).length,obs=checks().filter(c=>c.l!='ok');
 const head=f=>`<div class="dh"><div><b class="de">${esc(d.emp||'Tu empresa')}</b><small>${esc([d.tel,d.mail].filter(Boolean).join(' · '))}</small></div><div class="dr"><b>${f?'Presupuesto':esc(d.tit)}</b><small>${esc([f?'':d.cli,longDate(d.fecha)].filter(Boolean).join(' · '))}</small></div></div>`;
 const pages=[
 `${head(1)}<h1>${esc(d.tit)}</h1><div class="box"><div><div class="lab">Cliente</div>${esc(d.cli||'—')}</div><div><div class="lab">Dirección de la instalación</div>${esc(d.dir||'—')}</div></div><h4>Plano de puntos y recorridos</h4><div class="pl">${planDoc()}</div><div class="kp">${[['Enchufes',/^enc/],['Luces',/^(luz|apl|cint|emer)/],['Puntos de red',/^(rj|rj2|pc|imp|tel)$/],['WiFi',/^ap/],['Cámaras',/^(cam|camb|ptz)$/]].map(([n,k])=>`<div><b>${P.nodes.filter(x=>k.test(x.t)).length}</b>${n}</div>`).join('')}</div><p style="font-size:11px;color:#5b6570;margin-top:10px">Café, negro y gris fases; azul neutro; verde/amarillo tierra (IEC 60445); rojo y negro corriente continua; celeste red, morado coaxial, naranjo fibra. Largos con ${nf(P.baj,1)} m de bajada por extremo y ${nf(P.res,0)}% de reserva.</p>`,
 `${head()}<h4>Tableros eléctricos</h4><div class="figs">${P.panels.map(pn=>`<figure>${panelSVG(pn)}<figcaption>${esc(pn.name)} · ${pn.rails.length}×${pn.per} módulos</figcaption></figure>`).join('')||'<p>Sin tableros.</p>'}</div><h4>Racks de red</h4><div class="figs">${P.racks.map(rk=>`<figure style="max-width:330px">${rackSVG(rk)}<figcaption>${esc(rk.name)} · ${rk.size}U</figcaption></figure>`).join('')||'<p>Sin racks.</p>'}</div>`,
 `${head()}<h4>Materiales y mano de obra</h4>${matTable(t)}<div class="tt"><div><span>Materiales</span><b>${money(t.m)}</b></div><div><span>Mano de obra</span><b>${money(t.lab)}</b></div>${t.d?`<div><span>Descuento ${nf(P.dsc,0)}%</span><b>−${money(t.d)}</b></div>`:''}<div><span>Neto</span><b>${money(t.net)}</b></div><div><span>IVA ${nf(P.iva,0)}%</span><b>${money(t.iva)}</b></div><div class="T"><span>Total${t.miss?' parcial':''} · CLP</span><span>${money(t.tot)}</span></div>${t.miss?`<small class="pc" style="text-align:right;margin-top:4px">${t.miss} partidas pendientes de cotizar.</small>`:''}</div>${obs.length?`<h4>Observaciones técnicas</h4><ul>${obs.map(c=>`<li>${esc(c.t)}</li>`).join('')}</ul>`:''}<p style="font-size:11px;color:#5b6570;margin-top:14px">Validez de la oferta: 15 días desde la fecha del documento.</p>`];
 const F=diag();if(F.length)pages.splice(pages.length-1,0,`${head()}<h4>Diagnóstico y recomendaciones</h4><table><thead><tr><th>Riesgo</th><th>Elemento</th><th>Problema y qué hacer</th></tr></thead><tbody>${F.map(f=>`<tr><td style="color:${SEVC[f.s]};font-weight:800;white-space:nowrap">${SEVN[f.s]}</td><td>${esc(f.el)}</td><td><b>${esc(f.pr)}.</b> ${esc(f.f)}${f.x?`<small>Cambiar: ${esc(f.x)}</small>`:''}</td></tr>`).join('')}</tbody></table><p style="font-size:10px;color:#5b6570;margin-top:10px">Valores de referencia. Toda intervención debe hacerla un instalador autorizado según la norma vigente.</p>`);
 return pages.map((h,i)=>`<div class="pgw"><div class="pg">${h}<div class="pf"><span>${esc([d.emp,d.tel].filter(Boolean).join(' · '))}</span><span>Página ${i+1} de ${pages.length}</span></div></div></div>`).join('')}
function vDoc(){V.innerHTML=`<div class="wrap narrow" style="padding-bottom:8px"><h2>Documento</h2><p class="mut">Así se verá el presupuesto al guardarlo o compartirlo.</p><div class="acts"><button class="btn" data-act="pdf">Guardar PDF</button><button class="btn alt" data-act="share">Compartir</button><button class="btn alt" data-act="xlsx">Excel (.xlsx)</button><button class="btn alt" data-act="copy">Copiar resumen</button><button class="btn alt" data-act="docz" id="docz" hidden>Ver tamaño real</button></div></div><div id="docs">${docPages()}</div>`;fitDocs()}
let docFull=false;
function fitDocs(){const box=$('#docs');if(!box)return;const fit=Math.min(1,(box.clientWidth-32)/794),s=docFull?1:fit,z=$('#docz');if(z){z.hidden=fit>.9;z.textContent=docFull?'Ajustar a la pantalla':'Ver tamaño real'}box.classList.toggle('full',docFull&&fit<1);for(const w of box.querySelectorAll('.pgw')){const pg=w.firstElementChild;pg.style.transform=`scale(${s})`;w.style.width=794*s+'px';w.style.height=pg.offsetHeight*s+'px'}}

/* ---------- sheets ---------- */
function sheet(title,html){const s=$('#sheet');s.innerHTML=`<div class="sh" role="dialog" tabindex="-1" aria-modal="true" aria-label="${esc(title)}"><div class="shh"><h2>${esc(title)}</h2><button class="ib" data-act="close" aria-label="Cerrar"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg></button></div>${html}</div>`;s.hidden=false;s.querySelector('.sh').focus?.()}
const closeSheet=()=>{$('#sheet').hidden=true;if(dgDirty){dgDirty=false;render()}};
function toast(t){const el=$('#toast');el.textContent=t;el.classList.add('on');clearTimeout(toast.t);toast.t=setTimeout(()=>el.classList.remove('on'),2800)}
function menuSheet(){const list=[...(P.sample?[P]:[]),...projects.slice().sort((a,b)=>(b.up||0)-(a.up||0))];
 sheet('Proyectos',`<label class="f">Nombre del proyecto<input id="pj_name" value="${esc(P.name)}"></label><div class="acts"><button class="btn" data-act="newp">Nuevo proyecto</button><button class="btn alt" data-act="dup">Duplicar</button></div><h3>Tus proyectos</h3>${list.map(p=>`<button class="prj" data-act="open" data-id="${p.id}" aria-current="${p.id==P.id}"><b>${esc(p.name)}</b><small>${esc([p.doc?.cli,p.sample?'Ejemplo':new Date(p.up).toLocaleDateString('es-CL')].filter(Boolean).join(' · '))}</small></button>`).join('')}<h3>Respaldo</h3><p class="mut sm">Tus proyectos se guardan solo en este dispositivo. Descarga un respaldo para pasarlos a otro teléfono o computador.</p><div class="acts" style="margin-top:8px"><button class="btn alt" data-act="exp">Descargar respaldo</button><button class="btn alt" data-act="imp">Cargar respaldo</button></div>${bip?'<div class="acts"><button class="btn" data-act="install">Instalar la app</button></div>':''}<h3>Mejorar Cablea</h3><p class="mut sm">¿Qué le falta a la app, qué no funciona o qué cambiarías? Cuéntalo y lo revisamos.</p><div class="acts" style="margin-top:8px"><button class="btn alt" data-act="sug">Enviar una sugerencia</button></div><div class="acts"><button class="btn alt danger" data-act="delp">Eliminar este proyecto</button></div>`)}
/* ---------- sugerencias para mejorar la app ---------- */
// Llegan como avisos (issues) al repositorio público de la app: no hace falta servidor ni datos de contacto en el código.
const SUG_URL='https://github.com/TheRenadeus/cablea/issues/new';
const VER=(()=>{try{return new URL(document.currentScript.src).searchParams.get('v')||''}catch(e){return''}})();
const SUG_T=['Idea nueva','Algo no funciona','Se ve mal o confunde'],SUG_A=['Plano','Tableros','Racks','Cubicación','Presupuesto','Documento','Toda la app'];
const sg={t:SUG_T[0],a:SUG_A[6]};
function sugText(){const x=($('#sg_txt')?.value||'').trim(),ua=navigator.userAgent,os=['Android','iPhone','iPad','Windows','Mac OS','Linux'].find(k=>ua.includes(k))||'Otro',inst=matchMedia('(display-mode: standalone)').matches;
 return{x,title:'Sugerencia: '+(x.split('\n')[0].slice(0,70)||sg.t),body:`**Tipo:** ${sg.t}\n**Parte de la app:** ${sg.a}\n\n${x}\n\n---\nCablea v${VER} · ${os} · pantalla ${innerWidth}×${innerHeight}${inst?' · app instalada':''}`}}
function sugChips(k,list){return`<div class="chips" role="group">${list.map(v=>`<button class="chip" data-act="sgpick" data-k="${k}" data-v="${esc(v)}" aria-pressed="${sg[k]==v}">${esc(v)}</button>`).join('')}</div>`}
let bip=null;
addEventListener('beforeinstallprompt',e=>{e.preventDefault();bip=e});
addEventListener('appinstalled',()=>{bip=null;toast('Cablea quedó instalada.')});

/* ---------- export ---------- */
const libs={};
function lib(src){return libs[src]||(libs[src]=new Promise((ok,ko)=>{const s=document.createElement('script');s.src=src;s.onload=ok;s.onerror=()=>{delete libs[src];ko(new Error('lib'))};document.head.appendChild(s)}))}
const fname=()=>(P.name||'presupuesto').normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/[^\w]+/g,'-').replace(/^-|-$/g,'').toLowerCase()||'presupuesto';
function saveFile(name,blob){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),5000)}
const offline=()=>toast('Sin conexión: abre la app una vez con internet para poder generar archivos.');
async function makePdf(){await Promise.all([lib(H2C),lib(JSPDF)]);const box=document.createElement('div');box.style.cssText='position:fixed;left:-12000px;top:0;width:794px';box.innerHTML=docPages();document.body.appendChild(box);
 try{await document.fonts?.ready;const pdf=new window.jspdf.jsPDF({unit:'mm',format:'a4'});let first=true;
  for(const pg of box.querySelectorAll('.pg')){const c=await window.html2canvas(pg,{scale:2,backgroundColor:'#ffffff',logging:false});const per=Math.floor(c.width*297/210);
   for(let y=0;y<c.height;y+=per){const hh=Math.min(per,c.height-y);if(hh<per*.04&&y>0)break;const cv=document.createElement('canvas');cv.width=c.width;cv.height=hh;const g=cv.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,cv.width,hh);g.drawImage(c,0,-y);
    if(!first)pdf.addPage();first=false;pdf.addImage(cv.toDataURL('image/jpeg',.9),'JPEG',0,0,210,hh*210/c.width)}}
  return pdf.output('blob')}finally{box.remove()}}
let pdfCache=null;
async function pdfBlob(){const key=P.id+':'+P.up;if(pdfCache&&pdfCache.key==key)return pdfCache.blob;const blob=await makePdf();pdfCache={key,blob};return blob}
async function makeXlsx(){await lib(XLSXJS);const t=totals(),d=P.doc;const rows=[[d.tit],['Cliente',d.cli],['Dirección',d.dir],['Fecha',longDate(d.fecha)],[],['Grupo','Descripción','Detalle','Cantidad','Unidad','Precio unitario','Subtotal']];
 for(const l of t.L){const pr=priceOf(l);rows.push([l.g,l.n,l.d,l.q,l.u,pr||null,pr?Math.round(pr*l.q):null])}
 for(const x of P.lab)rows.push(['Mano de obra',x.n,'',1,'gl.',+x.p||0,+x.p||0]);
 rows.push([],['','','','','','Materiales',Math.round(t.m)],['','','','','','Mano de obra',Math.round(t.lab)],['','','','','','Descuento',-Math.round(t.d)],['','','','','','IVA '+P.iva+'%',Math.round(t.iva)],['','','','','','Total CLP',Math.round(t.tot)]);
 const ws=XLSX.utils.aoa_to_sheet(rows);ws['!cols']=[{wch:30},{wch:40},{wch:26},{wch:10},{wch:8},{wch:16},{wch:14}];const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Materiales');
 return new Blob([XLSX.write(wb,{bookType:'xlsx',type:'array'})],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
function clean(c){const ok=s=>typeof s=='string'&&/^[\w-]{1,40}$/.test(s),A=a=>Array.isArray(a)?a:[],S=s=>String(s??''),N=(v,d)=>Number.isFinite(+v)?+v:d;
 if(!c||!ok(c.id))return null;
 const dg=d=>{if(!d||typeof d!='object')return;const o={st:DST[d.st]!==undefined?d.st:'',age:Math.min(150,Math.max(0,N(d.age,0))),sy:A(d.sy).filter(k=>DSY[k]),m:{}};
  for(const k of Object.keys(DM))if(d.m&&d.m[k]!==''&&d.m[k]!=null&&Number.isFinite(+d.m[k]))o.m[k]=Math.max(0,+d.m[k]);return o.st||o.age||o.sy.length||Object.keys(o.m).length?o:undefined};
 const nodes=A(c.nodes).filter(n=>n&&ok(n.id)&&NT[n.t]).map(n=>{const o={id:n.id,t:n.t,x:Math.min(20000,Math.max(CELL,snap(N(n.x,CELL)))),y:Math.min(20000,Math.max(CELL,snap(N(n.y,CELL)))),l:S(n.l)};if(n.w!=null&&Number.isFinite(+n.w))o.w=Math.min(1e6,Math.max(0,+n.w));const d=dg(n.dg);if(d)o.dg=d;return o}),ids=new Set(nodes.map(n=>n.id));
 const lines=(a,f)=>A(a).filter(x=>x&&ok(x.id)).map(f);
 const runs=A(c.runs).filter(r=>r&&ok(r.id)&&ids.has(r.a)&&ids.has(r.b)&&CAB[r.k]).map(r=>{const o={id:r.id,a:r.a,b:r.b,k:r.k,c:CAB[r.k][r.c]?r.c:CABDEF[r.k],s:0,o:r.o=='v'?'v':'h'};
  if(r.k=='e'){o.sy=SYS[r.sy]?r.sy:'mono';o.s=SECS.includes(+r.s)?+r.s:2.5;const mx=CE[o.c].max;if(mx&&o.s>mx)o.s=mx;if(o.sy=='dc')o.v=DCV.includes(+r.v)?+r.v:48}
  const d=dg(r.dg);if(d)o.dg=d;return o});
 const pr={};for(const[k,v]of Object.entries(c.pr&&typeof c.pr=='object'?c.pr:{})){const mk=k.startsWith('mod_')&&OLDMOD[k.slice(4)]?mi(OLDMOD[k.slice(4)]).key:k;if(ok(mk.replace(/\./g,'_'))&&+v>0)pr[mk]=+v}
 return{id:c.id,name:S(c.name)||'Proyecto',up:N(c.up,Date.now()),esc:N(c.esc,.5)>0?N(c.esc,.5):.5,baj:Math.max(0,N(c.baj,1.2)),res:Math.max(0,N(c.res,10)),nodes,runs,
  panels:lines(c.panels,p=>{const o={id:p.id,name:S(p.name)||'Tablero',per:PERS.includes(+p.per)?+p.per:24,rails:(A(p.rails).length?A(p.rails):[[]]).slice(0,6).map(r=>A(r).filter(m=>m&&ok(m.id)).map(m=>modClean(OLDMOD[m.t]?{...OLDMOD[m.t],id:m.id}:m)).filter(Boolean))};const d=dg(p.dg);if(d)o.dg=d;return o}),
  racks:lines(c.racks,k=>{const size=RSIZES.includes(+k.size)?+k.size:42;return{id:k.id,name:S(k.name)||'Rack',size,items:A(k.items).filter(i=>i&&ok(i.id)&&RKI[i.t]).map(i=>({id:i.id,t:i.t,u:Math.min(size,Math.max(1,parseInt(i.u)||1))}))}}),
  pr,extra:lines(c.extra,x=>({id:x.id,n:S(x.n),q:N(x.q,0),u:S(x.u)||'ud.',p:N(x.p,0)})),lab:lines(c.lab,x=>({id:x.id,n:S(x.n),p:N(x.p,0)})),
  dsc:N(c.dsc,0),iva:N(c.iva,19),doc:Object.fromEntries(['emp','tel','mail','cli','dir','fecha','tit'].map(k=>[k,S(c.doc?.[k])]))}}
function importData(j){const list=Array.isArray(j)?j:Array.isArray(j?.p)?j.p:j&&j.id&&j.nodes?[j]:null;if(!list)return 0;let n=0;
 for(const r of list){const c=clean(r);if(!c)continue;const i=projects.findIndex(x=>x.id==c.id);
  if(i<0){projects.push(c);n++}else if((c.up||0)>(projects[i].up||0)){projects[i]=c;n++}}
 return n}
async function busy(b,fn){const t0=b.textContent;b.disabled=true;b.textContent='Preparando…';try{await fn()}finally{b.disabled=false;b.textContent=t0}}
function summary(){const t=totals();return[P.doc.tit+' · '+(P.doc.cli||P.name),longDate(P.doc.fecha),'',...t.L.map(l=>{const pr=priceOf(l);return`${l.n}${l.d?' ('+l.d+')':''}\t${qty(l)}\t${pr>0?money(pr*l.q):'Por cotizar'}`}),'',...P.lab.map(x=>`${x.n}\t\t${money(x.p)}`),`IVA ${P.iva}%\t\t${money(t.iva)}`,`Total CLP\t\t${money(t.tot)}`].join('\n')}

/* ---------- actions ---------- */
const ACT={
 go:b=>{view=b.dataset.v;saveLocal();render();V.scrollTop=0},
 menu:()=>menuSheet(),close:()=>closeSheet(),
 checks:()=>{const c=checks();sheet('Revisión técnica',`<p class="mut sm">Se revisa en cada cambio: puertos y presupuesto PoE de los switches, router, ONT, grabador, alimentación del rack, largos de cable, corriente de cada tramo, caída de tensión, diferenciales y protecciones de corriente continua.</p>${c.map(x=>`<div class="ck ${x.l}"><i></i><span style="color:var(--ink)">${esc(x.t)}</span></div>`).join('')}`)},
 undo:()=>{if(!hist.length)return;fut.push(JSON.stringify(P));P=JSON.parse(hist.pop());touch();render()},
 redo:()=>{if(!fut.length)return;hist.push(JSON.stringify(P));P=JSON.parse(fut.pop());touch();render()},
 tool:b=>{tool=b.dataset.t;pend=null;if(tool!='sel')sel=null;render()},
 grp:b=>{const g=TG.find(x=>x.k==b.dataset.g);if(!g)return;const ds=t=>{const N=NT[t];return[N.w?nf(N.w,0)+' W':'',N.poe?'PoE '+N.poe+' W':'',N.sy?SYS[N.sy].n:''].filter(Boolean).join(' · ')};
  sheet(g.n,`<div class="pal tp">${g.t.map(t=>`<button data-act="pick" data-t="${t}" aria-pressed="${tool==t}"><svg viewBox="-18 -18 36 36" aria-hidden="true">${glyph(t)}</svg><span>${esc(NT[t].n)}<small>${esc(ds(t))}</small></span></button>`).join('')}</div>`)},
 pick:b=>{const t=b.dataset.t,g=TG.find(x=>x.t.includes(t));if(g)gp[g.k]=t;tool=t;pend=null;sel=null;closeSheet();render()},
 dgn:b=>dgSheet(b.dataset.id),
 dgnp:b=>dgSheet(b.dataset.id||curPanel()?.id),
 dgst:b=>{dgSet(d=>{d.st=b.dataset.v});for(const c of b.parentElement.children)c.setAttribute('aria-pressed',c==b)},
 dgsy:b=>{const k=b.dataset.k;dgSet(d=>{const i=d.sy.indexOf(k);i<0?d.sy.push(k):d.sy.splice(i,1)});b.setAttribute('aria-pressed',b.getAttribute('aria-pressed')!='true')},
 dgclr:()=>{const x=dgTarget(dgId);if(!x)return;change(()=>{delete x.dg},false);dgDirty=true;dgSheet(dgId)},
 dgadd:b=>{const f=diag()[+b.dataset.i];if(f)addRep([f])},
 dgall:()=>addRep(diag()),
 dgsee:b=>{sel=b.dataset.id;tool='sel';view='plan';saveLocal();render()},
 docz:()=>{docFull=!docFull;fitDocs()},
 sug:()=>{sheet('Sugerencias',`<p class="mut sm">Tus ideas ayudan a decidir qué mejorar primero. No se envía nada de tus proyectos.</p><h3>¿Qué tipo de sugerencia es?</h3>${sugChips('t',SUG_T)}<h3>¿Sobre qué parte?</h3>${sugChips('a',SUG_A)}<label class="f mt">Tu sugerencia<textarea id="sg_txt" rows="5" maxlength="2000" placeholder="Ej.: poder dibujar los muros de la casa en el plano">${esc(localStorage.getItem('cablea.sug')||'')}</textarea></label><p class="mut sm">Al enviar se abre GitHub con tu sugerencia lista: presiona «Create» para mandarla (necesitas una cuenta gratis de GitHub). Si no tienes, cópiala y envíala por correo o WhatsApp.</p><div class="acts"><button class="btn" data-act="sgsend">Enviar por GitHub</button><button class="btn alt" data-act="sgcopy">Copiar texto</button></div>`);$('#sg_txt').focus()},
 sgpick:b=>{sg[b.dataset.k]=b.dataset.v;for(const c of b.parentElement.children)c.setAttribute('aria-pressed',c==b)},
 sgsend:()=>{const t=sugText();if(t.x.length<5){toast('Escribe tu sugerencia primero.');$('#sg_txt').focus();return}
  const w=open(SUG_URL+'?title='+encodeURIComponent(t.title)+'&body='+encodeURIComponent(t.body),'_blank','noopener');toast(w===null?'Se abrió GitHub en otra pestaña: presiona «Create» para enviarla.':'Se abrió GitHub: presiona «Create» para enviarla.')},
 sgcopy:async()=>{const t=sugText();if(t.x.length<5){toast('Escribe tu sugerencia primero.');return}try{await navigator.clipboard.writeText(t.title+'\n\n'+t.body.replace(/\*\*/g,''));toast('Sugerencia copiada.')}catch(e){toast('No se pudo copiar.')}},
 zin:()=>zoomMid(zoom*1.25),zout:()=>zoomMid(zoom/1.25),zfit:()=>{const pz=$('#pz'),xs=P.nodes.map(n=>n.x),ys=P.nodes.map(n=>n.y),cw=Math.max(400,Math.max(0,...xs)+80),ch=Math.max(300,Math.max(0,...ys)+80);zoom=Math.max(.35,Math.min(1.3,(pz.clientWidth-2)/cw,(pz.clientHeight-2)/ch));applyZoom();pz.scrollLeft=0;pz.scrollTop=0},
 pset:()=>sheet('Escala y largos',`<div class="grid2"><label class="f">Metros por cuadro<input id="ps_esc" type="number" step="0.05" min="0.05" value="${P.esc}"></label><label class="f">Bajada por extremo (m)<input id="ps_baj" type="number" step="0.1" min="0" value="${P.baj}"></label><label class="f">Reserva (%)<input id="ps_res" type="number" step="1" min="0" value="${P.res}"></label></div><p class="mut sm">Cada cable mide su recorrido en el plano más una bajada en cada extremo (del cielo a la caja) y la reserva.</p>`),
 delsel:()=>{const id=sel;sel=null;change(()=>{if(P.nodes.some(n=>n.id==id)){P.nodes=P.nodes.filter(n=>n.id!=id);P.runs=P.runs.filter(r=>r.a!=id&&r.b!=id)}else P.runs=P.runs.filter(r=>r.id!=id)})},
 flip:()=>{const r=P.runs.find(x=>x.id==sel);if(r)change(()=>{r.o=r.o=='v'?'h':'v'})},
 selpanel:b=>{pi=+b.dataset.i;msel=null;ri=0;render()},
 addpanel:()=>change(()=>{P.panels.push({id:uid(),name:'Tablero '+(P.panels.length+1),per:12,rails:[[],[]]});pi=P.panels.length-1;msel=null;ri=0}),
 delpanel:()=>change(()=>{P.panels.splice(pi,1);pi=0;msel=null}),
 rail:b=>{ri=+b.dataset.i;render()},
 addmod:()=>{const pn=curPanel(),m={...modNew(fam,fp||{}),id:uid()},w=mi(m).w;const r=[ri,...pn.rails.keys()].find(i=>pn.rails[i]&&used(pn.rails[i])+w<=pn.per);
  if(r===undefined){toast('No queda espacio: agrega un riel o usa más módulos por riel.');return}change(()=>{pn.rails[r].push(m);msel=m.id;ri=r})},
 mmove:b=>{const pn=curPanel(),rs=railOf(msel);if(!rs)return;const[i,j]=rs,k=j+ +b.dataset.d,rail=pn.rails[i];if(k<0||k>=rail.length)return;change(()=>{[rail[j],rail[k]]=[rail[k],rail[j]]})},
 mrail:()=>{const pn=curPanel(),rs=railOf(msel);if(!rs)return;const[i,j]=rs,m=pn.rails[i][j];
  for(let s=1;s<pn.rails.length;s++){const t=(i+s)%pn.rails.length;if(used(pn.rails[t])+mi(m).w<=pn.per){change(()=>{pn.rails[i].splice(j,1);pn.rails[t].push(m);ri=t});return}}toast('Los otros rieles están llenos.')},
 mdel:()=>{const pn=curPanel(),rs=railOf(msel);if(!rs)return;msel=null;change(()=>pn.rails[rs[0]].splice(rs[1],1))},
 selrack:b=>{ki=+b.dataset.i;isel=null;render()},
 addrack:()=>change(()=>{P.racks.push({id:uid(),name:'Rack '+(P.racks.length+1),size:9,items:[]});ki=P.racks.length-1;isel=null}),
 delrack:()=>change(()=>{P.racks.splice(ki,1);ki=0;isel=null}),
 additem:b=>{const rk=curRack(),h=RKI[b.dataset.t].h;let u=0;for(let q=1;q<=rk.size-h+1&&!u;q++)if(rk.items.every(x=>q+h-1<x.u||q>x.u+RKI[x.t].h-1))u=q;
  if(!u){toast('No queda espacio: elige un rack más alto.');return}const it={id:uid(),t:b.dataset.t,u};change(()=>{rk.items.push(it);isel=it.id})},
 imove:b=>{const rk=curRack(),it=rk.items.find(x=>x.id==isel);if(!it)return;const h=RKI[it.t].h;
  if(+b.dataset.d<0){if(it.u==1)return;const nb=rk.items.find(x=>x.id!=it.id&&x.u+RKI[x.t].h-1==it.u-1);change(()=>{if(!nb)it.u-=1;else{const nu=nb.u;nb.u=nu+h;it.u=nu}})}
  else{const end=it.u+h-1;if(end>=rk.size)return;const nb=rk.items.find(x=>x.id!=it.id&&x.u==end+1);change(()=>{if(!nb)it.u+=1;else{nb.u=it.u;it.u=it.u+RKI[nb.t].h}})}},
 idel:()=>{const rk=curRack(),id=isel;isel=null;change(()=>{rk.items=rk.items.filter(x=>x.id!=id)})},
 addx:()=>change(()=>P.extra.push({id:uid(),n:'',q:1,u:'ud.',p:0})),
 delx:b=>change(()=>{P.extra=P.extra.filter(x=>x.id!=b.dataset.id)}),
 addl:()=>change(()=>P.lab.push({id:uid(),n:'',p:0})),
 dell:b=>change(()=>{P.lab=P.lab.filter(x=>x.id!=b.dataset.id)}),
 newp:()=>{P=blank();resetHist();touch();closeSheet();view='plan';tool='sel';render()},
 dup:()=>{const c=JSON.parse(JSON.stringify(P));c.id=uid();c.name=P.name+' (copia)';delete c.sample;P=c;resetHist();touch();closeSheet();render()},
 open:b=>{const p=b.dataset.id==P.id?P:projects.find(x=>x.id==b.dataset.id);if(p){P=p;resetHist();saveLocal();setSt('');closeSheet();render()}},
 delp:()=>sheet('Eliminar proyecto',`<p>Se eliminará «${esc(P.name)}» con su plano, tableros, racks y presupuesto. No se puede deshacer.</p><div class="acts"><button class="btn danger" style="background:var(--err);border-color:var(--err);color:#fff" data-act="delp2">Eliminar</button><button class="btn alt" data-act="close">Cancelar</button></div>`),
 delp2:()=>{const id=P.id;projects=projects.filter(x=>x.id!=id);P=projects.slice().sort((a,b)=>(b.up||0)-(a.up||0))[0]||sample();resetHist();saveLocal();stTxt='';closeSheet();render();toast('Proyecto eliminado.')},
 copy:async b=>{try{await navigator.clipboard.writeText(summary());toast('Resumen copiado.')}catch(e){toast('No se pudo copiar.')}},
 xlsx:b=>busy(b,async()=>{try{saveFile(fname()+'.xlsx',await makeXlsx());toast('Excel descargado.')}catch(e){navigator.onLine?toast('No se pudo crear el Excel.'):offline()}}),
 pdf:b=>busy(b,async()=>{try{saveFile(fname()+'.pdf',await pdfBlob());toast('PDF descargado.')}catch(e){navigator.onLine?toast('No se pudo crear el PDF.'):offline()}}),
 share:async b=>{const ready=pdfCache&&pdfCache.key==P.id+':'+P.up;let blob;
  if(!ready){await busy(b,async()=>{try{blob=await pdfBlob()}catch(e){navigator.onLine?toast('No se pudo crear el PDF.'):offline()}});if(!blob)return}else blob=pdfCache.blob;
  const f=new File([blob],fname()+'.pdf',{type:'application/pdf'});
  if(!(navigator.canShare&&navigator.canShare({files:[f]}))){saveFile(f.name,blob);toast('Este navegador no comparte archivos: se descargó el PDF.');return}
  try{await navigator.share({files:[f],title:P.doc.tit})}catch(e){if(e.name=='NotAllowedError'){b.textContent='Compartir PDF listo';toast('El PDF está listo: toca Compartir otra vez.')}}},
 exp:()=>{saveFile('cablea-respaldo-'+today()+'.json',new Blob([JSON.stringify({cablea:1,exportado:Date.now(),p:projects},null,1)],{type:'application/json'}));toast('Respaldo descargado.')},
 imp:()=>$('#imp').click(),
 install:async()=>{if(!bip)return;closeSheet();bip.prompt();try{await bip.userChoice}catch(e){}bip=null}
};

document.addEventListener('click',e=>{const b=e.target.closest('[data-act]');if(b){ACT[b.dataset.act]?.(b,e);return}
 const m=e.target.closest('.board [data-m]');if(m&&m.dataset.m){msel=msel==m.dataset.m?null:m.dataset.m;const rs=railOf(msel);if(rs)ri=rs[0];render();return}
 const it=e.target.closest('.board [data-it]');if(it){isel=isel==it.dataset.it?null:it.dataset.it;render();return}
 if(e.target.id=='sheet')closeSheet()});
document.addEventListener('focusin',e=>{if(e.target.matches('input'))fsnap=JSON.stringify(P)});
document.addEventListener('input',e=>{const el=e.target,v=el.value,ds=el.dataset;
 if(ds.pr!==undefined){const n=+v.replace(/\D/g,'');if(n>0)P.pr[ds.pr]=n;else delete P.pr[ds.pr];el.classList.toggle('miss',!(n>0));const l=mats().find(x=>x.k==ds.pr),sb=document.getElementById('sb_'+ds.pr);if(sb&&l)sb.textContent=money((n||0)*l.q);touch();refreshTotals();return}
 if(ds.x){const x=P.extra.find(i=>i.id==ds.x);if(!x)return;x[ds.f]=ds.f=='p'?(+v.replace(/\D/g,'')||0):ds.f=='q'?(parseFloat(v.replace(',','.'))||0):v;touch();refreshTotals();return}
 if(ds.l){const x=P.lab.find(i=>i.id==ds.l);if(!x)return;x[ds.f]=ds.f=='p'?(+v.replace(/\D/g,'')||0):v;touch();refreshTotals();return}
 const id=el.id;
 if(id.startsWith('d_')){P.doc[id.slice(2)]=v;touch();return}
 if(id=='dsc'||id=='iva'){P[id]=parseFloat(v.replace(',','.'))||0;touch();refreshTotals();return}
 if(id=='nl'){const n=node(sel);if(n){n.l=v;touch();drawPlan()}return}
 if(id=='pn_name'){curPanel().name=v;touch();return}
 if(id=='rk_name'){curRack().name=v;touch();return}
 if(id=='pj_name'){P.name=v;touch();return}
 if(id=='sg_txt'){try{v.trim()?localStorage.setItem('cablea.sug',v):localStorage.removeItem('cablea.sug')}catch(e){}return}});
document.addEventListener('change',e=>{const el=e.target,id=el.id,v=el.value;
 if(id=='sec'){secPick=+v;return}
 if(id.startsWith('rs_')){const r=P.runs.find(x=>x.id==sel);if(!r)return;fsnap=null;const k=id.slice(3);
  change(()=>{if(k=='sy'){r.sy=v;if(v=='dc'){r.v=r.v||48;if(!CE[r.c]?.dc)r.c='pv'}else{delete r.v;if(CE[r.c]?.dc)r.c='nya'}}else if(k=='v')r.v=+v;else if(k=='s')r.s=+v;else{r.c=v;const mx=r.k=='e'&&CE[v]?.max;if(mx&&r.s>mx)r.s=mx}});return}
 if(id=='nw'){const n=node(sel);if(!n)return;fsnap=null;const w=Math.min(1e6,Math.max(0,+v||0));change(()=>{n.w=w});return}
 if(id=='fam_sel'){fam=v;fp=null;render();return}
 if(id.startsWith('fp_')){const k=id.slice(3);fp={...fp,[k]:typeof FAM[fam][k][0]=='number'?+v:v};render();return}
 if(id.startsWith('mp_')){const pn=curPanel(),rs=railOf(msel);if(!rs)return;fsnap=null;const m=pn.rails[rs[0]][rs[1]],k=id.slice(3),nv=typeof FAM[m.t][k][0]=='number'?+v:v,old=m[k];m[k]=nv;const fits=used(pn.rails[rs[0]])<=pn.per;m[k]=old;
  if(!fits){toast('Con ese tamaño no cabe en el riel.');render();return}change(()=>{m[k]=nv});return}
 if(id=='dg_age'||id.startsWith('dgm_')){fsnap=null;const val=v===''?null:Math.max(0,+v);dgSet(d=>{if(id=='dg_age')d.age=Number.isFinite(val)?Math.min(150,val):0;else{const k=id.slice(4);if(val==null||!Number.isFinite(val))delete d.m[k];else d.m[k]=val}});return}
 if(id=='pn_rails'){fsnap=null;const pn=curPanel(),n=+v;if(n>=pn.rails.length){change(()=>{while(pn.rails.length<n)pn.rails.push([])});return}
  const keep=pn.rails.slice(0,n).map(r=>r.slice()),rest=pn.rails.slice(n).flat();for(const m of rest){const t=keep.find(r=>used(r)+mi(m).w<=pn.per);if(!t){toast('Los módulos no caben en menos rieles. Quita algunos primero.');render();return}t.push(m)}
  change(()=>{pn.rails=keep;ri=0});return}
 if(id=='pn_per'){fsnap=null;const pn=curPanel(),n=+v;if(pn.rails.some(r=>used(r)>n)){toast('Hay rieles con más de '+n+' módulos ocupados.');render();return}change(()=>{pn.per=n});return}
 if(id=='rk_size'){fsnap=null;const rk=curRack(),n=+v;if(rk.items.some(x=>x.u+RKI[x.t].h-1>n)){toast('Hay equipos sobre la U '+n+'. Bájalos o quítalos primero.');render();return}change(()=>{rk.size=n});return}
 if(id.startsWith('ps_')){const k=id.slice(3),n=parseFloat(v);if(!(n>=0)||(k=='esc'&&!(n>0)))return;fsnap=null;change(()=>{P[k]=n});return}
 if(fsnap&&fsnap!==JSON.stringify(P)){hist.push(fsnap);fut=[];hdr()}fsnap=null;
 if(id=='pn_name'||id=='rk_name'||id=='pj_name')render()});
document.addEventListener('keydown',e=>{if(e.key=='Escape'&&!$('#sheet').hidden){closeSheet();return}
 if(e.target.matches('input,select,textarea'))return;
 if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()=='z'){e.preventDefault();ACT[e.shiftKey?'redo':'undo']();return}
 if((e.key=='Delete'||e.key=='Backspace')&&view=='plan'&&sel){ACT.delsel()}});
// Difumina el borde derecho de una barra que se desliza cuando quedan opciones fuera de la vista.
function fade(el){if(!el)return;const v=el.scrollWidth<=el.clientWidth+1&&el.scrollHeight>el.clientHeight+1;el.classList.toggle('vert',v);el.classList.toggle('more',v?el.scrollHeight-el.clientHeight-el.scrollTop>4:el.scrollWidth-el.clientWidth-el.scrollLeft>4)}
const fades=()=>{fade($('#tabs'));fade($('.tools'))};
document.addEventListener('scroll',e=>{if(e.target.matches?.('#tabs,.tools'))fade(e.target)},true);
window.addEventListener('resize',()=>{if(view=='doc')fitDocs();fades()});

/* ---------- boot ---------- */
const loc=loadLocal();
if(loc){projects=loc.p.map(clean).filter(Boolean);view=loc.view||'plan';P=projects.find(x=>x.id==loc.cur)||null}
if(!P)P=sample();
stTxt=P.sample?'Ejemplo':'Guardado';
render();
$('#imp').addEventListener('change',async e=>{const f=e.target.files[0];e.target.value='';if(!f)return;
 try{const n=importData(JSON.parse(await f.text()));if(!n){toast('El archivo no trae proyectos nuevos.');return}saveLocal();if(P.sample){P=projects.slice().sort((a,b)=>(b.up||0)-(a.up||0))[0];resetHist()}closeSheet();render();toast(n+(n>1?' proyectos cargados.':' proyecto cargado.'))}
 catch(err){toast('No es un respaldo válido de Cablea.')}});
if('serviceWorker' in navigator&&location.protocol!='file:'){
 // Al llegar una versión nueva, recargar una vez (solo si ya había una versión anterior controlando la página).
 const had=!!navigator.serviceWorker.controller;let reloaded=false;
 navigator.serviceWorker.addEventListener('controllerchange',()=>{if(!had||reloaded)return;reloaded=true;if(tmr){clearTimeout(tmr);saveLocal()}location.reload()});
 addEventListener('load',()=>navigator.serviceWorker.register('./sw.js',{updateViaCache:'none'}).then(r=>r.update()).catch(()=>{}))}
navigator.storage?.persist?.().catch(()=>{});
}
