{
const fM=v=>'$'+(v/1e6).toLocaleString('es-CO',{minimumFractionDigits:1,maximumFractionDigits:1})+' M';
const fN=v=>Math.round(Number(v)).toLocaleString('es-CO');
const fP=v=>(v*100).toLocaleString('es-CO',{maximumFractionDigits:1})+' %';
const num=v=>+v||0;
const MES=['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
const mesTxt=m=>{const [y,mm]=String(m).split('-');return MES[+mm-1]+' '+y.slice(2)};
const fecha=s=>{if(!s)return '';const [y,m,d]=String(s).split('-');return `${+d} ${MES[+m-1]} ${y.slice(2)}`};
const pDate=d3.utcParse('%Y-%m-%d');
const HOY=pDate('2026-11-27');
const COMP=['2026-08','2026-09','2026-10'];
const S={tipo:'Todos',inc:'si',adm:'no',nivel:'2'};
const CT={'Operativo':'#1A5632','Administrativo':'#A9BBC6'};

dash.calc('kpi',{title:'Indicadores generales',description:'Personal activo, horas operativas, costo estimado y MO proyectada de agosto a octubre de 2026 (meses con planillas completas), y MO del presupuesto.',
  inputs:['horas_mes','mo_mensual','personal_cargo','capitulos'],
  fn:(horas,mensual,personal,capitulos)=>{
    const ope=horas.filter(r=>r.tipo==='Operativo');
    const hOrd=ope.reduce((s,r)=>s+(+r.horasOrd||0),0),hExt=ope.reduce((s,r)=>s+(+r.horasExtra||0),0);
    const m=mensual.filter(r=>['2026-08','2026-09','2026-10'].includes(r.mes));
    const gast=m.reduce((s,r)=>s+(+r.gastadoOpe||0),0),proy=m.reduce((s,r)=>s+(+r.proyectado||0),0),inc=m.reduce((s,r)=>s+(+r.proyInclusiones||0),0);
    const act=t=>personal.filter(r=>!t||r.tipo===t).reduce((s,r)=>s+(+r.activos||0),0);
    const mo=capitulos.filter(r=>!String(r.codcap).startsWith('GG')).reduce((s,r)=>s+(+r.moPpto||0),0);
    return [{activos:act(),activosOpe:act('Operativo'),activosAdm:act('Administrativo'),hhOpe:hOrd+hExt,pctExtra:(hOrd+hExt)?hExt/(hOrd+hExt):null,
      gastAgoOct:gast,proyAgoOct:proy,proySinInc:proy-inc,pctProy:proy?gast/proy:null,pctSinInc:(proy-inc)?gast/(proy-inc):null,moPpto:mo}];
  }});

const ok=(el,d)=>{if(d.status==='ok')return true;if(d.status!=='loading'){el.classList.remove('dash-skeleton');el.textContent=d.status==='error'?'No se pudo cargar.':'—'}return false};
const one=(id,field,fmt)=>el=>{const d=dash.data(id);if(!ok(el,d)||d.data==null)return;el.classList.remove('dash-skeleton');const v=Array.isArray(d.data)?d.data[0]?.[field]:d.data;el.textContent=v==null?'—':fmt(v)};
[['t-gast','gastAgoOct',fM],['t-proy','proyAgoOct',fM],['k-act','activos',fN],['k-ope','activosOpe',fN],['k-adm','activosAdm',fN],['k-hh','hhOpe',fN],['k-ext','pctExtra',fP],
 ['k-gast','gastAgoOct',fM],['k-pct','pctProy',fP],['k-pct2','pctSinInc',fP],['k-mo','moPpto',fM],['m-gast','gastAgoOct',fM],['m-proy','proyAgoOct',fM],['m-sin','proySinInc',fM]]
 .forEach(([n,f,fmt])=>dash.draw(n,one('kpi',f,fmt)));

const tipTool=(el,W)=>{const tip=document.createElement('div');tip.className='tip';tip.hidden=true;el.append(tip);
  const show=(ev,lines)=>{tip.replaceChildren();lines.forEach((t,i)=>{const dv=document.createElement('div');if(i===0){const b=document.createElement('b');b.textContent=t;dv.append(b)}else dv.textContent=t;tip.append(dv)});
    tip.hidden=false;const [px,py]=d3.pointer(ev,el);tip.style.left=Math.max(0,Math.min(px+12,W-tip.offsetWidth-4))+'px';tip.style.top=Math.max(0,py-tip.offsetHeight-8)+'px'};
  return {show,hide:()=>{tip.hidden=true}}};
const ejes=(svg,x,y,W,H,m,fx,fy)=>{
  svg.append('g').attr('transform',`translate(${m.l},0)`).call(d3.axisLeft(y).ticks(5).tickSize(-(W-m.l-m.r)).tickFormat(fy)).call(g=>{g.select('.domain').remove();g.selectAll('line').style('stroke','#EDF0EA')});
  svg.append('g').attr('transform',`translate(0,${H-m.b})`).call(d3.axisBottom(x).tickFormat(fx).tickSize(0).tickPadding(8)).call(g=>g.select('.domain').style('stroke','#DDE2DA'))};

// Horas por mes (resumen)
dash.draw('g-horas-mes',el=>{const d=dash.data('horas_mes');if(!ok(el,d))return;el.classList.remove('dash-skeleton');el.replaceChildren();
  const ms=[...new Set(d.data.map(r=>r.mes))].sort();
  const rows=ms.map(m=>{const o={mes:m};for(const t of Object.keys(CT)){const r=d.data.find(x=>x.mes===m&&x.tipo===t);o[t]=r?num(r.horasOrd)+num(r.horasExtra):0;o.completo=r?r.completo:''}o.total=o.Operativo+o.Administrativo;return o});
  const W=el.clientWidth||600,H=260,m={t:20,r:10,b:28,l:52};
  const x=d3.scaleBand().domain(ms).range([m.l,W-m.r]).padding(.28),y=d3.scaleLinear().domain([0,(d3.max(rows,r=>r.total)||1)*1.12]).nice().range([H-m.b,m.t]);
  const svg=d3.select(el).append('svg').attr('height',H).attr('viewBox',`0 0 ${W} ${H}`).attr('role','img').attr('aria-label','Horas-hombre por mes, operativo y administrativo');
  ejes(svg,x,y,W,H,m,mesTxt,v=>fN(v));
  d3.stack().keys(Object.keys(CT))(rows).forEach(s=>svg.append('g').selectAll('rect').data(s).join('rect').attr('x',p=>x(p.data.mes)).attr('width',x.bandwidth()).attr('rx',3)
    .attr('y',p=>y(p[1])).attr('height',p=>Math.max(0,y(p[0])-y(p[1]))).style('fill',CT[s.key]).style('opacity',p=>p.data.completo==='No'?.45:1));
  const t=tipTool(el,W);
  svg.append('g').selectAll('rect').data(rows).join('rect').attr('x',r=>x(r.mes)-x.step()*x.paddingInner()/2).attr('width',x.step()).attr('y',m.t).attr('height',H-m.b-m.t).style('fill','transparent')
    .on('pointermove',(ev,r)=>t.show(ev,[mesTxt(r.mes)+(r.completo==='No'?' · planillas incompletas':''),`Operativo: ${fN(r.Operativo)} h`,`Administrativo: ${fN(r.Administrativo)} h`,`Total: ${fN(r.total)} h`])).on('pointerleave',t.hide)});

// Horas por quincena
dash.draw('g-quincena',el=>{const d=dash.data('horas_quincena');if(!ok(el,d))return;el.classList.remove('dash-skeleton');el.replaceChildren();
  const qs=[...new Set(d.data.map(r=>r.quincena))].sort((a,b)=>+a.slice(2)-+b.slice(2));
  const rows=qs.map(q=>{const f=d.data.filter(r=>r.quincena===q&&(S.tipo==='Todos'||r.tipo===S.tipo));return {q,ord:d3.sum(f,r=>num(r.horasOrd)),ext:d3.sum(f,r=>num(r.horasExtra)),per:d3.sum(f,r=>num(r.personas)),desde:d3.min(f,r=>r.desde),hasta:d3.max(f,r=>r.hasta)}});
  const W=el.clientWidth||600,H=320,m={t:20,r:10,b:28,l:52};
  const x=d3.scaleBand().domain(qs).range([m.l,W-m.r]).padding(.25),y=d3.scaleLinear().domain([0,(d3.max(rows,r=>r.ord+r.ext)||1)*1.12]).nice().range([H-m.b,m.t]);
  const svg=d3.select(el).append('svg').attr('height',H).attr('viewBox',`0 0 ${W} ${H}`).attr('role','img').attr('aria-label','Horas ordinarias y extra por quincena');
  ejes(svg,x,y,W,H,m,v=>v,v=>fN(v));
  svg.append('g').selectAll('rect').data(rows).join('rect').attr('x',r=>x(r.q)).attr('width',x.bandwidth()).attr('rx',3).attr('y',r=>y(r.ord)).attr('height',r=>y(0)-y(r.ord)).style('fill','#1A5632');
  svg.append('g').selectAll('rect').data(rows).join('rect').attr('x',r=>x(r.q)).attr('width',x.bandwidth()).attr('rx',3).attr('y',r=>y(r.ord+r.ext)).attr('height',r=>y(r.ord)-y(r.ord+r.ext)).style('fill','#C98A12');
  if(W>460)svg.append('g').selectAll('text').data(rows).join('text').attr('x',r=>x(r.q)+x.bandwidth()/2).attr('y',r=>y(r.ord+r.ext)-6).attr('text-anchor','middle').style('font-weight',600).style('fill','#3E4A42').text(r=>r.ord+r.ext?fP(r.ext/(r.ord+r.ext)):'');
  const t=tipTool(el,W);
  svg.append('g').selectAll('rect').data(rows).join('rect').attr('x',r=>x(r.q)-x.step()*x.paddingInner()/2).attr('width',x.step()).attr('y',m.t).attr('height',H-m.b-m.t).style('fill','transparent')
    .on('pointermove',(ev,r)=>t.show(ev,[`${r.q} · ${fecha(r.desde)} a ${fecha(r.hasta)}`,`Ordinarias: ${fN(r.ord)} h`,`Extra: ${fN(r.ext)} h (${r.ord+r.ext?fP(r.ext/(r.ord+r.ext)):'—'})`,`Personas: ${fN(r.per)}`])).on('pointerleave',t.hide)});

const cell=(tr,t,cls)=>{const td=tr.insertCell();if(t instanceof Node)td.append(t);else td.textContent=t;if(cls)td.className=cls;return td};
const pill=(t,c)=>{const s=document.createElement('span');s.className='pill '+c;s.textContent=t;return s};
const body=(tb,id,n)=>{const d=dash.data(id);tb.replaceChildren();if(d.status==='ok')return d.data;if(d.status==='error'){const tr=tb.insertRow();const td=tr.insertCell();td.colSpan=n;td.textContent='No se pudo cargar.'}return null};
const tono=p=>p==null?'info':p<=1?'ok':p<=1.1?'warn':'bad';

dash.draw('tb-quincena',tb=>{const rows=body(tb,'horas_quincena',7);if(!rows)return;
  rows.filter(r=>S.tipo==='Todos'||r.tipo===S.tipo).forEach(r=>{const tr=tb.insertRow();tr.dataset.key=`${encodeURIComponent(r.quincena)},${encodeURIComponent(r.tipo)}`;const tot=num(r.horasOrd)+num(r.horasExtra);
    cell(tr,r.quincena);cell(tr,r.tipo);cell(tr,`${fecha(r.desde)} – ${fecha(r.hasta)}`);cell(tr,fN(r.personas),'n');cell(tr,fN(r.horasOrd),'n');cell(tr,fN(r.horasExtra),'n');cell(tr,tot?fP(num(r.horasExtra)/tot):'—','n')})});

dash.draw('g-calidad',el=>{const d=dash.data('calidad_dato');if(!ok(el,d))return;el.classList.remove('dash-skeleton');el.replaceChildren();
  const K=['Con código del presupuesto','Texto libre (asignado aquí)','Sin actividad'],CC=['#1A5632','#C98A12','#B3261E'];
  d.data.forEach(r=>{const tot=K.reduce((s,k)=>s+num(r[k]),0)||1;const row=document.createElement('div');row.className='mrow';const a=document.createElement('span');a.textContent=r.quincena;
    const tr=document.createElement('div');tr.className='track';K.forEach((k,i)=>{const s=document.createElement('i');s.style.width=(num(r[k])/tot*100)+'%';s.style.background=CC[i];s.title=`${k}: ${fN(r[k])} h`;tr.append(s)});
    const b=document.createElement('b');b.className='n';b.textContent=fP(num(r[K[0]])/tot);row.append(a,tr,b);el.append(row)})});

// MO proyectada vs gastada
dash.draw('g-mo',el=>{const d=dash.data('mo_mensual');if(!ok(el,d))return;el.classList.remove('dash-skeleton');el.replaceChildren();
  const rows=d.data.map(r=>({mes:r.mes,proy:num(r.proyectado)-(S.inc==='si'?0:num(r.proyInclusiones))+(S.adm==='si'?num(r.proyADM):0),
    real:r.gastadoOpe===''||r.gastadoOpe==null?null:num(r.gastadoOpe)+(S.adm==='si'?num(r.gastadoAdm):0),dato:r.dato}));
  let ap=0,ar=0;rows.forEach(r=>{ap+=r.proy;r.ap=ap;if(r.real!=null){ar+=r.real;r.ar=ar}});
  const W=el.clientWidth||700,H=360,m={t:20,r:62,b:30,l:56};
  const x=d3.scaleBand().domain(rows.map(r=>r.mes)).range([m.l,W-m.r]).padding(.22);
  const y=d3.scaleLinear().domain([0,(d3.max(rows,r=>Math.max(r.proy,r.real||0))||1)*1.12]).nice().range([H-m.b,m.t]);
  const ya=d3.scaleLinear().domain([0,(d3.max(rows,r=>Math.max(r.ap,r.ar||0))||1)*1.05]).nice().range([H-m.b,m.t]);
  const fy=v=>(v/1e6).toLocaleString('es-CO')+' M';
  const svg=d3.select(el).append('svg').attr('height',H).attr('viewBox',`0 0 ${W} ${H}`).attr('role','img').attr('aria-label','Mano de obra proyectada frente a gastada estimada por mes, junio de 2026 a marzo de 2028');
  ejes(svg,x,y,W,H,m,v=>W<700?MES[+v.split('-')[1]-1].slice(0,1).toUpperCase():mesTxt(v),fy);
  svg.append('g').attr('transform',`translate(${W-m.r},0)`).call(d3.axisRight(ya).ticks(5).tickFormat(fy)).call(g=>{g.select('.domain').remove();g.selectAll('line').remove()});
  svg.append('g').selectAll('rect').data(rows).join('rect').attr('x',r=>x(r.mes)).attr('width',x.bandwidth()).attr('y',r=>y(r.proy)).attr('height',r=>y(0)-y(r.proy)).attr('rx',3).style('fill','#E3E8E1').style('stroke','#9AA7A0').attr('stroke-dasharray','3 2');
  const rr=rows.filter(r=>r.real!=null),bw=x.bandwidth()*.56,bx=r=>x(r.mes)+(x.bandwidth()-bw)/2,cx=r=>x(r.mes)+x.bandwidth()/2;
  svg.append('g').selectAll('rect').data(rr).join('rect').attr('x',bx).attr('width',bw).attr('y',r=>y(r.real)).attr('height',r=>y(0)-y(r.real)).style('fill','#1A5632').style('opacity',r=>r.dato==='Parcial'?.45:1);
  svg.append('path').datum(rows).attr('fill','none').style('stroke','#C98A12').attr('stroke-width',2.5).attr('stroke-dasharray','6 4').attr('d',d3.line().x(cx).y(r=>ya(r.ap)));
  svg.append('path').datum(rr).attr('fill','none').style('stroke','#123D24').attr('stroke-width',2.5).attr('d',d3.line().x(cx).y(r=>ya(r.ar)));
  const t=tipTool(el,W);
  svg.append('g').selectAll('rect').data(rows).join('rect').attr('x',r=>x(r.mes)-x.step()*x.paddingInner()/2).attr('width',x.step()).attr('y',m.t).attr('height',H-m.b-m.t).style('fill','transparent')
    .on('pointermove',(ev,r)=>{const L=[mesTxt(r.mes)+(r.dato==='Parcial'?' · planillas incompletas':''),`Proyectado: ${fM(r.proy)}`];if(r.real!=null){L.push(`Gastado (estimado): ${fM(r.real)}`);if(r.proy)L.push(`Gastado / proyectado: ${fP(r.real/r.proy)}`)}
      L.push(`Acumulado proyectado: ${fM(r.ap)}`);if(r.ar!=null)L.push(`Acumulado gastado: ${fM(r.ar)}`);t.show(ev,L)}).on('pointerleave',t.hide)});

dash.draw('tb-mo-mes',tb=>{const rows=body(tb,'mo_mensual',5);if(!rows)return;
  rows.filter(r=>r.dato).forEach(r=>{const tr=tb.insertRow();tr.dataset.key=r.mes;const p=num(r.proyectado)-(S.inc==='si'?0:num(r.proyInclusiones))+(S.adm==='si'?num(r.proyADM):0);
    const g=num(r.gastadoOpe)+(S.adm==='si'?num(r.gastadoAdm):0);
    cell(tr,mesTxt(r.mes));cell(tr,pill(r.dato,r.dato==='Completo'?'ok':'info'));cell(tr,fM(p),'n');cell(tr,fM(g),'n');const td=cell(tr,'','n');if(p&&r.dato==='Completo')td.append(pill(fP(g/p),tono(g/p)));else td.textContent='—'})});

dash.draw('tb-cap',tb=>{const rows=body(tb,'capitulos',8);if(!rows)return;
  rows.filter(r=>num(r.moPpto)>0||num(r.horas)>0).forEach(r=>{const tr=tb.insertRow();tr.dataset.key=encodeURIComponent(r.codcap);
    cell(tr,r.capitulo);cell(tr,r.frente);cell(tr,num(r.moPpto)?fM(num(r.moPpto)):'Sin MO','n');cell(tr,fN(r.horas),'n');cell(tr,num(r.costoEst)?fM(num(r.costoEst)):'—','n');
    const td=cell(tr,'','n');if(num(r.moPpto)&&num(r.costoEst))td.append(pill(fP(num(r.costoEst)/num(r.moPpto)),num(r.costoEst)/num(r.moPpto)>.5?'warn':'info'));else td.textContent='—';
    cell(tr,fecha(r.inicio));cell(tr,fecha(r.fin))})});

dash.draw('tb-act',tb=>{const rows=body(tb,'actividades_horas',6);if(!rows)return;
  rows.forEach(r=>{const tr=tb.insertRow();tr.dataset.key=encodeURIComponent(r.codact);cell(tr,r.codact);cell(tr,r.actividad);cell(tr,fN(r.horas),'n');cell(tr,fN(r.personas),'n');cell(tr,fM(num(r.costoEst)),'n');cell(tr,num(r.moPpto)?fM(num(r.moPpto)):'Sin MO','n')})});

// Programación
dash.draw('g-gantt',el=>{const d=dash.data('programacion');if(!ok(el,d))return;el.classList.remove('dash-skeleton');el.replaceChildren();
  const rows=d.data.filter(r=>S.nivel==='3'?true:r.nivel==='2'||+r.nivel===2).filter(r=>r.inicio&&r.fin);
  const W=el.clientWidth||600,lw=Math.min(260,W*.38),rh=S.nivel==='3'?24:36,H=rows.length*rh+40,m={t:26,r:14,b:14,l:lw};
  const x=d3.scaleUtc().domain([d3.min(rows,r=>pDate(r.inicio)),d3.max(rows,r=>pDate(r.fin))]).nice(d3.utcMonth).range([m.l,W-m.r]);
  const svg=d3.select(el).append('svg').attr('height',H).attr('viewBox',`0 0 ${W} ${H}`).attr('role','img').attr('aria-label','Programa de obra Da Porto por capítulo');
  svg.append('g').attr('transform',`translate(0,${m.t-6})`).call(d3.axisTop(x).ticks(W<520?4:8).tickFormat(d=>MES[d.getUTCMonth()]+' '+String(d.getUTCFullYear()).slice(2)).tickSize(0)).call(g=>g.select('.domain').remove());
  const g=svg.append('g').selectAll('g').data(rows).join('g').attr('transform',(r,i)=>`translate(0,${m.t+i*rh})`);
  g.append('text').attr('x',r=>+r.nivel===3?12:0).attr('y',rh/2+4).style('font-weight',r=>+r.nivel===2?700:400).style('fill',r=>+r.nivel===2?'#16201A':'#5B665E').style('font-size',S.nivel==='3'?'11px':'12px')
    .text(r=>{const t=r.tarea;const mx=Math.floor(lw/(S.nivel==='3'?6:7));return t.length>mx?t.slice(0,mx-1)+'…':t});
  const col=r=>pDate(r.fin)<HOY?'#7FB08A':pDate(r.inicio)>HOY?'#CFE5D5':'#C98A12';
  g.append('rect').attr('x',r=>x(pDate(r.inicio))).attr('y',5).attr('height',rh-10).attr('rx',4).attr('width',r=>Math.max(3,x(pDate(r.fin))-x(pDate(r.inicio)))).style('fill',col);
  if(HOY>=x.domain()[0]&&HOY<=x.domain()[1]){svg.append('line').attr('x1',x(HOY)).attr('x2',x(HOY)).attr('y1',m.t-4).attr('y2',H-m.b).style('stroke','#B3261E').attr('stroke-dasharray','4 3');svg.append('text').attr('x',x(HOY)+4).attr('y',H-m.b).style('fill','#B3261E').text('hoy')}
  const t=tipTool(el,W);g.on('pointermove',(ev,r)=>t.show(ev,[r.tarea,`${fecha(r.inicio)} → ${fecha(r.fin)}`,pDate(r.fin)<HOY?'Ya debía terminar':pDate(r.inicio)>HOY?'Aún no inicia':'En curso según el programa'])).on('pointerleave',t.hide)});

dash.draw('tb-pers',tb=>{const rows=body(tb,'personal_cargo',4);if(!rows)return;
  rows.forEach(r=>{const tr=tb.insertRow();tr.dataset.key=encodeURIComponent(r.cargo);cell(tr,r.cargo);cell(tr,pill(r.tipo,r.tipo==='Operativo'?'ok':'info'));cell(tr,fN(r.activos),'n');cell(tr,fN(r.retirados),'n')})});

dash.onData(()=>{const d=dash.data('kpi');if(d.status!=='ok'||!d.data)return;const k=d.data[0];
  for(const el of document.querySelectorAll('.mc [data-tono]')){const p=el.dataset.tono==='sin'?k.pctSinInc:k.pctProy;el.className='kpi '+(p==null?'':p<=1?'ok':p<=1.1?'warn':'bad')}});

const secs=()=>document.querySelectorAll('.mc [data-sec]');
function irA(id){let hay=false;for(const s of secs()){s.hidden=s.id!==id;if(s.id===id)hay=true}if(!hay)return;
  for(const b of document.querySelectorAll('.mc .nav [data-tab]'))b.setAttribute('aria-selected',String(b.dataset.tab===id));dash.setLink(id)}
for(const b of document.querySelectorAll('.mc .nav [data-tab]'))b.addEventListener('click',()=>irA(b.dataset.tab));
const chips=(attr,key,draws)=>{for(const b of document.querySelectorAll(`.mc [data-${attr}]`))b.addEventListener('click',()=>{S[key]=b.dataset[attr];
  for(const o of document.querySelectorAll(`.mc [data-${attr}]`))o.setAttribute('aria-pressed',String(o===b));draws.forEach(n=>dash.draw(n))})};
chips('tipo','tipo',['g-quincena','tb-quincena']);chips('inc','inc',['g-mo','tb-mo-mes']);chips('adm','adm',['g-mo','tb-mo-mes']);chips('nivel','nivel',['g-gantt']);
const h=(location.hash||'').slice(1);if(['horas','mo','programa','personal'].includes(h))irA(h);
}
