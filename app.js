'use strict';
const $=s=>document.querySelector(s), $$=s=>[...document.querySelectorAll(s)];
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const money=n=>'$'+Math.round(n||0).toLocaleString('es-CO');
const short=n=>Math.abs(n)>=1e6?'$'+(n/1e6).toLocaleString('es-CO',{maximumFractionDigits:1})+' M':money(n);
const pct=n=>isFinite(n)?(n*100).toLocaleString('es-CO',{maximumFractionDigits:1})+'%':'—';
const dlabel=s=>{const d=new Date(Math.round((s-25569)*864e5));return String(d.getUTCDate()).padStart(2,'0')+'/'+String(d.getUTCMonth()+1).padStart(2,'0')};
const ym=s=>{const d=new Date(Math.round((s-25569)*864e5));return d.getUTCFullYear()*12+d.getUTCMonth()};
const num=v=>typeof v==='number'&&isFinite(v)?v:0;
const store={get(k,d){try{return JSON.parse(localStorage.getItem(k))??d}catch{return d}},set(k,v){try{localStorage.setItem(k,JSON.stringify(v))}catch{}}};

let M=null;
const UI={tab:'vamos',sev:0,cat:'',dsel:0,sinSub:false,fp:'',estado:'',q:{punto:'',vend:'',texto:'',desde:'',hasta:'',grupo:'cliente'},sim:store.get('sim',{}),sel:null,day:null,ar:'',as:'',per:'mes',extra:0};

/* ---------- lectura del Excel ---------- */
function parse(buf){
  const wb=XLSX.read(buf,{type:'array',cellFormula:false,cellHTML:false,cellText:false});
  const find=n=>{const k=wb.SheetNames.find(s=>s.trim().toLowerCase()===n.toLowerCase());if(!k)throw new Error('Falta la hoja "'+n+'"');return XLSX.utils.sheet_to_json(wb.Sheets[k],{header:1,raw:true,defval:null,range:'A1:'+XLSX.utils.encode_cell({r:XLSX.utils.decode_range(wb.Sheets[k]['!ref']).e.r,c:25})})};
  const panel=find('Panel'), ej=find('ejecucion'), dh=find('Dias Habiles'), par=find('Parametros'), mt=find(wb.SheetNames.some(n=>n.trim().toLowerCase()==='comisiones')?'comisiones':'metas');
  const H=ej[0].map(h=>String(h||'').trim().toLowerCase());
  const col=n=>{const i=H.findIndex(h=>h.startsWith(n));if(i<0)throw new Error('En "ejecucion" falta la columna '+n);return i};
  const c={v:col('vendedor'),doc:col('documento'),f:col('fecha'),t:col('tercero'),d:col('descrip'),q:col('cantidad'),n:col('venta neta'),tipo:col('tipo doc'),k:col('clave'),a:col('área')};
  let rows=ej.slice(1).filter(r=>r[c.v]&&typeof r[c.f]==='number').map(r=>({v:r[c.v],doc:r[c.doc],f:Math.floor(r[c.f]),t:r[c.t]||'',d:r[c.d]||'',q:num(r[c.q]),n:num(r[c.n]),tipo:r[c.tipo],k:String(r[c.k]||''),a:String(r[c.a]||'')}));
  if(!rows.length)throw new Error('La hoja "ejecucion" no tiene ventas');
  const max=rows.reduce((m,r)=>Math.max(m,r.f),0), mes=ym(max);
  rows=rows.filter(r=>ym(r.f)===mes);
  const subV=new Set(rows.filter(r=>SUB.test(r.a)).map(r=>r.v));rows=rows.filter(r=>!SUB.test(r.a));
  const days=dh.slice(13,44).filter(r=>typeof r[1]==='number').map(r=>({f:r[1],tipo:r[3],w:num(r[4])}));
  if(!days.length||ym(days[0].f)!==mes)throw new Error('Los días hábiles no corresponden al mes de las ventas. Abra el Excel, deje que recalcule y guarde.');
  const corte=Math.min(max,days[days.length-1].f);
  const total=days.reduce((s,d)=>s+d.w,0), trans=days.filter(d=>d.f<=corte).reduce((s,d)=>s+d.w,0);
  // tablas del Panel
  const hp=panel.findIndex(r=>r[1]==='Punto'&&r[2]==='Meta mes'), ha=panel.findIndex(r=>r[1]==='Punto'&&r[2]==='Asesor');
  if(hp<0||ha<0)throw new Error('No encontré las tablas de puntos y asesores en "Panel"');
  const puntos=[];let tot=null,subP={venta:0,meta:0,proy:0},nsP={venta:0,meta:0,proy:0};
  for(let i=hp+1;i<ha;i++){const r=panel[i];if(!r[1])continue;if(String(r[1]).startsWith('Total')){tot=r;break}if(SUB.test(r[1]))subP={venta:num(r[4]),meta:num(r[2]),proy:num(r[6])};else{puntos.push({p:r[1],meta:num(r[2])});nsP.venta+=num(r[4]);nsP.meta+=num(r[2]);nsP.proy+=num(r[6])}}
  if(!tot)throw new Error('Falta la fila "Total equipo" en Panel (¿el Excel se guardó sin recalcular?)');
  const lineas=[];
  for(let i=ha+1;i<panel.length;i++){const r=panel[i];if(!r[1]||!r[2])break;if(SUB.test(r[1]))continue;lineas.push({p:r[1],n:r[2],meta:num(r[3]),key:r[1]+'|'+r[2]})}
  // semáforo y comisiones
  const pv=label=>{const r=par.find(r=>String(r[7]||'').startsWith(label));return r?r[8]:null};
  const verde=pv('Verde')??1, amarillo=pv('Amarillo')??0.85;
  const hc=par.findIndex(r=>r[0]==='Punto / Cumplimiento');
  const escala={};if(hc>=0){const th=par[hc].slice(1,5),fl=[];for(let i=hc+1;i<par.length&&par[i][0]&&typeof par[i][1]==='number';i++)fl.push(i);const vivos=[0,1,2,3].filter(j=>typeof th[j]==='number'&&fl.some(i=>typeof par[i][1+j]==='number'));for(const i of fl)escala[par[i][0]]=vivos.map(j=>[num(th[j]),num(par[i][1+j])])}
  let lider=null;const th=mt[1],pc=mt[2];
  if(th&&pc&&String(mt[0][12]||'').startsWith('Líder'))lider={punto:'Placa Centro',esc:[14,15,16,17,18].map(j=>[num(th[j]),num(pc[j])/100])};
  const festivos=par.slice(17).map(r=>r[0]).filter(v=>typeof v==='number');
  const mesMeta=String(mt[0][1]||''),mesAviso=String(mt[0][2]||'');
  const sinSub=Math.abs(num(tot[4])-nsP.venta)<2&&Math.abs(num(tot[6])-nsP.proy)<2; /* el total del Panel puede excluir o incluir Subdistribución */
  const xl={venta:sinSub?num(tot[4]):num(tot[4])-subP.venta,meta:sinSub?num(tot[2]):num(tot[2])-subP.meta,proy:sinSub?num(tot[6]):num(tot[6])-subP.proy,com:num(panel[9]&&panel[9][5])};
  const metasHoja=(()=>{const k=wb.SheetNames.find(x=>x.trim().toLowerCase()==='metas');if(!k)return null;const r=XLSX.utils.sheet_to_json(wb.Sheets[k],{header:1,raw:true,defval:null});const hi=r.findIndex(x=>x[0]==='Área'&&x[1]==='Línea');if(hi<0)return null;const meses=r[hi].slice(2).map(x=>String(x||'').trim()).filter(Boolean);const filas=[];for(let i=hi+1;i<r.length;i++){const x=r[i];if(!x[0]||/^control/i.test(String(x[0]))||x[1]==='Diferencia')break;filas.push({p:String(x[0]).trim(),n:String(x[1]||'').trim(),v:meses.map((_,j)=>typeof x[2+j]==='number'?x[2+j]:null)})}return {meses,filas}})();
  return {metasHoja,festivos,mesMeta,mesAviso,all:rows.filter(r=>r.f<=corte),rows:rows.filter(r=>r.f<=corte),max:corte,days,corte,total,trans,rest:total-trans,puntos,lineas,verde,amarillo,escala,lider,xl,subV};
}

/* ---------- cálculos ---------- */
const esEquipo=p=>/pelet|artes/i.test(String(p||''));
const rate=(esc,c)=>(esc||[]).reduce((a,[t,p])=>c+1e-9>=t?p:a,0);
const estado=(meta,proy)=>!meta?['Sin meta','n']:proy/meta>=M.verde?['En meta','g']:proy/meta>=M.amarillo?['En riesgo','y']:['Crítico','r'];
function calc(meta,venta){
  const esp=meta*M.trans/M.total, proy=M.trans?venta/M.trans*M.total:0, falta=Math.max(meta-venta,0);
  return {meta,venta,esp,proy,falta,vsEsp:esp?venta/esp:NaN,av:meta?venta/meta:NaN,pp:meta?proy/meta:NaN,dia:M.rest?falta/M.rest:falta,est:estado(meta,proy)};
}
const sum=(a,f)=>a.reduce((s,x)=>s+f(x),0);
function model(sim){
  const ov=sim?UI.sim:{};
  const lineas=M.lineas.map(l=>{const meta=ov[l.key]??l.meta;const r=calc(meta,sum(M.rows.filter(x=>x.k===l.key),x=>x.n));
    r.com=meta?rate(M.escala[l.p],r.av)*r.venta:0;r.comx=meta?rate(M.escala[l.p],r.pp)*r.proy:0;return {...l,...r}});
  const puntos=M.puntos.map(p=>{const ls=lineas.filter(l=>l.p===p.p);
    const base=sum(M.lineas.filter(l=>l.p===p.p),l=>l.meta), cambio=sum(ls,l=>l.meta)-base;
    const r=calc(Math.max(p.meta+cambio,0),sum(M.rows.filter(x=>x.a===p.p),x=>x.n));
    let otC=0,otX=0;
    if(esEquipo(p.p)){ /* meta global: el punto cumple o no cumple; el pago se reparte por igual entre las personas del equipo (incluida la fila «Otros») */
      const mi=ls.filter(l=>!/vacante/i.test(l.n)),hayOt=mi.some(l=>/^otros$/i.test(l.n)),n=Math.max(mi.length+(hayOt?0:1),1),esc_=M.escala[p.p];
      const pool=r.meta?rate(esc_,r.av)*r.venta:0,poolx=r.meta?rate(esc_,r.pp)*r.proy:0;
      for(const l of ls){const m=mi.includes(l);l.eq={n,av:r.av,pp:r.pp,meta:r.meta,venta:r.venta,pool,poolx};l.com=m?pool/n:0;l.comx=m?poolx/n:0}
      if(!hayOt){otC=pool/n;otX=poolx/n}
    }

    r.com=sum(ls,l=>l.com)+otC;r.comx=sum(ls,l=>l.comx)+otX;
    const esLider=M.lider&&M.lider.punto===p.p&&r.meta;
    r.lider=esLider?rate(M.lider.esc,r.av)*r.venta:0;r.com+=r.lider;r.comx+=esLider?rate(M.lider.esc,r.pp)*r.proy:0;
    return {...p,...r}});
  const inc=puntos.filter(p=>!(UI.sinSub&&!p.meta));
  const t=calc(sum(inc,p=>p.meta),sum(inc,p=>p.venta));t.com=sum(puntos,p=>p.com);t.comx=sum(puntos,p=>p.comx);
  return {lineas,puntos,t};
}

/* ---------- vistas ---------- */
const badge=e=>`<span class="b ${e[1]}">${{g:'✓',y:'▲',r:'✕',n:'•'}[e[1]]} ${e[0]}</span>`;
const bar=(v,e,mark,txt)=>`<div class="bar${txt?' det':''}"><i class="${e[1]}${txt&&(v||0)<.22?' lo':''}" style="width:${Math.max(0,Math.min((v||0)*100,100))}%">${txt?`<b>${txt}</b>`:''}</i>${mark!=null?`<u style="left:${Math.min(mark*100,100)}%"></u>`:''}</div>`;
const kpi=(l,v,s,cls='')=>`<div class="kpi ${cls}"><small>${l}</small><b>${v}</b><span>${s}</span></div>`;
const opts=(a,s)=>a.map(x=>`<option ${x===s?'selected':''} value="${esc(x)}">${esc(x)}</option>`).join('');
function alerts(m){
  const a=[];
  const sm=m.puntos.filter(p=>!p.meta&&p.venta);
  if(sm.length){const con=calc(m.t.meta,sum(m.puntos.filter(p=>p.meta),p=>p.venta));
    a.push(`<b>${esc(sm.map(p=>p.p).join(', '))}</b> vende ${short(sum(sm,p=>p.venta))} y no tiene meta. Sumándolo, el equipo proyecta <b>${pct(calc(m.t.meta,sum(m.puntos,p=>p.venta)).pp)}</b>; sin él, <b>${pct(con.pp)}</b>.`)}
  m.lineas.filter(l=>l.meta&&/vacante/i.test(l.n)).forEach(l=>a.push(`${esc(l.p)}: cuota vacante de ${short(l.meta)} sin responsable.`));
  const cero=M.days.filter(d=>d.f<=M.corte&&d.w>0&&!M.rows.some(r=>r.f===d.f));
  if(cero.length)a.push(`Días hábiles sin ventas registradas: <b>${cero.map(d=>dlabel(d.f)).join(', ')}</b>. Verifique si falta cargar información.`);
  const sa=sum(M.rows.filter(r=>!M.puntos.some(p=>p.p===r.a)),r=>r.n);if(sa)a.push(`${money(sa)} en ventas sin punto asignado (hoja Asesores).`);
  return a.length?`<div class="card warn"><h3>Alertas</h3><ul>${a.map(x=>`<li>${x}</li>`).join('')}</ul></div>`:'';
}
/* alcance seleccionado: equipo, área o asesor */
function scope(){
  const m=model(),l=UI.as&&m.lineas.find(x=>x.key===UI.as),p=!l&&UI.ar&&m.puntos.find(x=>x.p===UI.ar);
  const sinMeta=a=>UI.sinSub&&!(M.puntos.find(x=>x.p===a)||{}).meta;
  const inc=l?r=>r.k===l.key:p?r=>r.a===p.p:r=>!sinMeta(r.a);
  const s=l?{...l,name:l.n+' · '+l.p}:p?{...p,name:p.p}:{...m.t,name:'Todo el equipo'};
  return {...s,m,inc,linea:l,rows:M.rows.filter(inc)};
}
function serie(s){
  let av=0,ae=0;const byDay=new Map();s.rows.forEach(r=>byDay.set(r.f,(byDay.get(r.f)||0)+r.n));
  return M.days.map(d=>{const md=s.meta*d.w/M.total,v=byDay.get(d.f)||0,past=d.f<=M.corte;ae+=md;if(past)av+=v;return {f:d.f,w:d.w,md,v,ae,av:past?av:null,past}});
}
function timeline(s){
  const D=serie(s),ult=D.filter(d=>d.past).length-1,ritmo=M.trans?s.venta/M.trans:0;
  let acum=0;const tw=D.map((d,i)=>{if(i>ult)acum+=d.w;return acum});
  const proy=D.map((d,i)=>i<ult?null:s.venta+ritmo*tw[i]);
  const need=D.map((d,i)=>i<ult||!s.meta?null:s.venta+(M.rest?Math.max(s.meta-s.venta,0)/M.rest*tw[i]:0));
  const W=900,H=300,L=64,R=92,B=24,top=Math.max(s.meta,s.proy,s.venta,1)*1.08,X=i=>L+i*(W-L-R)/(D.length-1),Y=v=>H-B-v/top*(H-B-10);
  const path=a=>a.map((v,i)=>v==null?'':(a[i-1]==null?'M':'L')+X(i).toFixed(1)+' '+Y(v).toFixed(1)).join('');
  const ends=[[proy.at(-1),'Proyección '],...(s.meta?[[s.meta,'Meta ']]:[])].sort((a,b)=>b[0]-a[0]);
  let last=-99;const lbl=ends.map(([v,t])=>{const y=Math.max(Y(v),last+26);last=y;return `<text x="${W-R+6}" y="${y}">${t}</text><text x="${W-R+6}" y="${y+12}" class="val">${short(v)}</text>`}).join('');
  const step=(W-L-R)/(D.length-1);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Línea de tiempo de venta, meta y proyección">
  ${[0,.25,.5,.75,1].map(q=>`<line x1="${L}" x2="${W-R}" y1="${Y(top*q)}" y2="${Y(top*q)}" class="gr"/><text x="${L-6}" y="${Y(top*q)+4}" text-anchor="end">${short(top*q)}</text>`).join('')}
  ${D.map((d,i)=>i%5?'':`<text x="${X(i)}" y="${H-6}" text-anchor="middle">${dlabel(d.f)}</text>`).join('')}
  <line x1="${X(ult)}" x2="${X(ult)}" y1="8" y2="${H-B}" class="gr" style="stroke:#8a8f98"/><text x="${X(ult)+4}" y="16">corte</text>
  <path d="${path(D.map(d=>s.meta?d.ae:null))}" class="le"/><path d="${path(need)}" class="ln"/><path d="${path(proy)}" class="lp"/><path d="${path(D.map(d=>d.av))}" class="lr" fill="none"/>
  ${ult>=0?`<circle cx="${X(ult)}" cy="${Y(s.venta)}" r="5" class="pt"/>`:''}${lbl}
  ${D.map((d,i)=>`<rect class="hit" x="${X(i)-step/2}" y="0" width="${step}" height="${H-B}" ${d.past?`data-day="${d.f}"`:''} data-tip="${dlabel(d.f)}|${d.past?'Vamos: '+money(d.av)+'|Venta del día: '+money(d.v):'Proyectado: '+money(proy[i])}${s.meta?'|Deberíamos ir: '+money(d.ae):''}"/>`).join('')}</svg>
  <div class="leg"><span class="k1"></span>Cómo vamos <span class="k2"></span>Cómo deberíamos ir <span class="kp"></span>Proyección al ritmo actual <span class="kn"></span>Camino para cumplir</div>`;
}
function diario(s){
  const D=serie(s);
  const W=560,H=240,L=64,B=24,top=Math.max(...D.map(d=>Math.max(d.v,d.md)),1)*1.3,bw=(W-L-8)/D.length,Y=v=>H-B-Math.max(v,0)/top*(H-B-8);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Venta diaria frente a meta diaria">
  ${[0,.5,1].map(q=>`<line x1="${L}" x2="${W-8}" y1="${Y(top*q)}" y2="${Y(top*q)}" class="gr"/><text x="${L-6}" y="${Y(top*q)+4}" text-anchor="end">${short(top*q)}</text>`).join('')}
  ${D.map((d,i)=>{const x=L+i*bw,y=Y(d.v),h=H-B-y,r=Math.min(4,h,bw/3);return (d.past&&h>0?`<path d="M${x+2} ${H-B}V${y+r}q0-${r} ${r}-${r}H${x+bw-2-r}q${r} 0 ${r} ${r}V${H-B}Z" fill="${!s.meta||!d.md?'#2a78d6':d.v>=d.md?'#1baf7a':d.v>=d.md*.85?'#eda100':'#d03b3b'}"/>`+(d.v>0?`<text transform="rotate(-90 ${x+bw/2+3} ${y-4})" x="${x+bw/2+3}" y="${y-4}" style="font-size:9px;font-weight:700;fill:#17241f;paint-order:stroke;stroke:#fff;stroke-width:3px">${short(d.v).replace(' M','M')}</text>`:''):'')+(s.meta&&d.md?`<line x1="${x+1}" x2="${x+bw-1}" y1="${Y(d.md)}" y2="${Y(d.md)}" stroke="#17241f" stroke-width="2"/>`:'')+(i%7?'':`<text x="${x+bw/2}" y="${H-6}" text-anchor="middle">${dlabel(d.f)}</text>`)+`<rect class="hit" x="${x}" y="0" width="${bw}" height="${H-B}" ${d.past?`data-day="${d.f}"`:''} data-tip="${dlabel(d.f)}|Venta: ${d.past?money(d.v):'pendiente'}|Meta del día: ${money(d.md)}"/>`}).join('')}</svg>
  <div class="leg"><span style="background:#1baf7a"></span>Cumplió la meta del día <span style="background:#eda100"></span>Entre 85% y 100% <span style="background:#d03b3b"></span>Por debajo del 85% <span style="background:#17241f"></span>Meta del día</div>`;
}
function gauge(s){
  const v=s.meta?Math.min(s.pp,1.3):0,R=90,cx=120,cy=110,pt=(f,r=R)=>[cx-r*Math.cos(Math.PI*f/1.3),cy-r*Math.sin(Math.PI*f/1.3)];
  const arc=(a,b)=>`M${pt(a)}A${R} ${R} 0 0 1 ${pt(b)}`,col={g:'#0ca30c',y:'#fab219',r:'#d03b3b',n:'#8a8f98'}[s.est[1]];
  return `<svg viewBox="0 0 240 140" style="max-width:340px;display:block;margin:auto" role="img" aria-label="Proyección ${pct(s.pp)} de la meta">
  <path d="${arc(0,1.3)}" fill="none" stroke="#e8edeb" stroke-width="18"/>${v>0?`<path d="${arc(0,v)}" fill="none" stroke="${col}" stroke-width="18"/>`:''}
  <line x1="${pt(1,76)[0]}" y1="${pt(1,76)[1]}" x2="${pt(1,104)[0]}" y2="${pt(1,104)[1]}" stroke="#17241f" stroke-width="3"/><text x="${pt(1,114)[0]}" y="${pt(1,114)[1]}" text-anchor="middle">100%</text>
  <text x="${cx}" y="${cy-8}" text-anchor="middle" style="font-size:28px;font-weight:700;fill:#17241f">${s.meta?pct(s.pp):'—'}</text><text x="${cx}" y="${cy+12}" text-anchor="middle">proyección de cierre</text></svg><div style="text-align:center">${badge(s.est)}</div>`;
}
function gaugeAv(p){
  const r=p.esp?p.venta/p.esp:0,e=estado(p.esp,p.venta),v=Math.min(r,1.3),R=90,cx=120,cy=110,pt=(f,r2=R)=>[cx-r2*Math.cos(Math.PI*f/1.3),cy-r2*Math.sin(Math.PI*f/1.3)];
  const arc=(a,b)=>`M${pt(a)}A${R} ${R} 0 0 1 ${pt(b)}`,col={g:'#0ca30c',y:'#fab219',r:'#d03b3b',n:'#8a8f98'}[e[1]];
  return `<svg viewBox="0 0 240 140" style="max-width:340px;display:block;margin:auto" role="img" aria-label="Llevamos ${pct(r)} de lo que deberíamos llevar">
  <path d="${arc(0,1.3)}" fill="none" stroke="#e8edeb" stroke-width="18"/>${v>0?`<path d="${arc(0,v)}" fill="none" stroke="${col}" stroke-width="18"/>`:''}
  <line x1="${pt(1,76)[0]}" y1="${pt(1,76)[1]}" x2="${pt(1,104)[0]}" y2="${pt(1,104)[1]}" stroke="#17241f" stroke-width="3"/><text x="${pt(1,114)[0]}" y="${pt(1,114)[1]}" text-anchor="middle">100%</text>
  <text x="${cx}" y="${cy-8}" text-anchor="middle" style="font-size:28px;font-weight:700;fill:#17241f">${p.esp?pct(r):'—'}</text><text x="${cx}" y="${cy+12}" text-anchor="middle">de lo que deberíamos llevar</text></svg>
  <div style="text-align:center"><span class="b ${e[1]}">${{g:'✓ Al día',y:'▲ Algo atrasado',r:'✕ Atrasado',n:'• Sin meta'}[e[1]]}</span><div class="nota" style="margin-top:6px">Llevamos <b>${money(p.venta)}</b> de <b>${money(p.esp)}</b></div></div>`;
}
function gaugeReal(p){
  const r=p.meta?p.venta/p.meta:0,e=estado(p.esp,p.venta),v=Math.min(r,1.3),R=90,cx=120,cy=110,pt=(f,r2=R)=>[cx-r2*Math.cos(Math.PI*f/1.3),cy-r2*Math.sin(Math.PI*f/1.3)];
  const arc=(a,b)=>`M${pt(a)}A${R} ${R} 0 0 1 ${pt(b)}`,col={g:'#0ca30c',y:'#fab219',r:'#d03b3b',n:'#8a8f98'}[e[1]],f=p.meta?Math.min(p.esp/p.meta,1.3):0;
  return `<svg viewBox="0 0 240 140" style="max-width:340px;display:block;margin:auto" role="img" aria-label="Llevamos vendido ${pct(r)} de la meta del mes">
  <path d="${arc(0,1.3)}" fill="none" stroke="#e8edeb" stroke-width="18"/>${v>0?`<path d="${arc(0,v)}" fill="none" stroke="${col}" stroke-width="18"/>`:''}
  <line x1="${pt(1,76)[0]}" y1="${pt(1,76)[1]}" x2="${pt(1,104)[0]}" y2="${pt(1,104)[1]}" stroke="#17241f" stroke-width="3"/><text x="${pt(1,114)[0]}" y="${pt(1,114)[1]}" text-anchor="middle">100%</text>
  ${f>0?`<line x1="${pt(f,74)[0]}" y1="${pt(f,74)[1]}" x2="${pt(f,106)[0]}" y2="${pt(f,106)[1]}" stroke="#2a78d6" stroke-width="3" stroke-dasharray="3 2"/>`:''}
  <text x="${cx}" y="${cy-8}" text-anchor="middle" style="font-size:28px;font-weight:700;fill:#17241f">${p.meta?pct(r):'—'}</text><text x="${cx}" y="${cy+12}" text-anchor="middle">de la meta, vendido a hoy</text></svg>
  <div style="text-align:center"><span class="b ${e[1]}">${{g:'✓ Al día',y:'▲ Algo atrasado',r:'✕ Atrasado',n:'• Sin meta'}[e[1]]}</span><div class="nota" style="margin-top:6px">Llevamos <b>${money(p.venta)}</b> · debería ir en <b style="color:#2a78d6">${money(p.esp)}</b> (línea azul)</div></div>`;
}
function periodo(s){
  const dow=f=>(new Date(Math.round((f-25569)*864e5)).getUTCDay()+6)%7;
  const ini={dia:M.corte,semana:M.corte-dow(M.corte),mes:M.days[0].f}[UI.per];
  const v=sum(s.rows.filter(r=>r.f>=ini),r=>r.n),mt=s.meta*sum(M.days.filter(d=>d.f>=ini&&d.f<=M.corte),d=>d.w)/M.total;
  return `<div class="card"><h3>Desempeño del período <span class="seg">${[['dia','Día'],['semana','Semana'],['mes','Mes a la fecha']].map(([k,t])=>`<button data-per="${k}" class="${UI.per===k?'on':''}">${t}</button>`).join(' ')}</span></h3>
  <p>${dlabel(ini)} a ${dlabel(M.corte)}: vendido <b>${money(v)}</b>${s.meta?` de <b>${money(mt)}</b> que tocaba (${mt?pct(v/mt):'—'}). ${v>=mt?'Por encima en '+money(v-mt):'Faltan '+money(mt-v)}.`:' (sin meta).'}</p>${s.meta?bar(mt?v/mt:0,[0,v>=mt*M.verde?'g':v>=mt*M.amarillo?'y':'r']):''}</div>`;
}
const rank=(items,attr)=>{const max=Math.max(...items.map(x=>x.pp||0),1.2);return items.sort((a,b)=>(b.pp||0)-(a.pp||0)).map(x=>`<div class="row" ${attr(x)} data-tip="${esc(x.n||x.p)}|Vamos: ${money(x.venta)}|Deberíamos ir: ${money(x.esp)}|Proyección: ${money(x.proy)}"><span>${esc(x.n||x.p)}</span>${bar((x.pp||0)/max,x.est,1/max,x.meta?pct(x.pp):'')}<em>${x.meta?pct(x.pp):'Sin meta'} ${badge(x.est).replace(/ (En meta|En riesgo|Crítico|Sin meta)</,'<')}</em></div>`).join('')};
const celda=v=>Math.abs(v)<1?'0':Math.abs(v)>=999500?(v/1e6).toLocaleString('es-CO',{maximumFractionDigits:1})+' M':Math.abs(v)>=1000?Math.round(v/1000).toLocaleString('es-CO')+' mil':Math.round(v).toLocaleString('es-CO');
/* ventas de personas sin línea de meta: en el Excel quedan como "Otros" (suman al área y al equipo) */
function otros(){
  const conMeta=new Set(M.lineas.map(l=>l.key));
  return M.rows.filter(x=>!conMeta.has(x.k)&&(!UI.ar||x.a===UI.ar)&&!(UI.sinSub&&!(M.puntos.find(p=>p.p===x.a)||{}).meta));
}
const areaDe=x=>x.a||'Sin asignar';
function otrosCard(){
  if(UI.as)return '';
  const rs=otros();if(!rs.length)return '';
  const todas=M.rows.filter(x=>(!UI.ar||x.a===UI.ar)&&!(UI.sinSub&&!(M.puntos.find(p=>p.p===x.a)||{}).meta)),total=sum(rs,x=>x.n),venta=sum(todas,x=>x.n);
  const conMeta=new Set(M.lineas.map(l=>l.key)),tienen=new Set(M.rows.filter(x=>conMeta.has(x.k)).map(x=>x.v));
  const per=group(rs,x=>x.v+'\u0001'+areaDe(x)),areas=[...new Set(todas.map(areaDe))].map(a=>{const t=sum(todas.filter(x=>areaDe(x)===a),x=>x.n),o=sum(rs.filter(x=>areaDe(x)===a),x=>x.n);return {a,t,o}}).filter(x=>x.o).sort((a,b)=>b.o-a.o);
  return `<div class="card otros"><h3>Otros: ventas de personas sin meta <small>(suman al área y al equipo · clic en una persona para ver su venta)</small></h3>
  <p class="big"><b>${money(total)}</b> · ${venta?pct(total/venta):'—'} de la venta${UI.ar?' de '+esc(UI.ar):''}</p>
  <div class="sc"><table><tr><th>Área</th><th>Vendido por asesores con meta</th><th>Vendido en Otros</th><th>Total del área</th></tr>${areas.map(x=>`<tr data-punto="${esc(x.a)}"><td>${esc(x.a)}</td><td>${money(x.t-x.o)}</td><td><b>${money(x.o)}</b></td><td>${money(x.t)}</td></tr>`).join('')}</table></div>
  <div class="sc"><table><tr><th>Persona</th><th>Área donde suma</th><th>Venta</th><th>% de Otros</th><th>Documentos</th></tr>${per.map(o=>{const [v,a]=o.k.split('\u0001');return `<tr data-f="mv:${esc(v)}"><td>${esc(v)}${tienen.has(v)?' <small>(antes de cambiar de área)</small>':''}</td><td>${esc(a)}</td><td>${money(o.n)}</td><td>${total?pct(o.n/total):'—'}</td><td>${o.docs.size}</td></tr>`}).join('')}</table></div></div>`;
}
/* filas "Otros" del mapa diario */
function filasOtros(){
  if(UI.as||UI.estado&&UI.estado!=='Sin meta')return '';
  const rs=otros();
  return [...new Set(rs.map(areaDe))].map(a=>`<tr class="fo" data-punto="${esc(a)}"><td>Otros (sin meta)</td><td>${esc(a)}</td><td>—</td><td>${short(sum(rs.filter(x=>areaDe(x)===a),x=>x.n))}</td><td>—</td><td>—</td><td>—</td><td>${badge(['Sin meta','n'])}</td><td></td></tr>`).join('');
}
function calorOtros(ds){
  if(UI.as)return '';
  const rs=otros();
  return [...new Set(rs.map(areaDe))].map(a=>{let ceros=0;const tds=ds.map(d=>{const v=sum(rs.filter(x=>x.f===d.f&&areaDe(x)===a),x=>x.n);if(v<1)ceros++;return `<td><i style="background:${v<1?'#000':'#d5dcda'};color:${v<1?'#fff':'#17241f'}" data-day="${d.f}" data-tip="Otros · ${esc(a)} · ${dlabel(d.f)}|Venta: ${money(v)}|Sin meta asignada">${celda(v)}</i></td>`}).join('');return `<tr class="fo"><td>Otros · ${esc(a)}</td>${tds}<td class="ceros">${ceros}</td></tr>`}).join('');
}
function calor(lines){
  const ds=M.days.filter(d=>d.f<=M.corte&&d.w>0);
  /* [fondo, texto] según el cumplimiento del día; negro = no vendió */
  const color=(v,q)=>v<1?['#000','#fff']:[['#d03b3b','#fff'],['#ec9a9a','#17241f'],['#f0efec','#17241f'],['#86b6ef','#17241f'],['#2a78d6','#fff']][q<.4?0:q<.85?1:q<1.15?2:q<1.6?3:4];
  return `<div class="sc"><table class="heat"><tr><th>Asesor</th>${ds.map(d=>`<th>${wd(d.f)} ${dlabel(d.f).slice(0,2)}</th>`).join('')}<th>Días en 0</th></tr>${lines.filter(l=>l.meta).map(l=>{let ceros=0;const tds=ds.map(d=>{const v=sum(M.rows.filter(r=>r.f===d.f&&r.k===l.key),r=>r.n),md=l.meta*d.w/M.total,[bg,fg]=color(v,v/md);if(v<1)ceros++;return `<td><i style="background:${bg};color:${fg}" data-day="${d.f}" data-tip="${esc(l.n)} · ${dlabel(d.f)}|Venta: ${money(v)}|Meta del día: ${money(md)}|${pct(v/md)}">${celda(v)}</i></td>`}).join('');return `<tr><td data-line="${esc(l.key)}">${esc(l.n)}</td>${tds}<td class="ceros">${ceros}</td></tr>`}).join('')}${calorOtros(ds)}</table></div>
  <div class="leg"><span style="background:#000"></span>sin ventas (0) <span style="background:#d03b3b"></span>menos de 40% <span style="background:#ec9a9a"></span>40–85% <span style="background:#f0efec;outline:1px solid #c3cbc8"></span>cerca de la meta <span style="background:#86b6ef"></span>115–160% <span style="background:#2a78d6"></span>más de 160% de la meta del día <span style="background:#d5dcda"></span>Otros (sin meta)</div>`;
}
/* comisiones */
function extraHTML(){
  const s=scope();if(!s.linea||!s.meta)return '';
  const q=s.linea.eq,total=(q?q.venta:s.venta)+UI.extra,av=total/(q?q.meta:s.meta),c=rate(M.escala[s.linea.p],av)*total/(q?q.n||1:1);
  return q?`<p>Si el punto vende <b>${money(UI.extra)}</b> más, queda en <b>${money(total)}</b> (${pct(av)} de la meta global) y a cada integrante le tocaría <b style="font-size:22px">${money(c)}</b></p>`:`<p>Si vendo <b>${money(UI.extra)}</b> más de lo que llevo, quedo en <b>${money(total)}</b> (${pct(av)} de la meta) y mi comisión sería <b style="font-size:22px">${money(c)}</b></p>`;
}
function tiers(esc_,meta,venta,proy,n=1){
  if(!meta)return '<p>Sin meta asignada: no hay comisión calculable.</p>';
  if(!esc_.some(([,p])=>p))return '<p>El Excel no tiene porcentaje de comisión definido para esta área.</p>';
  const pp=venta/meta,act=esc_.filter(([t])=>pp+1e-9>=t).length-1;
  return `<div class="sc"><table class="tiers"><tr><th>Si llego a</th><th>Debo vender</th><th>Me falta</th><th>Por día desde hoy</th><th>% comisión</th><th>${n>1?'Ganaría c/u':'Ganaría'}</th></tr>${esc_.map(([t,p],i)=>{const req=t*meta,f=Math.max(req-venta,0);return `<tr class="${i===act?'on':''}"><td>${pct(t)}${i===act?' ← nivel en que voy':''}</td><td>${money(req)}</td><td>${money(f)}</td><td>${money(M.rest?f/M.rest:f)}</td><td>${(p*100).toLocaleString('es-CO',{maximumFractionDigits:2})}%</td><td><b>${money(req*p/n)}</b></td></tr>`}).join('')}</table></div>${n>1?`<small>Meta global del punto: si el punto cumple, la comisión total se reparte por igual entre ${n} personas. Si el punto no cumple, nadie comisiona.</small>`:''}`;
}
const lider=m=>m.puntos.find(p=>M.lider&&p.p===M.lider.punto);
function vAsesores(){
  const m=model();
  const ls=m.lineas.filter(l=>(!UI.ar||l.p===UI.ar)&&(!UI.as||l.key===UI.as)&&(!UI.estado||l.est[0]===UI.estado)).sort((a,b)=>(a.pp||0)-(b.pp||0));
  const com=store.get('compromisos',{});
  return `<div class="filters"><select id="fe"><option value="">Todos los estados</option>${opts(['Crítico','En riesgo','En meta','Sin meta'],UI.estado)}</select></div>
  ${UI.sel?detalle(m):''}
  <div class="card"><h3>Seguimiento por asesor <small>(de menor a mayor proyección; clic para ver detalle)</small></h3><div class="sc"><table><tr><th>Asesor</th><th>Punto</th><th>Meta</th><th>Venta</th><th>% meta</th><th>Proyectado</th><th>Requerido/día</th><th>Estado</th><th>Compromiso</th></tr>
  ${ls.map(l=>`<tr><td><a href="#" data-sel="${esc(l.key)}">${esc(l.n)}</a></td><td>${esc(l.p)}</td><td>${short(l.meta)}</td><td>${short(l.venta)}</td><td>${pct(l.av)}</td><td>${pct(l.pp)}</td><td>${l.meta?short(l.dia):'—'}</td><td>${badge(l.est)}</td><td><input class="com" data-c="${esc(l.key)}" value="${esc(com[l.key]||'')}" placeholder="Acción / fecha"></td></tr>`).join('')}${filasOtros()}</table></div></div>${otrosCard()}`;
}
function group(rows,f){const g=new Map();rows.forEach(r=>{const k=f(r),o=g.get(k)||{k,n:0,q:0,docs:new Set()};o.n+=r.n;o.q+=r.q;o.docs.add(r.doc);g.set(k,o)});return [...g.values()].sort((a,b)=>b.n-a.n)}
const gtable=(g,title,max=100)=>`<div class="sc"><table><tr><th>${title}</th><th>Venta neta</th><th>Documentos</th><th>Cantidad</th></tr>${g.slice(0,max).map(o=>`<tr ${({Cliente:'mc',Producto:'mp',Vendedor:'mv'})[title]&&UI.tab!=='consultas'?`data-f="${({Cliente:'mc',Producto:'mp',Vendedor:'mv'})[title]}:${esc(o.k)}"`:''}><td>${esc(o.k)}</td><td>${money(o.n)}</td><td>${o.docs.size}</td><td>${o.q.toLocaleString('es-CO',{maximumFractionDigits:1})}</td></tr>`).join('')}</table></div>${g.length>max?`<small>Se muestran ${max} de ${g.length}. En Consultas puede exportar el detalle.</small>`:''}`;
function detalle(m){
  const l=m.lineas.find(x=>x.key===UI.sel);if(!l){UI.sel=null;return ''}
  const rs=M.rows.filter(r=>r.k===l.key);
  return `<div class="card sel"><h3>${esc(l.n)} · ${esc(l.p)} <button data-close>Cerrar</button></h3>
  <p>Le faltan <b>${money(l.falta)}</b>; necesita <b>${money(l.dia)}</b> por día hábil (lleva ${money(M.trans?l.venta/M.trans:0)}).</p>
  <div class="two"><div>${gtable(group(rs,r=>r.t),'Top clientes',8)}</div><div>${gtable(group(rs,r=>r.d),'Top productos',8)}</div></div></div>`;
}
const qKeys={cliente:['Cliente',r=>r.t],producto:['Producto',r=>r.d],vendedor:['Vendedor',r=>r.v],punto:['Punto',r=>r.a],dia:['Día',r=>dlabel(r.f)],documento:['Documento',r=>r.doc]};
function qRows(){
  const q=UI.q,words=q.texto.toLowerCase().split(/\s+/).filter(Boolean);
  const dd=r=>new Date(Math.round((r.f-25569)*864e5)).toISOString().slice(0,10);
  return M.rows.filter(r=>(!UI.ar||r.a===UI.ar)&&(!UI.as||r.k===UI.as)&&(!q.punto||r.a===q.punto)&&(!q.vend||r.v===q.vend)&&(!hay('mp')||r.d===UI.mp)&&(!hay('mc')||r.t===UI.mc)&&(!hay('mv')||r.v===UI.mv)&&(!q.desde||dd(r)>=q.desde)&&(!q.hasta||dd(r)<=q.hasta)&&words.every(w=>(r.t+' '+r.d+' '+r.doc+' '+r.v).toLowerCase().includes(w)));
}
function qResult(){
  const rs=qRows(),[t,f]=qKeys[UI.q.grupo];
  return `<div class="kpis">${kpi('Venta neta',money(sum(rs,r=>r.n)),'')}${kpi('Documentos',new Set(rs.map(r=>r.doc)).size,'')}${kpi('Clientes',new Set(rs.map(r=>r.t)).size,'')}</div><div class="card">${gtable(group(rs,f),t)}</div>`;
}
function vConsultas(){
  const q=UI.q;
  return `<div class="filters"><input id="q_texto" type="search" placeholder="Buscar cliente, NIT, producto, factura…" value="${esc(q.texto)}">
  <select id="q_vend"><option value="">Todos los vendedores</option>${opts([...new Set(M.rows.map(r=>r.v))].sort(),q.vend)}</select>
  <input id="q_desde" type="date" value="${q.desde}" aria-label="Desde"><input id="q_hasta" type="date" value="${q.hasta}" aria-label="Hasta">
  <select id="q_grupo">${Object.entries(qKeys).map(([k,v])=>`<option value="${k}" ${k===q.grupo?'selected':''}>Agrupar por ${v[0].toLowerCase()}</option>`).join('')}</select>
  <button id="csvq">Exportar CSV</button></div><div id="qres">${qResult()}</div>`;
}
function simSummary(){
  const a=model(false).t,b=model(true).t,s=model(true);
  return `<div class="kpis">${kpi('Meta equipo',short(b.meta),'Oficial '+short(a.meta))}${kpi('Proyectado',pct(b.pp),'Oficial '+pct(a.pp),b.est[1])}${kpi('Requerido por día',short(b.dia),'Oficial '+short(a.dia))}</div>`;
}
function vMetas(){
  const s=scope(),m=s.m,U=[1,1.2];
  const celdas=(meta,venta)=>U.map(t=>{const req=t*meta,f=Math.max(req-venta,0),d=M.rest?f/M.rest:f;return f<=0?`<td class="ok"><b>✓ Alcanzado</b><small>vendido ${pct(venta/meta)}</small></td>`:`<td><b>${money(d)}</b><small>por día · falta ${short(f)}</small></td>`}).join('');
  const fila=(n,meta,venta,attr='',tot=false)=>`<tr${tot?' class="tot"':''} ${attr}><td><b>${esc(n)}</b></td><td>${short(meta)}</td><td>${short(venta)} <small>(${pct(meta?venta/meta:0)})</small></td><td>${money(M.trans?venta/M.trans:0)}</td>${celdas(meta,venta)}</tr>`;
  const cab=p=>`<tr><th>${p}</th><th>Meta</th><th>Vendido</th><th>Llevamos por día</th>${U.map(t=>`<th>Para cerrar al ${Math.round(t*100)}%</th>`).join('')}</tr>`;
  const areas=bloques(m).filter(p=>p.meta),ls=lineasVista(m).filter(l=>l.meta&&!/vacante/i.test(l.n));
  if(!s.meta)return '<div class="card">Sin meta asignada para esta selección.</div>';
  const t100=M.rest?Math.max(s.meta-s.venta,0)/M.rest:0,t120=M.rest?Math.max(1.2*s.meta-s.venta,0)/M.rest:0;
  const porArea=[...new Set(ls.map(l=>l.p))].map(p=>({p,ls:ls.filter(l=>l.p===p)}));
  return `<h3>Meta diaria · ${esc(s.name)} · corte ${dlabel(M.corte)}</h3>
  <div class="kpis">${kpi('Para cerrar al 100%',money(t100)+' por día','Faltan '+M.rest.toLocaleString('es-CO')+' días hábiles · hoy llevamos '+money(M.trans?s.venta/M.trans:0)+' por día')}${kpi('Para cerrar al 120%',money(t120)+' por día','Falta '+short(Math.max(1.2*s.meta-s.venta,0))+' para el 120%')}</div>
  <div class="card"><h3>Cuánto hay que vender por día, por área <small>(se recalcula cada vez que se actualiza la ejecución)</small></h3><div class="sc"><table class="tiers">${cab(UI.ar||UI.as?'Asesor':'Área')}
  ${(UI.ar||UI.as?ls.map(l=>({p:l.n,meta:l.meta,venta:l.venta})):areas).map(p=>fila(p.p,p.meta,p.venta,UI.ar||UI.as?'':`data-f="ar:${esc(p.p)}" style="cursor:pointer"`)).join('')}${fila('Total',s.meta,s.venta,'',true)}</table></div></div>
  ${UI.ar||UI.as?'':porArea.map(a=>`<div class="card area" style="--c:${colorArea(a.p)}"><h3>${esc(a.p)} <small>por asesor</small></h3><div class="sc"><table class="tiers">${cab('Asesor')}${a.ls.map(l=>fila(l.n,l.meta,l.venta)).join('')}</table></div></div>`).join('')}
  <p class="nota">Los días hábiles cuentan el sábado como medio día y excluyen domingos y festivos.</p>`;
}
function csv(name,data){
  const safe=v=>{let s=String(v??'');if(typeof v!=='number'&&/^[=+\-@]/.test(s))s="'"+s;return '"'+s.replace(/"/g,'""')+'"'};
  const a=document.createElement('a');a.href=URL.createObjectURL(new Blob(['﻿'+data.map(r=>r.map(safe).join(';')).join('\r\n')],{type:'text/csv;charset=utf-8'}));a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000);
}
function setDay(){
  const f=UI.day&&UI.day<M.max&&UI.day>=M.days[0].f?UI.day:M.max;
  M.corte=f;M.rows=M.all.filter(r=>r.f<=f);M.trans=sum(M.days.filter(d=>d.f<=f),d=>d.w);M.rest=M.total-M.trans;
}
function filtros(){
  const ds=M.days.filter(d=>d.f>=M.days[0].f&&d.f<=M.max);
  $('#gf').innerHTML=`<label>Área<select id="gar"><option value="">Todo el equipo</option>${opts(M.puntos.map(p=>p.p),UI.ar)}</select></label>
  <label>Asesor<select id="gas"><option value="">Todos</option>${M.lineas.filter(l=>!UI.ar||l.p===UI.ar).map(l=>`<option value="${esc(l.key)}" ${l.key===UI.as?'selected':''}>${esc(l.n)} · ${esc(l.p)}</option>`).join('')}</select></label>
  <div class="grow tl"><div>Línea de tiempo · <b id="dlb"></b></div><div class="dual" id="dual"><input type="range" id="gdes" min="0" max="${ds.length-1}" value="0" aria-label="Día de partida"><input type="range" id="gday" min="0" max="${ds.length-1}" value="${ds.findIndex(d=>d.f===M.corte)}" aria-label="Día final"></div><small class="tlh">Mueva la bolita izquierda para el día de partida y la derecha para el día final.</small></div>
  <button id="play">${playing?'❚❚ Pausar':'▶ Reproducir mes'}</button><button id="clear">Limpiar filtros</button>`;
}
const MESL=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
function render(keep){
  if(!M)return;
  if(/otro mes/i.test(M.mesAviso||'')&&String(M.mesMeta).toLowerCase()===MESL[ym(M.corte)%12]+' '+Math.floor(ym(M.corte)/12))M.mesAviso='';
  $('#empty').hidden=true;$('#app').hidden=false;
  // cuadre contra el Excel: siempre con la última fecha y sin filtros
  const d0=UI.day,sn=UI.sinSub;UI.day=null;UI.sinSub=false;setDay();const all=model().t;UI.day=d0;UI.sinSub=sn;setDay();
  const ok=Math.abs(all.venta-M.xl.venta)<2&&Math.abs(all.meta-M.xl.meta)<2&&Math.abs(all.proy-M.xl.proy)<2;
  const comOk=Math.abs(all.comx-M.xl.com)<2,eqPts=M.puntos.some(p=>esEquipo(p.p));
  $('#check').className='b '+(ok?'g':'r');$('#check').textContent=ok?(comOk||!eqPts?'✓ Cuadra con la hoja Panel':'✓ Cuadra (comisión de Peletería/Artesano por equipo)'):'⚠ No cuadra con Panel: recalcule y guarde el Excel';
  $('#corte').textContent=`${M.mesMeta?'Metas: '+M.mesMeta+(M.mesAviso.startsWith('⚠')?' '+M.mesAviso:'')+' · ':''}Corte ${dlabel(M.corte)} · día hábil ${M.trans} de ${M.total}`;
  if(!keep)filtros();
  pintarFiltros();
  const urg=alertas().filter(a=>a.sev===1).length;UI.urg=urg;
  pintarNav();
  $('#view').innerHTML={informe:vInforme,cresumen:vCartera,top:vTop,anios:vAnios,cbuscar:vBuscar,bprod:vBProd,enlaces:vEnlaces,ccontacto:vContacto,cventas:vVentas,alertas:vAlertas,diario:vDiario,ayer:vAyer,semanal:vSemanal,semanas:vSemanas,comp:vComp,prod:vProd,calidad:vCalidad,carta:vCarta,plan:vPlan,promesas:vPromesas,cierres:vCierres,accesos:vAccesos,vform:vVform,vlista:vVlista,turnos:vTurnos,kresumen:vKres,kclientes:vKcli,kvendedor:vKven,krevisar:vKrev,cequipo:vEquipo,cescala:vEscala,filtro:vFiltro,vamos:vVamos,deber:vDeber,proy:vProy,brechas:vBrechas,asesores:vAsesores,consultas:vConsultas,metas:vMetas}[hayMeta()&&seccion(UI.tab)==='meta'&&!['consultas','metas'].includes(UI.tab)?'filtro':UI.tab]();
  marcarSeleccion();
  graficasAnchas();
  if(UI.tab==='turnos')pintarMapaTurnos();
}
const SEC={meta:['Seguimiento de meta mensual','Cómo va el mes en curso',{vamos:'📍 Cómo vamos',deber:'🎯 Cómo deberíamos ir',proy:'📈 Proyección',brechas:'⚠️ Brechas',carta:'✉️ Carta de metas',alertas:'🔔 Alertas',diario:'📅 Día a día',ayer:'🕘 Días anteriores',semanal:'📆 Semanal',semanas:'🗓️ Lectura por semanas',comp:'📊 Comparativo',prod:'🏆 Productos',asesores:'👥 Asesores',informe:'🖨️ Informe',consultas:'🔎 Consultas',metas:'🎯 Meta diaria',calidad:'🩺 Calidad de datos'}],
  clientes:['Comportamiento de clientes','Todo el año, cliente por cliente',{cresumen:'📊 Comportamiento clientes',top:'🏆 Top clientes',anios:'📅 Comparativo anual',cbuscar:'🔎 Buscar cliente',bprod:'📦 Buscar producto',enlaces:'🔗 Enlazar clientes',ccontacto:'📞 A quién contactar',cventas:'📈 Ventas por mes',plan:'🗺️ Plan de visitas'}],
  comisiones:['Comisiones','Cuánto se gana y cómo subir',{cequipo:'💰 Equipo por área',cescala:'🪜 Escala y simulador',cierres:'📚 Cierres de mes',accesos:'🔐 Accesos'}],
  cartera:['Cartera','Lo que nos deben los clientes',{kresumen:'📊 Resumen de cartera',kclientes:'👥 Clientes que deben',kvendedor:'🧑‍💼 Por vendedor y área',krevisar:'⚠️ Por revisar',promesas:'🤝 Promesas'}],
  visitas:['Gestión externa','Asesores externos en la calle',{vform:'⏱ Mi turno y visitas',vlista:'🗂️ Visitas registradas',turnos:'🧭 Turnos en vivo'}]};
const seccion=t=>Object.keys(SEC).find(k=>SEC[k][2][t]);
const ultima={};
/* en celular las gráficas anchas se deslizan de lado para que la letra se lea */
function graficasAnchas(){
  document.querySelectorAll('#view svg[viewBox]').forEach(g=>{const w=g.viewBox.baseVal.width;if(w<400||g.parentElement.classList.contains('gxw'))return;
    const c=document.createElement('div');c.className='gxw '+(w>=800?'gxl':w>=500?'gxm':'gxs');g.before(c);c.append(g);if(g.querySelector('[data-mes]'))c.scrollLeft=c.scrollWidth});
  document.querySelector('#sub .on')?.scrollIntoView({block:'nearest',inline:'center'});
}
function marcarSeleccion(){
  document.querySelectorAll('#view [data-f]').forEach(el=>{const v=el.dataset.f,i=v.indexOf(':'),k=v.slice(0,i);if(hay(k)&&String(UI[k])===v.slice(i+1))el.classList.add('elegido')});
}
function ir(tab){if(tab===UI.tab)return;stop();UI.tab=tab;UI.cq=UI.cs=UI.cli='';UI.csin=false;if(tab==='ccontacto'&&!REC.includes(UI.ce))UI.ce='';UI.cp=0;UI.sel=null;UI.estado='';
  if(seccion(tab)!=='meta'){UI.day=null;UI.sinSub=false}ultima[seccion(tab)]=tab}
function pintarNav(){
  const act=seccion(UI.tab);
  const corta={meta:['📊','Meta'],clientes:['👥','Clientes'],comisiones:['💰','Comisión'],cartera:['🧾','Cartera'],visitas:['📍','Gestión externa']};
  $('#sec').innerHTML=Object.entries(SEC).map(([k,[t,d,tabs]])=>`<button class="${k===act?'on':''}" data-i="${corta[k][0]}" data-s="${corta[k][1]}" data-tab="${ultima[k]||Object.keys(tabs)[0]}"><b>${t}${k==='meta'&&UI.urg?` <i>${UI.urg}</i>`:''}</b><span>${d}</span></button>`).join('');
  $('#sub').innerHTML=Object.entries(SEC[act][2]).filter(([k])=>k!=='accesos'||esAdmin()).map(([k,t])=>`<button class="${k===UI.tab?'on':''}" data-tab="${k}">${t}</button>`).join('');
  document.body.dataset.sec=act;
  $('#corte').hidden=false;
}
let playing=null;
function stop(){clearInterval(playing);playing=null}
function play(){
  if(playing){stop();render();return}
  const ds=M.days.filter(d=>d.f<=M.max);let i=0;
  const step=()=>{UI.day=ds[i].f;if(i===ds.length-1){stop();UI.day=null}render();i++};
  playing=setInterval(step,800);step();
}


/* ========== análisis diario, alertas y oportunidades ========== */
const fam=d=>(String(d).split(' ')[1]||'').toLowerCase();
const code=d=>String(d).split(' ')[0];
const isSvc=d=>/^S289\b|domicilio|flete|transporte/i.test(d);
const workdays=()=>M.days.filter(d=>d.w>0&&d.f<=M.corte);
const wd=f=>['Lun','Mar','Mié','Jue','Vie','Sáb','Dom'][(new Date(Math.round((f-25569)*864e5)).getUTCDay()+6)%7];
function dayStats(rows,f){
  const r=rows.filter(x=>x.f===f),docs=group(r,x=>x.doc),pos=docs.filter(d=>d.n>0),n=sum(r,x=>x.n);
  return {f,n,docs:pos.length,cli:new Set(r.map(x=>x.t)).size,ticket:pos.length?sum(pos,d=>d.n)/pos.length:0,dev:-sum(r.filter(x=>x.n<0),x=>x.n),lpd:pos.length?r.filter(x=>x.n>0).length/pos.length:0};
}
const ticketOf=rows=>{const d=group(rows,x=>x.doc).filter(d=>d.n>0);return {docs:d.length,ticket:d.length?sum(d,x=>x.n)/d.length:0}};
function hoy(){const n=new Date();return Math.floor(Date.UTC(n.getFullYear(),n.getMonth(),n.getDate())/864e5)+25569}

function alertas(){
  const s=scope(),out=[],add=(sev,cat,titulo,detalle,key)=>out.push({sev,cat,titulo,detalle,key});
  const lines=s.m.lineas.filter(l=>(!UI.ar||l.p===UI.ar)&&(!UI.as||l.key===UI.as));
  const ds=workdays(),last3=ds.slice(-3),prev=ds.slice(0,-3);
  if(!UI.day){const atraso=M.days.filter(d=>d.w>0&&d.f>M.corte&&d.f<hoy()).length;
    if(atraso)add(1,'Datos','Información desactualizada',`El corte es ${dlabel(M.corte)} y hay ${atraso} día(s) hábil(es) sin cargar.`)}
  lines.forEach(l=>{
    const q=l.n+' · '+l.p,rs=M.rows.filter(r=>r.k===l.key);
    if(/vacante/i.test(l.n)){add(1,'Meta',q,`${money(l.meta)} de meta sin responsable. Reasígnela o repártala.`,l.key);return}
    if(!l.meta){if(l.venta>0)add(2,'Meta',q,`Vende ${money(l.venta)} y no tiene meta.`,l.key);return}
    const sin=[...ds].reverse().findIndex(d=>rs.some(r=>r.f===d.f&&r.n>0)),dias=sin<0?ds.length:sin;
    if(dias>=2)add(1,'Actividad',q,`Lleva ${dias} días hábiles sin ventas.`,l.key);
    if(l.est[1]==='r')add(1,'Ritmo',q,`Proyecta ${pct(l.pp)}. Debe pasar de ${money(M.trans?l.venta/M.trans:0)} a ${money(l.dia)} por día.`,l.key);
    else if(l.est[1]==='y')add(2,'Ritmo',q,`Proyecta ${pct(l.pp)}. Le faltan ${money(Math.max(l.meta-l.proy,0))} sobre su ritmo para llegar a 100%.`,l.key);
    else add(3,'Logro',q,`Va en meta: proyecta ${pct(l.pp)}.`,l.key);
    if(prev.length>=3){const prom=a=>sum(rs.filter(r=>a.some(d=>d.f===r.f)),r=>r.n)/sum(a,d=>d.w),a=prom(last3),b=prom(prev);
      if(b>0&&a<b*.7)add(2,'Tendencia',q,`Bajó de ${money(b)} a ${money(a)} por día hábil en sus últimos 3 días.`,l.key);
      if(b>0&&a>b*1.3)add(3,'Tendencia',q,`Subió de ${money(b)} a ${money(a)} por día hábil en sus últimos 3 días.`,l.key)}
    const br=sum(rs.filter(r=>r.n>0),r=>r.n),dv=-sum(rs.filter(r=>r.n<0),r=>r.n);
    if(br&&dv/br>.05)add(2,'Devoluciones',q,`Devoluciones y notas por ${money(dv)} (${pct(dv/br)} de su venta).`,l.key);
  });
  const tot=sum(s.rows,r=>r.n),top=group(s.rows,r=>r.t)[0];
  if(top&&tot>0&&top.n/tot>.2)add(2,'Concentración',s.name,`Un solo cliente (${top.k}) pesa ${pct(top.n/tot)} de la venta.`);
  const cero=ds.filter(d=>!s.rows.some(r=>r.f===d.f));
  if(cero.length)add(1,'Datos',s.name,`Días hábiles sin ninguna venta: ${cero.map(d=>dlabel(d.f)).join(', ')}. Verifique la carga.`);
  if(M.mesAviso.startsWith('⚠'))add(1,'Datos','Metas del mes',`${M.mesMeta}: ${M.mesAviso.slice(2)}. Revise la celda B1 de la hoja comisiones.`);
  return out.sort((a,b)=>a.sev-b.sev);
}
const SEV={1:['Urgente','r','✕'],2:['Atención','y','▲'],3:['Positivo','g','✓']};

function palancas(s){
  const t=ticketOf(s.rows),docDia=M.trans?t.docs/M.trans:0;
  if(!s.meta||!t.ticket||!M.rest)return '';
  if(s.falta<=0)return '<div class="card"><h3>Palancas para cumplir</h3><p>La meta ya está cumplida.</p></div>';
  const nd=s.dia/t.ticket,up=docDia?s.dia/(docDia*t.ticket)-1:0,mix=Math.sqrt(1+Math.max(up,0))-1;
  const box=(t_,v,d)=>`<div class="lever"><small>${t_}</small><b>${v}</b><span>${d}</span></div>`;
  return `<div class="card"><h3>Tres caminos para cumplir <small>(${money(s.dia)} por día hábil)</small></h3><div class="levers">
  ${box('A. Más ventas',up>0?nd.toFixed(1)+' docs/día':'Mantener',`Hoy: ${docDia.toFixed(1)} documentos por día, al mismo ticket de ${money(t.ticket)}`)}
  ${box('B. Ticket más alto',up>0?money(s.dia/docDia):'Mantener',`Hoy: ${money(t.ticket)} por documento, con los mismos ${docDia.toFixed(1)} al día`)}
  ${box('C. Combinado',up>0?'+'+pct(mix)+' y +'+pct(mix):'Mantener','Subir en esa proporción el número de documentos y el ticket')}</div></div>`;
}
function cascada(lines){
  const g=lines.filter(l=>l.meta).map(l=>({l,gap:Math.max(l.meta-l.proy,0)})).filter(x=>x.gap>0).sort((a,b)=>b.gap-a.gap),tot=sum(g,x=>x.gap);
  if(!tot)return '<p>Nadie proyecta quedar por debajo de su meta.</p>';
  let ac=0;return g.map(x=>{const left=ac/tot*100,w=x.gap/tot*100;ac+=x.gap;return `<div class="row" data-line="${esc(x.l.key)}" data-tip="${esc(x.l.n)}|Faltaría al cierre: ${money(x.gap)}|${pct(x.gap/tot)} de la brecha|Acumulado: ${pct(ac/tot)}"><span>${esc(x.l.n)}</span><div class="wf"><i style="left:${left}%;width:${w}%"></i></div><em>${short(x.gap)} · ${pct(x.gap/tot)}</em></div>`}).join('');
}
function seguimientoClientes(s){
  const ds=workdays();if(ds.length<5)return [];
  const lim=ds.at(-4).f;
  return group(s.rows,r=>r.t).filter(c=>c.n>0&&!/consumidor final|^222222/i.test(c.k)).map(c=>{const rs=s.rows.filter(r=>r.t===c.k);const u=rs.reduce((m,r)=>Math.max(m,r.f),0);return {...c,u,v:rs.find(r=>r.f===u).v}}).filter(c=>c.u<lim).slice(0,15);
}
function cruzada(l){
  const mine=new Set(M.rows.filter(r=>r.k===l.key).map(r=>code(r.d)));
  const peers=M.rows.filter(r=>r.a===l.p&&r.k!==l.key&&r.n>0&&!isSvc(r.d));
  return group(peers,r=>r.d).filter(g=>!mine.has(code(g.k))).slice(0,5);
}
function planTexto(l){
  const c=[],x=cruzada(l).slice(0,3),t=ticketOf(M.rows.filter(r=>r.k===l.key));
  return [`Plan del día · ${l.n} (${l.p})`,`Voy: ${money(l.venta)} de ${money(l.meta)} (${pct(l.av)}).`,`Meta de hoy: ${money(l.dia)}${t.ticket?` (≈ ${Math.ceil(l.dia/t.ticket)} ventas de ${money(t.ticket)})`:''}.`,
    c.length?'Contactar: '+c.map(o=>o.k.replace(/^\S+\s/,'')).join(', ')+'.':'',x.length?'Ofrecer: '+x.map(o=>o.k.replace(/^\S+\s/,'')).join(', ')+'.':''].filter(Boolean).join('\n');
}
function vAlertas(){
  const s=scope(),al=alertas(),f=UI.sev||0,cats=[...new Set(al.map(a=>a.cat))];
  const list=al.filter(a=>(!f||a.sev===f)&&(!UI.cat||a.cat===UI.cat));
  const lines=s.m.lineas.filter(l=>(!UI.ar||l.p===UI.ar)&&(!UI.as||l.key===UI.as));
  const plan=s.linea&&s.meta&&!/vacante/i.test(s.linea.n)?s.linea:null;
  return `<div class="sevs">${[1,2,3].map(k=>`<button class="sv ${SEV[k][1]} ${f===k?'on':''}" data-sev="${k}"><b>${al.filter(a=>a.sev===k).length}</b>${SEV[k][2]} ${SEV[k][0]}</button>`).join('')}</div>
  <div class="grid2"><div class="card"><h3>Alertas · ${esc(s.name)} <select id="cat"><option value="">Todos los tipos</option>${opts(cats,UI.cat)}</select></h3><div class="scroll">${list.map(a=>`<div class="al ${SEV[a.sev][1]}" ${a.key?`data-line="${esc(a.key)}"`:''}><span>${SEV[a.sev][2]} ${a.cat}</span><b>${esc(a.titulo)}</b><p>${esc(a.detalle)}</p></div>`).join('')||'<p>Sin alertas con este filtro.</p>'}</div></div>
  <div class="card"><h3>Dónde está la brecha <small>(suma de quienes no llegan a su meta)</small></h3>${cascada(lines)}</div></div>
  ${palancas(s)}
  ${plan?`<div class="card plan"><h3>Plan del día <button data-copy="${esc(plan.key)}">Copiar para enviar</button></h3><pre>${esc(planTexto(plan))}</pre></div>
  <div class="card"><h3>Venta cruzada <small>(productos que venden sus compañeros de ${esc(plan.p)} y esta línea no ha vendido este mes)</small></h3>${cruzada(plan).length?gtable(cruzada(plan),'Producto',5):'<p>Sin sugerencias: no hay otros productos en el área.</p>'}</div>`:'<div class="card">Elija un asesor para ver su plan del día y sus oportunidades de venta cruzada.</div>'}`;
}

/* ---------- comportamiento diario ---------- */
function mini(data,key,title,fmt){
  const W=420,H=130,B=18,top=Math.max(...data.map(d=>d[key]),1)*1.15,bw=W/Math.max(data.length,1),prom=sum(data,d=>d[key])/(data.length||1),last=data.at(-1);
  return `<div class="card"><h3>${title} <small>último: ${last?fmt(last[key]):'—'} · promedio: ${fmt(prom)}</small></h3><svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${title} por día">
  ${data.map((d,i)=>{const h=Math.max(d[key],0)/top*(H-B),x=i*bw,y=H-B-h,r=Math.min(4,h);return `${h>0?`<path d="M${x+3} ${H-B}V${y+r}q0-${r} ${r}-${r}H${x+bw-3-r}q${r} 0 ${r} ${r}V${H-B}Z" fill="${d.f===UI.dsel?'#104281':'#2a78d6'}"/>`:''}<text x="${x+bw/2}" y="${H-4}" text-anchor="middle">${dlabel(d.f).slice(0,2)}</text><rect class="hit" x="${x}" y="0" width="${bw}" height="${H-B}" data-dsel="${d.f}" data-tip="${wd(d.f)} ${dlabel(d.f)}|${title}: ${fmt(d[key])}"/>`}).join('')}
  <line x1="0" x2="${W}" y1="${H-B-prom/top*(H-B)}" y2="${H-B-prom/top*(H-B)}" class="le"/></svg></div>`;
}


/* cuánto hay que vender por día para cerrar al 85 / 100 / 120 % */
function cardMetaDia(){
  const s=scope(),ps=(UI.ar||UI.as?lineasVista(s.m).map(l=>({p:l.n,meta:l.meta,venta:l.venta,key:l.key})):bloques(s.m)).filter(p=>p.meta);
  if(!s.meta||!ps.length)return '';
  const T=[...new Set(Object.values(M.escala).flat().map(x=>x[0]).filter(Boolean))].sort((a,b)=>a-b),U=T.length?T:[.85,1,1.2];
  const cells=(meta,venta)=>U.map(t=>{const req=t*meta,f=Math.max(req-venta,0),d=M.rest?f/M.rest:f;return f<=0?`<td class="ok"><b>✓ Alcanzado</b><small>vendido ${pct(venta/meta)}</small></td>`:`<td><b>${money(d)}</b><small>por día · falta ${short(f)}</small></td>`}).join('');
  const fila=(n,meta,venta,extra='',tot=false)=>`<tr${tot?' class="tot"':''} ${extra}><td><b>${esc(n)}</b></td><td>${short(meta)}</td><td>${short(venta)} <small>(${pct(venta/meta)})</small></td><td>${money(M.trans?venta/M.trans:0)}</td>${cells(meta,venta)}</tr>`;
  return `<div class="card"><h3>¿Cuánto hay que vender por día para cerrar al ${U.map(t=>Math.round(t*100)+'%').join(', ').replace(/, ([^,]*)$/,' o $1')}? <small>(${M.rest.toLocaleString('es-CO')} días hábiles restantes; se recalcula con cada actualización de la ejecución)</small></h3>
  <div class="sc"><table class="tiers"><tr><th>${UI.ar||UI.as?'Asesor':'Área'}</th><th>Meta</th><th>Vendido</th><th>Llevamos por día</th>${U.map(t=>`<th>Para cerrar al ${Math.round(t*100)}%</th>`).join('')}</tr>
  ${ps.map(p=>fila(p.p,p.meta,p.venta,p.key?'':`data-f="ar:${esc(p.p)}" style="cursor:pointer"`)).join('')}${ps.length>1?fila('Total',s.meta,s.venta,'',true):''}</table></div></div>`;
}
const vVamos=()=>vVamos0()+cardMetaDia();
const vBrechas=()=>vBrechas0()+cardMetaDia();
/* ========== ventas por día anterior y por semana ========== */
const wkOf=f=>f-((new Date(Math.round((f-25569)*864e5)).getUTCDay()+6)%7);
const clsQ=q=>!isFinite(q)?'n':q>=1?'g':q>=M.amarillo?'y':'r';
function semanasDe(s){
  const g=new Map();
  M.days.forEach(d=>{const k=wkOf(d.f);let o=g.get(k);if(!o){o={k,ini:d.f,fin:d.f,wt:0,dias:[]};g.set(k,o)}o.ini=Math.min(o.ini,d.f);o.fin=Math.max(o.fin,d.f);o.wt+=d.w;o.dias.push(d)});
  return [...g.values()].sort((a,b)=>a.ini-b.ini).map(o=>{
    const rs=s.rows.filter(r=>r.f>=o.ini&&r.f<=o.fin),wp=sum(o.dias.filter(d=>d.f<=M.corte),d=>d.w),t=ticketOf(rs);
    const porDia=o.dias.map(d=>({f:d.f,w:d.w,past:d.f<=M.corte,n:sum(rs.filter(r=>r.f===d.f),r=>r.n),md:s.meta*d.w/M.total}));
    return {...o,rs,wp,venta:sum(rs,r=>r.n),meta:s.meta*o.wt/M.total,esp:s.meta*wp/M.total,docs:t.docs,ticket:t.ticket,cli:new Set(rs.map(r=>r.t)).size,porDia,
      est:wp===0?'futura':wp<o.wt?'en curso':'cerrada',lab:dlabel(o.ini)+' al '+dlabel(o.fin)};
  });
}
function vAyer(){
  const s=scope(),ws=workdays();
  if(!ws.length)return '<div class="card">Sin días hábiles en el período.</div>';
  let ae=0,av=0;
  const data=ws.map((d,i)=>{const st=dayStats(s.rows,d.f),md=s.meta*d.w/M.total;ae+=md;av+=st.n;return {...st,md,w:d.w,ae,av,q:md?st.n/md:NaN}}).map((d,i,a)=>({...d,ant:a[i-1]})).filter(d=>d.f>=desdeF());
  if(!data.length)return '<div class="card">Sin días hábiles en el período.</div>';
  const sel=data.find(d=>d.f===UI.dsel)||data.at(-1),ant=sel.ant;
  const dl=(k)=>{if(!ant||!ant[k])return 'Sin día anterior';const v=sel[k]/ant[k]-1;return (v>=0?'▲ ':'▼ ')+pct(Math.abs(v))+' vs '+dlabel(ant.f)};
  const rs=s.rows.filter(r=>r.f===sel.f),vsDia=sel.md?(sel.n>=sel.md?'Por encima en '+money(sel.n-sel.md):'Faltó '+money(sel.md-sel.n)):'Sin meta';
  const sinVenta=data.filter(d=>d.w>0&&d.n<=0).length;
  return `<div class="kpis">${kpi((sel.f===data.at(-1).f?'Último día con ventas · ':'')+wd(sel.f)+' '+dlabel(sel.f),money(sel.n),dl('n'),clsQ(sel.q)==='n'?'':clsQ(sel.q))}${kpi('Meta de ese día',s.meta?money(sel.md):'—',s.meta?pct(sel.q)+' · '+vsDia:'Sin meta')}${kpi('Acumulado del mes a ese día',money(sel.av),s.meta?'Tocaba '+money(sel.ae)+' · '+(sel.av>=sel.ae?'+':'−')+short(Math.abs(sel.av-sel.ae)):'')}${kpi('Días sin ventas',sinVenta,'de '+data.length+' hábiles transcurridos',sinVenta?'r':'g')}${kpiPeriodo(s)}</div>
  <div class="card"><h3>Ventas de los días anteriores <small>(toque un día para ver su detalle)</small></h3><div class="sc"><table><tr><th>Día</th><th>Venta</th><th>Meta del día</th><th>Cumplió</th><th>Vs día anterior</th><th>Acumulado</th><th>Debía ir</th><th>Documentos</th><th>Clientes</th><th>Ticket</th></tr>
  ${[...data].reverse().map(d=>{const dv=d.ant&&d.ant.n?d.n/d.ant.n-1:NaN;return `<tr data-dsel="${d.f}" class="${d.f===sel.f?'sel':''}" style="cursor:pointer"><td><b>${wd(d.f)} ${dlabel(d.f)}</b></td><td>${money(d.n)}</td><td>${s.meta?money(d.md):'—'}</td><td>${s.meta?`<span class="b ${clsQ(d.q)}">${pct(d.q)}</span>`:'—'}</td><td>${isFinite(dv)?(dv>=0?'▲ ':'▼ ')+pct(Math.abs(dv)):'—'}</td><td>${short(d.av)}</td><td>${s.meta?short(d.ae):'—'}</td><td>${d.docs}</td><td>${d.cli}</td><td>${money(d.ticket)}</td></tr>`}).join('')}</table></div></div>
  <div class="card"><h3>Detalle de ${wd(sel.f)} ${dlabel(sel.f)}</h3><div class="kpis">${kpi('Venta',money(sel.n),dl('n'))}${kpi('Documentos',sel.docs,dl('docs'))}${kpi('Ticket promedio',money(sel.ticket),dl('ticket'))}${kpi('Devoluciones y notas',money(sel.dev),'del día')}</div>
  <div class="two"><div>${gtable(group(rs,r=>r.v),'Vendedor',10)}</div><div>${gtable(group(rs,r=>r.t),'Cliente',10)}</div></div></div>`;
}
function vSemanal(){
  const s=scope(),W=semanasDe(s).filter(w=>w.est!=='futura'||s.meta);
  const hechas=W.filter(w=>w.est!=='futura'),cur=hechas.at(-1),prev=hechas.at(-2);
  if(!cur)return '<div class="card">Aún no hay semanas con ventas.</div>';
  const full=hechas.filter(w=>w.est==='cerrada'),best=[...full].sort((a,b)=>b.venta-a.venta)[0],worst=[...full].sort((a,b)=>a.venta-b.venta)[0],prom=full.length?sum(full,w=>w.venta)/full.length:0;
  const q=w=>w.esp?w.venta/w.esp:NaN;
  const Wd=560,H=210,L=8,B=34,top=Math.max(...W.map(w=>Math.max(w.venta,w.meta)),1)*1.12,bw=(Wd-L)/W.length,Y=v=>H-B-v/top*(H-B-14);
  const svg=`<svg viewBox="0 0 ${Wd} ${H}" role="img" aria-label="Venta por semana frente a la meta de la semana">${W.map((w,i)=>{const x=L+i*bw,h=Math.max(w.venta,0)/top*(H-B-14),y=H-B-h,r=Math.min(4,h),cc=w.est==='futura'?'#c9ced4':{g:'#1baf7a',y:'#eda100',r:'#d03b3b',n:'#2a78d6'}[clsQ(q(w))];
    return `<g data-tip="Semana ${esc(w.lab)}|Venta: ${money(w.venta)}|Meta de la semana: ${s.meta?money(w.meta):'—'}|Cumplimiento a la fecha: ${s.meta&&w.esp?pct(q(w)):'—'}">${h>0?`<path d="M${x+8} ${H-B}V${y+r}q0-${r} ${r}-${r}H${x+bw-8-r}q${r} 0 ${r} ${r}V${H-B}Z" fill="${cc}"/>`:''}
    ${s.meta?`<line x1="${x+4}" x2="${x+bw-4}" y1="${Y(w.meta)}" y2="${Y(w.meta)}" stroke="#17241f" stroke-width="2" stroke-dasharray="5 3"/>`:''}
    <text x="${x+bw/2}" y="${Math.max(y-5,24)}" text-anchor="middle" class="val">${w.est==='futura'?'':short(w.venta)}</text>${s.meta&&w.esp&&w.est!=='futura'?`<text x="${x+bw/2}" y="${Math.max(y-5,24)-13}" text-anchor="middle" style="font-size:10px;font-weight:700;fill:${cc}">${pct(q(w))}</text>`:''}<text x="${x+bw/2}" y="${H-18}" text-anchor="middle">Sem ${i+1}</text><text x="${x+bw/2}" y="${H-5}" text-anchor="middle" style="font-size:9px">${esc(dlabel(w.ini))}–${esc(dlabel(w.fin))}</text></g>`}).join('')}</svg>`;
  const dias=['Lun','Mar','Mié','Jue','Vie','Sáb','Dom'];
  return `<div class="kpis">${kpi('Semana en curso · '+cur.lab,money(cur.venta),s.meta&&cur.esp?pct(q(cur))+' de lo que tocaba a hoy ('+money(cur.esp)+')':'Sin meta',s.meta?clsQ(q(cur)):'')}${kpi('Vs semana anterior',prev?(cur.venta>=prev.venta?'▲ ':'▼ ')+pct(Math.abs(prev.venta?cur.venta/prev.venta-1:0)):'—',prev?(cur.est==='cerrada'?'Semana completa':'Semana aún en curso')+' · anterior: '+short(prev.venta):'Primera semana')}${kpi('Mejor semana cerrada',best?short(best.venta):'—',best?best.lab:'Aún no hay semanas cerradas','g')}${kpi('Promedio semanal',full.length?short(prom):'—',full.length?'en '+full.length+' semanas cerradas':'')}${kpiPeriodo(s)}</div>
  <div class="card"><h3>Venta por semana frente a la meta <small>(línea punteada = meta de la semana)</small></h3>${svg}</div>
  <div class="card"><h3>Mapa semana por semana <small>(cada cuadro es lo vendido ese día; el color es el cumplimiento de la meta del día)</small></h3><div class="sc"><table class="hm"><tr><th>Semana</th>${dias.map(d=>`<th>${d}</th>`).join('')}<th>Total</th></tr>
  ${W.map((w,i)=>`<tr><td><b>Sem ${i+1}</b><br><small>${esc(w.lab)}</small></td>${dias.map((_,j)=>{const d=w.porDia.find(x=>(wd(x.f))===dias[j]);if(!d)return '<td></td>';if(!d.past)return `<td class="hn">${d.w?'':'—'}</td>`;const qq=d.md?d.n/d.md:NaN;return `<td class="h${d.w===0&&d.n<=0?'n':d.n<=0?'k':clsQ(qq)}" data-dsel="${d.f}" style="cursor:pointer" title="${wd(d.f)} ${dlabel(d.f)}">${d.w===0&&d.n<=0?'—':celda(d.n)}</td>`}).join('')}<td><b>${short(w.venta)}</b></td></tr>`).join('')}</table></div><p><small>Negro = día hábil sin ventas. Gris = día que aún no llega.</small></p></div>
  <div class="card"><h3>Comparativo de semanas</h3><div class="sc"><table><tr><th>Semana</th><th>Venta</th><th>Meta de la semana</th><th>Cumplió</th><th>Vs semana anterior</th><th>Documentos</th><th>Clientes</th><th>Ticket</th></tr>
  ${W.filter(w=>w.est!=='futura').map((w,i,a)=>{const pv=a[i-1],dv=pv&&pv.venta&&w.est==='cerrada'?w.venta/pv.venta-1:NaN;return `<tr><td><b>${esc(w.lab)}</b> ${w.est==='en curso'?'<span class="b y">en curso</span>':''}</td><td>${money(w.venta)}</td><td>${s.meta?money(w.meta):'—'}</td><td>${s.meta&&w.esp?`<span class="b ${clsQ(q(w))}">${pct(q(w))}</span>`:'—'}</td><td>${isFinite(dv)?(dv>=0?'▲ ':'▼ ')+pct(Math.abs(dv)):'—'}</td><td>${w.docs}</td><td>${w.cli}</td><td>${money(w.ticket)}</td></tr>`}).join('')}</table></div></div>`;
}
function vSemanas(){
  const s=scope(),W=semanasDe(s),hechas=W.filter(w=>w.est!=='futura');
  if(!hechas.length)return '<div class="card">Aún no hay semanas con ventas.</div>';
  const q=w=>w.esp?w.venta/w.esp:NaN;
  const cards=hechas.map((w,i)=>{
    const pv=hechas[i-1],dd=w.porDia.filter(d=>d.past&&d.w>0),mj=[...dd].sort((a,b)=>b.n-a.n)[0],pe=[...dd].sort((a,b)=>a.n-b.n)[0],ceros=dd.filter(d=>d.n<=0);
    const vend=group(w.rs,r=>r.v),cli=group(w.rs,r=>r.t),tv=vend[0],tc=cli[0],tot=w.venta||1;
    const L=[];
    L.push(s.meta?`Vendió <b>${money(w.venta)}</b>${w.est==='cerrada'?` de <b>${money(w.meta)}</b> de meta (<b>${pct(q(w))}</b>).`:` frente a <b>${money(w.esp)}</b> que tocaba a hoy (<b>${pct(q(w))}</b>); la semana aún no termina.`}`:`Vendió <b>${money(w.venta)}</b> (sin meta).`);
    if(pv&&pv.est!=='futura'){const a=q(w),b=q(pv);L.push(s.meta&&isFinite(a)&&isFinite(b)?`Frente a la semana anterior el cumplimiento ${a>=b?'subió':'bajó'} ${Math.abs((a-b)*100).toLocaleString('es-CO',{maximumFractionDigits:1})} puntos (${pct(b)} → ${pct(a)}).`:`Semana anterior: ${money(pv.venta)}.`)}
    if(mj&&pe&&mj.f!==pe.f)L.push(`Mejor día: <b>${wd(mj.f)} ${dlabel(mj.f)}</b> con ${money(mj.n)}. Día más flojo: <b>${wd(pe.f)} ${dlabel(pe.f)}</b> con ${money(pe.n)}.`);
    if(ceros.length)L.push(`⚠️ Sin ventas en: ${ceros.map(d=>wd(d.f)+' '+dlabel(d.f)).join(', ')}.`);
    if(tv)L.push(`Quien más aportó: <b>${esc(tv.k)}</b> (${pct(tv.n/tot)} de la semana). Cliente que más compró: <b>${esc(tc.k)}</b> (${money(tc.n)}).`);
    L.push(`${w.docs} documentos · ${w.cli} clientes · ticket promedio ${money(w.ticket)}.`);
    return `<div class="card"><h3>Semana ${i+1} · ${esc(w.lab)} ${w.est==='en curso'?'<span class="b y">en curso</span>':''} ${s.meta&&w.esp?`<span class="b ${clsQ(q(w))}">${pct(q(w))}</span>`:''}</h3>${s.meta&&w.esp?bar(Math.min(q(w),1.2)/1.2,[0,clsQ(q(w))==='n'?'g':clsQ(q(w))],1/1.2):''}<ul class="lect">${L.map(x=>`<li>${x}</li>`).join('')}</ul></div>`}).reverse().join('');
  const falta=Math.max(s.meta-s.venta,0),pend=W.filter(w=>w.est!=='cerrada').map(w=>{const dr=sum(w.dias.filter(d=>d.f>M.corte),d=>d.w);return {w,dr,need:M.rest?falta*dr/M.rest:0}}).filter(x=>x.dr>0);
  const plan=s.meta?`<div class="card"><h3>Lo que falta para cerrar la meta, por semana</h3>${falta>0?`<p>Faltan <b>${money(falta)}</b> en <b>${M.rest}</b> días hábiles (${money(M.rest?falta/M.rest:0)} por día). Repartido por semana:</p><div class="sc"><table><tr><th>Semana</th><th>Días hábiles que faltan</th><th>Hay que vender</th></tr>${pend.map(x=>`<tr><td>${esc(x.w.lab)}</td><td>${x.dr.toLocaleString("es-CO")}</td><td><b>${money(x.need)}</b></td></tr>`).join('')}</table></div>`:'<p>✅ La meta del mes ya está cumplida.</p>'}</div>`:'';
  return plan+cards;
}
function vDiario(){
  const s=scope(),data=workdays().filter(d=>d.f>=desdeF()).map(d=>({...dayStats(s.rows,d.f),md:s.meta*d.w/M.total,w:d.w}));
  if(!data.length)return '<div class="card">Sin días hábiles en el período.</div>';
  const i=Math.max(data.findIndex(d=>d.f===UI.dsel),0),sel=data.some(d=>d.f===UI.dsel)?data[i]:data.at(-1),ant=data[data.indexOf(sel)-1];
  const delta=(k)=>{if(!ant||!ant[k])return 'Sin día anterior';const v=sel[k]/ant[k]-1;return (v>=0?'▲ ':'▼ ')+pct(Math.abs(v))+' vs '+dlabel(ant.f)};
  const rs=s.rows.filter(r=>r.f===sel.f),best=[...data].sort((a,b)=>b.n-a.n)[0],worst=[...data].sort((a,b)=>a.n-b.n)[0];
  const dows=['Lun','Mar','Mié','Jue','Vie','Sáb'].map(n=>{const a=data.filter(d=>wd(d.f)===n);return {n,v:a.length?sum(a,d=>d.n)/a.length:0,c:a.length}}).filter(x=>x.c),mx=Math.max(...dows.map(d=>d.v),1);
  const cum=data.filter(d=>d.md&&d.n>=d.md).length;
  return `<div class="kpis">${kpi('Días que cumplieron',s.meta?cum+' de '+data.length:'—','Meta diaria '+short(s.meta/M.total))}${kpi('Mejor día',short(best.n),wd(best.f)+' '+dlabel(best.f),'g')}${kpi('Día más flojo',short(worst.n),wd(worst.f)+' '+dlabel(worst.f),'r')}${kpi('Devoluciones y notas',short(sum(data,d=>d.dev)),pct(sum(data,d=>d.dev)/(sum(data,d=>d.n+d.dev)||1))+' de la venta')}${kpiPeriodo(s)}</div>
  <div class="card"><h3>Semáforo por día <small>(clic para abrir el día)</small></h3><div class="cal">${data.map(d=>{const q=d.md?d.n/d.md:NaN,c=!d.md?'n':q>=1?'g':q>=M.amarillo?'y':'r';return `<button class="${c} ${d.f===sel.f?'on':''}" data-dsel="${d.f}"><small>${wd(d.f)} ${dlabel(d.f)}</small><b>${short(d.n)}</b><em>${d.md?pct(q):'—'}</em></button>`}).join('')}</div></div>
  <div class="grid2">${mini(data,'n','Venta',short)}${mini(data,'docs','Documentos',v=>v.toLocaleString('es-CO',{maximumFractionDigits:0}))}${mini(data,'ticket','Ticket promedio',short)}${mini(data,'cli','Clientes',v=>v.toLocaleString('es-CO',{maximumFractionDigits:0}))}</div>
  <div class="card"><h3>Detalle de ${wd(sel.f)} ${dlabel(sel.f)}</h3><div class="kpis">${kpi('Venta',money(sel.n),delta('n'))}${kpi('Documentos',sel.docs,delta('docs'))}${kpi('Ticket promedio',money(sel.ticket),delta('ticket'))}${kpi('Líneas por documento',sel.lpd.toFixed(1),delta('lpd'))}</div>
  <div class="two"><div>${gtable(group(rs,r=>r.v),'Vendedor',10)}</div><div>${gtable(group(rs,r=>r.t),'Cliente',10)}</div></div></div>
  <div class="card"><h3>Patrón por día de la semana <small>(venta promedio; con pocas semanas es solo orientativo)</small></h3>${dows.map(d=>`<div class="row"><span>${d.n} (${d.c})</span>${bar(d.v/mx,[0,'n'],null,short(d.v))}<em>${d.c} días</em></div>`).join('')}</div>`;
}
document.addEventListener('click',e=>{
  const t=e.target.closest('[data-sev],[data-dsel],[data-copy]');if(!t)return;
  if(t.dataset.sev){UI.sev=UI.sev===+t.dataset.sev?0:+t.dataset.sev;render(true)}
  else if(t.dataset.dsel){UI.dsel=+t.dataset.dsel;render(true)}
  else{const l=model().lineas.find(x=>x.key===t.dataset.copy),txt=planTexto(l),ok=()=>{t.textContent='Copiado ✓'},fb=()=>{const a=document.createElement('textarea');a.value=txt;document.body.append(a);a.select();document.execCommand('copy');a.remove();ok()};
    navigator.clipboard?navigator.clipboard.writeText(txt).then(ok,fb):fb()}
});
document.addEventListener('change',e=>{if(e.target.id==='cat'){UI.cat=e.target.value;render(true)}});

/* ---------- eventos ---------- */
document.addEventListener('click',e=>{
  const t=e.target.closest('[data-tab],[data-punto],[data-line],[data-day],[data-per],[data-sel],[data-close],#csvq,#csvm,#reset,#play,#clear');if(!t)return;
  if(t.id==='play'){play();return}
  if(t.id==='clear'){stop();FSEC[seccion(UI.tab)].forEach(quitar);UI.ar=UI.as=UI.estado=UI.cat=UI.kq=UI.cq='';UI.day=null;UI.des='';UI.sel=null;UI.sinSub=UI.csin=false;UI.sev=UI.extra=UI.cp=UI.kp=0;UI.q={punto:'',vend:'',texto:'',desde:'',hasta:'',grupo:'cliente'};render();return}
  if(t.dataset.line){const l=M.lineas.find(x=>x.key===t.dataset.line);UI.ar=l.p;UI.as=l.key;ir('vamos');UI.ar=l.p;UI.as=l.key;render();scrollTo(0,0);return}
  if(t.dataset.day){stop();UI.day=+t.dataset.day;render();return}
  if(t.dataset.per){UI.per=t.dataset.per;render();return}
  if(t.dataset.tab){ir(t.dataset.tab);render()}
  else if(t.dataset.punto){UI.ar=t.dataset.punto;UI.as='';ir('vamos');render();scrollTo(0,0)}
  else if(t.dataset.sel){e.preventDefault();UI.sel=t.dataset.sel;render();scrollTo(0,0)}
  else if(t.hasAttribute('data-close')){UI.sel=null;render()}
  else if(t.id==='reset'){UI.sim={};store.set('sim',{});render()}
  else if(t.id==='csvq')csv('consulta_ventas.csv',[['Fecha','Vendedor','Punto','Documento','Cliente','Producto','Cantidad','Venta neta'],...qRows().map(r=>[dlabel(r.f),r.v,r.a,r.doc,r.t,r.d,r.q,Math.round(r.n)])]);
  else if(t.id==='csvm'){const com=store.get('compromisos',{});csv('escenario_metas.csv',[['Punto','Asesor','Meta simulada','Venta','% proyectado','Requerido por día','Comisión','Compromiso'],...model(true).lineas.map(l=>[l.p,l.n,l.meta,Math.round(l.venta),pct(l.pp),Math.round(l.dia),Math.round(l.com),com[l.key]||''])])}
});
document.addEventListener('input',e=>{
  const t=e.target;
  if(t.id==='gday'){stop();const ds=M.days.filter(d=>d.f<=M.max),d=ds[+t.value];UI.day=d.f===M.max?null:d.f;if(UI.des&&UI.des>d.f)UI.des=d.f<=ds[0].f?'':d.f;render(true);return}
  if(t.id==='gdes'){stop();const ds=M.days.filter(d=>d.f<=M.max),i=Math.min(+t.value,Math.max(ds.findIndex(d=>d.f===M.corte),0));UI.des=i?ds[i].f:'';render(true);return}
  if(t.id==='extra'){UI.extra=+t.value;$('#sim2').innerHTML=extraHTML();return}
  if(t.id.startsWith('q_')){UI.q[t.id.slice(2)]=t.value;$('#qres').innerHTML=qResult()}
  else if(t.dataset.sim){const v=t.value===''?undefined:Math.max(+t.value,0);if(v===undefined)delete UI.sim[t.dataset.sim];else UI.sim[t.dataset.sim]=v;store.set('sim',UI.sim);$('#sim').innerHTML=simSummary()}
  else if(t.dataset.c){const c=store.get('compromisos',{});c[t.dataset.c]=t.value;store.set('compromisos',c)}
});
document.addEventListener('change',e=>{
  const t=e.target;
  if(t.id==='sinSub'){UI.sinSub=t.checked;render()}
  else if(t.id==='gar'){UI.ar=t.value;UI.as='';UI.sel=null;render()}
  else if(t.id==='gas'){UI.as=t.value;UI.extra=0;if(t.value)UI.ar=M.lineas.find(l=>l.key===t.value).p;UI.sel=null;render()}
  else if(t.id==='fe'){UI.estado=t.value;render()}
  else if(t.id==='pn'){UI.pn=+t.value;render(true)}
});

/* ---------- vínculo con el archivo ---------- */
const status=(s,bad)=>{$('#status').textContent=s;$('#status').className=bad?'bad':''};
async function load(file){
  try{const m=parse(new Uint8Array(await file.arrayBuffer()));M=m;render();status(`${file.name} · leído ${new Date().toLocaleTimeString('es-CO')}`);return true}
  catch(err){console.error(err);status('No se pudo leer: '+err.message,true);return false}
}
/* ---------- tooltip ---------- */
document.addEventListener('pointermove',e=>{
  const t=e.target.closest?.('[data-tip]'),tip=$('#tip');
  if(!t){tip.hidden=true;return}
  tip.hidden=false;tip.innerHTML=t.dataset.tip.split('|').map((x,i)=>i?`<div>${esc(x)}</div>`:`<b>${esc(x)}</b>`).join('')+(t.closest(FSEL)&&!t.closest('[data-cli]')?'<small>👆 Clic para filtrar</small>':t.closest('[data-cli]')?'<small>👆 Clic para abrir el cliente</small>':'');
  tip.style.left=Math.min(e.clientX+14,innerWidth-tip.offsetWidth-8)+'px';tip.style.top=Math.min(e.clientY+14,innerHeight-tip.offsetHeight-8)+'px';
});

/* ========== histórico y clientes ========== */
const SUB=/subdistribuci/i;
let HS=null, CL=null, clKey='';
const med=a=>{const s=[...a].sort((x,y)=>x-y),m=s.length>>1;return s.length%2?s[m]:(s[m-1]+s[m])/2};
const MES=['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];
const moDe=s=>ym(s)%12;
const cid=t=>{const a=String(t).trim().split(/\s+/)[0];return /^\d{5,}/.test(a)?a:String(t).trim().toUpperCase()};
const anon=t=>/consumidor final|^222222/i.test(t);
function parseHist(buf,acc){
  const wb=XLSX.read(buf,{type:'array',dense:true,cellFormula:false,cellHTML:false,cellText:false});
  const A=acc||{rows:[],V:[],T:[],P:[],iv:new Map(),it:new Map(),ip:new Map(),hojas:[],vis:new Set()};
  const {rows,V,T,P,iv,it,ip,hojas}=A,antes=A.vis,nuevas=new Set();
  const id=(arr,map,v)=>{let i=map.get(v);if(i===undefined){i=arr.push(v)-1;map.set(v,i)}return i};
  for(const name of wb.SheetNames){
    const a=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,raw:true,defval:null});if(!a.length){hojas.push({name,n:0});continue}
    const H=a[0].map(h=>String(h||'').trim().toLowerCase()),col=n=>H.findIndex(h=>h.startsWith(n));
    const c=[col('vendedor'),col('fecha'),col('tercero'),col('descrip'),col('cantidad'),col('venta neta'),col('documento')];
    if(c.slice(0,6).some(i=>i<0)){hojas.push({name,n:0,mal:1});continue}
    const n0=rows.length;let tot=0,rep=0;
    for(let k=1;k<a.length;k++){const r=a[k],v=r[c[0]],f=r[c[1]];if(!v||typeof f!=='number')continue;
      const ln=[id(V,iv,v),Math.floor(f),id(T,it,String(r[c[2]]||'')),id(P,ip,String(r[c[3]]||'')),num(r[c[4]]),num(r[c[5]]),c[6]<0?'':String(r[c[6]]??'')];
      if(acc){const q=ln.join('|');tot++;if(antes.has(q)){rep++;continue}nuevas.add(q)}
      rows.push(ln)}
    hojas.push({name:(A.arch?A.arch+' › ':'')+name,n:rows.length-n0,rep:tot>0&&rep===tot?1:0});
  }
  nuevas.forEach(q=>antes.add(q));
  if(!rows.length)throw new Error('No encontré ventas. Se necesitan las columnas Vendedor, Fecha, Tercero, Descripción, Cantidad y Venta Neta.');
  return A;
}
let _hm=null;function hsMax(){const y0=M?Math.floor(ym(M.corte)/12)*12:0,k=HS.rows.length+'|'+y0;if(_hm&&_hm.r===HS.rows&&_hm.k===k)return _hm.v;let m=0,g=0;for(const r of HS.rows){if(r[1]>g)g=r[1];if(r[1]>m&&ym(r[1])>=y0)m=r[1]}m=m||g;_hm={r:HS.rows,k,v:m};return m}
const hsSinAnio=()=>!!(M&&HS&&!HS.rows.some(r=>ym(r[1])>=Math.floor(ym(M.corte)/12)*12));

async function loadHist(files){
  files=[].concat(files);
  status('Leyendo el histórico, puede tardar unos segundos…');await new Promise(r=>setTimeout(r,60));
  try{let acc=files.length>1?{rows:[],V:[],T:[],P:[],iv:new Map(),it:new Map(),ip:new Map(),hojas:[],vis:new Set()}:null,r0=null;
    for(const f of files){if(acc)acc.arch=f.name.replace(/\.xlsx?$/i,'').slice(0,40);const r=parseHist(new Uint8Array(await f.arrayBuffer()),acc);if(!acc)r0=r;await new Promise(r=>setTimeout(r,20))}
    HS=r0||acc;delete HS.iv;delete HS.it;delete HS.ip;delete HS.vis;delete HS.arch;HS.name=files.map(f=>f.name).join(' + ');clKey='';
    status(`Histórico cargado: ${HS.rows.length.toLocaleString('es-CO')} líneas`);render();return true}
  catch(e){console.error(e);status('No se pudo leer el histórico: '+e.message,true);return false}
}
/* histórico (meses anteriores) + mes en curso */
function todas(todos){
  const mes=ym(M.corte),y0=Math.floor(mes/12)*12,a=HS.rows.filter(r=>ym(r[1])<mes&&(todos||ym(r[1])>=y0)&&!M.subV.has(HS.V[r[0]])).map(r=>({v:HS.V[r[0]],f:r[1],t:HS.T[r[2]],d:HS.P[r[3]],q:r[4],n:r[5],doc:r[6]}));
  const b=a.concat(M.rows);
  if(ENL===null)cargarEnl();
  return LMAP.size?b.map(r=>{const g=LMAP.get(cid(r.t));return g&&r.t!==g.n?{...r,t:g.n}:r}):b;
}
function duenos(){
  const m=new Map();M.all.forEach(r=>{const o=m.get(r.v)||{};o[r.k]=(o[r.k]||0)+1;m.set(r.v,o)});
  const out=new Map();m.forEach((o,v)=>{const k=Object.entries(o).sort((a,b)=>b[1]-a[1])[0][0];out.set(v,{k,a:k.split('|')[0]})});return out;
}
function clientes(){
  if(!HS||!M)return [];
  const key=M.corte+'|'+M.all.length+'|'+HS.rows.length+'|'+LMAP.size;if(key===clKey)return CL;
  const g=new Map(),own=duenos(),mesAct=ym(M.corte);
  for(const r of todas()){if(anon(r.t))continue;const k=cid(r.t);let c=g.get(k);if(!c){c={k,t:r.t,rows:[],total:0};g.set(k,c)}c.rows.push(r);c.total+=r.n}
  CL=[...g.values()].map(c=>{
    const dias=[...new Set(c.rows.filter(r=>r.n>0).map(r=>r.f))].sort((a,b)=>a-b);if(!dias.length||Math.round(c.total)<=0)return null;
    const ult=dias.at(-1),rec=M.corte-ult,ciclo=dias.length>=3?med(dias.slice(1).map((d,i)=>d-dias[i])):null;
    const ini=ym(dias[0]),nm=Math.max(mesAct-ini,1),prom=c.total/(mesAct===ini?1:nm);
    const last=c.rows.filter(r=>r.f===ult)[0],o=own.get(last.v);
    const ventana=(a,b)=>sum(c.rows.filter(r=>ym(r.f)>=a&&ym(r.f)<b),r=>r.n),rec3=ventana(mesAct-3,mesAct)/3,antes=mesAct-3>ini?ventana(ini,mesAct-3)/(mesAct-3-ini):0;
    let est;
    if(ini===mesAct)est='Nuevo';
    else if(ciclo===null)est=rec>60?'Ocasional':'Activo';
    else if(rec>90&&rec>2*ciclo)est='Perdido';
    else if(rec>21&&rec>2*Math.max(ciclo,7))est='En riesgo';
    else if(antes>0&&rec3<antes*.6)est='Comprando menos';
    else est='Activo';
    const anio=Math.floor(mesAct/12),mm=Array.from({length:mesAct%12+1},()=>({n:0,q:0,c:0,docs:new Set()})),todosDocs=new Set();
    for(const r of c.rows){const k=ym(r.f);if(Math.floor(k/12)!==anio||k>mesAct)continue;const x=mm[k%12];x.n+=r.n;x.q+=r.q;if(r.n>0){const d=(r.doc||'')+'#'+r.f;x.docs.add(d);todosDocs.add(d)}}
    mm.forEach(x=>{x.n=Math.round(x.n);x.c=x.docs.size;delete x.docs});
    const nc=todosDocs.size,activos=mm.filter(x=>x.n>0).length,cerr=mm.slice(0,mesAct%12),u3=sum(cerr.slice(-3),x=>x.n)/3,p3=sum(cerr.slice(-6,-3),x=>x.n)/3,tend=p3>0?u3/p3-1:null;
    return {...c,al:(LMAP.get(c.k)?.m||[]).map(x=>x.n).join(' '),mm,nc,activos,tend,ticket:nc?c.total/nc:0,ult,rec,ciclo,prom,est,v:last.v,linea:o?.k||'',area:o?.a||'',sinVend:!o,compras:dias.length};
  }).filter(Boolean).sort((a,b)=>b.prom-a.prom);
  clKey=key;return CL;
}
const enAlcance=()=>clientes().filter(c=>(!UI.ar||c.area===UI.ar)&&(!UI.as||c.linea===UI.as));
const CEST=[['En riesgo','y','▲'],['Perdido','r','✕'],['Comprando menos','y','▼'],['Activo','g','✓'],['Nuevo','g','★'],['Ocasional','n','•']];
const cbadge=e=>{const x=CEST.find(s=>s[0]===e);return `<span class="b ${x[1]}">${x[2]} ${e}</span>`};
const riesgo=a=>a.filter(c=>c.est==='En riesgo'||c.est==='Comprando menos');
const gestion=()=>store.get('gestion',{});
/* venta por mes del alcance y por día hábil */
function porMes(){
  const own=duenos(),fest=new Set(M.festivos),res=new Map();
  for(const r of todas()){const o=own.get(r.v);if(UI.ar&&o?.a!==UI.ar)continue;if(UI.as&&o?.k!==UI.as)continue;
    const k=ym(r.f),x=res.get(k)||{k,n:0,max:0};x.n+=r.n;x.max=Math.max(x.max,r.f);res.set(k,x)}
  return [...res.values()].sort((a,b)=>a.k-b.k).map(x=>{let dh=0;for(let f=x.max;ym(f)===x.k;f--){const d=new Date(Math.round((f-25569)*864e5)).getUTCDay();if(!fest.has(f)&&d!==0)dh+=d===6?.5:1}
    return {...x,dh,dia:x.n/(dh||1),mes:MES[x.k%12],act:x.k===ym(M.corte)}});
}
function barrasMes(data,key,title){
  const W=560,H=200,B=20,top=Math.max(...data.map(d=>d[key]),1)*1.15,bw=W/data.length;
  return `<div class="card"><h3>${title}</h3><svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${title}">${data.map((d,i)=>{const h=Math.max(d[key],0)/top*(H-B-16),x=i*bw,y=H-B-h;return `<rect x="${x+4}" y="${y}" width="${bw-8}" height="${h}" rx="4" fill="${d.act?'#104281':'#86b6ef'}"/><text x="${x+bw/2}" y="${y-4}" text-anchor="middle">${Math.round(d[key]/1e6)}</text><text x="${x+bw/2}" y="${H-5}" text-anchor="middle">${d.mes}${d.act?'*':''}</text><rect class="hit" x="${x}" y="0" width="${bw}" height="${H-B}" data-mes="${d.k%12}" data-tip="${d.mes}${d.act?' (parcial)':''}|Venta: ${money(d.n)}|Días hábiles: ${d.dh}|Por día hábil: ${money(d.dia)}"/>`}).join('')}</svg><div class="leg">Cifras en millones. * Mes en curso, incompleto.</div></div>`;
}
const FREQ={'1':['Solo 1 mes',1,1],'2':['2 a 3 meses',2,3],'4':['4 a 7 meses',4,7],'8':['8 meses o más',8,99]};
const nmes=()=>ym(M.corte)%12+1;
const flecha=t=>t==null?'—':`<span class="${t>=0?'up':'down'}">${t>=0?'▲':'▼'} ${pct(Math.abs(t))}</span>`;
const miles=n=>Math.abs(n)>=1e6?(n/1e6).toLocaleString('es-CO',{maximumFractionDigits:1})+' M':n?Math.round(n/1e3).toLocaleString('es-CO')+' K':'·';
const METRICA={n:['Valor comprado',x=>x.n,miles],c:['Número de compras',x=>x.c,v=>v||'·'],q:['Unidades',x=>x.q,v=>v?Math.round(v).toLocaleString('es-CO'):'·']};
function lectura(c){
  const meses=nmes(),sin=c.mm.map((x,i)=>x.n>0?null:MES[i]).filter(Boolean),mejor=c.mm.reduce((a,x,i)=>x.n>c.mm[a].n?i:a,0);
  const t=[`Compró en <b>${c.activos} de ${meses} meses</b>, con ${c.nc} compras y un promedio de <b>${money(c.ticket)}</b> por compra.`,`Su mejor mes fue <b>${MES[mejor]}</b> (${money(c.mm[mejor].n)}).`];
  if(sin.length&&sin.length<meses)t.push(`Sin compras en: ${sin.join(', ')}.`);
  if(c.tend!=null)t.push(`Los últimos 3 meses cerrados van ${c.tend>=0?'<b>por encima</b>':'<b>por debajo</b>'} de los 3 anteriores en ${pct(Math.abs(c.tend))}.`);
  if(c.ciclo)t.push(`Compra cada ${Math.round(c.ciclo)} días y lleva ${c.rec} sin comprar${c.rec>c.ciclo*1.5?': <b>ya está atrasado</b>':''}.`);
  return t.join(' ');
}
function fichaCliente(c){
  const meses=c.mm,max=Math.max(...meses.map(m=>m.n),1),ventas=c.rows.filter(r=>!isSvc(r.d));
  const prods=group(ventas,r=>r.d);
  const dejo=prods.filter(p=>{const rs=c.rows.filter(r=>r.d===p.k&&r.n>0);return new Set(rs.map(r=>ym(r.f))).size>=2&&M.corte-Math.max(...rs.map(r=>r.f))>60}).slice(0,5);
  const mios=new Set(c.rows.map(r=>code(r.d))),base=new Set(prods.slice(0,3).map(p=>p.k)),cnt=new Map();
  clientes().forEach(o=>{if(o.k===c.k||o.rows.filter(r=>base.has(r.d)).length<2)return;new Set(o.rows.filter(r=>r.n>0&&!isSvc(r.d)&&!mios.has(code(r.d))).map(r=>r.d)).forEach(d=>cnt.set(d,(cnt.get(d)||0)+1))});
  const sug=[...cnt].sort((a,b)=>b[1]-a[1]).slice(0,5);
  const li=(a,f,v)=>a.length?'<ul>'+a.map(x=>`<li>${f(x)}</li>`).join('')+'</ul>':`<p>${v}</p>`;
  const top=prods.slice(0,12),pm=top.map(p=>{const v=meses.map(()=>0);c.rows.forEach(r=>{if(r.d===p.k&&ym(r.f)<=ym(M.corte)&&Math.floor(ym(r.f)/12)===Math.floor(ym(M.corte)/12))v[moDe(r.f)]+=r.q});return [p,v]});
  const facturas=[...c.rows.reduce((m,r)=>{const k=r.f+'#'+(r.doc||''),o=m.get(k)||{f:r.f,doc:r.doc,v:r.v,n:0,p:[]};o.n+=r.n;o.p.push(`${corto(r.d,30)} (${Math.round(r.q)})`);m.set(k,o);return m},new Map()).values()].sort((a,b)=>b.f-a.f);
  const dias=['Lun','Mar','Mié','Jue','Vie','Sáb','Dom'].map(d=>[d,facturas.filter(x=>x.n>0&&wd(x.f)===d).length]).filter(x=>x[1]),md=Math.max(...dias.map(x=>x[1]),1);
  return `<div class="card sel" id="ficha"><h3>${esc(c.t)} ${cbadge(c.est)} <button data-cli="">Cerrar ficha</button> <button data-en="ficha" data-c="${esc(c.k)}">🔗 Enlazar con otro cliente</button></h3>${enlInfo(c)}
  <p>${lectura(c)}</p><p>Última compra <b>${dlabel(c.ult)}</b>. Lo atendió ${esc(c.v)}${c.area?' · '+esc(c.area):''}.</p>
  <div class="kpis">${kpi('Comprado en el año',short(c.total),money(c.total))}${kpi('Número de compras',c.nc,c.activos+' meses con compra')}${kpi('Ticket promedio',short(c.ticket),'por compra')}${kpi('Tendencia 3 meses',flecha(c.tend),'contra los 3 anteriores')}</div>
  <h3>Comportamiento mes a mes</h3><div class="sc"><table class="mx"><tr><th>Mes</th><th>Comprado</th><th></th><th>Compras</th><th>Unidades</th><th>Ticket</th></tr>${meses.map((m,i)=>`<tr><td>${MES[i]}${i===nmes()-1?'*':''}</td><td>${money(m.n)}</td><td style="width:40%">${bar(m.n/max,[0,'n'])}</td><td>${m.c}</td><td>${Math.round(m.q).toLocaleString('es-CO')}</td><td>${m.c?short(m.n/m.c):'—'}</td></tr>`).join('')}</table></div>
  <h3>Qué lleva cada mes <small>(unidades, 12 productos principales)</small></h3><div class="sc"><table class="mx"><tr><th>Producto</th>${meses.map((_,i)=>`<th>${MES[i]}</th>`).join('')}<th>Valor año</th></tr>${pm.map(([p,v])=>`<tr><td>${esc(p.k)}</td>${v.map(x=>`<td class="${x?'on':''}">${x?Math.round(x):'·'}</td>`).join('')}<td>${short(p.n)}</td></tr>`).join('')}</table></div>
  <div class="two"><div><h3>Lo que más compra</h3>${li(prods.slice(0,6),p=>esc(p.k)+' · '+short(p.n),'Sin productos.')}<h3>Qué día compra</h3>${dias.map(([d,n])=>`<div class="row"><span>${d}</span>${bar(n/md,[0,'n'])}<em>${n}</em></div>`).join('')}</div>
  <div><h3>Dejó de llevar <small>(hace más de 60 días)</small></h3>${li(dejo,p=>esc(p.k),'Nada relevante.')}<h3>Para ofrecerle <small>(llevan clientes con compras parecidas)</small></h3>${li(sug,([p])=>esc(p),'Sin sugerencias.')}</div></div>
  <h3>Sus compras <small>(${facturas.length} documentos)</small></h3><div class="sc scroll"><table><tr><th>Fecha</th><th>Documento</th><th>Valor</th><th>Lo atendió</th><th>Productos (unidades)</th></tr>${facturas.slice(0,200).map(x=>`<tr><td>${dlabel(x.f)}</td><td>${esc(x.doc)}</td><td>${money(x.n)}</td><td>${esc(x.v)}</td><td>${esc(x.p.join(', '))}</td></tr>`).join('')}</table></div></div>`;
}
function tablaClientes(){
  const q=(UI.cq||'').toLowerCase().split(/\s+/).filter(Boolean);
  const a=cartera().filter(c=>(UI.tab!=='ccontacto'||REC.includes(c.est))&&(!UI.csin||c.sinVend)&&q.every(w=>(c.t+' '+c.v+' '+(c.al||'')).toLowerCase().includes(w)));
  const orden={total:c=>c.total,prom:c=>c.prom,nc:c=>c.nc,ticket:c=>c.ticket,rec:c=>c.rec,tend:c=>c.tend??-9e9,activos:c=>c.activos,nombre:c=>c.t};
  const k=UI.cs||'total';
  return a.sort(k==='nombre'?(x,y)=>x.t.replace(/^\d+\s*/,'').localeCompare(y.t.replace(/^\d+\s*/,'')):(x,y)=>orden[k](y)-orden[k](x));
}
function filasClientes(){
  const a=tablaClientes(),g=gestion(),E=['Pendiente','Llamado','Visitado','Hizo pedido','No le interesa'],PP=50,pags=Math.max(Math.ceil(a.length/PP),1),p=Math.min(UI.cp||0,pags-1),ver=a.slice(p*PP,p*PP+PP);
  const th=(k,t)=>`<th><a href="#" data-cs="${k}">${t}${(UI.cs||'total')===k?' ↓':''}</a></th>`,nombre=c=>`<td><a href="#" data-cli="${esc(c.k)}">${esc(c.t)}</a></td>`;
  let h;
  if(UI.tab==='ccontacto')h=`<tr>${th('nombre','Cliente')}<th>Estado</th>${th('prom','Compra mensual prom.')}<th>Última compra</th>${th('rec','Días sin comprar')}<th>Compra cada</th><th>Lo atendió</th><th>Gestión</th><th>Motivo / nota</th></tr>${ver.map(c=>`<tr>${nombre(c)}<td>${cbadge(c.est)}</td><td>${money(c.prom)}</td><td>${dlabel(c.ult)}</td><td>${c.rec}</td><td>${c.ciclo?Math.round(c.ciclo)+' días':'—'}</td><td>${esc(c.v)}${c.sinVend?' <span class="b n">sin ventas este mes</span>':''}</td><td><select data-ge="${esc(c.k)}">${opts(E,g[c.k]?.e||'Pendiente')}</select></td><td><input data-gn="${esc(c.k)}" value="${esc(g[c.k]?.n||'')}"></td></tr>`).join('')}`;
  else{const [,val,fmt]=METRICA[UI.cv||'n'];
    h=`<tr>${th('nombre','Cliente')}<th>Estado</th>${[...Array(nmes()).keys()].map(i=>`<th>${MES[i]}${i===nmes()-1?'*':''}</th>`).join('')}${th('total','Total año')}${th('nc','Compras')}${th('activos','Meses')}${th('ticket','Ticket')}${th('tend','Tendencia')}</tr>${ver.map(c=>{const mx=Math.max(...c.mm.map(val),1);return `<tr>${nombre(c)}<td>${cbadge(c.est)}</td>${c.mm.map((x,i)=>{const v=val(x);return `<td class="hc" style="background:rgba(42,120,214,${v>0?(.1+.55*v/mx).toFixed(2):0})" data-tip="${MES[i]}|${money(x.n)}|${x.c} compras|${Math.round(x.q)} unidades">${fmt(v)}</td>`}).join('')}<td><b>${short(c.total)}</b></td><td>${c.nc}</td><td>${c.activos}</td><td>${short(c.ticket)}</td><td>${flecha(c.tend)}</td></tr>`}).join('')}`}
  return `<div class="sc"><table class="mx">${h}</table></div><div class="pag"><button data-cp="${p-1}" ${p?'':'disabled'}>‹ Anterior</button><span>Página ${p+1} de ${pags} · ${a.length.toLocaleString('es-CO')} clientes · ${short(sum(a,c=>c.total))} en el año</span><button data-cp="${p+1}" ${p<pags-1?'':'disabled'}>Siguiente ›</button></div>`;
}
function analisisCartera(a){
  const n=nmes(),xf=cartera(['cf']),xt=cartera(['ft']),filas=[...Array(n).keys()].map(i=>{
    const hoy=a.filter(c=>c.mm[i].n>0),nuevos=hoy.filter(c=>c.mm.slice(0,i).every(x=>x.n<=0)).length,vuelven=i>1?hoy.filter(c=>c.mm[i-1].n<=0&&c.mm.slice(0,i-1).some(x=>x.n>0)).length:0;
    const antes=i?a.filter(c=>c.mm[i-1].n>0):[],siguen=antes.filter(c=>c.mm[i].n>0).length,venta=sum(a,c=>c.mm[i].n),compras=sum(a,c=>c.mm[i].c);
    return {i,clientes:hoy.length,nuevos:i?nuevos:null,vuelven:i>1?vuelven:null,dejan:i?antes.length-siguen:null,ret:antes.length?siguen/antes.length:null,venta,compras,ticket:compras?venta/compras:0}});
  const max=Math.max(...filas.map(f=>f.clientes),1),totF=sum(xf,c=>c.total)||1,totT=sum(xt,c=>c.total)||1,ord=[...xt].sort((x,y)=>y.total-x.total);
  const conc=[10,50,200].map(k=>[`Los ${k} que más compran`,sum(ord.slice(0,k),c=>c.total)/totT]);
  const fr=Object.entries(FREQ).map(([k,[t,lo,hi]])=>{const x=xf.filter(c=>c.activos>=lo&&c.activos<=hi);return [t,x.length,sum(x,c=>c.total)/totF,k]});
  const v=x=>x??'—';
  return `<div class="card"><h3>Comportamiento de los clientes mes a mes</h3><div class="sc"><table class="mx"><tr><th>Mes</th><th>Clientes que compraron</th><th></th><th>Nuevos</th><th>Vuelven tras no comprar</th><th>No repitieron</th><th>Retención</th><th>Compras</th><th>Ticket promedio</th><th>Venta</th></tr>${filas.map(f=>`<tr data-mes="${f.i}"><td>${MES[f.i]}${f.i===n-1?'*':''}</td><td><b>${f.clientes}</b></td><td style="width:18%">${bar(f.clientes/max,[0,'n'])}</td><td>${v(f.nuevos)}</td><td>${v(f.vuelven)}</td><td>${v(f.dejan)}</td><td>${f.ret==null?'—':pct(f.ret)}</td><td>${f.compras}</td><td>${short(f.ticket)}</td><td>${short(f.venta)}</td></tr>`).join('')}</table></div><small>* Mes en curso, incompleto: sus cifras de retención todavía van a subir. “No repitieron” compraron el mes anterior y no en este.</small></div>
  <div class="grid2"><div class="card"><h3>Con qué frecuencia compran</h3>${fr.map(([t,c,p,k])=>`<div class="row" data-f="cf:${k}"><span>${t}</span>${bar(p,[0,'n'],null,pct(p))}<em>${c} clientes · ${pct(p)} de la venta</em></div>`).join('')}</div><div class="card"><h3>Concentración de la venta</h3>${conc.map(([t,p],i)=>`<div class="row" data-f="ft:${[10,50,200][i]}"><span>${t}</span>${bar(p,[0,'n'])}<em>${pct(p)}</em></div>`).join('')}</div></div>`;
}
const sinHist='<div class="card" style="text-align:center"><h3>Cargue el histórico de ventas</h3><p>Ponga en la carpeta de Drive el archivo de enero a noviembre (nombre con “historico” o “por_asesor”).</p><button data-hist>Seleccionar histórico</button></div>';
const fuente=()=>`${HS&&HS.fallo&&HS.fallo.length?`<div class="card warn"><p><b>⚠ Faltan datos:</b> no se pudo descargar ${HS.fallo.map(esc).join(', ')}. Los informes pueden salir incompletos; se reintenta cada minuto.</p></div>`:''}${hsSinAnio()?`<div class="card warn"><p><b>⚠ El histórico no trae ventas del año en curso.</b> Los estados de clientes salen mal hasta que cargue el archivo del año actual (HISTORICO ${Math.floor(ym(M.corte)/12)}).</p></div>`:''}<p class="nota">Histórico hasta ${dlabel(hsMax())} + mes en curso hasta ${dlabel(M.corte)}. No incluye consumidor final. <button data-hist>Cambiar histórico</button></p>`;
const o=(v,t,s)=>`<option value="${v}" ${String(s??'')===String(v)?'selected':''}>${t}</option>`;
const buscador=()=>`<input type="search" id="cq" placeholder="Nombre, NIT o vendedor" value="${esc(UI.cq||'')}">`;
document.addEventListener('click',e=>{
  const t=e.target.closest('[data-hist],[data-cli],[data-csin],[data-csv],[data-cs],[data-cp],[data-clim]');if(!t)return;
  if(t.hasAttribute('data-hist'))$('#hfile').click();
  else if(t.hasAttribute('data-csin')){if(UI.tab==='ccontacto')UI.csin=!UI.csin;else{ir('ccontacto');UI.csin=true}UI.cp=0;render()}
  else if(t.hasAttribute('data-cs')){e.preventDefault();UI.cs=t.dataset.cs;UI.cp=0;$('#ctab').innerHTML=filasClientes()}
  else if(t.hasAttribute('data-cp')){UI.cp=+t.dataset.cp;$('#ctab').innerHTML=filasClientes()}
  else if(t.hasAttribute('data-clim')){UI.cq=UI.ce=UI.fm=UI.cf=UI.ft=UI.fp='';UI.cmm='si';UI.csin=false;UI.cp=0;render(true)}
  else if(t.hasAttribute('data-cli')){e.preventDefault();const k=t.dataset.cli;if(UI.tab!=='cbuscar'&&UI.tab!=='ccontacto')ir('cbuscar');UI.cli=k;render(true);scrollTo(0,0)}
  else{const g=gestion(),ms=[...Array(nmes()).keys()];csv('clientes.csv',[['Cliente','Estado','Total año','Compras','Meses con compra','Ticket promedio',...ms.map(i=>'Valor '+MES[i]),...ms.map(i=>'Compras '+MES[i]),'Última compra','Días sin comprar','Compra cada (días)','Lo atendió','Área actual','Gestión','Nota'],...tablaClientes().map(c=>[c.t,c.est,Math.round(c.total),c.nc,c.activos,Math.round(c.ticket),...c.mm.map(x=>Math.round(x.n)),...c.mm.map(x=>x.c),dlabel(c.ult),c.rec,c.ciclo?Math.round(c.ciclo):'',c.v,c.area,g[c.k]?.e||'Pendiente',g[c.k]?.n||''])])}
});
document.addEventListener('change',e=>{const k=e.target.dataset.cf;if(k){UI[k]=e.target.value;UI.cp=0;render(true)}});
const guardaG=(k,f,v)=>{const g=gestion();g[k]={...g[k],[f]:v};store.set('gestion',g)};
document.addEventListener('input',e=>{if(e.target.id==='cq'){UI.cq=e.target.value;UI.cp=0;$('#ctab').innerHTML=filasClientes()}else if(e.target.dataset.gn)guardaG(e.target.dataset.gn,'n',e.target.value)});
document.addEventListener('change',e=>{if(e.target.dataset.ge)guardaG(e.target.dataset.ge,'e',e.target.value)});
$('#hfile').onchange=e=>{const f=e.target.files[0];if(f)loadHist(f);e.target.value=''};

/* ========== informe gráfico ========== */
const PAL=['#2a78d6','#008300','#e87ba4','#eda100','#1baf7a','#eb6834'];
const colorArea=a=>PAL[M.puntos.findIndex(p=>p.p===a)]||'#8a8f98';
const corto=(t,n=34)=>{t=String(t).replace(/^\S+\s/,'');return t.length>n?t.slice(0,n-1)+'…':t};
function dona(items,centro='venta',hd='Área'){
  const VH={'venta':'Vendido','por vender':'Falta por vender','al mes':'Compra mensual','comisión':'Comisión','por cobrar':'Por cobrar'},vh=VH[centro]||'Valor',its=items.filter(i=>i.v>0),hm=its.some(i=>i.m);
  const tot=sum(items,i=>Math.max(i.v,0));if(!tot)return '<p>Sin ventas.</p>';
  let a=-Math.PI/2;const R=90,r=56,C=100,P=(q,rad)=>(C+rad*Math.cos(q)).toFixed(2)+' '+(C+rad*Math.sin(q)).toFixed(2);
  const arcs=items.filter(i=>i.v>0).map(i=>{const a0=a,b=a+Math.min(i.v/tot,.9999)*Math.PI*2,big=b-a0>Math.PI?1:0,d=`M${P(a0,R)}A${R} ${R} 0 ${big} 1 ${P(b,R)}L${P(b,r)}A${r} ${r} 0 ${big} 0 ${P(a0,r)}Z`,m=(a0+b)/2,mx=C+(R+r)/2*Math.cos(m),my=C+(R+r)/2*Math.sin(m);a=b;
    return `<path d="${d}" fill="${i.c}" stroke="#fff" stroke-width="2" data-tip="${esc(i.n)}|${money(i.v)}|${pct(i.v/tot)}" ${i.f?`data-f="${esc(i.f)}"`:''}/>`+(i.v/tot>=.07?`<text x="${mx.toFixed(1)}" y="${(my+4).toFixed(1)}" text-anchor="middle" style="font-size:11px;font-weight:700;fill:#fff;pointer-events:none">${Math.round(i.v/tot*100)}%</text>`:'')}).join('');
  return `<div class="dona"><svg viewBox="0 0 200 200" role="img" aria-label="Participación de la venta">${arcs}<text x="100" y="98" text-anchor="middle" style="font-size:18px;font-weight:700;fill:#17241f">${short(tot)}</text><text x="100" y="116" text-anchor="middle">${centro}</text></svg>
  <table class="dl"><tr><th>${esc(hd)}</th><th>${esc(vh)}</th><th>Participación</th>${hm?'<th>Avance vs su meta</th>':''}</tr>${its.map(i=>`<tr ${i.f?`data-f="${esc(i.f)}"`:''}><td><s style="background:${i.c}"></s>${esc(i.n)}</td><td><strong>${short(i.v)}</strong></td><td>${pct(i.v/tot)}</td>${hm?`<td>${i.m?`<div class="mini"><div style="width:${Math.min(i.v/i.m,1)*100}%;background:${i.c}"></div></div>${pct(i.v/i.m)}`:'<span class="mut">Sin meta</span>'}</td>`:''}</tr>`).join('')}</table></div>`;
}
function agrupadas(ps){
  const W=900,H=290,L=64,B=50,top=Math.max(...ps.flatMap(p=>[p.meta,p.venta,p.proy]),1)*1.18,gw=(W-L)/ps.length,bw=Math.min((gw-16)/3,34),Y=v=>H-B-Math.max(v,0)/top*(H-B-10);
  const barra=(x,v,c,t,k)=>{const y=Y(v),h=H-B-y,r=Math.min(4,h);return h>0?`<path d="M${x} ${H-B}V${y+r}q0-${r} ${r}-${r}h${bw-2*r}q${r} 0 ${r} ${r}V${H-B}Z" fill="${c}" ${k} data-tip="${t}|${money(v)}"/><text x="${x+bw/2}" y="${y-4}" text-anchor="middle" style="font-size:10px;font-weight:700;fill:#17241f">${short(v).replace(' M','M')}</text>`:''};
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Meta, venta y proyección por área">${[0,.25,.5,.75,1].map(q=>`<line x1="${L}" x2="${W}" y1="${Y(top*q)}" y2="${Y(top*q)}" class="gr"/><text x="${L-6}" y="${Y(top*q)+4}" text-anchor="end">${short(top*q)}</text>`).join('')}
  ${ps.map((p,i)=>{const x=L+i*gw+(gw-bw*3-4)/2;return barra(x,p.meta,'#c3cbc8',esc(p.p)+' · Meta',atr(p))+barra(x+bw+2,p.venta,'#104281',esc(p.p)+' · Venta',atr(p))+barra(x+2*bw+4,p.proy,'#5598e7',esc(p.p)+' · Proyección',atr(p))+`<text x="${L+i*gw+gw/2}" y="${H-28}" text-anchor="middle" style="font-weight:700;fill:#17241f">${esc(p.p)}</text><text x="${L+i*gw+gw/2}" y="${H-13}" text-anchor="middle" style="font-size:10px">${p.meta?`Lleva ${pct(p.venta/p.meta)} · proyecta ${pct(p.proy/p.meta)}`:'Sin meta'}</text>`}).join('')}</svg>
  <div class="leg"><span style="background:#c3cbc8"></span>Meta <span style="background:#104281"></span>Venta <span style="background:#5598e7"></span>Proyección</div>`;
}
const barrasH=(g,color='#2a78d6',key='')=>{const max=Math.max(...g.map(x=>x.n),1),tt=Math.max(g.reduce((a,x)=>a+Math.max(x.n,0),0),1);return g.map(x=>`<div class="row hb" ${x.key?`data-line="${esc(x.key)}"`:''} ${key?`data-f="${key}:${esc(x.k)}"`:''} data-tip="${esc(x.k)}|${money(x.n)}|${x.docs.size} documentos"><span>${esc(corto(x.k))}</span><div class="bar det"><i class="${x.n/max<.3?'lo':''}" style="width:${Math.max(x.n/max*100,0)}%;background:${color}"><b>${short(x.n)}</b></i></div><em>${pct(x.n/tt)}</em></div>`).join('')};
function pareto(rows){
  const g=group(rows,r=>r.t).filter(c=>c.n>0),tot=sum(g,c=>c.n);if(!tot)return '<p>Sin datos.</p>';
  const W=560,H=240,L=40,B=30;let ac=0,n80=0;const pts=[[0,0]];g.forEach((c,i)=>{ac+=c.n;if(!n80&&ac>=tot*.8)n80=i+1;pts.push([(i+1)/g.length,ac/tot])});
  const X=v=>L+v*(W-L-10),Y=v=>H-B-v*(H-B-10);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Concentración de clientes">${[0,.2,.4,.6,.8,1].map(q=>`<line x1="${L}" x2="${W-10}" y1="${Y(q)}" y2="${Y(q)}" class="gr"/><text x="${L-5}" y="${Y(q)+4}" text-anchor="end">${q*100}%</text><text x="${X(q)}" y="${H-14}" text-anchor="middle">${q*100}%</text>`).join('')}
  <path d="${pts.map((p,i)=>(i?'L':'M')+X(p[0]).toFixed(1)+' '+Y(p[1]).toFixed(1)).join('')}" class="lr" fill="none"/><circle cx="${X(n80/g.length)}" cy="${Y(.8)}" r="5" class="pt"/><text x="${(L+W)/2}" y="${H-1}" text-anchor="middle">% de los clientes (de mayor a menor compra)</text></svg>
  <p><b>${n80} de ${g.length} clientes</b> (${pct(n80/g.length)}) hacen el 80% de la venta.</p>`;
}
function mensualAreas(){
  if(!HS)return '<p>Aparece cuando esté cargado el histórico.</p>';
  const ar=UI.ar,as=UI.as;UI.as='';
  const out=M.puntos.filter(p=>!ar||p.p===ar).map(p=>{UI.ar=p.p;const h=porMes();if(!h.length)return '';const d=[...Array(ym(M.corte)%12+1).keys()].map(i=>h.find(x=>x.k%12===i)||{mes:MES[i],n:0,dia:0,act:i===moDe(M.corte)});
    const W=280,H=110,top=Math.max(...d.map(x=>x.dia),1)*1.2,bw=W/d.length;
    return `<div class="mm" data-punto="${esc(p.p)}"><b><s style="background:${colorArea(p.p)}"></s>${esc(p.p)}</b><svg viewBox="0 0 ${W} ${H}">${d.map((x,i)=>{const h=Math.max(x.dia,0)/top*(H-30);return `<rect x="${i*bw+2}" y="${H-16-h}" width="${bw-4}" height="${h}" rx="3" fill="${colorArea(p.p)}" opacity="${x.act?1:.55}" data-tip="${esc(p.p)} · ${x.mes}${x.act?' (parcial)':''}|Por día hábil: ${money(x.dia)}|Venta: ${money(x.n)}"/><text x="${i*bw+bw/2}" y="${H-3}" text-anchor="middle">${x.mes[0]}</text>`}).join('')}</svg><small>Este mes ${short(d.at(-1).dia)} por día</small></div>`}).join('');
  UI.ar=ar;UI.as=as;return `<div class="mms">${out}</div>`;
}
/* ========== plan de visitas por asesor ========== */
const normN=t=>String(t||'').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^a-z0-9]+/g,' ').trim();
function planVisitas(n=8){
  const hoyF=M.corte,cl=clientes(),debt=new Map();
  if(CAR)cclientes(cdocs(['ka','kv','ke','ks','kc','kn'])).forEach(c=>{if(c.neto>0)debt.set(c.k,c)});
  const vis=(VIS&&VIS.registros||[]).map(vfila),ultV=new Map();
  vis.forEach(v=>{const t=Date.parse(String(v.fh).replace(' ','T'))||Date.parse(v.fh);if(!t)return;const nm=normN(v.cliente);cl.forEach(c=>{if(!c.linea)return;const a=normN(c.t);if(a&&(nm===a||nm.includes(a)||a.includes(nm)&&nm.length>6||nm.includes(normN(c.k)))){const d=Math.floor(t/864e5)+25569;if(d>(ultV.get(c.k)||0))ultV.set(c.k,d)}})});
  return model().lineas.filter(l=>l.meta&&!/vacante/i.test(l.n)).map(l=>{
    const mios=cl.filter(c=>c.linea===l.key&&!/consumidor final|^222222/i.test(c.k)),mx=Math.max(...mios.map(c=>c.prom),1);
    const lista=mios.map(c=>{const d=debt.get(c.k),uv=ultV.get(c.k),dv=uv?hoyF-uv:null,motivos=[];let sc=Math.min(c.prom/mx,1)*40;
      if(c.est==='En riesgo'){sc+=30;motivos.push('🟠 En riesgo: '+c.rec+' días sin comprar'+(c.ciclo?' (compra cada '+Math.round(c.ciclo)+')':''))}
      else if(c.est==='Perdido'){sc+=25;motivos.push('🔴 Perdido: '+c.rec+' días sin comprar')}
      else if(c.est==='Comprando menos'){sc+=20;motivos.push('📉 Está comprando menos')}
      else if(c.ciclo&&c.rec>c.ciclo*1.2){sc+=15;motivos.push('⏰ Ya le toca pedir (cada '+Math.round(c.ciclo)+' días, van '+c.rec+')')}
      if(d){const venc=d.dias>0;sc+=venc?(d.dias>90?30:20):8;motivos.push('🧾 Debe '+short(d.neto)+(venc?' · vencido hace '+d.dias+' días':' · por vencer')+(c.rec<=60?' (sigue comprando: cobrar en la visita)':''))}
      if(dv===null)sc+=8;else if(dv>30)sc+=5;
      if(dv!==null&&dv<=7)sc=-1;
      return {c,d,dv,sc,motivos}}).filter(x=>x.sc>=35&&x.motivos.length).sort((a,b)=>b.sc-a.sc).slice(0,n);
    return {l,lista,total:mios.length}}).sort((a,b)=>a.l.p.localeCompare(b.l.p)||a.l.n.localeCompare(b.l.n));
}
function textoPlan(pl){
  const dia=M.rest?Math.max(pl.l.meta-pl.l.venta,0)/M.rest:0;
  return `*Plan de visitas · ${pl.l.n}* (${dlabel(M.corte)})\nLleva ${pct(pl.l.av)} de su meta. Para cerrar al 100% necesita vender ${money(dia)} por día.\n\n`+pl.lista.map((x,i)=>`${i+1}. ${x.c.t.replace(/^\d+\s*/,'')}\n   ${x.motivos.join(' · ').replace(/[🟠🔴📉⏰🧾]/gu,'').replace(/\s+/g,' ').trim()}`).join('\n')+'\n\n¡A vender! 💪';
}
function vPlan(){
  if(!HS)return sinHist;
  if(!VIS&&!visErr&&typeof clave!=='undefined'&&clave)cargarVisitas();
  const n=UI.pn||8,pls=planVisitas(n).filter(p=>(!UI.ar||p.l.p===UI.ar)&&(!UI.as||p.l.key===UI.as));
  return `<div class="hero">${kpi('Asesores con plan',pls.filter(p=>p.lista.length).length,'de '+pls.length)}${kpi('Clientes por visitar',sum(pls,p=>p.lista.length),'priorizados hoy')}${kpi('Con deuda por cobrar',sum(pls,p=>p.lista.filter(x=>x.d).length),short(sum(pls,p=>sum(p.lista.filter(x=>x.d),x=>x.d.neto)))+' en total')}</div>
  <div class="card"><h3>Plan de visitas por asesor <small>(clientes que más conviene visitar hoy)</small></h3><p>Se arma con el comportamiento de compra, la cartera y las visitas registradas. Se descartan los visitados en los últimos 7 días.</p>
  <p>Clientes por asesor: <select id="pn">${[5,8,12,20].map(v=>`<option value="${v}" ${v===n?'selected':''}>${v}</option>`).join('')}</select> <button id="pcsv">⬇ Exportar plan</button>${VIS?'':' <small>(Cargando las visitas registradas…)</small>'}</p></div>
  ${pls.map(p=>`<div class="card area" style="--c:${colorArea(p.l.p)}"><h3>${esc(p.l.n)} <span>${esc(p.l.p)} · lleva ${pct(p.l.av)}</span></h3>${p.lista.length?`<div class="sc"><table><tr><th>#</th><th>Cliente</th><th>Por qué visitarlo</th><th>Compra al mes</th><th>Última visita</th></tr>${p.lista.map((x,i)=>`<tr data-cli="${esc(x.c.k)}"><td>${i+1}</td><td><a href="#" data-cli="${esc(x.c.k)}">${esc(x.c.t.replace(/^\d+\s*/,''))}</a>${x.d&&x.d.tel?'<br><small>Tel. '+esc(x.d.tel)+'</small>':''}</td><td>${x.motivos.map(m=>`<div>${esc(m)}</div>`).join('')}</td><td>${short(x.c.prom)}</td><td>${x.dv===null?'<span class="b y">Sin visita registrada</span>':fecha(M.corte-x.dv)+' · hace '+x.dv+' d'}</td></tr>`).join('')}</table></div><p><a class="btn" target="_blank" rel="noopener" href="https://wa.me/?text=${encodeURIComponent(textoPlan(p))}">💬 Enviar este plan por WhatsApp</a></p>`:'<p>No hay clientes que requieran visita prioritaria.</p>'}</div>`).join('')||'<div class="card">Sin asesores con meta.</div>'}`;
}
function vCalidad(){
  const C=[],add=(est,t,v,q)=>C.push({est,t,v,q});
  const A=M.rows,hoyF=hoy(),atraso=M.days.filter(d=>d.w>0&&d.f>M.max&&d.f<=hoyF).length;
  const all=(()=>{const d0=UI.day,sn=UI.sinSub;UI.day=null;UI.sinSub=false;setDay();const t=model().t;UI.day=d0;UI.sinSub=sn;setDay();return t})();
  const dif=(a,b)=>Math.abs(a-b)<2;
  add(dif(all.venta,M.xl.venta)&&dif(all.meta,M.xl.meta)&&dif(all.proy,M.xl.proy)&&(dif(all.comx,M.xl.com)||M.puntos.some(p=>esEquipo(p.p)))?'ok':'mal','Cuadre contra la hoja Panel',dif(all.venta,M.xl.venta)?'Venta, meta, proyección y comisión coinciden':'No coincide: venta app '+money(all.venta)+' vs Panel '+money(M.xl.venta),'Si no cuadra: abra el Excel, deje que recalcule y guarde.');
  add(atraso?'avisa':'ok','Ventas al día',atraso?'Faltan '+atraso+' día(s) hábil(es) por cargar (última venta: '+dlabel(M.max)+')':'Última venta cargada: '+dlabel(M.max),'Actualice la hoja ejecucion con las ventas más recientes.');
  const dset=new Set(A.map(r=>r.f)),sinV=M.days.filter(d=>d.w>0&&d.f<=M.max&&!dset.has(d.f));
  add(sinV.length?'avisa':'ok','Días hábiles sin ventas',sinV.length?sinV.map(d=>dlabel(d.f)).join(', '):'Ninguno','Verifique si falta cargar información de esos días.');
  const neg=A.filter(r=>r.n<0);add(neg.length>A.length*.03?'avisa':'ok','Devoluciones y notas',neg.length+' líneas · '+money(sum(neg,r=>r.n)),'Revise que sean devoluciones reales.');
  add(A.some(r=>!r.v||!r.t)?'mal':'ok','Ventas sin vendedor o sin cliente',String(A.filter(r=>!r.v||!r.t).length),'Complete esos datos en la hoja ejecucion.');
  const keys=new Set(M.lineas.map(l=>l.key)),huer=A.filter(r=>!keys.has(r.k));
  add(huer.length?'avisa':'ok','Ventas de vendedores sin meta (aparecen en «Otros»)',huer.length?huer.length+' líneas · '+money(sum(huer,r=>r.n)):'Ninguna','Si deberían tener meta, agréguelos al Panel y a la hoja de metas.');
  const sm=M.lineas.filter(l=>!l.meta&&!/vacante/i.test(l.n));add(sm.length?'avisa':'ok','Asesores sin meta',sm.length?sm.map(l=>l.n+' ('+l.p+')').join(', '):'Todos tienen meta','Sin meta no entran en el semáforo ni en comisiones.');
  add(dif(sum(M.lineas,l=>l.meta||0),sum(M.puntos,p=>p.meta||0))?'ok':'avisa','Metas de asesores = metas de áreas',dif(sum(M.lineas,l=>l.meta||0),sum(M.puntos,p=>p.meta||0))?money(sum(M.puntos,p=>p.meta||0)):'Asesores '+money(sum(M.lineas,l=>l.meta||0))+' vs áreas '+money(sum(M.puntos,p=>p.meta||0)),'Revise la hoja de metas.');
  const esc0=Object.entries(M.escala||{}).filter(([k])=>!SUB.test(k));add(esc0.length&&esc0.every(([,v])=>v.length)?'ok':'mal','Escala de comisiones',esc0.length?esc0.map(([k,v])=>k+': '+v.map(x=>Math.round(x[0]*100)+'%').join('/')).join(' · '):'No se leyó','Debe tener números en cada nivel (sin #REF!).');
  if(HS){const ult=hsMax();add(ym(ult)<ym(M.corte)-1?'avisa':'ok','Histórico de ventas',HS.rows.length.toLocaleString('es-CO')+' líneas · hasta '+dlabel(ult),'Debe incluir hasta el mes anterior.')}
  if(CAR){const D=cdocs(['ka','kv','ke','ks','kc','kn']),hk=new Set(clientes().map(c=>c.k)),ck=[...new Set(D.map(d=>d.k))],sh=ck.filter(k=>!hk.has(k)),cl=cclientes(D),mix=cl.filter(c=>c.deuda>0&&c.favor<0);
    add(D.some(d=>!d.vence)?'mal':'ok','Cartera: facturas sin vencimiento',String(D.filter(d=>!d.vence).length),'Complete la fecha de vencimiento.');
    add(D.some(d=>d.a==='Sin área')?'avisa':'ok','Cartera: vendedores sin área',String(new Set(D.filter(d=>d.a==='Sin área').map(d=>d.v)).size),'Agregue el vendedor al Panel.');
    add(sh.length?'avisa':'ok','Cartera: clientes sin historial de ventas',sh.length+' de '+ck.length+' · deben '+money(sum(D.filter(d=>sh.includes(d.k)&&d.n>0),d=>d.n)),'Posible NIT o nombre distinto; no se les puede mostrar comportamiento.');
    const fav=-sum(D.filter(d=>d.n<0),d=>d.n),deu=sum(D.filter(d=>d.n>0),d=>d.n);add(fav>deu*.3?'avisa':'ok','Cartera: saldos a favor sin cruzar',money(fav)+' contra '+money(deu)+' facturas pendientes · '+mix.length+' clientes deben y tienen saldo a favor','Cruce pagos y notas para que la cartera neta sea confiable.')}
  else add('avisa','Cartera','Archivo de cartera no cargado','Debe estar en la carpeta de Drive y llamarse cartera.');
  if(VIS&&VIS.registros){const pr=VIS.registros.filter(r=>/prueba/i.test(JSON.stringify(r))).length;add(pr?'avisa':'ok','Visitas de prueba',pr?pr+' registro(s) con la palabra prueba':'Ninguna','Bórrelas del archivo registro de visitas.')}
  const n={ok:C.filter(c=>c.est==='ok').length,avisa:C.filter(c=>c.est==='avisa').length,mal:C.filter(c=>c.est==='mal').length},ic={ok:'✅',avisa:'⚠️',mal:'⛔'};
  return `<div class="hero">${kpi('Verificaciones',C.length,'automáticas con los datos cargados')}${kpi('Correctas',n.ok,'','g')}${kpi('Por revisar',n.avisa,'No frenan la app','y')}${kpi('Con error',n.mal,'Corregir antes de decidir','r')}</div>
  <div class="card"><h3>Panel de calidad de datos <small>(se recalcula cada vez que se actualizan los archivos)</small></h3><div class="sc"><table><tr><th></th><th>Verificación</th><th>Resultado</th><th>Qué hacer</th></tr>${[...C].sort((a,b)=>({mal:0,avisa:1,ok:2}[a.est]-{mal:0,avisa:1,ok:2}[b.est])).map(c=>`<tr><td>${ic[c.est]}</td><td><b>${esc(c.t)}</b></td><td>${esc(c.v)}</td><td>${c.est==='ok'?'—':esc(c.q)}</td></tr>`).join('')}</table></div></div>`;
}
function vInforme(){
  const s=scope(),m=s.m,ps=bloques(m),rows=s.rows;
  const porArea=!UI.ar&&!UI.as?ps.map(p=>({n:p.p,v:p.venta,m:p.meta,c:colorArea(p.p),f:'ar:'+p.p})):group(rows,r=>r.v).slice(0,6).map((x,i)=>({n:corto(x.k,28)||x.k,v:x.n,c:PAL[i],f:'mv:'+x.k}));
  return `<div class="filters np"><button data-print>Imprimir o guardar PDF</button></div>
  <h3>Informe gráfico · ${esc(s.name)} · corte ${dlabel(M.corte)}</h3>
  <div class="gauges">${ps.filter(p=>p.meta).map(p=>`<div class="card clic" ${atr(p)}><h3>${esc(p.p)}</h3>${gauge(p)}</div>`).join('')}</div>
  <div class="card"><h3>Meta, venta y proyección ${porQue()}</h3>${agrupadas(ps)}</div>
  <div class="grid2"><div class="card"><h3>${!UI.ar&&!UI.as?'Participación por área':'Participación por vendedor (6 primeros)'}</h3>${dona(porArea,'venta',!UI.ar&&!UI.as?'Área':'Vendedor')}</div><div class="card"><h3>Concentración de clientes</h3>${pareto(rows)}</div></div>
  <div class="grid2"><div class="card"><h3>10 productos que más venden</h3>${barrasH(group(rows.filter(r=>!isSvc(r.d)),r=>r.d).slice(0,10))}</div><div class="card"><h3>10 clientes que más compran</h3>${barrasH(group(rows,r=>r.t).slice(0,10),'#104281')}</div></div>`;
}
document.addEventListener('click',e=>{if(e.target.closest('[data-print]'))print()});

/* ========== seguimiento del mes: cómo vamos · cómo deberíamos ir · proyección · brechas ========== */
const lineasVista=m=>m.lineas.filter(l=>(!UI.ar||l.p===UI.ar)&&(!UI.as||l.key===UI.as));
const puntosVista=m=>m.puntos.filter(p=>!UI.ar||p.p===UI.ar);
const bloques=m=>UI.as?m.lineas.filter(l=>l.key===UI.as).map(l=>({...l,p:l.n})):puntosVista(m);
const atr=p=>p.key?`data-line="${esc(p.key)}"`:`data-punto="${esc(p.p)}"`;
const porQue=()=>UI.as?'de la persona elegida':'por área';
/* barras con marcas: venta real, dónde debería ir (línea negra) y meta (línea punteada) */
function marcas(items,val='venta',ref='esp',refTxt='Debería ir'){
  const top=Math.max(...items.map(x=>Math.max(x[val],x.meta)),1)*1.04;
  return items.map(x=>{const ok=x[val]>=x[ref]*M.verde?'g':x[val]>=x[ref]*M.amarillo?'y':'r',nom=x.n||x.p;
    return `<div class="row mk" ${x.key?`data-line="${esc(x.key)}"`:`data-punto="${esc(x.p)}"`} data-tip="${esc(nom)}|${val==='proy'?'Proyección':'Vamos'}: ${money(x[val])}|${refTxt}: ${money(x[ref])}|Meta: ${money(x.meta)}"><span>${esc(nom)}</span><div class="bar det"><i class="${x.meta?ok:'n'}${x[val]/top<.2?' lo':''}" style="width:${Math.max(x[val],0)/top*100}%"><b>${x.meta?short(x[val])+' · '+pct(x[val]/x.meta):short(x[val])}</b></i>${x.meta?`<u style="left:${x[ref]/top*100}%"></u>${ref!=='meta'?`<u class="m" style="left:${x.meta/top*100}%"></u>`:''}`:''}</div><em>${x.meta?(x[ref]?pct(x[val]/x[ref]):'—')+'<small>de lo esperado</small>':'Sin meta'}</em></div>`}).join('');
}
function lineasSVG(series,labels,days,alto=260){
  const W=900,H=alto,L=64,B=24,top=Math.max(...series.flatMap(s=>s.v.filter(x=>x!=null)),1)*1.08,n=labels.length,X=i=>L+i*(W-L-12)/Math.max(n-1,1),Y=v=>H-B-v/top*(H-B-10);
  const step=(W-L-12)/Math.max(n-1,1);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${series.map(s=>s.n).join(' y ')}">${[0,.25,.5,.75,1].map(q=>`<line x1="${L}" x2="${W-12}" y1="${Y(top*q)}" y2="${Y(top*q)}" class="gr"/><text x="${L-6}" y="${Y(top*q)+4}" text-anchor="end">${short(top*q)}</text>`).join('')}
  ${labels.map((l,i)=>i%Math.ceil(n/8)?'':`<text x="${X(i)}" y="${H-6}" text-anchor="middle">${l}</text>`).join('')}
  ${series.map(s=>`<path d="${s.v.map((v,i)=>v==null?'':(i&&s.v[i-1]!=null?'L':'M')+X(i).toFixed(1)+' '+Y(v).toFixed(1)).join('')}" fill="none" stroke="${s.c}" stroke-width="2.5" ${s.d?'stroke-dasharray="6 5"':''}/>`).join('')}
  ${labels.map((l,i)=>`<rect class="hit" x="${X(i)-step/2}" y="0" width="${step}" height="${H-B}" ${days&&days[i]?`data-day="${days[i]}"`:''} data-tip="${l}|${series.filter(s=>s.v[i]!=null).map(s=>s.n+': '+money(s.v[i])).join('|')}"/>`).join('')}</svg>
  <div class="leg">${series.map(s=>`<span style="background:${s.c}"></span>${s.n}`).join(' ')}</div>`;
}
function diferencia(s){
  const D=serie(s).filter(d=>d.past),v=D.map(d=>d.av-d.ae),max=Math.max(...v.map(Math.abs),1),W=900,H=220,L=64,mid=100,bw=(W-L-8)/Math.max(D.length,1),h=x=>Math.abs(x)/max*86;
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Adelanto o atraso acumulado por día"><line x1="${L}" x2="${W-8}" y1="${mid}" y2="${mid}" stroke="#8a8f98"/><text x="${L-6}" y="${mid+4}" text-anchor="end">$0</text><text x="${L-6}" y="18" text-anchor="end">${short(max)}</text><text x="${L-6}" y="${mid+90}" text-anchor="end">-${short(max)}</text>
  ${D.map((d,i)=>`<rect x="${L+i*bw+3}" y="${v[i]>=0?mid-h(v[i]):mid}" width="${bw-6}" height="${h(v[i])}" rx="3" fill="${v[i]>=0?'#2a78d6':'#d03b3b'}"/><text x="${L+i*bw+bw/2}" y="${H-6}" text-anchor="middle">${dlabel(d.f).slice(0,2)}</text><rect class="hit" x="${L+i*bw}" y="0" width="${bw}" height="${H-18}" data-day="${d.f}" data-tip="${dlabel(d.f)}|${v[i]>=0?'Adelante':'Atrás'} ${money(Math.abs(v[i]))}|Acumulado real: ${money(d.av)}|Esperado: ${money(d.ae)}"/>`).join('')}</svg><div class="leg"><span style="background:#2a78d6"></span>Por encima de lo esperado <span style="background:#d03b3b"></span>Por debajo</div>`;
}
const excluir=s=>!UI.ar&&!UI.as?alerts(s.m):'';
function vVamos0(){
  const s=scope(),ls=lineasVista(s.m),ps=bloques(s.m),gap=s.venta-s.esp,rows=s.rows;
  const part=!UI.ar&&!UI.as?ps.map(p=>({n:p.p,v:p.venta,m:p.meta,c:colorArea(p.p),f:'ar:'+p.p})):group(rows,r=>r.v).slice(0,6).map((x,i)=>({n:corto(x.k,28)||x.k,v:x.n,c:PAL[i],f:'mv:'+x.k}));
  return `<h3>Cómo vamos · ${esc(s.name)} · corte ${dlabel(M.corte)}</h3><div class="hero">
  ${kpi('Vendido',money(s.venta),s.meta?'Meta del mes '+money(s.meta):'Sin meta asignada')}
  ${kpi('Avance de la meta',s.meta?pct(s.av):'—',s.meta?(gap>=0?'▲ Adelante ':'▼ Atrás ')+money(Math.abs(gap))+' frente a lo esperado':'')}
  ${kpi('Clientes atendidos',new Set(rows.map(r=>r.t)).size.toLocaleString('es-CO'),new Set(rows.map(r=>r.doc)).size.toLocaleString('es-CO')+' documentos')}
  ${kpiPeriodo(s)}</div>
  <h3>Cómo vamos en realidad <small>(lo vendido a hoy frente a la meta del mes)</small></h3><div class="gauges">${ps.filter(p=>p.meta).map(p=>`<div class="card clic" ${atr(p)}><h3>${esc(p.p)}</h3>${gaugeReal(p)}</div>`).join('')}</div>
  <h3>Cómo nos proyectamos al cierre</h3>
  <div class="gauges">${ps.filter(p=>p.meta).map(p=>`<div class="card clic" ${atr(p)}><h3>${esc(p.p)}</h3>${gauge(p)}</div>`).join('')}</div>
  <div class="grid2"><div class="card"><h3>Venta por día</h3>${diario(s)}</div><div class="card"><h3>${!UI.ar&&!UI.as?'Participación por área':'Participación por vendedor'}</h3>${dona(part,'venta',!UI.ar&&!UI.as?'Área':'Vendedor')}</div></div>
  <div class="card"><h3>Avance por asesor <small>(línea negra: dónde debería ir · punteada: meta)</small></h3>${marcas(ls.map(l=>({...l})).sort((a,b)=>b.venta-a.venta))}</div>
  ${otrosCard()}
  <div class="grid2"><div class="card"><h3>10 productos que más venden</h3>${barrasH(group(rows,r=>r.d).slice(0,10),'#2a78d6','mp')}</div><div class="card"><h3>10 clientes del mes</h3>${barrasH(group(rows,r=>r.t).slice(0,10),'#1baf7a','mc')}</div></div>
  ${periodo(s)}${excluir(s)}`;
}
function vDeber(){
  const s=scope(),D=serie(s),gap=s.venta-s.esp,ls=lineasVista(s.m).filter(l=>l.meta),cum=ls.filter(l=>l.venta>=l.esp).length;
  return `<h3>Cómo deberíamos ir · ${esc(s.name)} · corte ${dlabel(M.corte)}</h3><div class="hero">
  ${kpi('Deberíamos llevar',money(s.esp),pct(M.trans/M.total)+' del mes transcurrido ('+M.trans+' de '+M.total+' días hábiles)')}
  ${kpi('Llevamos',money(s.venta),s.esp?pct(s.venta/s.esp)+' de lo esperado':'—')}
  ${kpi(gap>=0?'Vamos adelante':'Vamos atrás',money(Math.abs(gap)),cum+' de '+ls.length+' asesores al día','' + (gap>=0?'g':'r'))}</div>
  <h3>Cómo vamos frente a lo que deberíamos llevar <small>(a hoy, no al cierre)</small></h3><div class="gauges">${bloques(s.m).filter(p=>p.meta).map(p=>`<div class="card clic" ${atr(p)}><h3>${esc(p.p)}</h3>${gaugeAv(p)}</div>`).join('')}</div>
  <div class="card"><h3>Real frente a lo esperado, acumulado</h3>${lineasSVG([{n:'Real',c:'#2a78d6',v:D.map(d=>d.av)},{n:'Esperado',c:'#8a9a94',v:D.map(d=>d.ae),d:1}],D.map(d=>dlabel(d.f)),D.map(d=>d.past?d.f:''))}</div>
  <div class="card"><h3>Adelanto o atraso acumulado <small>(clic en un día para ver cómo íbamos)</small></h3>${diferencia(s)}</div>
  <div class="grid2"><div class="card"><h3>${UI.as?'La persona elegida':'Por área'}</h3>${marcas(bloques(s.m).map(p=>({...p})))}</div><div class="card"><h3>Por asesor, de más atrasado a más adelantado</h3>${marcas(ls.map(l=>({...l})).sort((a,b)=>a.venta/a.esp-b.venta/b.esp))}</div></div>
  <div class="card"><h3>Mapa diario: quién cumplió cada día</h3>${calor(ls)}</div>
  ${otrosCard()}`;
}
/* curva histórica: qué fracción de la venta del mes suele llevarse a esta altura (equipo, últimos 6 meses) */
let CURVA=null,CURVAK='';
function curvaHist(){
  const key=M.corte+'|'+M.trans+'|'+(HS?HS.rows.length:0);if(CURVA&&CURVAK===key)return CURVA;
  CURVAK=key;CURVA=null;if(!HS)return null;
  const r=M.trans/M.total,mes=ym(M.corte),por=new Map();
  for(const x of HS.rows){const m=ym(x[1]);if(m>=mes||m<mes-6||M.subV.has(HS.V[x[0]]))continue;let o=por.get(m);if(!o)por.set(m,o=new Map());o.set(x[1],(o.get(x[1])||0)+x[5])}
  const wdw=f=>{const d=(new Date(Math.round((f-25569)*864e5)).getUTCDay()+6)%7;return d<5?1:d===5?.5:0};
  const meses=[];
  for(const [m,dias] of [...por].sort((a,b)=>a[0]-b[0])){const fs=[...dias.keys()].sort((a,b)=>a-b),tot=sum(fs,f=>dias.get(f));if(tot<=0||fs.length<15)continue;
    const f0=fs[0]-((new Date(Math.round((fs[0]-25569)*864e5)).getUTCDate())-1),nd=new Date(Date.UTC(Math.floor(m/12),m%12+1,0)).getUTCDate(),W=sum([...Array(nd).keys()],i=>wdw(f0+i));
    let cw=0,cs=0,share=0;for(let i=0;i<nd;i++){const f=f0+i,w=wdw(f);if(cw+w>r*W+1e-9)break;cw+=w;cs+=dias.get(f)||0}share=cs/tot;
    meses.push({m,share,tot})}
  if(meses.length<2)return null;
  const sh=meses.map(x=>x.share),prom=sum(sh,x=>x)/sh.length;
  CURVA={r,prom,min:Math.min(...sh),max:Math.max(...sh),meses};return CURVA;
}
function cardCurva(s){
  const c=curvaHist();if(!c||c.prom<.12)return `<div class="card"><h3>Proyección con la curva histórica</h3><p>Todavía no hay suficiente histórico de meses completos para calcularla.</p></div>`;
  const ph=s.venta/c.prom,pl=s.proy,lo=s.venta/c.max,hi=s.venta/c.min,f=v=>s.meta?pct(v/s.meta):'—';
  return `<div class="card"><h3>Dos proyecciones de cierre <small>(la curva histórica tiene en cuenta que el mes no se vende parejo)</small></h3>
  <div class="sc"><table class="tiers"><tr><th>Método</th><th>Cerraríamos en</th><th>% de la meta</th><th>Cómo se calcula</th></tr>
  <tr><td>📏 Ritmo lineal <small>(el que usa el Panel)</small></td><td>${money(pl)}</td><td>${f(pl)}</td><td>Lo vendido ÷ días hábiles transcurridos × días hábiles del mes</td></tr>
  <tr><td>📈 Curva histórica</td><td><b>${money(ph)}</b></td><td><b>${f(ph)}</b></td><td>Lo vendido ÷ ${pct(c.prom)}, que es lo que normalmente se lleva vendido el mes a esta altura (promedio de ${c.meses.length} meses)</td></tr></table></div>
  <p>Rango según el mejor y el peor mes de referencia: <b>${money(lo)}</b> a <b>${money(hi)}</b>. ${ph>pl*1.03?'La curva histórica es más optimista: en este equipo la venta suele concentrarse en la segunda parte del mes.':ph<pl*.97?'La curva histórica es más cautelosa: normalmente la primera parte del mes vende más que el resto.':'Ambos métodos coinciden.'}</p>
  <small>La curva es del equipo completo y cuenta sábados como medio día; no incluye festivos de meses anteriores. Úsela como segundo panorama, no como cifra oficial.</small></div>`;
}
function vProy(){
  const s=scope(),ult=workdays().slice(-5),w5=sum(ult,d=>d.w),r5=w5?sum(s.rows.filter(r=>ult.some(d=>d.f===r.f)),r=>r.n)/w5:0;
  const esc3=[['Al ritmo promedio del mes',s.proy],['Al ritmo de los últimos 5 días',s.venta+r5*M.rest],['Si subimos 15% el ritmo del mes',s.venta+(M.trans?s.venta/M.trans:0)*1.15*M.rest]];
  const top=Math.max(s.meta,...esc3.map(e=>e[1]),1)*1.05,ls=lineasVista(s.m).filter(l=>l.meta),en=ls.filter(l=>l.proy>=l.meta).length;
  return `<h3>Proyección de cierre · ${esc(s.name)}</h3><div class="hero">
  ${kpi('Cerraríamos en',money(s.proy),s.meta?pct(s.pp)+' de la meta':'Sin meta')}
  ${kpi('Meta del mes',s.meta?money(s.meta):'—',s.meta?(s.proy>=s.meta?'▲ Sobrarían ':'▼ Faltarían ')+money(Math.abs(s.meta-s.proy)):'')}
  ${kpi('Asesores que llegarían',en+' de '+ls.length,'al ritmo actual')}</div>
  ${cardCurva(s)}
  <div class="card"><h3>Línea de tiempo del mes</h3>${timeline(s)}</div>
  <div class="grid2"><div class="card"><h3>Escenarios de cierre <small>(línea negra: meta)</small></h3>${esc3.map(([t,v])=>`<div class="row mk" data-tip="${t}|${money(v)}${s.meta?'|'+pct(v/s.meta)+' de la meta':''}"><span>${t}</span><div class="bar"><i class="${!s.meta?'n':v>=s.meta*M.verde?'g':v>=s.meta*M.amarillo?'y':'r'}" style="width:${v/top*100}%"></i>${s.meta?`<u style="left:${s.meta/top*100}%"></u>`:''}</div><em>${short(v)}</em></div>`).join('')}</div>
  <div class="card"><h3>Velocímetro</h3>${gauge(s)}</div></div>
  <div class="card"><h3>Meta, venta y proyección ${porQue()}</h3>${agrupadas(bloques(s.m))}</div>
  <div class="card"><h3>Proyección por asesor <small>(línea negra: su meta)</small></h3>${marcas(ls.map(l=>({...l})).sort((a,b)=>b.pp-a.pp),'proy','meta','Meta')}</div>`;
}
function vBrechas0(){
  const s=scope(),ls=lineasVista(s.m),ps=bloques(s.m).filter(p=>p.meta),ritmo=M.trans?s.venta/M.trans:0;
  const pares=ps.map(p=>({p:p.p,key:p.key,a:M.trans?p.venta/M.trans:0,b:p.dia})),mx=Math.max(...pares.flatMap(x=>[x.a,x.b]),1);
  const falt=ps.filter(p=>p.falta>0).sort((a,b)=>b.falta-a.falta);
  return `<h3>Brechas · ${esc(s.name)}</h3><div class="hero">
  ${kpi('Falta para la meta',s.meta?money(s.falta):'—',s.meta?pct(s.falta/s.meta)+' de la meta':'Sin meta')}
  ${kpi('Hay que vender por día',s.meta?money(s.dia):'—',M.rest+' días hábiles restantes')}
  ${kpi('Hoy vendemos por día',money(ritmo),s.meta&&ritmo?(s.dia>ritmo?'Hay que subir '+pct(s.dia/ritmo-1):'El ritmo alcanza'):'')}</div>
  <div class="grid2"><div class="card"><h3>¿Dónde está lo que falta?</h3>${falt.length?dona(falt.map(p=>({n:p.p,v:p.falta,c:colorArea(p.key?UI.ar:p.p),f:p.key?'':'ar:'+p.p})),'por vender'):'<p>Todas las áreas cubren su meta.</p>'}</div>
  <div class="card"><h3>Ritmo diario: actual frente a necesario</h3>${pares.map(x=>`<div class="par" ${atr(x)} data-tip="${esc(x.p)}|Actual: ${money(x.a)}|Necesario: ${money(x.b)}"><b>${esc(x.p)}</b><div class="bar"><i style="width:${x.a/mx*100}%;background:#2a78d6"></i></div><em>${short(x.a)}</em><div class="bar"><i style="width:${x.b/mx*100}%;background:#d03b3b"></i></div><em>${short(x.b)}</em></div>`).join('')}<div class="leg"><span style="background:#2a78d6"></span>Actual <span style="background:#d03b3b"></span>Necesario</div></div></div>
  <div class="card"><h3>Lo que le falta a cada asesor para su meta</h3>${barrasH(ls.filter(l=>l.meta&&l.falta>0).sort((a,b)=>b.falta-a.falta).map(l=>({k:'· '+l.n,n:l.falta,docs:new Set(),key:l.key})),'#d03b3b').replace(/\|0 documentos/g,'')||'<p>Nadie tiene brecha.</p>'}</div>
  <div class="card"><h3>Brecha que quedaría al cierre <small>(al ritmo actual, quién pesa más)</small></h3>${cascada(ls)}</div>
  ${palancas(s)}`;
}

/* ========== clientes: lectura dinámica ========== */
const CCOL={'En riesgo':'#eb6834','Perdido':'#d03b3b','Comprando menos':'#eda100','Activo':'#008300','Nuevo':'#2a78d6','Ocasional':'#8a8f98'};
const CQUE={'En riesgo':'Pasó más del doble de su ciclo normal sin comprar. Llamar esta semana.','Perdido':'Más de 90 días sin comprar. Visitar y entender el motivo.','Comprando menos':'Sigue comprando, pero 40% o más por debajo de antes. Revisar precio, surtido y competencia.','Activo':'Compra con normalidad. Proteger y ofrecer venta cruzada.','Nuevo':'Primera compra este mes. Asegurar la segunda.','Ocasional':'Pocas compras, sin ciclo definido.'};
const nit=(t,n=34)=>{t=String(t).replace(/^\d+\s*/,'');return t.length>n?t.slice(0,n-1)+'…':t};
/* fin del histórico, si no llega al último día del mes */
const corteHist=()=>{const u=hsMax();return ym(u)===ym(u+4)&&ym(u)<ym(M.corte)?u:null};
const enlace=c=>`<a href="#" data-cli="${esc(c.k)}">${esc(nit(c.t,38))}</a>`;
const tarjetas2=a=>{const tot=a.length||1;return `<div class="est">${CEST.map(([e,,i])=>{const x=a.filter(c=>c.est===e);return `<button class="${UI.ce===e?'on':''}" style="--c:${CCOL[e]}" data-est="${e}"><span><i>${i}</i>${e}</span><b>${x.length.toLocaleString('es-CO')}</b><small>${short(sum(x,c=>c.prom))} al mes · ${pct(x.length/tot)}</small><u style="width:${x.length/tot*100}%"></u></button>`}).join('')}</div>`};
/* meses de cada cliente: nuevo, repite (compró el mes anterior) o regresa */
function porTipo(a){
  return [...Array(nmes()).keys()].map(i=>{const r={i,nuevo:{c:0,v:0},repite:{c:0,v:0},regresa:{c:0,v:0}};
    a.forEach(c=>{const x=c.mm[i];if(x.n<=0)return;const t=i&&c.mm[i-1].n>0?'repite':c.mm.slice(0,i).some(m=>m.n>0)?'regresa':'nuevo';r[t].c++;r[t].v+=x.n});return r});
}
const TIPOS=[['repite','Repiten','#2a78d6'],['regresa','Regresan','#1baf7a'],['nuevo','Nuevos','#eda100']];
function apiladas(a,campo){
  const d=porTipo(a),W=900,H=250,L=84,B=22,top=Math.max(...d.map(m=>sum(TIPOS,t=>m[t[0]][campo])),1)*1.1,bw=(W-L)/d.length,fmt=campo==='v'?short:v=>Math.round(v).toLocaleString('es-CO');
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Clientes que repiten, regresan y nuevos por mes">${[0,.5,1].map(q=>`<line x1="${L}" x2="${W}" y1="${H-B-q*(H-B-10)}" y2="${H-B-q*(H-B-10)}" class="gr"/><text x="${L-6}" y="${H-B-q*(H-B-10)+4}" text-anchor="end">${fmt(top*q)}</text>`).join('')}
  ${d.map((m,i)=>{let y=H-B;const x=L+i*bw;return TIPOS.map(([k,,c])=>{const h=Math.max(m[k][campo],0)/top*(H-B-10);y-=h;return h>0?`<rect x="${x+8}" y="${y}" width="${bw-16}" height="${Math.max(h-2,0)}" rx="3" fill="${c}"/>`:''}).join('')+`<text x="${x+bw/2}" y="${H-6}" text-anchor="middle" ${hay('fm')&&+UI.fm===i?'style="font-weight:700;fill:#17241f"':''}>${MES[i]}${i===d.length-1?'*':''}</text><rect class="hit" x="${x}" y="0" width="${bw}" height="${H-B}" data-mes="${i}" data-tip="${MES[i]}|${TIPOS.map(([k,t])=>t+': '+m[k].c+' · '+short(m[k].v)).join('|')}"/>`}).join('')}</svg>
  <div class="leg">${TIPOS.map(([,t,c])=>`<span style="background:${c}"></span>${t}`).join(' ')} · * mes en curso, incompleto</div>`;
}
function mapaClientes(a){
  if(!a.length)return '<p>Sin clientes.</p>';
  const W=900,H=330,L=64,B=34,mx=Math.max(...a.map(c=>c.rec),30),top=Math.max(...a.map(c=>c.prom),1),lo=Math.max(Math.min(...a.map(c=>Math.max(c.prom,1))),1e4),X=v=>L+Math.max(v,0)/mx*(W-L-14),Y=v=>H-B-(Math.log10(Math.max(v,lo))-Math.log10(lo))/(Math.log10(top)-Math.log10(lo)||1)*(H-B-12);
  const marcasY=[1e4,1e5,1e6,1e7,1e8].filter(v=>v>=lo&&v<=top);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Cada cliente según días sin comprar y compra mensual">${marcasY.map(v=>`<line x1="${L}" x2="${W-14}" y1="${Y(v)}" y2="${Y(v)}" class="gr"/><text x="${L-6}" y="${Y(v)+4}" text-anchor="end">${short(v)}</text>`).join('')}
  ${[0,30,60,90,180,270].filter(v=>v<=mx).map(v=>`<text x="${X(v)}" y="${H-18}" text-anchor="middle">${v}</text>`).join('')}<text x="${(W+L)/2}" y="${H-3}" text-anchor="middle">Días sin comprar → (a la derecha, más frío) · Alto = compra más al mes</text>
  ${a.map(c=>`<circle cx="${X(c.rec).toFixed(1)}" cy="${Y(c.prom).toFixed(1)}" r="4" fill="${CCOL[c.est]}" fill-opacity=".65" data-cli="${esc(c.k)}" data-tip="${esc(c.t)}|${c.est}|${money(c.prom)} al mes|${c.rec} días sin comprar"/>`).join('')}</svg>
  <div class="leg">${CEST.map(([e])=>`<em data-est="${e}"><span style="background:${CCOL[e]}"></span>${e}</em>`).join(' ')} · toque un punto para abrir el cliente</div>`;
}
function lecturaCartera(a,todos){
  const tot=sum(todos,c=>c.prom)||1,v=sum(a,c=>c.prom),li=[];
  if(!a.length)return '<p>No hay clientes con este filtro.</p>';
  if(!UI.ce){const r=todos.filter(c=>['En riesgo','Comprando menos','Perdido'].includes(c.est)),ac=todos.filter(c=>c.est==='Activo'),ord=[...todos].sort((x,y)=>y.total-x.total),t10=sum(ord.slice(0,10),c=>c.total)/(sum(todos,c=>c.total)||1);
    li.push(`<b>${todos.length.toLocaleString('es-CO')} clientes</b> en total; <b>${ac.length.toLocaleString('es-CO')} activos</b> aportan el ${pct(sum(ac,c=>c.prom)/tot)} de la compra mensual.`,
    `<b>${r.length.toLocaleString('es-CO')} necesitan gestión</b> (en riesgo, comprando menos o perdidos): representan <b>${short(sum(r,c=>c.prom))} al mes</b>.`,
    `Los 10 más grandes hacen el ${pct(t10)} de la venta del año.`,'Toque un estado arriba para que las gráficas muestren solo ese grupo.');}
  else{const dias=med(a.map(c=>c.rec)),area=group(a.map(c=>({k:c.area||'Sin área',n:c.prom,q:0,doc:c.k})),x=>x.k)[0];
    li.push(`<b>${a.length.toLocaleString('es-CO')} clientes ${UI.ce.toLowerCase()}</b>: ${short(v)} al mes, ${pct(v/tot)} de la compra mensual de todos los clientes.`,
    `La mitad lleva <b>${Math.round(dias)} días o más</b> sin comprar.`,area?`Donde más pesa: <b>${esc(area.k)}</b> (${short(area.n)} al mes).`:'',CQUE[UI.ce]);}
  return `<ul>${li.filter(Boolean).map(t=>`<li>${t}</li>`).join('')}</ul>`;
}
function lecturaMes(a){
  const n=nmes(),i=hay('fm')?+UI.fm:Math.max(n-2,0),t=porTipo(a),m=t[i],hoy=a.filter(c=>c.mm[i].n>0),ant=i?a.filter(c=>c.mm[i-1].n>0):[],venta=sum(a,c=>c.mm[i].n),va=i?sum(a,c=>c.mm[i-1].n):0,dej=ant.filter(c=>c.mm[i].n<=0);
  const dif=i?a.map(c=>({c,d:c.mm[i].n-c.mm[i-1].n})).filter(x=>x.d):[],sub=[...dif].sort((x,y)=>y.d-x.d).slice(0,6).filter(x=>x.d>0),baj=[...dif].sort((x,y)=>x.d-y.d).slice(0,6).filter(x=>x.d<0);
  const lista=(l,cls)=>l.length?l.map(x=>`<div class="mov">${enlace(x.c)}<b class="${cls}">${x.d>0?'+':'-'}${short(Math.abs(x.d))}</b></div>`).join(''):'<p>Sin datos.</p>';
  return `<div class="card"><h3>Lectura mes a mes <small>(elija un mes)</small></h3><div class="pills">${[...Array(n).keys()].map(k=>`<button data-mes="${k}" class="${k===i?'on':''}">${MES[k]}${k===n-1?'*':''}</button>`).join('')}</div>
  <p class="lee">En <b>${MES[i]}</b> compraron <b>${hoy.length.toLocaleString('es-CO')} clientes</b>${i?` (${flecha(ant.length?hoy.length/ant.length-1:null)} frente a ${MES[i-1]})`:''} por <b>${short(venta)}</b>${i&&va?` (${flecha(venta/va-1)})`:''}. ${i?`${m.repite.c} repitieron, ${m.regresa.c} regresaron y ${m.nuevo.c} fueron nuevos. <b>${dej.length}</b> que compraron en ${MES[i-1]} no volvieron (${short(sum(dej,c=>c.mm[i-1].n))}).`:''}${i===n-1?' <small>Mes incompleto: todavía puede cambiar.</small>':''}</p>${corteHist()&&ym(corteHist())%12===i?`<p class="nota">⚠ El histórico solo llega al ${dlabel(corteHist())}: a ${MES[i]} le faltan días y la comparación sale más baja de lo real.</p>`:''}
  ${i?`<div class="two"><div><h3>▲ Los que más subieron</h3>${lista(sub,'up')}</div><div><h3>▼ Los que más bajaron</h3>${lista(baj,'down')}</div></div>`:''}</div>`;
}
function productos(a){
  const g=group(a.flatMap(c=>c.rows.filter(r=>!isSvc(r.d))),r=>r.d).slice(0,12);
  return `<div class="card"><h3>Qué compran <small>(toque un producto para ver quiénes lo llevan)</small></h3>${barrasH(g,'#2a78d6','fp')}</div>`;
}
function listaFiltrada(a){
  if(!hayCli())return '';
  const l=[...a].sort((x,y)=>y.total-x.total),max=25;
  return `<div class="card" id="lfil"><h3>Clientes de este filtro: ${a.length.toLocaleString('es-CO')} <small>(toque un nombre para abrir su ficha)</small></h3>${l.length?`<div class="sc"><table><tr><th>Cliente</th><th>Estado</th><th>Comprado en el año</th><th>Compra mensual prom.</th><th>Última compra</th><th>Días sin comprar</th><th>Lo atendió</th></tr>${l.slice(0,max).map(c=>`<tr><td>${enlace(c)}</td><td>${cbadge(c.est)}</td><td>${money(c.total)}</td><td>${money(c.prom)}</td><td>${dlabel(c.ult)}</td><td>${c.rec}</td><td>${esc(c.v)}</td></tr>`).join('')}</table></div>`:'<p>Ningún cliente cumple todos los filtros a la vez. Quite uno arriba.</p>'}${l.length>max?`<p><button data-ver>Ver los ${a.length.toLocaleString('es-CO')} en la lista completa</button></p>`:''}</div>`;
}
function vCartera(){
  if(!HS)return sinHist;
  const todos=cartera(['ce']),a=cartera(),sinMes=cartera(['fm']),sv=riesgo(todos).concat(todos.filter(c=>c.est==='Perdido')).filter(c=>c.sinVend);
  const porEst=CEST.map(([e])=>({n:e,v:sum(todos.filter(c=>c.est===e),c=>c.prom),c:CCOL[e],f:'ce:'+e}));
  const top=[...a].sort((x,y)=>y.total-x.total).slice(0,12),mx=Math.max(...top.map(c=>c.total),1);
  return `${fuente()}${tarjetas2(todos)}
  <div class="card lect" style="--c:${CCOL[UI.ce]||'#0f6b52'}"><h3>Lectura · ${UI.ce||'todos los clientes'}</h3>${lecturaCartera(a,todos)}</div>
  ${listaFiltrada(a)}
  <div class="grid2"><div class="card"><h3>Compra mensual por estado</h3>${dona(porEst,'al mes','Estado')}</div>
  <div class="card"><h3>Los 12 que más han comprado</h3>${top.map(c=>`<div class="row hb clic" data-cli="${esc(c.k)}" data-tip="${esc(c.t)}|${money(c.total)} en el año|${c.est}"><span>${esc(nit(c.t,30))}</span><div class="bar"><i style="width:${c.total/mx*100}%;background:${CCOL[c.est]}"></i></div><em>${short(c.total)}</em></div>`).join('')}</div></div>
  <div class="card"><h3>Mapa de clientes</h3>${mapaClientes(a)}</div>
  <div class="card"><h3>¿Quién compra cada mes? <span class="seg"><button data-met="c" class="${UI.met!=='v'?'on':''}">Clientes</button> <button data-met="v" class="${UI.met==='v'?'on':''}">Venta</button></span></h3>${apiladas(sinMes,UI.met||'c')}</div>
  ${productos(a)}
  ${lecturaMes(sinMes)}
  ${sv.length&&!UI.ce?`<div class="card warn"><b>${sv.length} clientes en riesgo o perdidos fueron atendidos por alguien que no registra ventas este mes</b> (${short(sum(sv,c=>c.prom))} de compra mensual). <button data-csin>Ver y reasignar</button></div>`:''}
  ${analisisCartera(a)}`;
}
const chips=(lista,vacio)=>`<div class="pills"><button data-chip="" class="${UI.ce?'':'on'}">${vacio}</button>${lista.map(e=>`<button data-chip="${e}" style="--c:${CCOL[e]}" class="${UI.ce===e?'on':''}"><s style="background:${CCOL[e]}"></s>${e}</button>`).join('')}</div>`;
function graficasCliente(c){
  const bar1=(t,val,fmt,col)=>{const d=c.mm.map(val),W=420,H=170,B=20,top=Math.max(...d,1)*1.18,bw=W/d.length;
    return `<div class="card"><h3>${t}</h3><svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${t}">${d.map((v,i)=>{const h=Math.max(v,0)/top*(H-B);return `<rect x="${i*bw+4}" y="${H-B-h}" width="${bw-8}" height="${h}" rx="3" fill="${col}"/><text x="${i*bw+bw/2}" y="${H-B-h-4}" text-anchor="middle">${v?fmt(v):''}</text><text x="${i*bw+bw/2}" y="${H-5}" text-anchor="middle">${MES[i]}</text>`}).join('')}</svg></div>`};
  return `<div class="grid2">${bar1('Cuánto compró cada mes (millones)',x=>x.n,v=>(v/1e6).toLocaleString('es-CO',{maximumFractionDigits:1}),'#2a78d6')}${bar1('Cuántas veces compró cada mes',x=>x.c,v=>v,'#1baf7a')}</div>`;
}
const volver=c=>`<p><button data-cli="">‹ Volver a la lista</button> <span class="b" style="background:${CCOL[c.est]}22">${c.est}</span></p>${graficasCliente(c)}${fichaCliente(c)}`;
function carteraDe(c){
  if(!CAR)return `<div class="card warn">🧾 <b>Cartera:</b> todavía no se ha cargado el archivo de cartera, por eso no se puede cruzar este cliente.</div>`;
  const docs=cdocs(['ka','kv','ke','ks','kc','kn']).filter(d=>d.k===c.k),cl=cclientes(docs)[0];
  if(!cl)return `<div class="card lect" style="--c:#1baf7a"><h3>🧾 Cartera de este cliente</h3><p><b>✓ Sin saldo en cartera.</b> No aparece con facturas pendientes en el archivo de cartera.</p></div>`;
  const venc=sum(cl.docs.filter(d=>d.n>0&&d.dias>0),d=>d.n),est=cl.neto>0?(cl.dias>180?'Cartera vencida hace más de 180 días':cl.dias>0?'Tiene facturas vencidas':'Al día, con facturas por vencer'):'Saldo a favor del cliente';
  return `<h3 style="margin:18px 0 6px">🧾 Cartera de este cliente · <span style="color:${cl.neto>0&&cl.dias>0?'#d03b3b':'#0f6b52'}">${est}</span></h3>${cl.neto>0?`<p>${cl.compra?'<span class="b g">Sigue comprando</span> compró en los últimos 60 días: se puede cobrar en la próxima venta.':'<span class="b r">Dejó de comprar</span> lleva más de 60 días sin comprar y tiene deuda: priorice la gestión de cobro.'} Vencido: <b>${money(venc)}</b>.</p>`:''}${detalleCliente(cl)}`;
}
function vBuscar(){
  if(!HS)return sinHist;
  const sel=UI.cli&&clientes().find(c=>c.k===UI.cli);
  if(sel)return volver(sel)+carteraDe(sel);
  return `${fuente()}<div class="card"><h3>Buscar y filtrar clientes</h3><div class="filters">${buscador()}</div>${chips(CEST.map(e=>e[0]),'Todos')}<div class="filters">
  <select data-cf="cmm">${o('si','Compraron en',UI.cmm||'si')}${o('no','NO compraron en',UI.cmm)}</select>
  <select data-cf="fm">${o('','cualquier mes',UI.fm)}${[...Array(nmes()).keys()].map(i=>o(i,MES[i],UI.fm)).join('')}</select>
  <select data-cf="cf">${o('','Cualquier frecuencia',UI.cf)}${Object.entries(FREQ).map(([k,x])=>o(k,x[0],UI.cf)).join('')}</select>
  <select data-cf="cv">${Object.entries(METRICA).map(([k,x])=>o(k,x[0],UI.cv||'n')).join('')}</select>
  <button data-clim>Limpiar</button><button data-csv>Exportar lista</button></div><small>Toque un cliente para ver su ficha con gráficas. Toque un encabezado para ordenar.</small><div id="ctab">${filasClientes()}</div></div>`;
}
function vContacto(){
  if(!HS)return sinHist;
  const sel=UI.cli&&clientes().find(c=>c.k===UI.cli);
  if(sel)return volver(sel);
  const cl=seguimientoClientes(scope()),base=cartera(['ce']).filter(c=>REC.includes(c.est)&&(!UI.csin||c.sinVend)),a=base.filter(c=>!UI.ce||c.est===UI.ce);
  const top=a.slice(0,10),mx=Math.max(...top.map(c=>c.prom),1),g=gestion(),hechos=base.filter(c=>g[c.k]?.e&&g[c.k].e!=='Pendiente').length;
  return `<div class="hero">${kpi('Por recuperar',base.length.toLocaleString('es-CO')+' clientes',short(sum(base,c=>c.prom))+' de compra mensual','r')}${kpi('Ya gestionados',hechos.toLocaleString('es-CO'),pct(hechos/(base.length||1))+' de la lista (en este computador)')}${kpi('Los 10 primeros valen',short(sum(top,c=>c.prom)),'al mes: empiece por ellos','y')}</div>
  <div class="card"><h3>Prioridad de llamada <small>(toque uno para abrirlo)</small></h3>${chips(REC,'Todos')}${top.map(c=>`<div class="row hb clic" data-cli="${esc(c.k)}" data-tip="${esc(c.t)}|${c.est}|${money(c.prom)} al mes|${c.rec} días sin comprar|${esc(c.v)}"><span>${esc(nit(c.t,30))}</span><div class="bar"><i style="width:${c.prom/mx*100}%;background:${CCOL[c.est]}"></i></div><em>${short(c.prom)}</em></div>`).join('')}</div>
  <div class="card"><h3>Lista de gestión</h3><div class="filters">${buscador()}<button data-csin>${UI.csin?'Ver todos':'Solo sin vendedor activo'}</button><button data-clim>Limpiar</button><button data-csv>Exportar lista</button></div><div id="ctab">${filasClientes()}</div></div>
  <div class="card"><h3>Compraron este mes y llevan más de 3 días hábiles sin volver</h3>${cl.length?`<div class="sc"><table><tr><th>Cliente</th><th>Compró en el mes</th><th>Última compra</th><th>Lo atendió</th></tr>${cl.map(c=>`<tr><td>${esc(c.k)}</td><td>${money(c.n)}</td><td>${dlabel(c.u)}</td><td>${esc(c.v)}</td></tr>`).join('')}</table></div>`:'<p>No hay clientes en esta condición.</p>'}</div>`;
}
function vVentas(){
  if(!HS)return sinHist;
  const data=porMes(),a=cartera(['fm']),f=cartera();
  if(hayCli())data.forEach(d=>{d.n=sum(a,c=>c.mm[d.k%12]?.n||0);d.dia=d.n/(d.dh||1)});
  return `${fuente()}<div class="grid2">${barrasMes(data,'n','Venta por mes')}${barrasMes(data,'dia','Venta por día hábil (comparación justa)')}</div>
  <div class="card"><h3>Venta de clientes identificados: repiten, regresan y nuevos</h3>${apiladas(a,'v')}</div>
  ${productos(f)}
  ${lecturaMes(a)}
  ${hayCli()?'':`<div class="card"><h3>Venta por día hábil, por área <small>(según el área actual de cada vendedor; no incluye vendedores sin ventas este mes)</small></h3>${mensualAreas()}</div>`}`;
}
document.addEventListener('click',e=>{
  const t=e.target.closest('[data-est],[data-mes],[data-met],[data-chip],[data-ver]');if(!t)return;
  if(t.hasAttribute('data-est'))UI.ce=UI.ce===t.dataset.est?'':t.dataset.est;
  else if(t.hasAttribute('data-mes'))UI.mes=+t.dataset.mes;
  else if(t.hasAttribute('data-met'))UI.met=t.dataset.met;
  else if(t.hasAttribute('data-chip')){UI.ce=t.dataset.chip;UI.cp=0}
  else{const est=UI.ce;ir('cbuscar');UI.ce=est;scrollTo(0,0)}
  render(true);
});


/* ========== comparativo: punto / asesor / vendedor frente a otros períodos ========== */
const ymIni=k=>Math.floor(Date.UTC(Math.floor(k/12),k%12,1)/864e5)+25569, ymFin=k=>ymIni(k+1)-1;
const MESN=['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
const fLarga=s=>{const d=new Date(Math.round((s-25569)*864e5));return d.getUTCDate()+' '+MESN[d.getUTCMonth()]+' '+d.getUTCFullYear()};
const tc=s=>String(s||'').toLowerCase().replace(/(^|\s)\S/g,c=>c.toUpperCase());
function dhw(f0,f1){const fest=new Set(M.festivos);let n=0;for(let f=f0;f<=f1;f++){if(fest.has(f))continue;const d=new Date(Math.round((f-25569)*864e5)).getUTCDay();n+=d===0?0:d===6?.5:1}return n}
const hace12=f=>{const d=new Date(Math.round((f-25569)*864e5));return Math.floor(Date.UTC(d.getUTCFullYear()-1,d.getUTCMonth(),d.getUTCDate())/864e5)+25569};
function periodos(){
  const cm=ym(M.corte),b=UI.cb||'mes',dn=M.corte-ymIni(cm),clip=(k,n)=>Math.min(ymIni(k)+n,ymFin(k));
  if(b==='sem'){const s0=cm-cm%6;return {A:[ymIni(s0),M.corte],B:[ymIni(s0-6),ymFin(s0-1)],tit:'semestre anterior (completo)',tA:'Semestre actual',tB:'Semestre anterior'}}
  if(b==='anio')return {A:[ymIni(cm),M.corte],B:[ymIni(cm-12),clip(cm-12,dn)],tit:'mismo mes del año anterior',full:[ymIni(cm-12),ymFin(cm-12)],tA:'Este mes',tB:'Año anterior'};
  if(b==='acum'){const y0=cm-cm%12;return {A:[ymIni(y0),M.corte],B:[ymIni(y0-12),hace12(M.corte)],tit:'mismo período del año anterior',tA:'Año en curso',tB:'Año anterior'}}
  return {A:[ymIni(cm),M.corte],B:[ymIni(cm-1),clip(cm-1,dn)],tit:'mes anterior (mismos días)',full:[ymIni(cm-1),ymFin(cm-1)],tA:'Este mes',tB:'Mes anterior'};
}
const varP=(a,b)=>b>0?a/b-1:null;
function vComp(){
  if(!HS)return sinHist;
  const P=periodos(),own=duenos(),cd=UI.cd||'punto',rs=todas(),inR=(f,x)=>f>=x[0]&&f<=x[1];
  const dueno=r=>r.k?{k:r.k,a:r.a}:own.get(r.v); /* mes en curso: área según la fecha de cada venta (como el Panel); meses anteriores: área actual del vendedor */
  const nombre=r=>{const o=dueno(r);if(cd==='punto')return o?o.a:'Sin área actual';if(cd==='linea')return o?o.k.split('|')[1]+' · '+o.a:'Sin línea actual';return tc(r.v)+(o?' · '+o.a:'')};
  const g=new Map();let hayB=false;
  for(const r of rs){const o=dueno(r);if(UI.ar&&o?.a!==UI.ar)continue;if(UI.as&&o?.k!==UI.as)continue;
    const a=inR(r.f,P.A),b=inR(r.f,P.B),c=P.full&&inR(r.f,P.full);if(!a&&!b&&!c)continue;if(b)hayB=true;
    const k=nombre(r),x=g.get(k)||{k,A:0,B:0,C:0};if(a)x.A+=r.n;if(b)x.B+=r.n;if(c)x.C+=r.n;g.set(k,x)}
  const dA=dhw(...P.A),dB=dhw(...P.B);
  const L=[...g.values()].filter(x=>Math.abs(x.A)>1||Math.abs(x.B)>1).map(x=>({...x,pa:x.A/(dA||1),pb:x.B/(dB||1)})).sort((a,b)=>b.A-a.A||b.B-a.B);
  const T=L.reduce((t,x)=>({A:t.A+x.A,B:t.B+x.B,C:t.C+x.C}),{A:0,B:0,C:0}),TA=T.A/(dA||1),TB=T.B/(dB||1);
  const seg=(attr,opts,cur)=>`<span class="seg">${opts.map(([k,t])=>`<button class="${k===cur?'on':''}" data-${attr}="${k}">${t}</button>`).join('')}</span>`;
  const ctr=`<div class="card"><div class="pills" style="margin-bottom:8px"><b style="margin-right:6px">Comparar contra:</b>${seg('cb',[['mes','Mes anterior'],['sem','Semestre anterior'],['anio','Mismo mes año anterior'],['acum','Año anterior (acumulado)']],UI.cb||'mes')}</div>
  <div class="pills" style="margin:0"><b style="margin-right:6px">Ver por:</b>${seg('cd',[['punto','Punto de venta'],['linea','Asesor (línea de meta)'],['vend','Vendedor']],cd)}</div>
  <p class="nota" style="margin:8px 0 0">${P.tA}: <b>${fLarga(P.A[0])} – ${fLarga(P.A[1])}</b> · ${P.tB}: <b>${fLarga(P.B[0])} – ${fLarga(P.B[1])}</b>. Días hábiles (sábado = medio día, sin festivos): ${dA.toLocaleString('es-CO')} frente a ${dB.toLocaleString('es-CO')}. Incluye todas las ventas del vendedor, también consumidor final; sin Subdistribución. En el mes en curso el área es la de cada venta (igual al Panel); en meses anteriores, la actual del vendedor.</p></div>`;
  if(!hayB||T.B<=0)return ctr+`<div class="card"><h3>Todavía no hay con qué comparar</h3><p>El histórico no tiene ventas de ${P.tB.toLowerCase()} (${fLarga(P.B[0])} – ${fLarga(P.B[1])}). ${/anio|acum/.test(UI.cb||'')?'Esta comparación se activa sola en enero de 2027, porque el histórico de 2026 ya queda guardado.':'Cargue un histórico que llegue a ese período.'}</p></div>`;
  const ok=L.filter(x=>x.B>0&&x.A>0),mej=[...ok].sort((a,b)=>(b.pa/b.pb)-(a.pa/a.pb))[0],peor=[...ok].sort((a,b)=>(a.pa/a.pb)-(b.pa/b.pb))[0],vT=varP(TA,TB),vTot=varP(T.A,T.B);
  const kp=`<div class="hero">${kpi(P.tA,money(T.A),`${short(TA)} por día hábil`)}${kpi(P.tB,money(T.B),`${short(TB)} por día hábil`)}${kpi('Cambio por día hábil',flecha(vT),`Total: ${flecha(vTot)} · ${T.A>=T.B?'+':'−'}${short(Math.abs(T.A-T.B))}`)}${P.full&&T.C?kpi('Cierre del período anterior',money(T.C),`Lo de hoy equivale a ${pct(T.A/T.C)} de ese cierre`):''}</div>`;
  const lectura=`<div class="card"><p class="lee" style="margin:0">Por día hábil el equipo vende <b>${short(TA)}</b> frente a <b>${short(TB)}</b> en el ${P.tB.toLowerCase()}: ${vT==null?'sin referencia':`<b>${vT>=0?'sube':'baja'} ${pct(Math.abs(vT))}</b>`}.${mej&&peor&&mej.k!==peor.k?` Quien más mejora: <b>${esc(mej.k)}</b> (${flecha(varP(mej.pa,mej.pb))}). Quien más cae: <b>${esc(peor.k)}</b> (${flecha(varP(peor.pa,peor.pb))}).`:''}</p></div>`;
  const mx=Math.max(...L.map(x=>Math.max(x.pa,x.pb)),1);
  const bar=(v,c)=>`<span class="mini"><div style="width:${Math.max(0,v)/mx*100}%;background:${c}"></div></span>`;
  const fila=(x,t)=>`<tr ${t?'style="font-weight:700;background:#f3f5f4"':''}><td>${esc(x.k)}</td><td>${money(x.A)}</td><td>${money(x.B)}</td><td class="${x.A-x.B>=0?'up':'down'}">${x.A-x.B>=0?'+':'−'}${money(Math.abs(x.A-x.B))}</td><td>${flecha(varP(x.A,x.B))}</td><td>${bar(x.pa,'#104281')}${short(x.pa)}</td><td>${bar(x.pb,'#9fb8d6')}${short(x.pb)}</td><td>${flecha(varP(x.pa,x.pb))}</td></tr>`;
  const tabla=`<div class="card"><h3>${P.tA} frente a ${P.tB.toLowerCase()}</h3><div class="sc"><table class="dl"><tr><th>${cd==='punto'?'Punto de venta':cd==='linea'?'Asesor':'Vendedor'}</th><th>${P.tA}</th><th>${P.tB}</th><th>Diferencia</th><th>Cambio</th><th>Por día hábil · actual</th><th>Por día hábil · anterior</th><th>Cambio por día</th></tr>${L.map(x=>fila(x)).join('')}${fila({k:'Total',...T,pa:TA,pb:TB},1)}</table></div>${L.some(x=>/^Sin (área|línea)/.test(x.k)||/Sin área actual/.test(x.k))?'<p class="nota">«Sin área / línea actual» agrupa las ventas de vendedores del histórico que no tienen ventas en el mes en curso (ya no están o todavía no venden).</p>':''}</div>`;
  /* evolución mensual (últimos 12 meses con venta) */
  const cm=ym(M.corte),ks=[...Array(12).keys()].map(i=>cm-11+i),mk=new Map();
  for(const r of rs){const k=ym(r.f);if(k<cm-11||k>cm)continue;const o=dueno(r);if(UI.ar&&o?.a!==UI.ar)continue;if(UI.as&&o?.k!==UI.as)continue;
    const n=nombre(r),m=mk.get(n)||{k:n,v:{}};m.v[k]=(m.v[k]||0)+r.n;mk.set(n,m)}
  const dm=k=>dhw(ymIni(k),Math.min(ymFin(k),M.corte)),porDia=(UI.cm||'dia')==='dia';
  const kv=ks.filter(k=>[...mk.values()].some(m=>Math.abs(m.v[k]||0)>1)),val=(m,k)=>(m.v[k]||0)/(porDia?dm(k)||1:1);
  const ML=[...mk.values()].sort((a,b)=>sum(kv,k=>b.v[k]||0)-sum(kv,k=>a.v[k]||0));
  const lab=k=>MES[k%12]+(k%12===0||k===kv[0]?' '+String(Math.floor(k/12)).slice(-2):'')+(k===cm?'*':'');
  const matriz=`<div class="card"><h3>Evolución mensual <small>(${porDia?'venta por día hábil':'venta total'} · * mes en curso, parcial)</small></h3><p style="margin:0 0 8px">${seg('cm',[['dia','Por día hábil'],['total','Venta total']],UI.cm||'dia')}</p><div class="sc"><table class="mx"><tr><th>${cd==='punto'?'Punto de venta':cd==='linea'?'Asesor':'Vendedor'}</th>${kv.map(k=>`<th>${lab(k)}</th>`).join('')}</tr>${ML.map(m=>{const vals=kv.map(k=>val(m,k)),top=Math.max(...vals.map(Math.abs),1);return `<tr><td>${esc(m.k)}</td>${vals.map(v=>`<td style="background:rgba(42,120,214,${(.06+.5*Math.max(v,0)/top).toFixed(2)})">${v?short(v):'·'}</td>`).join('')}</tr>`}).join('')}</table></div></div>`;
  return ctr+kp+lectura+tabla+matriz;
}
document.addEventListener('click',e=>{const t=e.target.closest('[data-cb],[data-cd],[data-cm]');if(!t)return;
  if(t.dataset.cb)UI.cb=t.dataset.cb;if(t.dataset.cd)UI.cd=t.dataset.cd;if(t.dataset.cm)UI.cm=t.dataset.cm;render(true)});

/* ========== productos más vendidos y de mayor rotación por punto ========== */
function vProd(){
  if(!HS)return sinHist;
  const own=duenos(),cm=ym(M.corte),pp=UI.pp||'mes',met=UI.pm||'valor',pq=UI.pq||'';
  const dow=new Date(Math.round((M.corte-25569)*864e5)).getUTCDay(),lun=M.corte-((dow+6)%7);
  const diasMes=[...new Set(M.rows.map(r=>r.f))].sort((a,b)=>b-a),dia=diasMes.includes(UI.pdia)?UI.pdia:M.corte;
  const y0=cm-cm%12,per={dia:{r:[dia,dia],t:'Día '+fLarga(dia)},sem:{r:[lun,M.corte],t:'Semana del '+fLarga(lun)+' al '+fLarga(M.corte)},mes:{r:[ymIni(cm),M.corte],t:'Mes en curso ('+fLarga(ymIni(cm))+' al '+fLarga(M.corte)+')'},mant:{r:[ymIni(cm-1),ymFin(cm-1)],t:'Mes anterior completo'},sems:{r:[ymIni(cm-cm%6),M.corte],t:'Semestre en curso'},anio:{r:[ymIni(y0),M.corte],t:'Año en curso ('+fLarga(ymIni(y0))+' al '+fLarga(M.corte)+')'}}[pp]||{};
  const [d0,d1]=per.r,g=new Map(),totP=new Map();
  for(const r of todas()){
    if(r.f<d0||r.f>d1)continue;const o=r.k?{a:r.a}:own.get(r.v),p=o?o.a:'Sin área actual';
    if(p==='Subdistribución'||/domicilio/i.test(r.d))continue;
    const code=(String(r.d).match(/^[A-Za-z]{1,3}\d+/)||[r.d])[0].toUpperCase(),key=p+'|'+code;
    let x=g.get(key);if(!x)g.set(key,x={p,code,d:r.d,n:0,q:0,docs:new Set(),dias:new Set()});
    x.n+=r.n;x.q+=r.q;if(r.n>0){x.docs.add(r.doc);x.dias.add(r.f)}totP.set(p,(totP.get(p)||0)+r.n)}
  const porP=new Map();g.forEach(x=>{if(!porP.has(x.p))porP.set(x.p,[]);porP.get(x.p).push({...x,fac:x.docs.size,nd:x.dias.size})});
  const diasHab=Math.max(1,dhw(d0,d1)),orden={valor:(a,b)=>b.n-a.n,unid:(a,b)=>b.q-a.q,rot:(a,b)=>b.fac-a.fac||b.nd-a.nd||b.n-a.n}[met];
  const puntos=[...porP.keys()].filter(p=>!pq||p===pq).sort((a,b)=>(totP.get(b)||0)-(totP.get(a)||0));
  const seg=(attr,opts,cur)=>`<span class="seg">${opts.map(([k,t])=>`<button class="${k===cur?'on':''}" data-${attr}="${k}">${t}</button>`).join('')}</span>`;
  const todosP=[...porP.keys()].sort((a,b)=>(totP.get(b)||0)-(totP.get(a)||0));
  const ctr=`<div class="card"><div class="pills" style="margin-bottom:8px"><b style="margin-right:6px">Período:</b>${seg('pp',[['dia','Un día'],['sem','Esta semana'],['mes','Este mes'],['mant','Mes anterior'],['sems','Semestre'],['anio','Año']],pp)}
  ${pp==='dia'?`<select data-pdia style="margin-left:8px">${diasMes.map(f=>`<option value="${f}" ${f===dia?'selected':''}>${fLarga(f)}</option>`).join('')}</select>`:''}</div>
  <div class="pills" style="margin-bottom:8px"><b style="margin-right:6px">Punto:</b>${seg('pq',[['','Todos'],...todosP.map(p=>[p,p])],pq)}</div>
  <div class="pills" style="margin:0"><b style="margin-right:6px">Ordenar por:</b>${seg('pm',[['valor','Lo que más dinero deja'],['rot','Mayor rotación (más facturas)'],['unid','Más unidades']],met)}</div>
  <p class="nota" style="margin:8px 0 0"><b>${per.t}</b>. <b>Rotación</b> = en cuántas facturas distintas se vendió el producto y en cuántos días hubo venta: lo que se vende todos los días y a muchos clientes rota más que lo que se vende en una sola factura grande. Las unidades no se pueden comparar entre productos distintos (metros, rollos, cajas). Incluye consumidor final; sin Subdistribución ni domicilios. Las devoluciones restan. En meses anteriores el punto es el actual del vendedor.</p></div>`;
  if(!puntos.length)return ctr+'<div class="card"><h3>Sin ventas en este período</h3></div>';
  const N=pq?30:10,card=p=>{const L=porP.get(p).filter(x=>x.n>0||x.fac>0).sort(orden),top=L.slice(0,N),mx=Math.max(...top.map(x=>met==='unid'?x.q:met==='rot'?x.fac:x.n),1),rot=[...L].sort((a,b)=>b.fac-a.fac||b.nd-a.nd||b.n-a.n)[0],mas=[...L].sort((a,b)=>b.n-a.n)[0],tp=totP.get(p)||0;
    const val=x=>met==='unid'?x.q:met==='rot'?x.fac:x.n;
    return `<div class="card area" style="--c:${colorArea(p)}"><h3>${esc(p)} <small>vendió ${short(tp)}</small></h3>
    <p class="lee" style="margin:0 0 8px">${mas?`💰 Más vendido: <b>${esc(mas.d)}</b> (${short(mas.n)}).`:''} ${rot?`🔄 Mayor rotación: <b>${esc(rot.d)}</b> (${rot.fac} facturas en ${rot.nd} ${rot.nd===1?'día':'días'}).`:''}</p>
    <div class="sc"><table class="dl"><tr><th>#</th><th>Producto</th><th>Vendido</th><th>% del punto</th><th>Unidades</th><th>Facturas</th><th>Días con venta</th></tr>${top.map((x,i)=>`<tr><td class="mut">${i+1}</td><td style="white-space:normal;min-width:180px">${esc(x.d)}</td><td><span class="mini"><div style="width:${Math.max(0,val(x))/mx*100}%;background:#104281"></div></span>${short(x.n)}</td><td>${tp>0?pct(x.n/tp):'—'}</td><td>${x.q.toLocaleString('es-CO',{maximumFractionDigits:1})}</td><td>${x.fac}</td><td>${x.nd}</td></tr>`).join('')}</table></div>${!pq&&L.length>N?`<p class="nota">Se muestran ${N} de ${L.length} productos. Elija el punto arriba para ver más.</p>`:''}</div>`};
  return ctr+puntos.map(card).join('');
}
document.addEventListener('click',e=>{const t=e.target.closest('[data-pp],[data-pq],[data-pm]');if(!t)return;
  if(t.dataset.pp)UI.pp=t.dataset.pp;if('pq' in t.dataset)UI.pq=t.dataset.pq;if(t.dataset.pm)UI.pm=t.dataset.pm;render(true)});
document.addEventListener('change',e=>{if('pdia' in e.target.dataset){UI.pdia=+e.target.value;render(true)}});

/* ========== buscar un producto: quién lo compró y cuándo ========== */
const sinAc=s=>String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
function bpDatos(){
  const own=duenos(),cm=ym(M.corte),y0=cm-cm%12,per=UI.bpp||'anio';
  const [d0,d1]={anio:[ymIni(y0),M.corte],mes:[ymIni(cm),M.corte],mant:[ymIni(cm-1),ymFin(cm-1)],d90:[M.corte-89,M.corte],sems:[ymIni(cm-cm%6),M.corte]}[per]||[0,M.corte];
  const w=sinAc(UI.bpq).split(/\s+/).filter(Boolean);
  if(!w.length)return null;
  const rs=[];
  for(const r of todas()){
    if(r.f<d0||r.f>d1)continue;const o=r.k?{a:r.a}:own.get(r.v),p=o?o.a:'Sin área actual';
    if(p==='Subdistribución')continue;
    const h=sinAc(r.d);if(!w.every(x=>h.includes(x)))continue;
    rs.push({...r,p})}
  return {rs,d0,d1};
}
function bpHtml(){
  const D=bpDatos();
  if(!D)return '<div class="card"><p class="lee">Escriba arriba el nombre o el código del producto (por ejemplo <i>soga fique</i>, <i>melamina carvalo</i> o <i>C014</i>). Puede escribir varias palabras en cualquier orden.</p></div>';
  const {rs}=D;if(!rs.length)return '<div class="card"><h3>No se encontró ese producto en el período elegido</h3><p class="nota">Pruebe con menos palabras, sin tildes, o cambie el período a «Todo el año».</p></div>';
  const prods=new Map(),cli=new Map();
  for(const r of rs){
    const code=(String(r.d).match(/^[A-Za-z]{1,3}\d+/)||[r.d])[0].toUpperCase();
    let x=prods.get(code);if(!x)prods.set(code,x={code,d:r.d,n:0,q:0,c:new Set()});x.n+=r.n;x.q+=r.q;x.c.add(r.t);
    let c=cli.get(r.t);if(!c)cli.set(r.t,c={t:r.t,n:0,q:0,docs:new Set(),ult:0,pri:1e9,ps:new Set(),v:new Set()});
    c.n+=r.n;c.q+=r.q;if(r.n>0){c.docs.add(r.doc);c.ult=Math.max(c.ult,r.f);c.pri=Math.min(c.pri,r.f)}c.ps.add(r.p);c.v.add(r.v)}
  const PL=[...prods.values()].sort((a,b)=>b.n-a.n),CL=[...cli.values()].filter(c=>c.docs.size).sort((a,b)=>b.ult-a.ult||b.n-a.n);
  const dev=rs.filter(r=>r.n<0).length,tot=sum(rs,r=>r.n),q=x=>x.toLocaleString('es-CO',{maximumFractionDigits:1});
  const det=[...rs].sort((a,b)=>b.f-a.f||String(a.doc).localeCompare(String(b.doc))),MAXD=300;
  return `<div class="kpis">${kpi('Vendido',money(tot),'neto del período')}${kpi('Clientes que lo compraron',CL.length,'')}${kpi('Facturas',new Set(rs.filter(r=>r.n>0).map(r=>r.doc)).size,dev?dev+' devolución(es) restan':'')}${kpi('Última compra',CL.length?fLarga(Math.max(...CL.map(c=>c.ult))):'—',CL.length?esc(CL.sort((a,b)=>b.ult-a.ult)[0].t):'')}</div>
  ${PL.length>1?`<div class="card"><h3>Productos que coinciden <small>(${PL.length} · toque uno para ver solo ese)</small></h3><div class="sc"><table class="dl"><tr><th>Producto</th><th>Vendido</th><th>Unidades</th><th>Clientes</th></tr>${PL.slice(0,15).map(p=>`<tr data-bpq="${esc(p.code)}" style="cursor:pointer"><td style="white-space:normal">${esc(p.d)}</td><td>${short(p.n)}</td><td>${q(p.q)}</td><td>${p.c.size}</td></tr>`).join('')}</table></div>${PL.length>15?`<p class="nota">Se muestran 15 de ${PL.length}. Escriba más palabras para afinar.</p>`:''}</div>`:`<p class="lee" style="margin:6px 2px"><b>${esc(PL[0].d)}</b></p>`}
  <div class="card"><h3>Quién lo compró <small>(del más reciente al más antiguo)</small></h3><div class="sc"><table class="dl"><tr><th>Cliente</th><th>Última compra</th><th>Primera compra</th><th>Facturas</th><th>Unidades</th><th>Vendido</th><th>Punto</th></tr>${CL.slice(0,60).map(c=>`<tr><td style="white-space:normal;min-width:160px">${esc(c.t)}</td><td>${fLarga(c.ult)}</td><td>${fLarga(c.pri)}</td><td>${c.docs.size}</td><td>${q(c.q)}</td><td>${short(c.n)}</td><td>${esc([...c.ps].join(', '))}</td></tr>`).join('')}</table></div>${CL.length>60?`<p class="nota">Se muestran 60 de ${CL.length} clientes. Descargue el CSV para ver todos.</p>`:''}</div>
  <div class="card"><h3>Detalle de cada compra <small>(${det.length.toLocaleString('es-CO')} líneas${det.length>MAXD?' · se muestran las '+MAXD+' más recientes':''})</small></h3><div class="sc"><table class="dl"><tr><th>Fecha</th><th>Factura</th><th>Cliente</th><th>Producto</th><th>Cant.</th><th>Valor</th><th>Vendedor</th></tr>${det.slice(0,MAXD).map(r=>`<tr${r.n<0?' class="neg"':''}><td>${fLarga(r.f)}</td><td>${esc(r.doc)}</td><td style="white-space:normal;min-width:150px">${esc(r.t)}</td><td style="white-space:normal;min-width:150px">${esc(r.d)}</td><td>${q(r.q)}</td><td>${r.n<0?'−'+short(-r.n):short(r.n)}</td><td>${esc(r.v)}</td></tr>`).join('')}</table></div></div>`;
}
function vBProd(){
  if(!HS)return sinHist;
  const op=[['anio','Todo el año'],['sems','Este semestre'],['d90','Últimos 90 días'],['mant','Mes anterior'],['mes','Este mes']],per=UI.bpp||'anio';
  return `<div class="filters"><input id="bpq" type="search" placeholder="Nombre o código del producto (ej. soga fique, C014)" value="${esc(UI.bpq||'')}" autocomplete="off">
  <select id="bpp">${op.map(([k,t])=>`<option value="${k}" ${k===per?'selected':''}>${t}</option>`).join('')}</select><button id="bpcsv">Exportar CSV</button></div>
  <p class="nota" style="margin:4px 2px 8px">Busca en todas las ventas desde enero hasta el corte (${fLarga(M.corte)}), incluido consumidor final. Sin Subdistribución. Las devoluciones aparecen en negativo.</p><div id="bpres">${bpHtml()}</div>`;
}
(()=>{let tm;
  document.addEventListener('input',e=>{if(e.target.id!=='bpq')return;UI.bpq=e.target.value;clearTimeout(tm);tm=setTimeout(()=>{const r=document.querySelector('#bpres');if(r)r.innerHTML=bpHtml()},250)});
  document.addEventListener('change',e=>{if(e.target.id!=='bpp')return;UI.bpp=e.target.value;const r=document.querySelector('#bpres');if(r)r.innerHTML=bpHtml()});
  document.addEventListener('click',e=>{
    const t=e.target.closest('[data-bpq]');if(t){UI.bpq=t.dataset.bpq;const i=document.querySelector('#bpq');if(i)i.value=UI.bpq;document.querySelector('#bpres').innerHTML=bpHtml();return}
    if(e.target.id==='bpcsv'){const D=bpDatos();if(!D||!D.rs.length)return;csv('compras-producto.csv',[['Fecha','Factura','Cliente','Producto','Cantidad','Valor neto','Vendedor','Punto'],...[...D.rs].sort((a,b)=>b.f-a.f).map(r=>[fLarga(r.f),r.doc,r.t,r.d,r.q,Math.round(r.n),r.v,r.p])])}});
})();

/* ========== enlazar clientes: varios nombres o NIT que son el mismo cliente ========== */
let ENL=null,enlCarg=false,enlErr='',LMAP=new Map(),TERC=null,TKEY='',enMsg='';
const enlGuardados=()=>store.get('enlaces',[]);
function aplicarEnl(l){ENL=(l||[]).filter(g=>g&&Array.isArray(g.m)&&g.m.length>1);LMAP=new Map();ENL.forEach(g=>g.m.forEach(x=>LMAP.set(x.c,g)));clKey='';TERC=null}
function cargarEnl(){
  if(enlCarg||ENL!==null)return;enlCarg=true;
  const lee=(SERV()&&clave&&(!YO||YO.rol!=='asesor'))?pedir({accion:'enlaces'}).then(d=>{if(!Array.isArray(d.enlaces))throw new Error('El servicio aún no está actualizado');aplicarEnl(d.enlaces.map(f=>{try{return JSON.parse(f[1])}catch{return null}}));enlErr=''}):Promise.reject(new Error('Sin conexión con el servicio'));
  lee.catch(e=>{enlErr=e.message;aplicarEnl(enlGuardados())}).finally(()=>{enlCarg=false;try{if(M&&HS)render(true)}catch{}});
}
async function guardarEnl(nuevo,mensaje){
  const lista=nuevo.filter(g=>g.m.length>1);
  try{await enviarK({accion:'enlaces_guardar',enlaces:lista.map(g=>JSON.stringify(g))});enMsg=mensaje+' ✓ Guardado para todos.';enlErr='';store.set('enlaces',[])}
  catch(e){store.set('enlaces',lista);enMsg=mensaje+' Quedó guardado solo en este navegador ('+e.message+').';enlErr=e.message}
  aplicarEnl(lista);render(true);
}
function terceros(){
  const key=M.corte+'|'+HS.rows.length+'|'+M.rows.length;if(TERC&&TKEY===key)return TERC;
  const g=new Map(),mes=ym(M.corte),add=(t,n,f)=>{if(!t||anon(t))return;const k=cid(t);let x=g.get(k);if(!x)g.set(k,x={c:k,n:t,tot:0,ult:0});x.tot+=n;if(n>0&&f>=x.ult){x.ult=f;x.n=t}};
  HS.rows.forEach(r=>{if(ym(r[1])<mes&&!M.subV.has(HS.V[r[0]]))add(HS.T[r[2]],r[5],r[1])});M.rows.forEach(r=>add(r.t,r.n,r.f));
  TKEY=key;return TERC=[...g.values()].filter(x=>x.tot>0).sort((a,b)=>b.tot-a.tot);
}
const ENS=()=>UI.en||(UI.en={q:'',sel:[],p:''});
const nomLimpio=t=>String(t).replace(/^\d{5,}\s*/,'');
const STOPW=new Set('sas ltda limitada cia compania colombia medellin antioquia comercializadora distribuciones inversiones grupo empresa servicios industrias sociedad comercial hermanos hijos and the para'.split(' '));
function sugerenciasEnl(){
  const m=new Map();
  terceros().forEach(t=>{new Set(sinAc(nomLimpio(t.n)).split(/[^a-z0-9]+/).filter(w=>w.length>=4&&!/^\d+$/.test(w)&&!STOPW.has(w))).forEach(w=>{if(!m.has(w))m.set(w,[]);m.get(w).push(t)})});
  return [...m].filter(([w,a])=>a.length>=2&&a.length<=5&&new Set(a.map(t=>(LMAP.get(t.c)||{id:t.c}).id||t.c)).size>1)
    .map(([w,a])=>({w,a,tot:sum(a,t=>t.tot)})).sort((x,y)=>y.tot-x.tot).slice(0,25);
}
function enRes(){
  const E=ENS(),w=sinAc(E.q).split(/\s+/).filter(Boolean);
  if(!w.length)return '<p class="nota">Escriba parte del nombre o el NIT de uno de los clientes.</p>';
  const ya=new Set(E.sel.map(x=>x.c)),r=terceros().filter(t=>!ya.has(t.c)&&w.every(x=>sinAc(t.n).includes(x))).slice(0,10);
  if(!r.length)return '<p class="nota">No encontré clientes con ese texto.</p>';
  return `<div class="sc"><table class="dl"><tr><th>Cliente</th><th>Comprado en el año</th><th>Última compra</th><th></th></tr>${r.map(t=>{const g=LMAP.get(t.c);return `<tr><td style="white-space:normal">${esc(t.n)}${g?` <small>(ya enlazado con ${esc(nomLimpio(g.n))})</small>`:''}</td><td>${short(t.tot)}</td><td>${fLarga(t.ult)}</td><td><button data-en="add" data-c="${esc(t.c)}">+ Agregar</button></td></tr>`}).join('')}</table></div>`;
}
function enSel(){
  const E=ENS();
  if(!E.sel.length)return '<p class="nota">Todavía no ha elegido ningún cliente.</p>';
  const p=E.sel.some(x=>x.c===E.p)?E.p:E.sel[0].c;
  return `<table class="dl"><tr><th>Cliente elegido</th><th>Nombre principal</th><th></th></tr>${E.sel.map(x=>`<tr><td style="white-space:normal">${esc(x.n)}</td><td><input type="radio" name="enp" data-en="princ" data-c="${esc(x.c)}" ${x.c===p?'checked':''}></td><td><button data-en="quita" data-c="${esc(x.c)}">✕</button></td></tr>`).join('')}</table>
  <p style="margin:8px 0 0"><button data-en="enlazar" ${E.sel.length<2?'disabled':''}>🔗 Enlazar ${E.sel.length>1?'estos '+E.sel.length+' clientes':'(elija al menos 2)'}</button> <button data-en="limpia">Vaciar</button></p>`;
}
function vEnlaces(){
  if(!HS)return sinHist;
  if(ENL===null){cargarEnl();return '<div class="card"><p>Cargando enlaces…</p></div>'}
  const E=ENS(),sug=sugerenciasEnl(),tp=new Map(terceros().map(t=>[t.c,t]));
  return `${enMsg?`<div class="card"><p>${esc(enMsg)}</p></div>`:''}${enlErr&&!ENL.length?`<div class="card warn"><p>Aviso: ${esc(enlErr)}. Los enlaces se guardarán solo en este navegador hasta que el servicio se actualice.</p></div>`:''}
  <div class="card"><h3>🔗 Enlazar clientes</h3><p class="lee">Use esto cuando una misma empresa le compra con distintos nombres: la empresa, su dueño, un empleado, otro NIT. Al enlazarlos, el tablero los suma como <b>un solo cliente</b> en Comportamiento de clientes (compras, frecuencia, último mes, estado) y en Buscar cliente. Las facturas no se modifican, solo cómo se agrupan.</p>
  <label><b>1. Busque el cliente</b></label> <input type="search" id="enq" placeholder="Nombre o NIT (ej. durga)" value="${esc(E.q)}" autocomplete="off" style="min-width:260px"><div id="enres">${enRes()}</div>
  <p style="margin:12px 0 4px"><b>2. Elegidos</b> <small>(marque cuál nombre quiere que se vea)</small></p><div id="ensel">${enSel()}</div></div>
  <div class="card"><h3>Clientes ya enlazados <small>(${ENL.length})</small></h3>${ENL.length?ENL.map(g=>`<div class="card" style="margin:8px 0"><h3>${esc(nomLimpio(g.n))} <small>${g.m.length} nombres</small> <button data-en="desenlaza" data-id="${esc(g.id)}">Desenlazar todo</button> <button data-en="edita" data-id="${esc(g.id)}">Agregar más</button></h3>
  <table class="dl"><tr><th>Nombre en la factura</th><th>Comprado en el año</th><th>Última compra</th><th></th></tr>${g.m.map(x=>{const t=tp.get(x.c);return `<tr><td style="white-space:normal">${esc(x.n)}${x.c===g.c?' <b>★</b>':''}</td><td>${t?short(t.tot):'—'}</td><td>${t?fLarga(t.ult):'—'}</td><td><button data-en="sacar" data-id="${esc(g.id)}" data-c="${esc(x.c)}">Quitar</button></td></tr>`}).join('')}</table></div>`).join(''):'<p class="nota">Aún no hay clientes enlazados.</p>'}</div>
  ${sug.length?`<div class="card"><h3>Posibles mismos clientes <small>(nombres que comparten una palabra · revise antes de enlazar)</small></h3><div class="sc"><table class="dl"><tr><th>Palabra</th><th>Clientes</th><th></th></tr>${sug.map(s=>`<tr><td>${esc(s.w)}</td><td style="white-space:normal">${s.a.map(t=>esc(nomLimpio(t.n))+' <small>('+short(t.tot)+')</small>').join(' · ')}</td><td><button data-en="sug" data-w="${esc(s.w)}">Revisar</button></td></tr>`).join('')}</table></div></div>`:''}`;
}
function enlInfo(c){
  const g=LMAP.get(c.k);if(!g)return '';
  return `<p>🔗 <b>Cliente enlazado</b>: reúne ${g.m.length} nombres: ${g.m.map(x=>esc(nomLimpio(x.n))).join(' · ')}.</p>`;
}
document.addEventListener('input',e=>{if(e.target.id!=='enq')return;ENS().q=e.target.value;const r=$('#enres');if(r)r.innerHTML=enRes()});
document.addEventListener('click',async e=>{
  const t=e.target.closest('[data-en]');if(!t)return;const a=t.dataset.en,E=ENS(),c=t.dataset.c;
  const sel=()=>{const x=$('#ensel');if(x)x.innerHTML=enSel();const r=$('#enres');if(r)r.innerHTML=enRes()};
  const nom=k=>(terceros().find(x=>x.c===k)||{n:k}).n;
  if(a==='add'){if(!E.sel.some(x=>x.c===c)){const g=LMAP.get(c);(g?g.m:[{c,n:nom(c)}]).forEach(x=>{if(!E.sel.some(y=>y.c===x.c))E.sel.push({c:x.c,n:x.n})});if(g&&!E.p)E.p=g.c;if(!E.p)E.p=c}sel()}
  else if(a==='quita'){E.sel=E.sel.filter(x=>x.c!==c);sel()}
  else if(a==='princ'){E.p=c}
  else if(a==='limpia'){E.sel=[];E.p='';E.q='';enMsg='';render(true)}
  else if(a==='ficha'){const g=LMAP.get(c);E.sel=(g?g.m:[{c,n:nom(c)}]).map(x=>({c:x.c,n:x.n}));E.p=g?g.c:c;E.q='';enMsg='';UI.tab!=='enlaces'?(ir('enlaces'),UI.en=E):render(true);scrollTo(0,0)}
  else if(a==='edita'){const g=ENL.find(x=>x.id===t.dataset.id);if(g){E.sel=g.m.map(x=>({c:x.c,n:x.n}));E.p=g.c;E.q='';enMsg='';render(true);scrollTo(0,0)}}
  else if(a==='sug'){const s=sugerenciasEnl().find(x=>x.w===t.dataset.w);if(s){E.sel=s.a.map(x=>({c:x.c,n:x.n}));E.p=s.a[0].c;E.q='';enMsg='';render(true);scrollTo(0,0)}}
  else if(a==='enlazar'){
    if(E.sel.length<2)return;t.disabled=true;
    const p=E.sel.find(x=>x.c===E.p)||E.sel[0],ids=new Set(E.sel.map(x=>x.c)),otros=[],mem=new Map(E.sel.map(x=>[x.c,x.n]));
    ENL.forEach(g=>{if(g.m.some(x=>ids.has(x.c)))g.m.forEach(x=>{if(!mem.has(x.c))mem.set(x.c,x.n)});else otros.push(g)});
    const g={id:Math.random().toString(36).slice(2,10),c:p.c,n:p.n,m:[...mem].map(([c,n])=>({c,n}))};
    E.sel=[];E.p='';E.q='';await guardarEnl([...otros,g],'Se enlazaron '+g.m.length+' nombres como «'+nomLimpio(g.n)+'».')}
  else if(a==='desenlaza'){if(!confirm('¿Separar de nuevo estos nombres en clientes distintos?'))return;await guardarEnl(ENL.filter(g=>g.id!==t.dataset.id),'Se desenlazó el grupo.')}
  else if(a==='sacar'){const g=ENL.find(x=>x.id===t.dataset.id);if(!g)return;const m=g.m.filter(x=>x.c!==c),np=m.find(x=>x.c===g.c)||m[0];
    await guardarEnl(ENL.map(x=>x.id===g.id?{...g,m,c:np?np.c:g.c,n:np?np.n:g.n}:x),'Se quitó el nombre del enlace.')}
});


/* ========== comparativo anual (varios años del histórico) ========== */
const DSEM=['Dom','Lun','Mar','Mié','Jue','Vie','Sáb'],MESX=['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];
let _AN=null;
const nf=n=>Math.round(n||0).toLocaleString('es-CO');
const vr=(a,b)=>b>0?a/b-1:null;
const cdia=(()=>{const m=new Map();return s=>{let r=m.get(s);if(!r){const d=new Date(Math.round((s-25569)*864e5));r={y:d.getUTCFullYear(),mo:d.getUTCMonth(),dd:d.getUTCDate(),wd:d.getUTCDay()};m.set(s,r)}return r}})();
function anData(){
  const own=duenos(),key=[HS.rows.length,M.corte,M.rows.length,LMAP.size,UI.ar||'',UI.as||''].join('|');
  if(_AN&&_AN.key===key)return _AN;
  const cd=cdia(M.corte),recs=[];
  for(const r of todas(true)){const o=own.get(r.v);if(UI.ar&&o?.a!==UI.ar)continue;if(UI.as&&o?.k!==UI.as)continue;
    const c=cdia(r.f);recs.push({y:c.y,mo:c.mo,dd:c.dd,wd:c.wd,f:r.f,v:r.v,a:o?.a||'(sin área actual)',t:r.t,q:r.q||0,n:r.n||0,doc:r.doc||'',cod:String(r.d||'').trim().split(/\s+/)[0]||'?',d:String(r.d||'')})}
  const ys=[...new Set(recs.map(r=>r.y))].sort();
  return _AN={key,recs,ys,cm:cd.mo,cd:cd.dd,ya:cd.y};
}
function anAgg(D,S){
  const out={};
  for(const y of D.ys)out[y]={n:0,q:0,docs:new Set(),cli:new Map(),area:new Map(),ven:new Map(),pro:new Map(),mN:Array(12).fill(0),mQ:Array(12).fill(0),mD:Array.from({length:12},()=>new Set()),mC:Array.from({length:12},()=>new Set()),wd:Array(7).fill(0),wdD:Array.from({length:7},()=>new Set()),ter:[0,0,0],dias:new Map(),ult:new Map()};
  for(const r of D.recs){
    if(S.modo==='ytd'&&(r.mo>D.cm||(r.mo===D.cm&&r.dd>D.cd)))continue;
    const g=out[r.y],an=anon(r.t),k=an?null:cid(r.t);
    g.mN[r.mo]+=r.n;g.mQ[r.mo]+=r.q;if(r.doc)g.mD[r.mo].add(r.doc);if(k)g.mC[r.mo].add(k);
    if(S.mes>=0&&r.mo!==S.mes)continue;
    g.n+=r.n;g.q+=r.q;if(r.doc)g.docs.add(r.doc);
    g.area.set(r.a,(g.area.get(r.a)||0)+r.n);g.ven.set(r.v,(g.ven.get(r.v)||0)+r.n);
    g.wd[r.wd]+=r.n;g.wdD[r.wd].add(r.f);g.ter[r.dd<=10?0:r.dd<=20?1:2]+=r.n;g.dias.set(r.f,(g.dias.get(r.f)||0)+r.n);
    let p=g.pro.get(r.cod);if(!p)g.pro.set(r.cod,p={n:0,q:0,nom:r.d});p.n+=r.n;p.q+=r.q;
    if(k){let c=g.cli.get(k);if(!c)g.cli.set(k,c={t:r.t,n:0,f:0});c.n+=r.n;if(r.f>c.f)c.f=r.f}}
  return out;
}
const cmed=(g,med)=>med==='q'?g.mQ:med==='f'?g.mD.map(s=>s.size):med==='c'?g.mC.map(s=>s.size):g.mN;
const fmed=(v,med)=>med==='n'?short(v):nf(v);
const MEDN={n:'Venta ($)',q:'Unidades',f:'Facturas',c:'Clientes activos'};
function anBarras(ser,med,W=900,H=280){
  const L=64,B=26,top=Math.max(...ser.flatMap(s=>s.v),1)*1.1,gw=(W-L)/12,bw=Math.min(24,(gw-10)/ser.length);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${MEDN[med]} por mes">${[0,.5,1].map(t=>`<line x1="${L}" x2="${W}" y1="${H-B-t*(H-B-14)}" y2="${H-B-t*(H-B-14)}" class="gr"/><text x="${L-4}" y="${H-B-t*(H-B-14)+4}" text-anchor="end">${t?fmed(top*t/1.1,med):0}</text>`).join('')}${MES.map((m,i)=>`<text x="${L+i*gw+gw/2}" y="${H-8}" text-anchor="middle" data-anmes="${i}" style="cursor:pointer">${m}</text>`).join('')}${ser.map((s,j)=>s.v.map((v,i)=>{const h=v/top*(H-B-14),x=L+i*gw+(gw-bw*ser.length)/2+j*bw;return v>0?`<rect x="${x}" y="${H-B-h}" width="${bw-2}" height="${h}" rx="3" fill="${s.c}" data-anmes="${i}" data-tip="${s.n} · ${MESX[i]}|${med==='n'?money(v):nf(v)}"/>`:''}).join('')).join('')}</svg>`;
}
function anLineas(ser,med,W=900,H=260){
  const L=64,B=26,top=Math.max(...ser.flatMap(s=>s.v.filter(x=>x!=null)),1)*1.08,X=i=>L+(W-L-20)*i/11,Y=v=>H-B-v/top*(H-B-14);
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Acumulado por mes">${[0,.5,1].map(t=>`<line x1="${L}" x2="${W}" y1="${H-B-t*(H-B-14)}" y2="${H-B-t*(H-B-14)}" class="gr"/><text x="${L-4}" y="${H-B-t*(H-B-14)+4}" text-anchor="end">${t?fmed(top*t/1.08,med):0}</text>`).join('')}${MES.map((m,i)=>`<text x="${X(i)}" y="${H-8}" text-anchor="middle">${m}</text>`).join('')}${ser.map(s=>{const pts=s.v.map((v,i)=>v==null?null:[X(i),Y(v)]).filter(Boolean);return `<polyline fill="none" stroke="${s.c}" stroke-width="2.5" stroke-linejoin="round" points="${pts.map(p=>p.join(',')).join(' ')}"/>${s.v.map((v,i)=>v==null?'':`<circle cx="${X(i)}" cy="${Y(v)}" r="4.5" fill="${s.c}" stroke="#fff" stroke-width="2" data-tip="${s.n} · hasta ${MESX[i]}|${med==='n'?money(v):nf(v)}"/>`).join('')}`}).join('')}</svg>`;
}
const anMini=(v,max,c)=>`<span style="display:inline-block;width:110px;vertical-align:middle"><span style="display:block;height:8px;border-radius:4px;background:${c};width:${Math.max(2,Math.min(100,Math.abs(v)/Math.max(max,1)*100))}%"></span></span>`;
function anTabla(cab,filas,extra=''){return `<div class="sc"><table class="mx"><tr>${cab.map((h,i)=>`<th${i?'':' style="text-align:left"'}>${h}</th>`).join('')}</tr>${filas.length?filas.join(''):`<tr><td colspan="${cab.length}">Sin datos</td></tr>`}</table></div>${extra}`}
const anFila=c=>`<tr>${c.map((x,i)=>`<td${i?'':' style="text-align:left"'}>${x}</td>`).join('')}</tr>`;
function vAnios(){
  if(!HS)return sinHist;
  const S=UI.an=Object.assign({sec:'res',med:'n',modo:'ytd',mes:-1},UI.an||{});
  const hojas=(HS.hojas||[]).map(h=>`<span class="b ${h.n?'g':'y'}">${esc(h.name)}: ${h.n?nf(h.n)+' líneas':h.mal?'sin las columnas esperadas':h.rep?'repetida (ya estaba en otro archivo)':'vacía'}</span>`).join(' ');
  const cab=`<details class="cmp"><summary>Hojas leídas del histórico (${(HS.hojas||[]).length})</summary><p>${hojas||'—'}</p>${HS.fallo&&HS.fallo.length?`<p class="nota" style="color:#b3261e">No se pudo descargar: ${HS.fallo.map(esc).join(', ')}.</p>`:''}</details>`;
  const D=anData();
  if(D.ys.length<2)return fuente()+cab+`<div class="card warn"><p>Para comparar años se necesitan ventas de al menos dos años. Hoy solo hay datos de <b>${D.ys.join(', ')||'ningún año'}</b>. Revise que cada archivo «histórico» tenga un año distinto (las líneas repetidas entre archivos se descartan).</p></div>`;
  const ys=D.ys;if(S.B==null||!ys.includes(S.B))S.B=ys[ys.length-1];if(S.A!=null&&ys.includes(S.A)&&S.A>=S.B)S.B=ys.find(y=>y>S.A);if(S.A==null||!ys.includes(S.A))S.A=ys[Math.max(ys.indexOf(S.B)-1,0)];
  const {A,B}=S,AG=anAgg(D,S),a=AG[A],b=AG[B],col=y=>PAL[ys.indexOf(y)%PAL.length],cm=D.cm,cd=D.cd;
  const cut=S.modo==='ytd'?`del 01/01 al ${String(cd).padStart(2,'0')}/${String(cm+1).padStart(2,'0')}`:'año completo';
  const per=(S.mes>=0?MESX[S.mes]+' · ':'')+cut;
  const sel=(k,lab,opts)=>`<label>${lab}<select data-an="${k}">${opts.map(([v,t])=>`<option value="${v}" ${String(S[k])===String(v)?'selected':''}>${t}</option>`).join('')}</select></label>`;
  const ctl=`<div class="card anctl" style="display:flex;gap:12px;flex-wrap:wrap;align-items:end">${sel('A','Año base',ys.slice(0,-1).map(y=>[y,y]))}${sel('B','Comparar con',ys.filter(y=>y>S.A).map(y=>[y,y]))}${sel('modo','Período',[['ytd','Hasta la misma fecha ('+String(cd).padStart(2,'0')+'/'+String(cm+1).padStart(2,'0')+')'],['full','Año completo']])}${sel('mes','Mes',[[-1,'Todo el período'],...MESX.map((m,i)=>[i,m])])}${sel('med','Medida (gráficos)',Object.entries(MEDN))}</div>`;
  const SECS=[['res','🧭 Resumen'],['mes','📅 Meses y tendencia'],['are','🏢 Áreas y asesores'],['cli','👥 Clientes'],['pro','📦 Productos'],['rit','⏱ Ritmo de ventas'],['est','🌦 Estacionalidad']];
  const nav=`<div class="pills" style="margin:8px 0">${SECS.map(([k,t])=>`<button class="${S.sec===k?'on':''}" data-ansec="${k}">${t}</button>`).join('')}</div>`;
  const ctx={S,D,AG,A,B,a,b,col,per,ys};
  const body={res:anRes,mes:anMes,are:anAreas,cli:anCli,pro:anPro,rit:anRit,est:anEst}[S.sec](ctx);
  return fuente()+cab+ctl+nav+`<p class="nota">Período: <b>${per}</b> · comparando <b style="color:${col(A)}">${A}</b> contra <b style="color:${col(B)}">${B}</b>. Sigue los filtros de Área y Asesor de arriba. No incluye Subdistribución; el análisis por cliente excluye consumidor final.</p><div id="anbody">${body}</div>`;
}
function anRes({D,AG,A,B,a,b,col,per,ys,S}){
  const m=g=>({n:g.n,q:g.q,f:g.docs.size,c:g.cli.size,t:g.docs.size?g.n/g.docs.size:0,pc:g.cli.size?[...g.cli.values()].reduce((s,x)=>s+x.n,0)/g.cli.size:0}),ma=m(a),mb=m(b);
  const kp=(l,k,fm)=>{const v=vr(mb[k],ma[k]);return kpi(l,fm(mb[k]),`${A}: ${fm(ma[k])} · `+(v==null?'—':(v>=0?'▲ ':'▼ ')+pct(Math.abs(v))),v==null?'':v>=0?'g':'r')};
  const K=`<div class="kpis">${kp('Venta','n',short)}${kp('Unidades','q',nf)}${kp('Facturas','f',nf)}${kp('Clientes activos','c',nf)}${kp('Ticket por factura','t',short)}${kp('Venta por cliente','pc',short)}</div>`;
  const filas=[['Venta',y=>AG[y].n,short],['Unidades',y=>AG[y].q,nf],['Facturas',y=>AG[y].docs.size,nf],['Clientes activos',y=>AG[y].cli.size,nf],['Ticket por factura',y=>AG[y].docs.size?AG[y].n/AG[y].docs.size:0,short],['Venta por cliente',y=>AG[y].cli.size?[...AG[y].cli.values()].reduce((s,x)=>s+x.n,0)/AG[y].cli.size:0,short],['Días con venta',y=>AG[y].dias.size,nf],['Venta por día con venta',y=>AG[y].dias.size?AG[y].n/AG[y].dias.size:0,short]].map(([l,f,fm])=>anFila([l,...ys.map(y=>fm(f(y))),...ys.slice(1).map((y,i)=>flecha(vr(f(y),f(ys[i]))))]));
  const T=anTabla(['Indicador',...ys,...ys.slice(1).map((y,i)=>`${y} vs ${ys[i]}`)],filas);
  const cA=new Set(a.cli.keys()),cB=new Set(b.cli.keys()),ret=[...cB].filter(k=>cA.has(k)),nue=[...cB].filter(k=>!cA.has(k)),per_=[...cA].filter(k=>!cB.has(k));
  const antes=new Set();for(const y of ys)if(y<A)for(const k of AG[y].cli.keys())antes.add(k);
  const rea=nue.filter(k=>antes.has(k)),nuev=nue.filter(k=>!antes.has(k));
  const vB=k=>b.cli.get(k)?.n||0,vA=k=>a.cli.get(k)?.n||0;
  const cartera=`<div class="grid2"><div class="card"><h3>Movimiento de clientes ${A} → ${B}</h3>${anTabla(['Grupo','Clientes','Venta '+A,'Venta '+B],[anFila(['✅ Retenidos (compraron en ambos)',nf(ret.length),short(sum(ret,vA)),short(sum(ret,vB))]),anFila(['🆕 Nuevos (nunca antes)',nf(nuev.length),'—',short(sum(nuev,vB))]),anFila(['↩️ Reactivados (de años anteriores)',nf(rea.length),'—',short(sum(rea,vB))]),anFila(['⚠️ Perdidos (no compraron en '+B+')',nf(per_.length),short(sum(per_,vA)),'—'])],`<p class="nota">Retención de clientes: <b>${cA.size?pct(ret.length/cA.size):'—'}</b> · retención de venta: <b>${sum([...cA],vA)?pct(sum(ret,vA)/sum([...cA],vA)):'—'}</b> de lo que se vendía en ${A}.</p>`)}</div>
  <div class="card"><h3>Qué explica el cambio en la venta</h3>${(()=>{const d=b.n-a.n,cr=sum(ret,k=>vB(k)-vA(k)),cn=sum(nue,vB),cp=-sum(per_,vA);const mx=Math.max(Math.abs(cr),Math.abs(cn),Math.abs(cp),1);return anTabla(['Efecto','Valor',''],[anFila(['Clientes que siguen (más / menos compra)',(cr>=0?'+':'')+short(cr),anMini(cr,mx,cr>=0?'#1baf7a':'#d03b3b')]),anFila(['Clientes nuevos y reactivados','+'+short(cn),anMini(cn,mx,'#1baf7a')]),anFila(['Clientes perdidos','−'+short(-cp),anMini(cp,mx,'#d03b3b')]),anFila(['<b>Cambio total</b> (incluye consumidor final)',`<b>${d>=0?'+':'−'}${short(Math.abs(d))}</b>`,''])],`<p class="nota">El consumidor final no entra en los efectos por cliente, por eso la suma puede diferir del cambio total.</p>`)})()}</div></div>`;
  /* hallazgos */
  const H=[],mA=a.mN,mB=b.mN,lim=S.modo==='ytd'?D.cm:11;
  const ch=[];for(let i=0;i<=lim;i++)if(mA[i]>0&&mB[i]>0&&!(B===D.ya&&i===D.cm&&S.modo==='full'))ch.push([i,mB[i]/mA[i]-1]);
  if(S.mes<0&&ch.length>1){ch.sort((x,y)=>y[1]-x[1]);H.push(`📈 Mejor mes: <b>${MESX[ch[0][0]]}</b> (${(ch[0][1]>=0?'+':'')+pct(ch[0][1])} frente a ${A}). Mes más flojo: <b>${MESX[ch[ch.length-1][0]]}</b> (${(ch[ch.length-1][1]>=0?'+':'')+pct(ch[ch.length-1][1])}).`)}
  const ar=[...new Set([...a.area.keys(),...b.area.keys()])].map(k=>({k,d:(b.area.get(k)||0)-(a.area.get(k)||0),a:a.area.get(k)||0})).sort((x,y)=>y.d-x.d);
  if(ar.length>1){H.push(`🏢 Área que más aportó al cambio: <b>${esc(ar[0].k)}</b> (${ar[0].d>=0?'+':'−'}${short(Math.abs(ar[0].d))}). La que más cayó o menos creció: <b>${esc(ar[ar.length-1].k)}</b> (${ar[ar.length-1].d>=0?'+':'−'}${short(Math.abs(ar[ar.length-1].d))}).`)}
  const top=(g,n)=>{const v=[...g.cli.values()].map(x=>x.n).sort((x,y)=>y-x),t=v.reduce((s,x)=>s+x,0);return t?v.slice(0,n).reduce((s,x)=>s+x,0)/t:0};
  H.push(`🎯 Concentración: los 10 mayores clientes pesaban <b>${pct(top(a,10))}</b> de la venta en ${A} y <b>${pct(top(b,10))}</b> en ${B}${top(b,10)>top(a,10)?' (más dependencia de pocos clientes)':' (menos dependencia)'}.`);
  H.push(`👥 ${nf(nuev.length)} clientes nuevos aportaron ${short(sum(nuev,vB))} en ${B}; se perdieron ${nf(per_.length)} clientes que vendían ${short(sum(per_,vA))} en ${A}.`);
  const tk=vr(mb.t,ma.t),cl=vr(mb.c,ma.c);if(tk!=null&&cl!=null)H.push(`🧾 La venta cambió por dos vías: clientes activos <b>${cl>=0?'+':''}${pct(cl)}</b> y ticket por factura <b>${tk>=0?'+':''}${pct(tk)}</b>.`);
  const pr=[...new Set([...a.pro.keys(),...b.pro.keys()])].map(k=>({k,d:(b.pro.get(k)?.n||0)-(a.pro.get(k)?.n||0),nom:(b.pro.get(k)||a.pro.get(k)).nom})).sort((x,y)=>y.d-x.d);
  if(pr.length)H.push(`📦 Producto que más sumó: <b>${esc(nomP(pr[0].nom))}</b> (+${short(pr[0].d)}). El que más restó: <b>${esc(nomP(pr[pr.length-1].nom))}</b> (−${short(Math.abs(pr[pr.length-1].d))}).`);
  return K+`<div class="card"><h3>Hallazgos automáticos</h3><ul class="hall">${H.map(h=>`<li>${h}</li>`).join('')}</ul></div><div class="card"><h3>Todos los años</h3>${T}</div>`+cartera;
}
const nomP=d=>String(d).replace(/^\S+\s*/,'').trim()||String(d);
function anMes({D,AG,A,B,col,ys,S}){
  const med=S.med,ser=ys.map(y=>({n:y,c:col(y),v:cmed(AG[y],med)}));
  const acum=ys.map(y=>{let t=0;const v=cmed(AG[y],med).map((x,i)=>{t+=x;return (S.modo==='ytd'&&y===D.ya&&i>D.cm)||(y===D.ya&&S.modo==='full'&&i>D.cm)?null:t});return {n:y,c:col(y),v}});
  const leg=ys.map(y=>`<span style="margin-right:12px"><i style="display:inline-block;width:12px;height:12px;border-radius:3px;background:${col(y)};vertical-align:-1px"></i> ${y}</span>`).join('');
  const meses=`<div class="pills" style="margin:6px 0"><button class="${S.mes<0?'on':''}" data-anmes="-1">Todo</button>${MES.map((m,i)=>`<button class="${S.mes===i?'on':''}" data-anmes="${i}">${m}</button>`).join('')}</div>`;
  const tot=y=>sum(cmed(AG[y],med),x=>x);
  const filas=MESX.map((m,i)=>{const v=y=>cmed(AG[y],med)[i];return anFila([m+(D.ya&&ys.includes(D.ya)&&i===D.cm?'*':''),...ys.map(y=>v(y)?fmedF(v(y),med):'—'),...ys.slice(1).map((y,j)=>v(y)&&v(ys[j])&&!(y===D.ya&&i===D.cm)?flecha(vr(v(y),v(ys[j]))):'—')])}).concat([anFila(['<b>Total</b>',...ys.map(y=>`<b>${fmedF(tot(y),med)}</b>`),...ys.slice(1).map((y,j)=>flecha(vr(tot(y),tot(ys[j]))))])]);
  return `<div class="card"><h3>${MEDN[med]} por mes</h3><p class="nota">${leg} · toque un mes para ver el detalle de ese mes en todas las vistas.</p>${meses}<div style="display:block;width:100%">${anBarras(ser,med)}</div></div>
  <div class="card"><h3>Acumulado del año · ${MEDN[med]}</h3><p class="nota">${leg}</p><div style="display:block;width:100%">${anLineas(acum,med)}</div></div>
  <div class="card"><h3>Tabla mes a mes</h3>${anTabla(['Mes',...ys,...ys.slice(1).map((y,j)=>`${y} vs ${ys[j]}`)],filas,`<p class="nota">*${MESX[D.cm]} ${D.ya} es parcial (hasta el ${String(D.cd).padStart(2,'0')}/${String(D.cm+1).padStart(2,'0')}); no se compara.</p>`)}</div>`;
}
const fmedF=(v,med)=>med==='n'?money(v):nf(v);
function anAreas({AG,A,B,a,b,col,S}){
  const mk=(ga,gb)=>[...new Set([...ga.keys(),...gb.keys()])].map(k=>({k,a:ga.get(k)||0,b:gb.get(k)||0})).map(o=>({...o,d:o.b-o.a,v:vr(o.b,o.a)}));
  const ar=mk(a.area,b.area).sort((x,y)=>y.b-x.b),tb=b.n||1,mx=Math.max(...ar.map(o=>Math.abs(o.d)),1);
  const TA=anTabla(['Área',A,B,'Cambio $','Cambio %','Aporte al cambio','Part. '+B],ar.map(o=>anFila([esc(o.k),money(o.a),money(o.b),(o.d>=0?'+':'−')+short(Math.abs(o.d)),flecha(o.v),anMini(o.d,mx,o.d>=0?'#1baf7a':'#d03b3b'),pct(o.b/tb)])));
  const own=duenos(),ve=mk(a.ven,b.ven).sort((x,y)=>y.b-x.b);
  const ordena=S.ord||'b';if(ordena==='d')ve.sort((x,y)=>y.d-x.d);else if(ordena==='dn')ve.sort((x,y)=>x.d-y.d);
  const TV=anTabla(['Asesor','Área actual',A,B,'Cambio $','Cambio %','Part. '+B],ve.slice(0,40).map(o=>anFila([esc(o.k),esc(own.get(o.k)?.a||'(ya no está / sin área)'),money(o.a),money(o.b),(o.d>=0?'+':'−')+short(Math.abs(o.d)),flecha(o.v),pct(o.b/tb)])));
  const ord=`<label>Ordenar asesores por <select data-an="ord">${[['b','Venta '+B],['d','Mayor crecimiento $'],['dn','Mayor caída $']].map(([v,t])=>`<option value="${v}" ${ordena===v?'selected':''}>${t}</option>`).join('')}</select></label>`;
  return `<div class="card"><h3>Por área</h3>${TA}<p class="nota">El área se toma del vendedor actual; los que ya no venden este mes aparecen en «sin área actual».</p></div><div class="card"><h3>Por asesor (los 40 mayores)</h3>${ord}${TV}</div>`;
}
function anCli({D,AG,A,B,a,b,col,ys,S}){
  const tB=sum([...b.cli.values()],x=>x.n)||1,tA=sum([...a.cli.values()],x=>x.n)||1;
  const pareto=g=>{const v=[...g.cli.values()].map(x=>x.n).sort((x,y)=>y-x),t=v.reduce((s,x)=>s+x,0)||1,c=n=>pct(v.slice(0,n).reduce((s,x)=>s+x,0)/t);return [c(10),c(50),c(100),nf(v.length)]};
  const PA=pareto(a),PB=pareto(b);
  const bandas=[['Más de $50 M',5e7,1e12],['$10 M a $50 M',1e7,5e7],['$1 M a $10 M',1e6,1e7],['Menos de $1 M',-1e12,1e6]];
  const TB=anTabla(['Tamaño del cliente (venta del período)','Clientes '+A,'Venta '+A,'Clientes '+B,'Venta '+B],bandas.map(([l,lo,hi])=>{const f=(g)=>{const x=[...g.cli.values()].filter(c=>c.n>=lo&&c.n<hi);return [nf(x.length),short(sum(x,c=>c.n))]};return anFila([l,...f(a),...f(b)])}));
  const m=[...new Set([...a.cli.keys(),...b.cli.keys()])].map(k=>({k,t:(b.cli.get(k)||a.cli.get(k)).t,a:a.cli.get(k)?.n||0,b:b.cli.get(k)?.n||0,fa:a.cli.get(k)?.f||0})).map(o=>({...o,d:o.b-o.a}));
  const L=(arr,f)=>anTabla(['Cliente',A,B,'Cambio'],arr.slice(0,15).map(o=>anFila([esc(nomLimpio(o.t)),money(o.a),money(o.b),f(o)])));
  const up=o=>`<span class="up">+${money(o.d)}</span>`,dn=o=>`<span class="down">−${money(Math.abs(o.d))}</span>`;
  const topB=[...m].sort((x,y)=>y.b-x.b);
  return `<div class="grid2"><div class="card"><h3>Concentración de la venta</h3>${anTabla(['Indicador',A,B],[anFila(['Clientes activos',PA[3],PB[3]]),anFila(['Peso de los 10 mayores',PA[0],PB[0]]),anFila(['Peso de los 50 mayores',PA[1],PB[1]]),anFila(['Peso de los 100 mayores',PA[2],PB[2]])])}</div><div class="card"><h3>Clientes por tamaño</h3>${TB}</div></div>
  <div class="card"><h3>Buscar un cliente en todos los años</h3><input id="ancli" placeholder="Nombre o NIT del cliente" style="width:100%;max-width:420px"><div id="ancres" style="margin-top:8px">${anBuscaCli('',D,S)}</div></div>
  <div class="card"><h3>15 mayores clientes en ${B}</h3>${L(topB,o=>o.a?flecha(vr(o.b,o.a)):'<span class="up">nuevo</span>')}</div>
  <div class="grid2"><div class="card"><h3>Los que más crecieron</h3>${L([...m].filter(o=>o.a&&o.b&&o.d>0).sort((x,y)=>y.d-x.d),up)}</div><div class="card"><h3>Los que más bajaron</h3>${L([...m].filter(o=>o.a&&o.b&&o.d<0).sort((x,y)=>x.d-y.d),dn)}</div></div>
  <div class="grid2"><div class="card"><h3>Nuevos en ${B}</h3>${L([...m].filter(o=>!o.a&&o.b).sort((x,y)=>y.b-x.b),up)}</div><div class="card"><h3>Compraron en ${A} y no en ${B}</h3>${anTabla(['Cliente',A,'Última compra en '+A],[...m].filter(o=>o.a&&!o.b).sort((x,y)=>y.a-x.a).slice(0,15).map(o=>anFila([esc(nomLimpio(o.t)),money(o.a),o.fa?dlabel(o.fa)+'/'+A:'—'])))}</div></div>`;
}
function anBuscaCli(q,D,S){
  q=q.trim().toLowerCase();if(q.length<3)return '<p class="nota">Escriba al menos 3 letras para ver su historia año por año.</p>';
  const m=new Map();for(const r of D.recs){if(anon(r.t)||!String(r.t).toLowerCase().includes(q))continue;const k=cid(r.t);let o=m.get(k);if(!o)m.set(k,o={t:r.t,y:{}});o.y[r.y]=(o.y[r.y]||0)+r.n}
  const arr=[...m.values()].sort((x,y)=>sum(Object.values(y.y),z=>z)-sum(Object.values(x.y),z=>z)).slice(0,20);
  return anTabla(['Cliente',...D.ys,'Total'],arr.map(o=>anFila([esc(nomLimpio(o.t)),...D.ys.map(y=>o.y[y]?money(o.y[y]):'—'),`<b>${money(sum(Object.values(o.y),z=>z))}</b>`])),'<p class="nota">Venta de año completo de cada año (no sigue el filtro de período).</p>');
}
function anPro({D,AG,A,B,a,b,col,ys}){
  const m=[...new Set([...a.pro.keys(),...b.pro.keys()])].map(k=>{const pa=a.pro.get(k),pb=b.pro.get(k);return {k,nom:(pb||pa).nom,a:pa?.n||0,b:pb?.n||0,qa:pa?.q||0,qb:pb?.q||0,d:(pb?.n||0)-(pa?.n||0)}});
  const L=(arr,f)=>anTabla(['Producto',A,B,'Unid. '+A,'Unid. '+B,'Cambio'],arr.slice(0,20).map(o=>anFila([`${esc(nomP(o.nom))} <small>${esc(o.k)}</small>`,money(o.a),money(o.b),nf(o.qa),nf(o.qb),f(o)])));
  const up=o=>`<span class="up">+${short(o.d)}</span>`,dn=o=>`<span class="down">−${short(Math.abs(o.d))}</span>`;
  const fam=new Map();for(const [g,y] of[[a,A],[b,B]])for(const [k,p] of g.pro){const f=(k[0]||'?').toUpperCase();let o=fam.get(f);if(!o)fam.set(f,o={a:0,b:0,n:0});o[y===A?'a':'b']+=p.n;o.n++}
  const FA=anTabla(['Familia (letra del código)',A,B,'Cambio %','Aporte'],[...fam.entries()].sort((x,y)=>y[1].b-x[1].b).slice(0,12).map(([k,o])=>anFila([k,money(o.a),money(o.b),flecha(vr(o.b,o.a)),(o.b-o.a>=0?'+':'−')+short(Math.abs(o.b-o.a))])));
  return `<div class="card"><h3>Buscar un producto en todos los años</h3><input id="anpro" placeholder="Código o nombre del producto" style="width:100%;max-width:420px"><div id="anpres" style="margin-top:8px">${anBuscaPro('',D)}</div></div>
  <div class="card"><h3>20 productos que más venden en ${B}</h3>${L([...m].sort((x,y)=>y.b-x.b),o=>o.a?flecha(vr(o.b,o.a)):'<span class="up">nuevo</span>')}</div>
  <div class="grid2"><div class="card"><h3>Los que más crecieron</h3>${L([...m].filter(o=>o.d>0).sort((x,y)=>y.d-x.d),up)}</div><div class="card"><h3>Los que más cayeron</h3>${L([...m].filter(o=>o.d<0).sort((x,y)=>x.d-y.d),dn)}</div></div>
  <div class="grid2"><div class="card"><h3>Productos nuevos en ${B}</h3>${L([...m].filter(o=>!o.a&&o.b).sort((x,y)=>y.b-x.b),up)}</div><div class="card"><h3>Vendían en ${A} y ya no en ${B}</h3>${L([...m].filter(o=>o.a&&!o.b).sort((x,y)=>y.a-x.a),dn)}</div></div>
  <div class="card"><h3>Por familia de producto</h3>${FA}<p class="nota">La familia se toma de la primera letra del código del producto (P, T…).</p></div>`;
}
function anBuscaPro(q,D){
  q=q.trim().toLowerCase();if(q.length<3)return '<p class="nota">Escriba al menos 3 letras para ver el producto año por año.</p>';
  const m=new Map();for(const r of D.recs){if(!(r.d.toLowerCase().includes(q)))continue;let o=m.get(r.cod);if(!o)m.set(r.cod,o={nom:r.d,y:{},q:{}});o.y[r.y]=(o.y[r.y]||0)+r.n;o.q[r.y]=(o.q[r.y]||0)+r.q}
  const arr=[...m.entries()].sort((x,y)=>sum(Object.values(y[1].y),z=>z)-sum(Object.values(x[1].y),z=>z)).slice(0,20);
  return anTabla(['Producto',...D.ys.map(y=>y+' $'),...D.ys.map(y=>y+' unid.')],arr.map(([k,o])=>anFila([`${esc(nomP(o.nom))} <small>${esc(k)}</small>`,...D.ys.map(y=>o.y[y]?money(o.y[y]):'—'),...D.ys.map(y=>o.q[y]?nf(o.q[y]):'—')])),'<p class="nota">Año completo de cada año.</p>');
}
function anRit({D,AG,A,B,col,ys,S}){
  const leg=ys.map(y=>`<span style="margin-right:12px"><i style="display:inline-block;width:12px;height:12px;border-radius:3px;background:${col(y)};vertical-align:-1px"></i> ${y}</span>`).join('');
  const prom=(g,i)=>g.wdD[i].size?g.wd[i]/g.wdD[i].size:0;
  const W=900,H=240,L=64,B_=26,top=Math.max(...ys.flatMap(y=>DSEM.map((_,i)=>prom(AG[y],i))),1)*1.1,gw=(W-L)/7,bw=Math.min(34,(gw-14)/ys.length);
  const svg=`<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Venta promedio por día de la semana">${[0,.5,1].map(t=>`<line x1="${L}" x2="${W}" y1="${H-B_-t*(H-B_-14)}" y2="${H-B_-t*(H-B_-14)}" class="gr"/><text x="${L-4}" y="${H-B_-t*(H-B_-14)+4}" text-anchor="end">${t?short(top*t/1.1):0}</text>`).join('')}${DSEM.map((d,i)=>`<text x="${L+i*gw+gw/2}" y="${H-8}" text-anchor="middle">${d}</text>`).join('')}${ys.map((y,j)=>DSEM.map((_,i)=>{const v=prom(AG[y],i),h=v/top*(H-B_-14);return v>0?`<rect x="${L+i*gw+(gw-bw*ys.length)/2+j*bw}" y="${H-B_-h}" width="${bw-2}" height="${h}" rx="3" fill="${col(y)}" data-tip="${y} · ${DSEM[i]}|Promedio por día: ${money(v)}|${AG[y].wdD[i].size} días con venta"/>`:''}).join('')).join('')}</svg>`;
  const TS=anTabla(['Indicador',...ys],[anFila(['Días con venta',...ys.map(y=>nf(AG[y].dias.size))]),anFila(['Venta promedio por día con venta',...ys.map(y=>short(AG[y].dias.size?AG[y].n/AG[y].dias.size:0))]),anFila(['Mejor día',...ys.map(y=>{const e=[...AG[y].dias.entries()].sort((p,q)=>q[1]-p[1])[0];return e?`${dlabel(e[0])} · ${short(e[1])}`:'—'})]),anFila(['Días de 1 al 10 del mes',...ys.map(y=>pct(AG[y].ter[0]/(AG[y].n||1)))]),anFila(['Días de 11 al 20',...ys.map(y=>pct(AG[y].ter[1]/(AG[y].n||1)))]),anFila(['Días de 21 al fin de mes',...ys.map(y=>pct(AG[y].ter[2]/(AG[y].n||1)))])]);
  const TD=anTabla(['Día de la semana',...ys.map(y=>y+' · promedio'),'Cambio '+B+' vs '+A],DSEM.map((d,i)=>anFila([d,...ys.map(y=>prom(AG[y],i)?short(prom(AG[y],i)):'—'),flecha(vr(prom(AG[B],i),prom(AG[A],i)))])));
  return `<div class="card"><h3>Venta promedio por día de la semana</h3><p class="nota">${leg}</p><div style="display:block;width:100%">${svg}</div>${TD}</div><div class="card"><h3>Ritmo del período</h3>${TS}<p class="nota">El promedio divide la venta entre los días en que hubo ventas, así no se afecta por festivos o domingos.</p></div>`;
}
function anEst({D,AG,A,B,col,ys,S}){
  const compl=ys.filter(y=>y<D.ya),base=compl.length?compl:ys;
  const idx=Array(12).fill(0),med=S.med==='n'?'n':S.med;
  const sh=y=>{const v=cmed(AG[y],med),t=v.reduce((s,x)=>s+x,0)/12||1;return v.map(x=>x/t)};
  base.forEach(y=>{const s=sh(y);s.forEach((x,i)=>idx[i]+=x/base.length)});
  const color=v=>{if(!v)return '#f1f3f2';const t=Math.max(-1,Math.min(1,v-1));return t>=0?`rgba(27,175,122,${.15+t*.7})`:`rgba(208,59,59,${.15+(-t)*.7})`};
  const H=anTabla(['Año',...MES],ys.map(y=>{const v=cmed(AG[y],med),t=v.reduce((s,x)=>s+x,0)/12||1,parcial=y===D.ya&&S.modo==='ytd';return `<tr><td style="text-align:left"><b>${y}</b>${parcial?' *':''}</td>${v.map((x,i)=>`<td style="background:${parcial&&i>D.cm?'#f1f3f2':color(x/t)};text-align:center" title="${MESX[i]} ${y}: ${fmedF(x,med)}">${x&&!(parcial&&i>D.cm)?(x/t*100).toFixed(0):'—'}</td>`).join('')}</tr>`}),`<p class="nota">100 = el promedio mensual de ese año. Verde: mes por encima del promedio; rojo: por debajo. *El año en curso es parcial: su promedio se calcula con los meses que van.</p>`);
  const ord=idx.map((v,i)=>({i,v})).sort((x,y)=>y.v-x.v);
  const IX=anTabla(['Mes','Índice estacional','',''],idx.map((v,i)=>anFila([MESX[i],(v*100).toFixed(0),anMini(v,1.4,v>=1?'#1baf7a':'#d03b3b'),v>=1.1?'🔥 mes fuerte':v<=.9?'🧊 mes flojo':'normal'])),`<p class="nota">Promedio de ${base.map(y=>y).join(', ')} (${compl.length?'años completos':'incluye el año en curso'}). Útil para fijar metas y planear inventario.</p>`);
  return `<div class="card"><h3>Mapa de calor de meses · ${MEDN[med]}</h3>${H}</div><div class="grid2"><div class="card"><h3>Índice estacional</h3>${IX}</div><div class="card"><h3>Meses más fuertes y más flojos</h3>${anTabla(['Posición','Mes','Índice'],[...ord.slice(0,3).map((o,k)=>anFila(['🔝 '+(k+1),MESX[o.i],(o.v*100).toFixed(0)])),...ord.slice(-3).reverse().map((o,k)=>anFila(['🔻 '+(k+1),MESX[o.i],(o.v*100).toFixed(0)]))])}</div></div>`;
}
document.addEventListener('change',e=>{const k=e.target.dataset?.an;if(!k)return;const v=e.target.value;UI.an=UI.an||{};UI.an[k]=['A','B','mes'].includes(k)?+v:v;if(k==='B'&&UI.an.A>=UI.an.B)UI.an.A=null;render(true)});
document.addEventListener('click',e=>{const s=e.target.closest('[data-ansec]');if(s){UI.an=UI.an||{};UI.an.sec=s.dataset.ansec;render(true);return}const m=e.target.closest('[data-anmes]');if(m){UI.an=UI.an||{};UI.an.mes=+m.dataset.anmes;if(UI.tab==='anios')render(true)}});
document.addEventListener('input',e=>{if(e.target.id==='ancli'){const r=$('#ancres');if(r)r.innerHTML=anBuscaCli(e.target.value,anData(),UI.an)}if(e.target.id==='anpro'){const r=$('#anpres');if(r)r.innerHTML=anBuscaPro(e.target.value,anData())}});

/* ========== top clientes: del mejor al peor, con la escala de tiempo móvil ========== */
function topDatos(){
  const A=enAlcance(),n=nmes(),e=Math.min(UI.te==null?n-1:UI.te,n-1),ts=Math.min(UI.ts==null?Math.max(e-2,0):UI.ts,e),w=0;
  const val=(c,a,b)=>{let s=0;for(let i=Math.max(a,0);i<=b&&i<n;i++)s+=c.mm[i].n;return s};
  const ini=k=>ts;
  const rank=k=>{const L=A.map(c=>({c,v:val(c,ini(k),k)})).filter(x=>x.v>0).sort((a,b)=>b.v-a.v||b.c.total-a.c.total);const m=new Map();L.forEach((x,i)=>m.set(x.c.k,{p:i+1,v:x.v}));return {L,m}};
  return {A,n,e,ts,w,rank,ini,val};
}
let TSL='';
function vTop(solo){
  if(!HS)return sinHist;
  const D=topDatos(),{n,e,ts,w}=D,cur=D.rank(e),prev=e>0?D.rank(e-1):{L:[],m:new Map()},tot=sum(cur.L,x=>x.v),a0=D.ini(e);
  let ac0=0;cur.L.forEach((x,i)=>{x.p=i+1;ac0+=x.v;x.ac=ac0});
  const nomT=c=>nomLimpio(c.t),q=(UI.tq||'').toLowerCase().split(/\s+/).filter(Boolean);
  const rows=cur.L.filter(x=>q.every(t=>(x.c.t+' '+(x.c.al||'')).toLowerCase().includes(t)));
  const PP=50,pags=Math.max(Math.ceil(rows.length/PP),1),pg=Math.min(UI.tp||0,pags-1);
  const mf=k=>MES[k]+(k===n-1?'*':''),perT=(k)=>ts===k?mf(k):mf(ts)+' a '+mf(k);
  const camb=(id,p)=>{const o=prev.m.get(id);if(!o)return e<=ts?'—':'<span class="up">★ nuevo</span>';const d=o.p-p;return d>0?`<span class="up">▲ ${d}</span>`:d<0?`<span class="down">▼ ${-d}</span>`:'<span class="mut">＝</span>'};
  const tabla=`<div class="sc"><table class="mx"><tr><th>Puesto</th><th style="text-align:left">Cambio</th><th style="text-align:left">Cliente</th><th>Comprado (${perT(e)})</th><th>% del total</th><th>% acumulado</th><th>Antes (${e>ts?perT(e-1):'—'})</th><th>Variación</th><th>Estado</th><th>Lo atendió</th></tr>
  ${rows.slice(pg*PP,pg*PP+PP).map(x=>{const o=prev.m.get(x.c.k),var_=o&&o.v>0?x.v/o.v-1:null;return `<tr><td><b>${x.p}</b></td><td style="text-align:left;white-space:nowrap">${camb(x.c.k,x.p)}${o&&o.p!==x.p?` <small class="mut">(era ${o.p})</small>`:''}</td><td style="text-align:left"><a href="#" data-cli="${esc(x.c.k)}">${esc(nomT(x.c))}</a>${x.c.al?' 🔗':''}</td><td>${money(x.v)}</td><td>${tot?pct(x.v/tot):'—'}</td><td>${tot?pct(x.ac/tot):'—'}</td><td>${o?money(o.v):'—'}</td><td>${flecha(var_)}</td><td>${cbadge(x.c.est)}</td><td>${esc(x.c.v||'')}</td></tr>`}).join('')}</table></div>
  <div class="pag"><button data-tpg="${pg-1}" ${pg?'':'disabled'}>‹ Anterior</button><span>Página ${pg+1} de ${pags} · ${rows.length.toLocaleString('es-CO')} clientes · ${money(tot)} en el período</span><button data-tpg="${pg+1}" ${pg<pags-1?'':'disabled'}>Siguiente ›</button></div>`;
  /* gráfico de puestos de los 10 mejores a lo largo del tiempo */
  const top10=cur.L.slice(0,10),k0=Math.max(ts,e-11),ks=[];for(let k=k0;k<=e;k++)ks.push(k);
  const rk=new Map(ks.map(k=>[k,k===e?cur:D.rank(k)])),MAXP=15,W=900,H=320,L=34,R=230,B=26,X=i=>L+i*(W-L-R)/Math.max(ks.length-1,1),Y=p=>14+(Math.min(p,MAXP+1)-1)*(H-B-20)/MAXP;
  const bump=ks.length<2?'<p class="nota">Mueva la escala hasta un mes posterior a enero para ver cómo cambian los puestos.</p>':`<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Puesto de los 10 mejores clientes mes a mes">
  ${[1,5,10,15].map(p=>`<line x1="${L}" x2="${W-R}" y1="${Y(p)}" y2="${Y(p)}" class="gr"/><text x="${L-8}" y="${Y(p)+4}" text-anchor="end">${p}</text>`).join('')}
  ${ks.map((k,i)=>`<text x="${X(i)}" y="${H-6}" text-anchor="middle">${mf(k)}</text>`).join('')}
  ${top10.map((x,j)=>{const col=PAL[j%PAL.length],pts=ks.map((k,i)=>{const o=rk.get(k).m.get(x.c.k);return {i,k,p:o?o.p:null,v:o?o.v:0}});
    const path=pts.map((s,i)=>s.p==null?'':(i&&pts[i-1].p!=null?'L':'M')+X(s.i).toFixed(1)+' '+Y(s.p).toFixed(1)).join('');
    return `<path d="${path}" fill="none" stroke="${col}" stroke-width="2.5"/>${pts.filter(s=>s.p!=null).map(s=>`<circle cx="${X(s.i)}" cy="${Y(s.p)}" r="${s.p>MAXP?3:4.5}" fill="${s.p>MAXP?'#fff':col}" stroke="${col}" stroke-width="2" data-tip="${esc(nomLimpio(x.c.t))}|${perT(s.k)}: puesto ${s.p}|${money(s.v)}"/>`).join('')}<text x="${W-R+10}" y="${Y(pts.at(-1).p||MAXP+1)+4}" fill="currentColor">${x.p}. ${esc(corto(x.c.t,28))}</text>`}).join('')}</svg>`;
  const subes=cur.L.filter(x=>{const o=prev.m.get(x.c.k);return o&&o.p>x.p&&x.p<=50}).sort((a,b)=>(prev.m.get(b.c.k).p-b.p)-(prev.m.get(a.c.k).p-a.p)).slice(0,3),bajas=cur.L.filter(x=>{const o=prev.m.get(x.c.k);return o&&o.p<x.p&&o.p<=50}).sort((a,b)=>(b.p-prev.m.get(b.c.k).p)-(a.p-prev.m.get(a.c.k).p)).slice(0,3),nuevos=cur.L.filter(x=>!prev.m.has(x.c.k)).length;
  const lee=`<p class="lee">En <b>${perT(e)}</b> compraron ${cur.L.length.toLocaleString('es-CO')} clientes por ${money(tot)}. Los 10 primeros reúnen el <b>${tot?pct(sum(top10,x=>x.v)/tot):'—'}</b> del valor.${e>0?` Entre los 50 primeros, frente al período anterior: ${subes.length?'suben más '+subes.map(x=>`<b>${esc(corto(x.c.t,24))}</b> (+${prev.m.get(x.c.k).p-x.p})`).join(', ')+'; ':''}${bajas.length?'bajan más '+bajas.map(x=>`<b>${esc(corto(x.c.t,24))}</b> (−${x.p-prev.m.get(x.c.k).p})`).join(', ')+'; ':''}${nuevos} cliente(s) vuelven a aparecer o son nuevos.`:''}</p>`;
  const pill=(k,t)=>`<button class="${(k?e-ts+1===k:ts===0)?'on':''}" data-tw="${k}">${t}</button>`;
  TSL=perT(e);
  const cuerpo=`<div class="card">${lee}</div><div class="card"><h3>Puesto de los 10 mejores, mes a mes <small>(puesto 1 arriba · toque un punto)</small></h3>${bump}</div>
  <div class="card"><h3>Todos los clientes, del mejor al peor</h3><input type="search" id="tq" placeholder="Buscar en el ranking (nombre o NIT)" value="${esc(UI.tq||'')}" autocomplete="off" style="margin-bottom:8px">${tabla}</div>`;
  if(solo)return cuerpo;
  return `<div class="card"><div class="pills" style="margin-bottom:8px"><b style="margin-right:6px">Atajos:</b><span class="seg">${pill(1,'Un mes')}${pill(3,'Trimestre móvil')}${pill(6,'Semestre móvil')}${pill(0,'Acumulado desde enero')}</span></div>
  <div class="grow tl" style="max-width:640px"><div>Línea de tiempo · <b id="tsl">${perT(e)}</b></div><div class="dual" id="tdual" style="--a:${ts/Math.max(n-1,1)*100}%;--b:${e/Math.max(n-1,1)*100}%"><input type="range" id="tsd" min="0" max="${n-1}" value="${ts}" aria-label="Mes de partida"><input type="range" id="tse" min="0" max="${n-1}" value="${e}" aria-label="Mes final"></div><small class="tlh">Mueva la bolita izquierda para el mes de partida y la derecha para el mes final.</small></div>
  <p class="nota" style="margin:8px 0 0">Elija el mes de partida y el mes final. «Cambio» compara contra el mismo período terminando un mes antes. ${MES[n-1]}* es parcial (hasta el ${dlabel(M.corte)}). Los clientes enlazados cuentan como uno solo (🔗). Sigue los filtros de área y vendedor.</p></div>
  <div id="topres">${cuerpo}</div>`;
}
(()=>{let tm;
  document.addEventListener('input',e=>{
    if(e.target.id==='tse'||e.target.id==='tsd'){const a=$('#tsd'),b=$('#tse'),nn=Math.max(+b.max,1);let s0=+a.value,e0=+b.value;if(e.target.id==='tsd'&&s0>e0)e0=s0;if(e.target.id==='tse'&&e0<s0)s0=e0;a.value=s0;b.value=e0;UI.ts=s0;UI.te=e0;UI.tp=0;const dd=$('#tdual');dd.style.setProperty('--a',s0/nn*100+'%');dd.style.setProperty('--b',e0/nn*100+'%');const r=$('#topres');if(r){r.innerHTML=vTop(1);$('#tsl').textContent=TSL}}
    else if(e.target.id==='tq'){UI.tq=e.target.value;UI.tp=0;clearTimeout(tm);tm=setTimeout(()=>{const r=$('#topres');if(r){r.innerHTML=vTop(1);const i=$('#tq');if(i){i.focus();i.setSelectionRange(i.value.length,i.value.length)}}},250)}});
  document.addEventListener('click',e=>{const t=e.target.closest('[data-tw],[data-tpg]');if(!t)return;
    if('tw' in t.dataset){const k=+t.dataset.tw,ee=Math.min(UI.te==null?nmes()-1:UI.te,nmes()-1);UI.ts=k?Math.max(ee-k+1,0):0;UI.tp=0}else UI.tp=+t.dataset.tpg;render(true)});
})();

/* ========== turnos en vivo de asesores externos ========== */
let TUR=null,turErr='',turCarg=false,turHab=null,turMapa=null,turCapa=null,turTimer=null;
async function cargarTurnos(){
  if(turCarg)return;turCarg=true;
  try{const d=await pedir({accion:'turnos'});if(!d.envivo)throw new Error('El servicio todavía no tiene los turnos activados (falta actualizar el Apps Script).');TUR={...d,t:Date.now()};turErr='';if(!turHab)turHab=new Set(d.habilitados)}
  catch(e){turErr=e.message}
  turCarg=false;if(UI.tab==='turnos'&&!document.activeElement.matches('#view input,#view select'))render(true);
}
const tHora=s=>s?String(s).slice(11,16):'—';
const tMin=(a,b)=>{const t=x=>new Date(String(x).replace(' ','T')+'-05:00').getTime();return Math.max(0,Math.round((t(b)-t(a))/6e4))};
const tDur=m=>m<60?m+' min':Math.floor(m/60)+' h '+(m%60)+' min';
/* horas trabajadas = tiempo en turno menos break y almuerzo, por asesor y día */
function resumenTurnos(){
  const por=new Map();
  [...TUR.eventos].sort((a,b)=>String(a[1]).localeCompare(String(b[1]))).forEach(r=>{
    const dia=String(r[1]).slice(0,10),k=r[2]+'|'+dia;let o=por.get(k);if(!o){o={a:r[2],dia,ini:null,fin:null,tr:0,br:0,al:0,ult:null,est:null};por.set(k,o)}
    const ev=r[3],h=r[1];
    if(o.est&&o.ult){const m=tMin(o.ult,h);if(o.est==='trabajo')o.tr+=m;else if(o.est==='break')o.br+=m;else if(o.est==='almuerzo')o.al+=m}
    if(ev==='inicio'){o.ini=o.ini||h;o.est='trabajo'}else if(ev==='reanudar')o.est='trabajo';else if(ev==='break')o.est='break';else if(ev==='almuerzo')o.est='almuerzo';else{o.fin=h;o.est=null}
    o.ult=h});
  por.forEach(o=>{if(o.est&&o.ult){const m=tMin(o.ult,TUR.ahora);if(o.est==='trabajo')o.tr+=m;else if(o.est==='break')o.br+=m;else o.al+=m}});
  return [...por.values()].sort((a,b)=>b.dia.localeCompare(a.dia)||a.a.localeCompare(b.a));
}
function vTurnos(){
  if(!clave&&!YO)return `<div class="card warn">Abra la plataforma con su enlace completo para ver los turnos.</div>`;
  if(!TUR||Date.now()-TUR.t>25000&&!turCarg)cargarTurnos();
  if(!TUR)return `<div class="card ${turErr?'warn':''}">${esc(turErr||'Cargando turnos…')} ${turErr?'<button data-tr>Reintentar</button>':''}</div>`;
  const E={'En turno':'🟢','Break':'⏸','Almuerzo':'🍽','Fuera de turno':'⚪'};
  const ahoraMs=new Date(TUR.ahora.replace(' ','T')+'-05:00').getTime();
  const hace=s=>{if(!s)return '—';const m=Math.round((ahoraMs-new Date(String(s).replace(' ','T')+'-05:00').getTime())/6e4);return m<1?'ahora':m<60?'hace '+m+' min':'hace '+Math.floor(m/60)+' h'};
  const vivo=[...TUR.envivo].sort((a,b)=>(b[1]==='En turno')-(a[1]==='En turno')||String(a[0]).localeCompare(b[0]));
  const en=vivo.filter(r=>r[1]==='En turno').length;
  const res=resumenTurnos(),hoy=TUR.ahora.slice(0,10);
  return `<div class="hero">${kpi('En turno',en,'Compartiendo ubicación ahora')}${kpi('En pausa',vivo.filter(r=>r[1]==='Break'||r[1]==='Almuerzo').length,'Break o almuerzo: sin ubicación')}${kpi('Con botón de turno',(TUR.habilitados||[]).length,'Asesores habilitados')}</div>
  <div class="card"><h3>🧭 Ubicación en vivo <small>(se actualiza sola cada 30 s · ${esc(tHora(TUR.ahora))})</small></h3>
  <div id="turmapa" style="height:380px;border-radius:12px;background:#e8eeec"></div>
  <p class="nota">La posición se recibe solo mientras el asesor está en turno con la página abierta. En break, almuerzo o fuera de turno el celular no la envía y el servicio la descarta. Si el celular se bloquea o cierra la página, el punto queda en la última posición y se ve “hace X min”.</p></div>
  <div class="card"><h3>Estado de los asesores</h3><div class="sc"><table><tr><th>Asesor</th><th>Estado</th><th>Turno desde</th><th>Última señal</th><th>Precisión</th><th>Mapa</th></tr>${vivo.length?vivo.map(r=>{const sin=r[1]==='En turno'&&r[5]&&(ahoraMs-new Date(String(r[5]).replace(' ','T')+'-05:00').getTime())>10*6e4;return `<tr><td><b>${esc(r[0])}</b></td><td>${E[r[1]]||''} ${esc(r[1])}${sin?' <small style="color:#b02a2a">⚠ sin señal</small>':''}</td><td>${r[1]==='Fuera de turno'?'—':esc(tHora(r[6]))}</td><td>${esc(hace(r[5]))}</td><td>${r[4]?'±'+esc(r[4])+' m':'—'}</td><td>${r[2]?`<a href="https://www.google.com/maps?q=${r[2]},${r[3]}" target="_blank" rel="noopener">Ver mapa</a>`:'—'}${r[1]!=='Fuera de turno'&&esGestor()?` <button data-tc="${esc(r[0])}" style="margin-left:6px;background:#b02a2a;color:#fff;border:0;border-radius:8px;padding:5px 10px">⏹ Cerrar turno</button>`:''}</td></tr>`}).join(''):'<tr><td colspan="6">Nadie ha iniciado turno todavía.</td></tr>'}</table></div></div>
  <div class="card"><h3>Horas por día <small>(últimos 7 días)</small></h3><div class="sc"><table><tr><th>Día</th><th>Asesor</th><th>Inicio</th><th>Fin</th><th>Trabajado</th><th>Break</th><th>Almuerzo</th></tr>${res.length?res.map(o=>`<tr><td>${esc(o.dia===hoy?'Hoy':o.dia)}</td><td>${esc(o.a)}</td><td>${esc(tHora(o.ini))}</td><td>${o.fin?esc(tHora(o.fin)):(o.dia===hoy?'<small>en curso</small>':'<small style="color:#b02a2a">sin cerrar</small>')}</td><td><b>${tDur(o.tr)}</b></td><td>${tDur(o.br)}</td><td>${tDur(o.al)}</td></tr>`).join(''):'<tr><td colspan="7">Sin turnos registrados.</td></tr>'}</table></div></div>
  ${esGestor()?turConfig():''}`;
}
function turConfig(){
  const own=duenos(),g=new Map();own.forEach((o,v)=>{if(!g.has(o.a))g.set(o.a,[]);g.get(o.a).push(v)});
  (TUR.habilitados||[]).forEach(h=>{if(![...own.keys()].some(v=>sinAc(v)===sinAc(h))){if(!g.has('Otros'))g.set('Otros',[]);g.get('Otros').push(h)}});
  const sel=turHab||new Set(),marc=v=>[...sel].some(x=>sinAc(x)===sinAc(v));
  const areas=[...g].sort((a,b)=>(/extern/i.test(b[0]))-(/extern/i.test(a[0]))||a[0].localeCompare(b[0]));
  return `<div class="card lect" style="--c:#0f6b52"><h3>Quién tiene el botón de turno</h3><p>Solo los asesores marcados ven el botón en su pantalla de visitas (por defecto, los externos). Marque o quite a quien aplique y guarde. El asesor debe escribir su nombre igual al de esta lista; al abrir el formulario se lo completa solo.</p>
  ${areas.map(([a,vs])=>`<details ${/extern/i.test(a)||vs.some(marc)?'open':''}><summary><b>${esc(a)}</b> <small>(${vs.filter(marc).length}/${vs.length})</small></summary><div style="display:flex;flex-wrap:wrap;gap:6px 18px;margin:6px 0">${vs.sort().map(v=>`<label style="font-weight:400"><input type="checkbox" data-th="${esc(v)}" ${marc(v)?'checked':''}> ${esc(v)}</label>`).join('')}</div></details>`).join('')}
  <p><button data-ths>💾 Guardar quién tiene el botón</button> <span id="thm"></span></p></div>`;
}
function pintarMapaTurnos(){
  const el=document.getElementById('turmapa');if(!el||!TUR)return;
  const dibujar=()=>{
    if(turMapa&&turMapa._container!==el){turMapa.remove();turMapa=null}
    if(!turMapa){turMapa=L.map(el).setView([6.25,-75.57],11);L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:19,attribution:'© OpenStreetMap'}).addTo(turMapa);turCapa=L.layerGroup().addTo(turMapa)}
    turCapa.clearLayers();const pts=[],col={'En turno':'#008300','Break':'#e8a317','Almuerzo':'#e8a317','Fuera de turno':'#8a9692'};
    const tr=new Map();TUR.trazas.forEach(r=>{if(!tr.has(r[1]))tr.set(r[1],[]);tr.get(r[1]).push([+r[3],+r[4]])});
    tr.forEach(l=>{if(l.length>1)L.polyline(l,{color:'#0f6b52',weight:2,opacity:.45,dashArray:'4 6'}).addTo(turCapa)});
    TUR.envivo.forEach(r=>{if(!r[2]&&!r[3])return;const p=[+r[2],+r[3]];pts.push(p);
      L.circleMarker(p,{radius:9,color:'#fff',weight:2,fillColor:col[r[1]]||'#8a9692',fillOpacity:.95}).bindTooltip(`<b>${esc(r[0])}</b><br>${esc(r[1])} · ${esc(tHora(r[5]))}`,{permanent:pts.length<=12,direction:'top',offset:[0,-8]}).addTo(turCapa)});
    if(pts.length&&!turMapa._ajustado){turMapa.fitBounds(pts,{padding:[40,40],maxZoom:15});turMapa._ajustado=true}
    setTimeout(()=>turMapa&&turMapa.invalidateSize(),50);
  };
  if(window.L)return dibujar();
  if(!document.getElementById('leafcss')){const l=document.createElement('link');l.id='leafcss';l.rel='stylesheet';l.href='https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.css';document.head.appendChild(l)}
  if(!window._leafCargando){window._leafCargando=true;const s=document.createElement('script');s.src='https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.js';s.onload=()=>{window._leafCargando=false;pintarMapaTurnos()};s.onerror=()=>{window._leafCargando=false;el.innerHTML='<p style="padding:20px">No se pudo cargar el mapa. Use los enlaces “Ver mapa” de la tabla.</p>'};document.head.appendChild(s)}
}
setInterval(()=>{if(UI.tab==='turnos'&&!document.hidden&&clave)cargarTurnos()},30000);
document.addEventListener('click',async e=>{
  const tc=e.target.closest('[data-tc]');if(tc){const n=tc.dataset.tc;if(!confirm('¿Cerrar el turno de '+n+'? Úselo cuando el asesor no pudo marcar el fin (celular descargado, sin señal…). Quedará registrado que lo cerró usted.'))return;tc.disabled=true;try{await enviarK({accion:'turno_cerrar',asesor:n});TUR=null;cargarTurnos()}catch(er){alert('No se pudo cerrar el turno: '+er.message);tc.disabled=false}return}
  if(e.target.closest('[data-tr]')){turErr='';TUR=null;cargarTurnos();render(true)}
  const b=e.target.closest('[data-ths]');if(b){
    const lista=[...document.querySelectorAll('[data-th]:checked')].map(x=>x.dataset.th);
    b.disabled=true;$('#thm').textContent='Guardando…';
    try{await enviarK({accion:'turno_habilitados_guardar',asesores:lista});turHab=new Set(lista);if(TUR)TUR.habilitados=lista;$('#thm').textContent='✓ Guardado: '+lista.length+' asesor(es) con botón de turno'}
    catch(er){$('#thm').textContent='No se pudo guardar: '+er.message}b.disabled=false}
});

/* ========== mi turno (gestión externa): inicio, break, almuerzo y fin con ubicación en vivo ========== */
const TU={est:'Fuera de turno',desde:'',hab:null,lista:[],ult:0,pos:null,w:null,wl:null,msg:'',nom:'',ini:false,ocup:false};
const snm=x=>String(x||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/\s+/g,' ').trim();
const personal=()=>YO&&YO.nombre&&!/llave/i.test(YO.nombre);
const tuNom=()=>{if(personal())return TU.nom||YO.nombre;if(TU.nom)return TU.nom;try{const g=localStorage.getItem('turnoNom');if(g)return g}catch{}return YO&&YO.nombre&&!/llave/i.test(YO.nombre)?YO.nombre:''};
const tuLlamar=async d=>{const r=await fetch(SERV(),{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({...d,v:VIS.clave})});if(!r.ok)throw new Error('red');return r.json()};
function tuPintar(){const el=document.getElementById('tupanel');if(el)el.innerHTML=tuHtml();try{tuChip()}catch{}}
async function tuCargar(){
  if(!VIS||!VIS.clave)return;
  const nom=tuNom();
  try{const r=await tuLlamar({accion:'turno_config',asesor:nom});TU.lista=r.asesores||[];
    const n=snm(nom),tk=n.split(' ').filter(Boolean);let x=TU.lista.find(y=>snm(y)===n);
    if(!x&&tk.length>=2){const c=TU.lista.filter(y=>{const t=snm(y).split(' ');return tk.every(w=>t.includes(w))});if(c.length===1)x=c[0]}
    TU.hab=!!x;
    if(!x&&personal()&&esGestor()&&!TU.auto){TU.auto=true;await enviarK({accion:'turno_habilitados_guardar',asesores:[...TU.lista,YO.nombre]});return tuCargar()}
    if(x){TU.nom=x;try{localStorage.setItem('turnoNom',x)}catch{}const e=await tuLlamar({accion:'turno_config',asesor:x});TU.est=e.estado||'Fuera de turno';TU.desde=e.desde||''}
    TU.msg=''}catch(e){TU.msg='No se pudo consultar el turno: '+(e.message==='red'?'sin conexión':e.message)}
  tuVigia();tuPintar();
}
function tuUbicar(){
  if(TU.w!==null||!navigator.geolocation)return;
  TU.w=navigator.geolocation.watchPosition(p=>{TU.pos=p;tuPing()},e=>{TU.msg=e.code===1?'Falta permitir la ubicación en el navegador (candado junto a la dirección).':'Sin ubicación todavía, se sigue intentando.';tuPintar()},{enableHighAccuracy:true,maximumAge:0,timeout:20000});
}
function tuParar(){if(TU.w!==null&&navigator.geolocation)navigator.geolocation.clearWatch(TU.w);TU.w=null}
async function tuVigia(){
  if(TU.est==='En turno'&&TU.hab){tuUbicar();try{if('wakeLock'in navigator&&!TU.wl){TU.wl=await navigator.wakeLock.request('screen');TU.wl.addEventListener('release',()=>TU.wl=null)}}catch{}}
  else{tuParar();try{TU.wl&&TU.wl.release()}catch{}TU.wl=null}
}
async function tuPing(){
  if(TU.est!=='En turno'||!TU.hab||!TU.pos||Date.now()-TU.ult<55000||!VIS)return;
  TU.ult=Date.now();const c=TU.pos.coords;
  try{const r=await tuLlamar({accion:'turno_ping',asesor:TU.nom,lat:c.latitude,lng:c.longitude,precision:c.accuracy});if(r.estado&&r.estado!==TU.est){TU.est=r.estado;tuVigia()}}catch{TU.ult=0}
  tuPintar();
}
setInterval(()=>{if(TU.est==='En turno')tuPing()},30000);
const tuPos=()=>new Promise(ok=>{if(!navigator.geolocation)return ok(null);navigator.geolocation.getCurrentPosition(p=>ok(p),()=>ok(TU.pos&&Date.now()-TU.pos.timestamp<180000?TU.pos:null),{enableHighAccuracy:true,timeout:15000,maximumAge:30000})});
async function tuEvento(ev){
  if(TU.ocup||!TU.hab)return;TU.ocup=true;TU.msg='Registrando…';tuPintar();
  const p=await tuPos();
  if(!p&&ev==='inicio'){TU.msg='No hay ubicación. Active el GPS y permita la ubicación en el navegador, y vuelva a intentar.';TU.ocup=false;tuPintar();return}
  const c=p?p.coords:{latitude:0,longitude:0,accuracy:0};
  try{const r=await tuLlamar({accion:'turno_evento',asesor:TU.nom,evento:ev,id:Date.now().toString(36)+Math.random().toString(36).slice(2,6),lat:c.latitude,lng:c.longitude,precision:c.accuracy,capturado:new Date().toLocaleString('es-CO')});
    if(r.error)throw new Error(r.error==='permiso'?'su nombre no está habilitado':r.error);
    TU.est=r.estado||TU.est;if(ev==='inicio')TU.desde=new Date().toLocaleString('sv-SE',{timeZone:'America/Bogota'});
    if(p)TU.pos=p;TU.ult=0;TU.msg=''}
  catch(e){TU.msg='No se pudo registrar: '+(e.message==='red'||e.message==='Failed to fetch'?'sin conexión, intente de nuevo':e.message)}
  TU.ocup=false;await tuVigia();tuPintar();tuPing();
}

/* ----- barra superior: estado del turno y cerrar turno ----- */
function tuChip(){
  let c=document.getElementById('tchip');
  if(!c){c=document.createElement('button');c.id='tchip';c.className='alt';const s=document.getElementById('salir');s.parentNode.insertBefore(c,s)}
  if(!TU.hab){c.hidden=true;return}
  c.hidden=false;c.className='alt tchip '+(TU.est==='En turno'?'en':TU.est==='Fuera de turno'?'':'pa');
  c.innerHTML=TU.est==='Fuera de turno'?'▶ Iniciar turno':`${TU.est==='En turno'?'🟢':'⏸'} <b id="tchipc">${tuCrono()}</b> · ⏹ Cerrar turno`;
}
setInterval(()=>{const e=document.getElementById('tchipc');if(e)e.textContent=tuCrono()},1000);
document.addEventListener('click',async e=>{
  const c=e.target.closest('#tchip');if(!c)return;
  if(TU.est==='Fuera de turno'){ir('vform');return}
  if(confirm('¿Cerrar su turno ahora? Se detiene la ubicación y queda registrada la hora de fin.'))tuEvento('fin');
});
document.getElementById('salir').addEventListener('click',async e=>{
  if(TU.hab&&TU.est!=='Fuera de turno'&&!TU.saliendo){e.stopImmediatePropagation();e.preventDefault();
    if(!confirm('Tiene un turno abierto. ¿Cerrar el turno y salir?'))return;
    await tuEvento('fin');if(TU.est!=='Fuera de turno')return;TU.saliendo=true;document.getElementById('salir').click()}
},true);
const tuCrono=()=>{if(!TU.desde||TU.est==='Fuera de turno')return '00:00:00';const t=new Date(TU.desde.replace(' ','T')+'-05:00').getTime(),s=Math.max(0,Math.floor((Date.now()-t)/1000));return [Math.floor(s/3600),Math.floor(s%3600/60),s%60].map(x=>String(x).padStart(2,'0')).join(':')};
setInterval(()=>{const e=document.getElementById('tucrono');if(e)e.textContent=tuCrono()},1000);
function tuHtml(){
  if(!VIS||!VIS.clave)return '<div class="tu"><h3>⏱ Mi turno</h3><p class="sub">Cargando…</p></div>';
  if(TU.hab===null)return '<div class="tu"><h3>⏱ Mi turno</h3><p class="sub">Consultando…</p></div>';
  if(!TU.hab&&personal())return `<div class="tu"><h3>⏱ Mi turno</h3><p class="est">Turno no habilitado</p><p class="sub">Su perfil (${esc(YO.nombre)}) no tiene el botón de turno. ${esGestor()?'Se activa solo; si no aparece, actualice la página.':'Pídale a la coordinación que lo habilite.'}</p><p class="nt">${esc(TU.msg)}</p></div>`;
  if(!TU.hab)return `<div class="tu"><h3>⏱ Mi turno</h3><p class="est">¿Quién es usted?</p><p class="sub">Escriba su nombre como aparece en la lista de asesores.</p><input id="tunom" value="${esc(tuNom())}" placeholder="Nombre y apellido"><button class="bt2" data-tunom>Buscar</button>${esGestor()?`<button class="bt2" data-tuhab style="background:rgba(255,255,255,.25);color:#fff">Habilitarme el turno</button>`:''}<p class="nt">${esc(TU.msg)}</p></div>`;
  const e=TU.est,d=TU.ocup?'disabled':'',b=(ev,i,t,c)=>`<button data-tu="${ev}" class="${c||''}" ${d}><span>${i}</span>${t}</button>`;
  const cls=e==='En turno'?'en':e==='Fuera de turno'?'':'pa';
  const t=e==='En turno'?'En turno':e==='Break'?'En break':e==='Almuerzo'?'En almuerzo':'Fuera de turno';
  const bt=e==='Fuera de turno'?`<div class="una">${b('inicio','▶️','Iniciar turno','gr')}</div>`:e==='En turno'?b('break','☕','Break')+b('almuerzo','🍽️','Almuerzo')+`<div class="una">${b('fin','⏹️','Fin de turno','fn')}</div>`:`<div class="una">${b('reanudar','▶️','Volver a labores','gr')}</div><div class="una">${b('fin','⏹️','Fin de turno','fn')}</div>`;
  return `<div class="tu ${cls}"><h3>Mi turno · <small>${esc(TU.nom)}</small></h3><div class="est"><i class="pt"></i>${t}</div>
  <div class="cr" id="tucrono">${tuCrono()}</div><p class="sub">${e==='Fuera de turno'?'Marque “Iniciar turno” al comenzar sus labores':'Turno desde las '+esc(TU.desde.slice(11,16))+(e==='En turno'&&TU.ult?' · última señal '+new Date(TU.ult).toLocaleTimeString('es-CO',{hour:'2-digit',minute:'2-digit'}):'')}</p>
  <div class="bt">${bt}</div><p class="nt">${e==='En turno'?'📍 Compartiendo ubicación. Mantenga esta pestaña abierta; puede moverse por la plataforma.':'📍 La ubicación está en pausa.'} ${esc(TU.msg)}</p></div>`;
}
document.addEventListener('click',async e=>{
  if(e.target.closest('[data-vnom]')&&TU.nom){try{localStorage.setItem('asesorVisita',JSON.stringify(TU.nom))}catch{}}
  const b=e.target.closest('[data-tu]');if(b){tuEvento(b.dataset.tu);return}
  if(e.target.closest('[data-tunom]')){const v=($('#tunom')||{}).value||'';TU.nom=v.trim();try{localStorage.setItem('turnoNom',TU.nom)}catch{}TU.hab=null;tuPintar();tuCargar();return}
  if(e.target.closest('[data-tuhab]')){const n=tuNom();if(!n){TU.msg='Escriba su nombre primero.';tuPintar();return}
    try{await enviarK({accion:'turno_habilitados_guardar',asesores:[...(TU.lista||[]).filter(x=>snm(x)!==snm(n)),n]});TU.nom=n;TU.hab=null;tuPintar();tuCargar()}catch(er){TU.msg='No se pudo habilitar: '+er.message;tuPintar()}}
});

/* ========== comisiones por área (el líder va dentro de su punto) ========== */
function fichaLider(lid){
  return `<div class="lider"><div><b>Líder de ${esc(lid.p)}</b><small>Sobre lo vendido por el punto: lleva ${lid.meta?pct(lid.av):'—'} de la meta</small></div><strong>${money(lid.lider)}</strong></div>`;
}
function vEquipo(){
  const s=scope(),ls=lineasVista(s.m),lid=lider(s.m),areas=puntosVista(s.m).filter(p=>!UI.as||ls.some(l=>l.p===p.p));
  const al100=p=>sum(s.m.lineas.filter(l=>l.p===p.p),l=>rate(M.escala[l.p],1)*l.meta)+(lid&&lid.p===p.p?rate(M.lider.esc,1)*p.meta:0);
  const comp=areas.map(p=>({n:p.p,a:p.com,b:al100(p)})),mx=Math.max(...comp.flatMap(x=>[x.a,x.b]),1),max=Math.max(...ls.map(l=>l.av||0),1);
  const vistoEq=new Set(),cerca=ls.map(l=>{const q=l.eq,av=q?q.av:l.av,mt=q?q.meta:l.meta,vt=q?q.venta:l.venta,nx=(M.escala[l.p]||[]).find(([t,p])=>t>av+1e-9&&p);if(!nx||!mt||/vacante/i.test(l.n))return null;if(q){if(vistoEq.has(l.p))return null;vistoEq.add(l.p)}return {l:q?{...l,n:'Equipo '+l.p,av,meta:mt,venta:vt}:l,t:nx[0],extra:nx[0]*mt-vt,gana:nx[0]*mt*nx[1]}}).filter(x=>x&&x.extra>0).sort((a,b)=>a.extra/a.l.meta-b.extra/b.l.meta).slice(0,6);
  const dosP=`<div class="card"><h3>Dos panoramas de comisión <small>(una sola fórmula, dos puntos de partida)</small></h3><div class="sc"><table class="tiers"><tr><th>Área</th><th>🔵 Real: lo vendido a hoy</th><th>🟡 Proyectada: si mantenemos el ritmo</th><th>⚪ Si todos cumplen el 100%</th></tr>${comp.map(x=>{const p=areas.find(a=>a.p===x.n);return `<tr data-punto="${esc(x.n)}"><td>${esc(x.n)}</td><td>${money(x.a)}</td><td>${money(p?p.comx:0)}</td><td>${money(x.b)}</td></tr>`}).join('')}<tr class="tot"><td>Total</td><td>${money(sum(comp,x=>x.a))}</td><td>${money(sum(areas,p=>p.comx))}</td><td>${money(sum(comp,x=>x.b))}</td></tr></table></div><small>🔵 Es lo que ya se ganó con las ventas ejecutadas al ${dlabel(M.corte)}. 🟡 Es lo que pagaría el cierre del mes si se sostiene el ritmo de venta actual (es la cifra de la hoja Panel de Excel). Ninguna de las dos es el pago final: el pago real se define al cerrar el mes.</small></div>`;
  return `<div class="hero">${kpi('🔵 Comisión real a hoy · '+esc(s.name),money(s.com),'Sobre lo vendido al '+dlabel(M.corte))}${kpi('🟡 Comisión proyectada al cierre',money(s.comx),'Si se mantiene el ritmo actual · igual al Panel','y')}${kpi('Si cada uno cumple el 100%',money(sum(comp,x=>x.b)),UI.as?'Total del área':'Personas y líder')}${kpi('Personas que comisionan',ls.filter(l=>l.com>0).length+' de '+ls.length,'hoy · '+ls.filter(l=>l.comx>0).length+' al cierre proyectado')}</div>
  ${dosP}
  ${personaHTML()}
  <div class="grid2"><div class="card"><h3>Comisión ganada por área</h3>${comp.some(x=>x.a>0)?dona(comp.map(x=>({n:x.n,v:x.a,c:colorArea(x.n),f:'ar:'+x.n})),'comisión'):'<p>Todavía nadie llega al cumplimiento mínimo que paga comisión. Abajo está cuánto le falta a cada uno.</p>'}</div>
  <div class="card"><h3>Ganada frente a cumplir el 100%</h3>${comp.map(x=>`<div class="par" data-punto="${esc(x.n)}" data-tip="${esc(x.n)}|Ganada: ${money(x.a)}|Al 100%: ${money(x.b)}"><b>${esc(x.n)}</b><div class="bar"><i style="width:${x.a/mx*100}%;background:#2a78d6"></i></div><em>${short(x.a)}</em><div class="bar"><i style="width:${x.b/mx*100}%;background:#c3cbc8"></i></div><em>${short(x.b)}</em></div>`).join('')}<div class="leg"><span style="background:#2a78d6"></span>Ganada <span style="background:#c3cbc8"></span>Al 100%</div></div></div>
  ${areas.map(p=>{const gente=ls.filter(l=>l.p===p.p).sort((a,b)=>b.com-a.com);return `<div class="card area" style="--c:${colorArea(p.p)}"><h3>${esc(p.p)} <span>${money(UI.as?sum(gente,l=>l.com):p.com)}</span></h3>${lid&&lid.p===p.p&&!UI.as?fichaLider(lid):''}${gente.map(l=>{const min=(M.escala[l.p]||[]).find(([,p])=>p),falta=min&&l.meta?min[0]*l.meta-l.venta:0;
    return `<div class="row com-r" data-com="${esc(l.key)}" data-tip="${esc(l.n)}|Lleva ${l.meta?pct(l.av):'—'}|Comisión ganada ${money(l.com)}|Toque para ver su escala"><span>${esc(l.n)}</span>${bar((l.av||0)/max,[0,l.com>0?'g':'y'],min?min[0]/max:null)}<em><b>${money(l.com)}</b><small>${!l.meta?'Sin meta':!min?'Sin porcentaje':l.com>0?'Lleva '+pct(l.av):'Lleva '+pct(l.av)+' · le faltan '+short(falta)}</small><small>Proyectada: ${money(l.comx)}</small></em></div>`}).join('')}</div>`}).join('')}
  <div class="card"><h3>Quiénes están más cerca de comisionar o subir de nivel</h3>${cerca.length?`<div class="sc"><table><tr><th>Asesor</th><th>Área</th><th>Lleva</th><th>Siguiente nivel</th><th>Le falta vender</th><th>Comisionaría</th></tr>${cerca.map(x=>`<tr data-line="${esc(x.l.key)}"><td>${esc(x.l.n)}</td><td>${esc(x.l.p)}</td><td>${pct(x.l.av)}</td><td>${pct(x.t)}</td><td>${money(x.extra)}</td><td><b>${money(x.gana)}</b></td></tr>`).join('')}</table></div>`:'<p>Nadie tiene un nivel superior pendiente.</p>'}</div>`;
}
function vEscala(){
  const s=scope(),lid=lider(s.m),q=s.linea&&s.linea.eq,Mq=q?q.meta:s.meta,Vq=q?q.venta:s.venta,Aq=q?q.av:s.av,nq=q?q.n||1:1,next=s.linea&&Mq&&(M.escala[s.linea.p]||[]).find(([t,p])=>t>Aq+1e-9&&p);
  if(!s.linea)return `<div class="card"><h3>Elija una persona</h3><div class="pills">${lineasVista(s.m).map(l=>`<button data-com="${esc(l.key)}">${esc(l.n)} · ${esc(l.p)}</button>`).join('')}</div></div>
    ${lid&&(!UI.ar||UI.ar===lid.p)?`<div class="card area" style="--c:${colorArea(lid.p)}"><h3>${esc(lid.p)}</h3>${fichaLider(lid)}</div>`:''}`;
  return `<div class="hero">${kpi('🔵 Comisión real a hoy · '+esc(s.name),money(s.com),'Sobre lo vendido al '+dlabel(M.corte))}${kpi('🟡 Comisión proyectada al cierre',money(s.comx),'Proyecta '+(s.meta?pct(s.pp):'—')+' de la meta','y')}${kpi(q?'Siguiente nivel (c/u)':'Siguiente nivel',next?money(next[0]*Mq*next[1]/nq):'—',next?'Al llegar a '+pct(next[0])+': el punto debe vender '+money(Math.max(next[0]*Mq-Vq,0))+' más':'No hay un nivel superior')}${kpi(q?'Cumplimiento del punto (meta global)':'Cumplimiento real',Mq?pct(Aq):'—',money(Vq)+(Mq?' de '+money(Mq):''))}</div>
  <div class="grid2"><div class="card"><h3>Velocímetro</h3>${gauge(s)}</div><div class="card"><h3>Simulador: ¿y si vendo más?</h3><input type="range" id="extra" min="0" max="${Math.round(Math.max(s.meta*1.3-s.venta,s.meta*.3))}" step="500000" value="${UI.extra}"><div id="sim2">${extraHTML()}</div></div></div>
  <div class="card"><h3>Mi escala de comisión</h3>${tiers(M.escala[s.linea.p]||[],Mq,Vq,s.proy,nq)}</div>`;
}

/* ========== filtro cruzado: toda gráfica, barra o fila filtra las demás ========== */
const REC=['En riesgo','Comprando menos','Perdido'];
const hay=k=>UI[k]!==undefined&&UI[k]!==null&&UI[k]!=='';
const hayMeta=()=>['mp','mc','mv'].some(hay);
const hayCli=()=>['ce','fm','cf','ft','fp'].some(hay);
/* clientes del área/asesor con todos los filtros, menos los que se pidan omitir */
function cartera(sin=[]){
  const u=k=>!sin.includes(k)&&hay(k);
  let base=enAlcance();
  if(u('ft'))base=[...base].sort((x,y)=>y.total-x.total).slice(0,+UI.ft);
  return base.filter(c=>(!u('ce')||c.est===UI.ce)&&(!u('fm')||((c.mm[+UI.fm]?.n>0)===(UI.cmm!=='no')))&&(!u('cf')||(c.activos>=FREQ[UI.cf][1]&&c.activos<=FREQ[UI.cf][2]))&&(!u('fp')||c.rows.some(r=>r.d===UI.fp&&r.n>0)));
}
const FNOM={ar:'Área',as:'Asesor',day:'Corte',mv:'Vendedor',mp:'Producto',mc:'Cliente',ce:'Estado',fm:'Mes',cf:'Frecuencia',ka:'Área',kv:'Vendedor',ke:'Edad',ks:'Empresa',kc:'Cliente',kn:'Compra',va:'Asesor',ft:'Los que más compran',fp:'Producto',des:'Desde'};
const FSEC={meta:['ar','as','day','des','mv','mp','mc'],clientes:['ar','as','ce','fm','cf','ft','fp'],comisiones:['ar','as','day'],cartera:['ka','kv','ke','ks','kc','kn'],visitas:['va']};
function fTexto(k){
  const v=UI[k];
  if(k==='as')return M.lineas.find(l=>l.key===v)?.n||v;
  if(k==='day')return 'al '+dlabel(v);
  if(k==='des')return dlabel(v);
  if(k==='fm')return (UI.cmm==='no'?'NO compraron en ':'compraron en ')+MES[+v];
  if(k==='cf')return FREQ[v][0];
  if(k==='ke')return EDADES[v][0];
  if(k==='kc')return corte2(CAR.docs.find(d=>d.k===v)?.t||v,40);
  if(k==='kn')return v==='si'?'Siguen comprando (últimos 60 días)':'Dejaron de comprar (más de 60 días)';
  if(k==='ka'||k==='kv'||k==='ks'||k==='va')return v;
  if(k==='ft')return 'Los '+v;
  return corto(v,40)&&(k==='mp'||k==='fp'||k==='mc'?corto(v,40):v);
}
const desdeF=()=>{const a=M.days[0].f;return UI.des&&UI.des>a&&UI.des<=M.corte?UI.des:a};
function rangoVenta(s){const d0=desdeF(),rows=s.rows.filter(r=>r.f>=d0&&r.f<=M.corte),v=sum(rows,r=>r.n),w=M.days.filter(d=>d.w>0&&d.f>=d0&&d.f<=M.corte);return {d0,v,n:w.length,prom:w.length?v/w.length:0,todo:d0===M.days[0].f&&M.corte===M.max}}
function kpiPeriodo(s){const p=rangoVenta(s);return kpi('Total vendido · '+(p.todo?'todo el mes':'días seleccionados'),money(p.v),`Del ${dlabel(p.d0)} al ${dlabel(M.corte)} · ${p.n} ${p.n===1?'día hábil':'días hábiles'} · ${short(p.prom)} por día`+(s.meta?` · ${pct(p.v/s.meta)} de la meta`:''))}
function sliderSync(){
  const ds=M.days.filter(d=>d.f<=M.max),a=$('#gdes'),b=$('#gday');if(!a||!b)return;
  const ie=Math.max(ds.findIndex(d=>d.f===M.corte),0),is=Math.min(Math.max(ds.findIndex(d=>d.f===desdeF()),0),ie),n=Math.max(ds.length-1,1);
  a.value=is;b.value=ie;$('#dual').style.setProperty('--a',(is/n*100)+'%');$('#dual').style.setProperty('--b',(ie/n*100)+'%');
  $('#dlb').textContent=is===ie?'Solo el '+dlabel(ds[ie].f):'Del '+dlabel(ds[is].f)+' al '+dlabel(ds[ie].f)+' · '+(ie-is+1)+' días';
}
function pintarFiltros(){sliderSync();
  const on=FSEC[seccion(UI.tab)].filter(hay);
  $('#chips').innerHTML=on.length?`<b>Filtrando:</b>${on.map(k=>`<button data-x="${k}">${FNOM[k]}: ${esc(fTexto(k))} <i>✕</i></button>`).join('')}<button class="todo" data-x="*">Quitar todos</button>`:'<span>👆 Toque cualquier gráfica, barra o fila para filtrar.</span>';
}
function quitar(k){
  if(k==='*'){FSEC[seccion(UI.tab)].forEach(quitar);UI.ce='';return}
  if(k==='day')UI.day=null;else UI[k]='';
  if(k==='ar')UI.as='';if(k==='fm')UI.cmm='si';
}
function filtrar(k,v){
  stop();
  if(k==='day'){v=+v;UI.day=UI.day===v||v===M.max?null:v;return}
  const igual=String(UI[k]??'')===String(v);UI[k]=igual?'':v;UI.cp=0;UI.kp=0;
  if(k==='kc'&&!igual){UI.tab='kclientes';UI.kq='';ultima.cartera='kclientes'}
  if(k==='ar')UI.as='';
  if(k==='as'&&!igual)UI.ar=M.lineas.find(l=>l.key===v).p;
  if(k==='fm')UI.cmm='si';
}
const FATR={punto:'ar',line:'as',com:'as',day:'day',est:'ce',mes:'fm'};
const FSEL=Object.keys(FATR).map(a=>`[data-${a}]`).join(',')+',[data-f]';
document.addEventListener('click',e=>{
  if(!M)return;
  const x=e.target.closest('[data-x]');
  let t=null;
  if(!x){
    if(e.target.closest('input,select,textarea,summary,[data-cli],[data-tab]'))return;
    t=e.target.closest(FSEL);if(!t)return;
  }
  e.stopPropagation();e.preventDefault();
  const y=scrollY;
  const tab0=UI.tab;
  if(x)quitar(x.dataset.x);
  else if(t.dataset.f){const i=t.dataset.f.indexOf(':');filtrar(t.dataset.f.slice(0,i),t.dataset.f.slice(i+1))}
  else{const a=Object.keys(FATR).find(a=>t.dataset[a]!==undefined);filtrar(FATR[a],t.dataset[a])}
  $('#tip').hidden=true;render();scrollTo(0,UI.tab!==tab0||(t&&t.dataset.f?.startsWith('kc:'))?0:y);
},true);

/* mes en curso filtrado por producto, cliente o vendedor */
function vFiltro(){
  const s=scope(),base=s.rows,fil=sin=>base.filter(r=>(sin==='mp'||!hay('mp')||r.d===UI.mp)&&(sin==='mc'||!hay('mc')||r.t===UI.mc)&&(sin==='mv'||!hay('mv')||r.v===UI.mv)),rows=fil();
  const v=sum(rows,r=>r.n),tot=sum(base,r=>r.n),ds=workdays(),dia=ds.map(d=>sum(rows.filter(r=>r.f===d.f),r=>r.n)),mx=Math.max(...dia,1),W=900,H=220,bw=W/Math.max(ds.length,1);
  const areas=M.puntos.map(p=>({n:p.p,v:sum(rows.filter(r=>r.a===p.p),r=>r.n),c:colorArea(p.p),f:'ar:'+p.p}));
  const top=(t,key,f,color)=>`<div class="card"><h3>${t}</h3>${barrasH(group(fil(key),f).slice(0,10),color,key)||'<p>Sin datos.</p>'}</div>`;
  return `<div class="card warn">Las metas se definen por área y asesor, no por producto ni cliente: esta vista muestra la venta filtrada. Quite esos filtros para volver a comparar con la meta.</div>
  <div class="hero">${kpi('Venta filtrada',money(v),tot?pct(v/tot)+' de la venta de '+esc(s.name):'')}${kpi('Clientes',new Set(rows.map(r=>r.t)).size.toLocaleString('es-CO'),new Set(rows.map(r=>r.doc)).size.toLocaleString('es-CO')+' documentos')}${kpi('Unidades',Math.round(sum(rows,r=>r.q)).toLocaleString('es-CO'),'Corte '+dlabel(M.corte))}</div>
  <div class="card"><h3>Venta por día</h3><svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Venta filtrada por día">${ds.map((d,i)=>{const h=Math.max(dia[i],0)/mx*(H-40);return `<rect x="${i*bw+6}" y="${H-20-h}" width="${bw-12}" height="${h}" rx="4" fill="#2a78d6"/>${dia[i]>0?`<text x="${i*bw+bw/2}" y="${H-20-h-4}" text-anchor="middle" style="font-size:10px;font-weight:700;fill:#17241f">${short(dia[i])}</text>`:''}<text x="${i*bw+bw/2}" y="${H-5}" text-anchor="middle">${dlabel(d.f)}</text><rect class="hit" x="${i*bw}" y="0" width="${bw}" height="${H-20}" data-day="${d.f}" data-tip="${dlabel(d.f)}|${money(dia[i])}"/>`}).join('')}</svg></div>
  <div class="grid2"><div class="card"><h3>Por área</h3>${dona(areas)}</div>${top('Por vendedor','mv',r=>r.v,'#104281')}</div>
  <div class="grid2">${top('Productos','mp',r=>r.d,'#2a78d6')}${top('Clientes','mc',r=>r.t,'#1baf7a')}</div>`;
}
/* ficha rápida de la persona filtrada en comisiones */
function personaHTML(){
  const s=scope();if(!s.linea)return '';
  return `<div class="grid2"><div class="card"><h3>${esc(s.name)}</h3>${gauge(s)}</div><div class="card"><h3>Simulador: ¿y si vende más?</h3><input type="range" id="extra" min="0" max="${Math.round(Math.max(s.meta*1.3-s.venta,s.meta*.3))}" step="500000" value="${UI.extra}"><div id="sim2">${extraHTML()}</div></div></div>
  <div class="card"><h3>Escala de comisión de ${esc(s.linea.n)}</h3>${s.linea.eq?tiers(M.escala[s.linea.p]||[],s.linea.eq.meta,s.linea.eq.venta,s.proy,s.linea.eq.n||1):tiers(M.escala[s.linea.p]||[],s.meta,s.venta,s.proy)}</div>`;
}

/* ========== conexión con Google Drive (solo lectura) ========== */
const DRV='https://www.googleapis.com/drive/v3/files';
const CFG=()=>({...(window.CONFIG||{}),...store.get('cfg',{})});
/* conexión automática por el servicio: la clave llega en el enlace (#k=...) y queda en este navegador */
const claveEnlace=()=>{const m=location.hash.match(/k=([\w-]+)/);if(m){store.set('clave',m[1]);history.replaceState(null,'',location.pathname+location.search)}return store.get('clave','')};
const SERV=()=>(window.CONFIG||{}).servicio||'';
let clave='';
async function pedir(params){
  const r=await fetch(SERV()+'?'+new URLSearchParams({k:clave,...params}));
  if(!r.ok)throw new Error('El servicio respondió '+r.status);
  const d=await r.json();
  if(d.error){if(d.error==='clave'){store.set('clave','');await copia('clear');clave='';YO=null;setTimeout(()=>pantallaLogin('Su sesión venció o el acceso fue revocado. Ingrese de nuevo.'))}throw new Error(d.error==='clave'?'Su sesión venció o el acceso fue revocado. Ingrese de nuevo.':'No encontré el archivo en la carpeta')}
  return d;
}
let token='', tokenClient=null, vistos={}, ciclo=null, leyendo=false;
const folderId=v=>(String(v||'').match(/folders\/([\w-]+)/)||[,String(v||'').trim()])[1];
/* copia de los archivos en este navegador, para abrir con datos sin esperar a Google */
const db=()=>new Promise((ok,no)=>{const r=indexedDB.open('metas',1);r.onupgradeneeded=()=>r.result.createObjectStore('f');r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)});
async function copia(modo,k,v){try{const d=await db();return await new Promise((ok,no)=>{const st=d.transaction('f',modo==='get'?'readonly':'readwrite').objectStore('f'),r=modo==='get'?st.get(k):modo==='put'?st.put(v,k):st.clear();r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)})}catch(e){console.warn(e)}}
const conectado=()=>{$('#open').textContent='Actualizar ahora';$('#salir').hidden=false};
const aviso=(t,p)=>{$('#empty h3').textContent=t;$('#empty p').textContent=p};
async function arrancar(){
  if(SERV()){document.body.classList.add('auto');aviso('Cargando la información…','Se conecta automáticamente. La primera vez puede tardar un minuto.')}
  const s=store.get('tk',null),a=await copia('get','act'),h=await copia('get','his'),k=await copia('get','car');
  if(a&&await load(new File([a.blob],a.name))){vistos.act=a.ver;$('#salir').hidden=false;if(h&&await loadHist(h.files?h.files.map(x=>new File([x.blob],x.name)):new File([h.blob],h.name)))vistos.his=h.ver;if(k&&await loadCartera(new File([k.blob],k.name)))vistos.car=k.ver;
    status(`Datos guardados del ${new Date(a.fecha).toLocaleString('es-CO',{dateStyle:'short',timeStyle:'short'})}.${SERV()?'':' Pulse Conectar Drive para actualizar.'}`)}
  if(SERV()){
    if((clave=claveEnlace())){status('Conectando…');sincronizar()}
    else{status('Ingrese con su cédula y clave');pantallaLogin('')}
  }
  else if(s&&s.exp>Date.now()){token=s.t;conectado();sincronizar()}
}
function conectar(silencioso){
  const c=CFG();
  if(!c.clientId||!c.folderId){$('#cfg').showModal();return}
  if(!window.google?.accounts){status('No cargó el inicio de sesión de Google. Revise la conexión y recargue.',true);return}
  if(!/^[\w-]+$/.test(folderId(c.folderId))){status('El ID de la carpeta no es válido',true);return}
  tokenClient=google.accounts.oauth2.initTokenClient({client_id:c.clientId,scope:'https://www.googleapis.com/auth/drive.readonly',
    callback:r=>{if(r.error){status('Google no autorizó el acceso: '+r.error,true);return}token=r.access_token;store.set('tk',{t:token,exp:Date.now()+((+r.expires_in||3600)-60)*1000});conectado();sincronizar()},
    error_callback:()=>status('Se cerró la ventana de Google. Pulse Conectar para intentarlo de nuevo.',true)});
  tokenClient.requestAccessToken(silencioso?{prompt:''}:{});
}
async function api(url){
  const r=await fetch(url,{headers:{Authorization:'Bearer '+token}});
  if(r.status===401){token='';store.set('tk',null);$('#open').textContent='Reconectar Drive';throw new Error('La sesión venció. Pulse Reconectar Drive.')}
  if(r.status===403||r.status===404)throw new Error('Su cuenta no tiene acceso a la carpeta, o la API de Drive no está activada ('+r.status+').');
  if(!r.ok)throw new Error('Drive respondió '+r.status);
  return r;
}
async function listar(){
  if(clave)return (await pedir({})).files;
  const q=encodeURIComponent(`'${folderId(CFG().folderId)}' in parents and trashed=false`);
  const r=await api(`${DRV}?q=${q}&orderBy=modifiedTime desc&pageSize=100&fields=files(id,name,mimeType,modifiedTime)&supportsAllDrives=true&includeItemsFromAllDrives=true`);
  return (await r.json()).files||[];
}
async function bajar(f,n=3){for(let i=1;;i++){try{return await bajar1(f)}catch(e){if(i>=n)throw e;await new Promise(r=>setTimeout(r,1500*i))}}}
async function bajar1(f){
  if(clave)return new File([Uint8Array.from(atob((await pedir({id:f.id})).base64),c=>c.charCodeAt(0))],f.name);
  const hoja=f.mimeType==='application/vnd.google-apps.spreadsheet';
  const url=hoja?`${DRV}/${f.id}/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`:`${DRV}/${f.id}?alt=media&supportsAllDrives=true`;
  return new File([await (await api(url)).blob()],f.name);
}
async function sincronizar(){
  clearTimeout(ciclo);if((!token&&!clave)||leyendo)return;leyendo=true;
  try{
    if(clave&&!YO&&SERV())await identificar();
    if(YO&&YO.rol==='asesor'){await modoAsesor();return}
    const fs=(await listar()).filter(f=>/\.xls[xm]$/i.test(f.name)||f.mimeType==='application/vnd.google-apps.spreadsheet').sort((a,b)=>b.modifiedTime.localeCompare(a.modifiedTime));
    const act=fs.find(f=>/seguimiento/i.test(f.name)), car=fs.find(f=>/cartera/i.test(f.name)&&f!==act), hiss=fs.filter(f=>f!==act&&f!==car&&/hist[oó]ric|por_asesor|enero/i.test(f.name)),his=hiss[0],hver=hiss.map(f=>f.id+f.modifiedTime).join(',');
    if(!act)throw new Error('En la carpeta no hay un Excel cuyo nombre contenga "seguimiento"');
    const ocupado=playing||document.activeElement.matches('#view input:not([type=range]):not([type=checkbox]):not([type=radio])');
    if(!ocupado&&vistos.act!==act.id+act.modifiedTime){status('Descargando '+act.name+'…');const f=await bajar(act);if(await load(f)){vistos.act=act.id+act.modifiedTime;await copia('put','act',{blob:f,name:f.name,ver:vistos.act,fecha:act.modifiedTime})}}
    if(!ocupado&&his&&M&&vistos.his!==hver){const fl=[],mal=[];
      for(const h of hiss){status('Descargando '+h.name+'…');try{fl.push(await bajar(h))}catch(e){console.error(e);mal.push(h.name)}}
      if(!fl.length)throw new Error('No se pudo descargar el histórico «'+mal[0]+'». Si el archivo trae varios años, Google no deja exportar archivos de más de 10 MB: guarde un archivo por año (histórico 2024, histórico 2025…) en la misma carpeta.');
      if(mal.length&&HS){status('No se pudo descargar «'+mal.join('», «')+'». Se mantienen los datos anteriores y se reintenta en un minuto.',true);throw new Error('No se pudo descargar «'+mal.join('», «')+'». Se mantienen los datos anteriores y se reintenta en un minuto.')}
      if(await loadHist(fl)){vistos.his=mal.length?'':hver;HS.fallo=mal;await copia('put','his',{files:fl.map(f=>({blob:f,name:f.name})),blob:fl[0],name:fl[0].name,ver:hver})}}
    if(!ocupado&&car&&M&&vistos.car!==car.id+car.modifiedTime){const f=await bajar(car);if(await loadCartera(f)){vistos.car=car.id+car.modifiedTime;await copia('put','car',{blob:f,name:f.name,ver:vistos.car})}}
    if(M&&!ocupado)status(`${clave?'Conectado':'Drive conectado'} · ventas hasta el ${dlabel(M.max)} · archivo del ${new Date(act.modifiedTime).toLocaleString('es-CO',{dateStyle:'short',timeStyle:'short'})}${his?'':' · sin histórico en la carpeta'} · revisado ${new Date().toLocaleTimeString('es-CO')}`);
  }catch(e){console.error(e);status(e.message,true);if(SERV()&&!M)aviso('No fue posible cargar la información',e.message)}
  finally{leyendo=false;if(token||clave)ciclo=setTimeout(sincronizar,playing||document.activeElement.matches('#view input:not([type=range]):not([type=checkbox]):not([type=radio])')?10000:60000)}
}
$('#open').onclick=$('#open2').onclick=()=>token||clave?sincronizar():conectar(false);
$('#salir').onclick=async()=>{const t=token;token='';clave='';store.set('clave','');clearTimeout(ciclo);store.set('tk',null);await copia('clear');if(t&&window.google)google.accounts.oauth2.revoke(t,()=>{});location.reload()};
$('#ajustes').onclick=()=>{const c=CFG();$('#c_id').value=c.clientId||'';$('#c_folder').value=c.folderId||'';$('#cfg').showModal()};
$('#c_ok').onclick=()=>{store.set('cfg',{clientId:$('#c_id').value.trim(),folderId:folderId($('#c_folder').value)});vistos={};$('#cfg').close();status('Datos guardados. Pulse Conectar Drive.')};
$('#c_no').onclick=()=>$('#cfg').close();
$('#manual').onclick=()=>$('#file').click();
$('#file').onchange=e=>{const f=e.target.files[0];if(f)load(f);e.target.value=''};
document.addEventListener('click',e=>{const t=e.target.closest('[data-com]');if(!t)return;const l=M.lineas.find(x=>x.key===t.dataset.com);ir('cescala');UI.ar=l.p;UI.as=l.key;UI.extra=0;render();scrollTo(0,0)});
/* ========== cartera (cuentas por cobrar) ========== */
let CAR=null;
const hoyS=()=>Math.floor((Date.now()-new Date().getTimezoneOffset()*6e4)/864e5)+25569;
const fecha=s=>s?dlabel(s)+'/'+new Date(Math.round((s-25569)*864e5)).getUTCFullYear():'—';
const EDADES=[['Por vencer',-1e9,0,'#1baf7a'],['1 a 60 días',1,60,'#8fbdf0'],['61 a 90 días',61,90,'#5598e7'],['91 a 180 días',91,180,'#2a78d6'],['181 a 365 días',181,365,'#1c5cab'],['Más de 1 año',366,1e9,'#0d366b']];
const AREACOL={'Placa Centro':'#2a78d6','Peletería':'#e87ba4','Artesano':'#eda100','Logística':'#1baf7a','Asesor externo':'#008300','Contabilidad y caja':'#d03b3b','Varias áreas':'#eb6834','Sin área':'#8a8f98'};
function areaCartera(s){
  s=String(s||'').trim().toLowerCase();
  if(!s)return 'Sin área';
  if(/contab|caja/.test(s))return 'Contabilidad y caja';
  if(/\sy\s*/.test(s))return 'Varias áreas';
  if(/placa/.test(s))return 'Placa Centro';if(/pelet/.test(s))return 'Peletería';if(/artes/.test(s))return 'Artesano';if(/logis/.test(s))return 'Logística';if(/extern/.test(s))return 'Asesor externo';
  return 'Sin área';
}
function parseCartera(buf){
  const wb=XLSX.read(buf,{type:'array',cellFormula:false,cellHTML:false});
  const areas={};let docs=null;
  for(const name of wb.SheetNames){
    const a=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,raw:true,defval:null});if(!a.length)continue;
    const H=a[0].map(h=>String(h||'').trim().toLowerCase()),col=n=>H.findIndex(h=>h.startsWith(n));
    const c={t:col('nombres'),id:col('identific'),v:col('vendedor'),e:col('empresa'),doc:col('doc'),num:col('num'),f:col('fecha'),vence:col('fecha vence'),val:col('valor total'),tel:col('telefono'),ciu:col('ciudad')};
    c.t=H.indexOf('nombres');c.num=H.indexOf('num');c.f=H.indexOf('fecha');
    if(!docs&&c.id>=0&&c.val>=0&&c.v>=0){
      const last=H.indexOf('numdias'),nota=H.indexOf('notas')>=0?H.indexOf('notas'):last>=0?last+1:-1;
      docs=a.slice(1).filter(r=>r[c.t]&&typeof r[c.val]==='number').map(r=>{
        const nombre=String(r[c.t]).trim(),nid=String(r[c.id]||'').split('-')[0].replace(/\D/g,'');
        const vence=num(r[c.vence])||num(r[c.f]);
        return {k:nid||nombre.toUpperCase(),t:nombre,v:String(r[c.v]||'').trim().replace(/^-$/,'')||'Sin vendedor',e:String(r[c.e]||'').trim(),tipo:String(r[c.doc]||'').trim(),num:String(r[c.num]||'').trim(),f:num(r[c.f]),vence,n:r[c.val],tel:String(r[c.tel]||'').replace(/^tel:\s*/i,'').trim(),ciu:String(r[c.ciu]||'').trim(),nota:nota<0?'':String(r[nota]??'').trim()}});
    }else if(H[0]==='vendedor'&&c.val<0){a.slice(1).forEach(r=>{if(r[0])areas[String(r[0]).trim()]=areaCartera(r[1])})}
  }
  if(!docs||!docs.length)throw new Error('No encontré la cartera. Se necesitan las columnas Nombres, Identificacion, Vendedor y Valor Total.');
  docs.forEach(d=>d.a=areas[d.v]||'Sin área');
  return {docs:docs.filter(d=>!SUB.test(d.a))};
}
async function loadCartera(file){
  try{CAR=parseCartera(new Uint8Array(await file.arrayBuffer()));CAR.name=file.name;render();return true}
  catch(e){console.error(e);status('No se pudo leer la cartera: '+e.message,true);return false}
}
/* documentos con edad y filtros aplicados */
let ULT=null,ULTK=null;
function ultimaCompra(k){
  const cl=clientes();if(ULTK!==cl){ULTK=cl;ULT=new Map(cl.map(c=>{let u=0;c.rows.forEach(r=>{if(r.n>0&&r.f>u)u=r.f});return [c.k,u]}))}
  return ULT.get(k)||0;
}
function cdocs(sin=[]){
  const hoy=hoyS(),on=k=>UI[k]&&!sin.includes(k);
  return CAR.docs.map(d=>{const dias=d.vence?hoy-d.vence:0;return {...d,dias,ed:EDADES.findIndex(e=>dias>=e[1]&&dias<=e[2])}})
    .filter(d=>(!on('ka')||d.a===UI.ka)&&(!on('kv')||d.v===UI.kv)&&(!on('ks')||d.e===UI.ks)&&(!on('ke')||(d.n>0&&d.ed===+UI.ke))&&(!on('kc')||d.k===UI.kc)&&(!on('kn')||((u=>u>0&&hoy-u<=60)(ultimaCompra(d.k))===(UI.kn==='si'))));
}
function cclientes(docs){
  const g=new Map();docs.forEach(d=>{let c=g.get(d.k);if(!c){c={k:d.k,t:d.t,deuda:0,favor:0,neto:0,nf:0,dias:0,v:{},tel:d.tel,ciu:d.ciu,docs:[]};g.set(d.k,c)}
    c.docs.push(d);c.neto+=d.n;if(d.n>0){c.deuda+=d.n;c.nf++;c.dias=Math.max(c.dias,d.dias)}else c.favor+=d.n;c.v[d.v]=(c.v[d.v]||0)+Math.abs(d.n)});
  const ventas=new Map(clientes().map(c=>[c.k,c])),hoy=hoyS();
  return [...g.values()].map(c=>{const h=ventas.get(c.k);let ult=0;if(h)h.rows.forEach(r=>{if(r.n>0&&r.f>ult)ult=r.f});
    return {...c,vend:Object.entries(c.v).sort((a,b)=>b[1]-a[1])[0][0],ult,compra:ult&&hoy-ult<=60}}).sort((a,b)=>b.neto-a.neto);
}
const corte2=(t,n=34)=>t.length>n?t.slice(0,n-1)+'…':t;
function filas(list,f,color,max=12){
  const top=Math.max(...list.map(x=>x.n),1);
  return list.slice(0,max).map(x=>`<div class="row hb" ${f?`data-f="${f}:${esc(x.k)}"`:''} data-tip="${esc(x.label||x.k)}|${money(x.n)}${x.sub?'|'+esc(x.sub):''}"><span>${esc(corte2(x.label||x.k))}</span><div class="bar"><i style="width:${Math.max(x.n/top*100,0)}%;background:${x.c||color}"></i></div><em>${short(x.n)}</em></div>`).join('')||'<p>Sin datos con estos filtros.</p>';
}
function agrupa(docs,f){const g=new Map();docs.forEach(d=>{const k=f(d),o=g.get(k)||{k,n:0,c:new Set()};o.n+=d.n;o.c.add(d.k);g.set(k,o)});return [...g.values()].map(o=>({...o,sub:o.c.size+' clientes',c:undefined})).sort((a,b)=>b.n-a.n)}
const sinCar=()=>`<div class="card warn">${CAR?'':'Todavía no se ha cargado el archivo de cartera. Debe estar en la carpeta de Drive y llamarse <b>cartera</b>.'}</div>`;
function kpisCartera(docs,cl){
  const pos=docs.filter(d=>d.n>0),deuda=sum(pos,d=>d.n),favor=sum(docs.filter(d=>d.n<0),d=>d.n),v180=sum(pos.filter(d=>d.dias>180),d=>d.n),deben=cl.filter(c=>c.neto>0);
  const base=cclientes(cdocs(['kn'])).filter(c=>c.neto>0),sg=base.filter(c=>c.compra),dj=base.filter(c=>!c.compra),bt=(v,t,x)=>`<button data-f="kn:${v}" class="${UI.kn===v?'on':''}">${t} <b>${x.length}</b><small>${short(sum(x,c=>c.neto))}</small></button>`;
  const selK=`<div class="card"><h3>¿Siguen comprando? <small>(clientes que deben, según su última compra en los últimos 60 días)</small></h3><div class="pills kcomp"><button data-x="kn" class="${UI.kn?'':'on'}">Todos <b>${base.length}</b><small>${short(sum(base,c=>c.neto))}</small></button>${bt('si','✓ Siguen comprando',sg)}${bt('no','Dejaron de comprar',dj)}</div></div>`;
  return selK+`<div class="hero">${kpi('Facturas pendientes de cobro',money(deuda),pos.length+' documentos','r')}${kpi('Saldos a favor / pagos sin cruzar','−'+money(-favor),'Restan a la cartera: revisar','y')}${kpi('Cartera neta',money(deuda+favor),'Lo que suma el archivo')}${kpi('Clientes que deben',deben.length,'Deben '+short(sum(deben,c=>c.neto))+' neto')}${kpi('Vencido hace más de 180 días',short(v180),deuda?pct(v180/deuda)+' de las facturas':'—','r')}</div>`;
}
function vKres(){
  if(!CAR)return sinCar();
  const docs=cdocs(),cl=cclientes(docs),pos=docs.filter(d=>d.n>0);
  const edades=EDADES.map((e,i)=>({n:e[0],v:sum(cdocs(['ke']).filter(d=>d.n>0&&d.ed===i),d=>d.n),c:e[3],f:'ke:'+i}));
  const areas=agrupa(cdocs(['ka']).filter(d=>d.n>0),d=>d.a).map(x=>({n:x.k,v:x.n,c:AREACOL[x.k],f:'ka:'+x.k}));
  const deben=cl.filter(c=>c.neto>0),total=sum(deben,c=>c.neto),top5=sum(deben.slice(0,5),c=>c.neto),sig=deben.filter(c=>c.compra);
  return `${kpisCartera(docs,cl)}
  ${total?`<div class="card lect" style="--c:#d03b3b"><h3>Lectura rápida</h3><ul><li><b>5 clientes</b> concentran el <b>${pct(top5/total)}</b> de lo que deben los clientes. Empiece por ellos.</li><li><b>${sig.length} clientes</b> deben ${short(sum(sig,c=>c.neto))} y <b>compraron en los últimos 60 días</b>: se puede cobrar en la próxima venta.</li></ul></div>`:''}
  <div class="grid2"><div class="card"><h3>Edad de la deuda <small>(días desde el vencimiento, a hoy)</small></h3>${dona(edades,'por cobrar','Edad de la deuda')}</div><div class="card"><h3>Deuda por área</h3>${dona(areas,'por cobrar')}</div></div>
  <div class="grid2"><div class="card"><h3>Quiénes más deben <small>(clic para ver sus facturas)</small></h3>${filas(deben.map(c=>({k:c.k,label:c.t,n:c.neto,sub:c.nf+' facturas · hasta '+c.dias+' días'})),'kc','#d03b3b',10)}</div>
  <div class="card"><h3>Deuda por vendedor</h3>${filas(agrupa(cdocs(['kv']).filter(d=>d.n>0),d=>d.v),'kv','#104281',10)}</div></div>
  <div class="card"><h3>Por empresa</h3>${filas(agrupa(cdocs(['ks']).filter(d=>d.n>0),d=>d.e),'ks','#2a78d6')}</div>
  ${cardClientesK()}`;
}
function detalleCliente(c){
  const d=[...c.docs].sort((a,b)=>a.vence-b.vence);
  return `<div class="card lect" style="--c:#d03b3b"><h3>${esc(c.t)}</h3><p>${c.ciu?esc(c.ciu)+' · ':''}${c.tel?'Tel. '+esc(c.tel)+' · ':''}Vendedor: ${esc(c.vend)} · Última compra: <b>${fecha(c.ult)}</b></p>
  <div class="kpis">${kpi('Debe (neto)',money(c.neto),c.nf+' facturas','r')}${kpi('Facturas pendientes',money(c.deuda),'La más antigua: '+c.dias+' días')}${kpi('A favor del cliente',money(c.favor),'Por cruzar')}</div>
  <div class="sc"><table><tr><th>Documento</th><th>Fecha</th><th>Vence</th><th>Días</th><th>Valor</th><th>Novedad</th></tr>${d.map(x=>`<tr><td>${esc(x.tipo)} ${esc(x.num)}</td><td>${fecha(x.f)}</td><td>${fecha(x.vence)}</td><td>${x.n>0?x.dias:'—'}</td><td>${money(x.n)}</td><td class="nov">${esc(x.nota)}</td></tr>`).join('')}</table></div></div>`;
}
function buscarK(cl){const q=(UI.kq||'').trim().toLowerCase();return q?cl.filter(c=>(c.t+' '+c.k+' '+c.vend).toLowerCase().includes(q)):cl}
function tablaK(){
  const cl=buscarK(cclientes(cdocs())).filter(c=>UI.kc||UI.kq||c.neto>0),PP=20,n=Math.max(Math.ceil(cl.length/PP),1);UI.kp=Math.min(UI.kp||0,n-1);
  return `<div class="sc"><table><tr><th>Cliente</th><th>Debe (neto)</th><th>Facturas</th><th>Días más antiguo</th><th>Vendedor</th><th>Última compra</th></tr>${cl.slice(UI.kp*PP,UI.kp*PP+PP).map(c=>`<tr data-f="kc:${esc(c.k)}" data-tip="${esc(c.t)}|${money(c.neto)}"><td><b>${esc(c.t)}</b></td><td>${money(c.neto)}</td><td>${c.nf}</td><td>${c.dias}</td><td>${esc(c.vend)}</td><td>${fecha(c.ult)}${c.compra?' <span class="b g">Sigue comprando</span>':''}</td></tr>`).join('')}</table></div>
  <div class="pag"><button data-kp="-1" ${UI.kp?'':'disabled'}>← Anterior</button><span>${cl.length} clientes · página ${UI.kp+1} de ${n}</span><button data-kp="1" ${UI.kp<n-1?'':'disabled'}>Siguiente →</button></div>`;
}
function cardClientesK(){
  const n=buscarK(cclientes(cdocs())).filter(c=>c.neto>0||UI.kc).length,f=['ka','kv','ke','ks','kn','kc'].filter(hay).map(k=>FNOM[k]+': '+fTexto(k));
  return `<div class="card" id="kcard"><h3>Clientes con deuda <small>(${f.length?'con los filtros aplicados':'todos'} · clic en una fila para ver sus facturas)</small></h3><p><input id="kq" type="search" placeholder="Buscar por nombre, NIT/cédula o vendedor" value="${esc(UI.kq||'')}" style="min-width:300px"> <button id="kcsv" class="exp">⬇ Exportar ${n} clientes (según filtros)</button></p>${f.length?`<p class="mut">Filtros: ${esc(f.join(' · '))}</p>`:''}<div id="ktabla">${tablaK()}</div></div>`;
}
function vKcli(){
  if(!CAR)return sinCar();
  const docs=cdocs(),cl=cclientes(docs);
  return `${kpisCartera(docs,cl)}${UI.kc&&cl[0]?detalleCliente(cl[0]):''}
  ${cardClientesK()}`;
}
function vKven(){
  if(!CAR)return sinCar();
  const docs=cdocs(),cl=cclientes(docs),g=new Map();
  docs.forEach(d=>{const o=g.get(d.v)||{v:d.v,a:d.a,deuda:0,favor:0,viejo:0,c:new Set()};if(d.n>0){o.deuda+=d.n;o.c.add(d.k);if(d.dias>180)o.viejo+=d.n}else o.favor+=d.n;g.set(d.v,o)});
  const l=[...g.values()].sort((a,b)=>b.deuda-a.deuda);
  return `${kpisCartera(docs,cl)}
  <div class="grid2"><div class="card"><h3>Facturas pendientes por vendedor</h3>${filas(l.map(o=>({k:o.v,n:o.deuda,sub:o.c.size+' clientes',c:AREACOL[o.a]})),'kv','#104281',15)}</div>
  <div class="card"><h3>Facturas pendientes por área</h3>${filas(agrupa(docs.filter(d=>d.n>0),d=>d.a).map(x=>({...x,c:AREACOL[x.k]})),'ka','#2a78d6')}</div></div>
  <div class="card"><h3>Detalle por vendedor</h3><div class="sc"><table><tr><th>Vendedor</th><th>Área</th><th>Clientes</th><th>Facturas pendientes</th><th>Más de 180 días</th><th>Saldos a favor</th><th>Neto</th></tr>${l.map(o=>`<tr data-f="kv:${esc(o.v)}"><td>${esc(o.v)}</td><td>${esc(o.a)}</td><td>${o.c.size}</td><td>${money(o.deuda)}</td><td>${money(o.viejo)}</td><td>${money(o.favor)}</td><td><b>${money(o.deuda+o.favor)}</b></td></tr>`).join('')}</table></div></div>
  ${cardClientesK()}`;
}
function vKrev(){
  if(!CAR)return sinCar();
  const docs=cdocs(),favor=docs.filter(d=>d.n<0).sort((a,b)=>a.n-b.n),cont=docs.filter(d=>d.a==='Contabilidad y caja'),dif=docs.filter(d=>d.n>0&&/jur[ií]dic|no quiere pagar|moros|no contesta|no se logra contactar|no ha pagado/i.test(d.nota)),min=docs.filter(d=>d.n>0&&d.n<=5000);
  const tabla=(l,max=25)=>l.length?`<div class="sc"><table><tr><th>Cliente</th><th>Documento</th><th>Valor</th><th>A nombre de</th><th>Novedad</th></tr>${l.slice(0,max).map(d=>`<tr data-f="kc:${esc(d.k)}"><td>${esc(d.t)}</td><td>${esc(d.tipo)} ${esc(d.num)}</td><td>${money(d.n)}</td><td>${esc(d.v)}</td><td class="nov">${esc(d.nota)}</td></tr>`).join('')}</table></div>${l.length>max?`<p class="nota">Se muestran ${max} de ${l.length}, los de mayor valor.</p>`:''}`:'<p>Nada con estos filtros.</p>';
  return `<div class="hero">${kpi('Saldos a favor / sin cruzar',money(sum(favor,d=>d.n)),favor.length+' documentos','y')}${kpi('A nombre de contabilidad o caja',money(sum(cont,d=>d.n)),cont.length+' documentos: asignar al asesor','r')}${kpi('Cobro difícil según la novedad',money(sum(dif,d=>d.n)),dif.length+' facturas','r')}${kpi('Saldos de $5.000 o menos',money(sum(min,d=>d.n)),min.length+' documentos para ajuste')}</div>
  <div class="card"><h3>Cobro difícil <small>(jurídico, no contesta, no quiere pagar)</small></h3>${tabla([...dif].sort((a,b)=>b.n-a.n))}</div>
  <div class="card"><h3>Saldos a favor y pagos sin cruzar</h3>${tabla(favor)}</div>
  <div class="card"><h3>Saldos a nombre de contabilidad o caja</h3>${tabla([...cont].sort((a,b)=>Math.abs(b.n)-Math.abs(a.n)))}</div>`;
}
document.addEventListener('input',e=>{if(e.target.id==='kq'){UI.kq=e.target.value;UI.kp=0;$('#ktabla').innerHTML=tablaK()}});
document.addEventListener('click',e=>{
  if(e.target.id==='pcsv'){const pls=planVisitas(UI.pn||8).filter(p=>(!UI.ar||p.l.p===UI.ar)&&(!UI.as||p.l.key===UI.as));csv('plan_de_visitas.csv',[['Asesor','Área','#','Cliente','NIT','Por qué visitarlo','Compra al mes','Última visita','Deuda'],...pls.flatMap(p=>p.lista.map((x,i)=>[p.l.n,p.l.p,i+1,x.c.t,x.c.k,x.motivos.join(' | '),Math.round(x.c.prom),x.dv===null?'Sin visita':fecha(M.corte-x.dv),x.d?Math.round(x.d.neto):0]))]);return}
  const p=e.target.closest('[data-kp]');if(p){UI.kp=(UI.kp||0)+ +p.dataset.kp;$('#ktabla').innerHTML=tablaK();return}
  if(e.target.id==='kcsv'){const f=['ka','kv','ke','ks','kn','kc'].filter(hay),cl=buscarK(cclientes(cdocs())).filter(c=>c.neto>0||UI.kc),slug=f.map(k=>String(UI[k]).replace(/[^A-Za-z0-9]+/g,'-').slice(0,18)).join('_');
    csv('cartera'+(slug?'_'+slug:'')+'.csv',[['Cliente','NIT o cédula','Teléfono','Ciudad','Vendedor','Debe neto','Facturas','Días más antiguo','Última compra','¿Sigue comprando? (60 días)','Filtros aplicados'],...cl.map(c=>[c.t,c.k,c.tel,c.ciu,c.vend,Math.round(c.neto),c.nf,c.dias,c.ult?fecha(c.ult):'',c.compra?'Sí':'No',f.map(k=>FNOM[k]+': '+fTexto(k)).join(' | ')||'Ninguno'])])}
});
/* ========== visitas de asesores externos ========== */
let VIS=null,visErr='',visCargando=false;
let visT=0;
async function cargarVisitas(){
  if(visCargando)return;visCargando=true;visT=Date.now();
  try{const d=await pedir({accion:'visitas'});if(!d.registros)throw new Error('El registro de visitas todavía no está activado.');VIS={...d,t:Date.now()};visErr=''}
  catch(e){visErr=e.message;VIS=VIS&&{...VIS,t:Date.now()}}
  visCargando=false;
  if(VIS&&VIS.clave&&!TU.ini){TU.ini=true;tuCargar()}
  if((seccion(UI.tab)==='visitas'||UI.tab==='plan')&&!document.activeElement.matches('#view input'))render(true);
}
const enlaceVisita=()=>VIS?new URL('visita.html#v='+VIS.clave,location.href).href:'';
function pideVisitas(){
  if(!clave)return `<div class="card">Conectando con el servicio…</div>`;
  if(!VIS&&!visCargando||VIS&&Date.now()-VIS.t>60000)cargarVisitas();
  return VIS?'':`<div class="card ${visErr?'warn':''}">${esc(visErr||'Cargando…')} ${visErr?'<button data-vr>Reintentar</button>':''}</div>`;
}
/* se conecta y carga solo: sin clave todavía espera; si falla, reintenta cada 12 s */
setInterval(()=>{if(!clave||visCargando||!M||(YO&&YO.rol==='asesor'))return;if(Date.now()-visT>(VIS?60000:visErr?12000:3000))cargarVisitas()},3000);
function vVform(){
  const falta=pideVisitas();if(falta)return falta;
  const u=enlaceVisita(),wa='https://wa.me/?text='+encodeURIComponent('Registre aquí cada visita a clientes: '+u);
  if(!TU.ini){TU.ini=true;tuCargar()}
  const hoy=hoyBog(),mias=VIS.registros.map(vfila).filter(x=>x.fh.startsWith(hoy)&&(!TU.nom||snm(x.asesor)===snm(TU.nom))),todasHoy=VIS.registros.map(vfila).filter(x=>x.fh.startsWith(hoy));
  const ir=`visita.html#v=${VIS.clave}`;
  return `<div id="tupanel">${tuHtml()}</div>
  <a class="cta" href="${esc(u)}" target="_blank" rel="noopener" data-vnom><span>📍</span>Registrar una visita</a>
  <div class="gx"><div class="m"><b>${mias.length}</b><small>Mis visitas hoy</small></div><div class="m"><b>${todasHoy.length}</b><small>Visitas del equipo hoy</small></div></div>
  <details class="cmp"><summary>🔗 Enlace para los asesores externos</summary><p>Solo sirve para <b>registrar visitas y marcar turno</b>: no muestra ventas, comisiones ni cartera. Pídales guardarlo en la pantalla de inicio del celular.</p>
  <p><input id="venlace" readonly value="${esc(u)}" style="width:100%"></p><p><button data-vc>Copiar enlace</button> <a class="boton" href="${esc(wa)}" target="_blank" rel="noopener">Enviar por WhatsApp</a></p></details>`;
}
const vfila=r=>({id:r[0],fh:String(r[1]),asesor:String(r[2]),cliente:String(r[3]),atiende:r[4],logro:r[5],pend:r[6],obs:r[7],lat:+r[8],lng:+r[9],prec:r[10],acc:String(r[13]??''),res:String(r[14]??''),prox:String(r[15]??'')});
function vVlista(){
  const falta=pideVisitas();if(falta)return falta;
  const todas=VIS.registros.map(vfila).reverse(),l=todas.filter(x=>!UI.va||x.asesor===UI.va);
  const d=new Date(),iso=x=>new Date(x-x.getTimezoneOffset()*6e4).toISOString().slice(0,10),hoy=iso(d),semana=iso(new Date(d-6*864e5));
  const g=new Map();todas.forEach(x=>g.set(x.asesor,(g.get(x.asesor)||0)+1));const top=Math.max(...g.values(),1);
  return `<div class="hero">${kpi('Visitas hoy',l.filter(x=>x.fh.startsWith(hoy)).length,'Registradas en el día')}${kpi('Últimos 7 días',l.filter(x=>x.fh.slice(0,10)>=semana).length,new Set(l.filter(x=>x.fh.slice(0,10)>=semana).map(x=>x.cliente.toLowerCase())).size+' clientes distintos')}${kpi('Total registradas',l.length,UI.va?esc(UI.va):g.size+' asesores')}</div>
  ${todas.length?`<div class="card"><h3>Visitas por asesor <small>(clic para filtrar)</small></h3>${[...g].sort((a,b)=>b[1]-a[1]).map(([k,n])=>`<div class="row hb" data-f="va:${esc(k)}" data-tip="${esc(k)}|${n} visitas"><span>${esc(k)}</span><div class="bar"><i style="width:${n/top*100}%;background:#0f6b52"></i></div><em>${n}</em></div>`).join('')}</div>`:''}
  ${l.some(x=>x.acc)?(()=>{const con=l.filter(x=>x.acc),c=new Map();con.forEach(x=>x.acc.split(' | ').forEach(a=>c.set(a,(c.get(a)||0)+1)));return `<div class="card"><h3>Acciones realizadas <small>(en ${con.length} visitas con checklist)</small></h3>${[...c].sort((a,b)=>b[1]-a[1]).map(([a,n])=>`<div class="row hb"><span>${esc(a)}</span><div class="bar"><i style="width:${n/con.length*100}%;background:#0f6b52"></i></div><em>${pct(n/con.length)}</em></div>`).join('')}</div>`})():''}
  <div class="card"><h3>Visitas registradas</h3><p><button data-vr>Actualizar</button> <button data-vx>Exportar</button> <a class="boton" href="${esc(VIS.hoja)}" target="_blank" rel="noopener">Abrir en Google Sheets</a></p>
  ${l.length?`<div class="sc"><table><tr><th>Fecha y hora</th><th>Asesor</th><th>Cliente</th><th>Atendió</th><th>Resultado</th><th>Acciones realizadas</th><th>Próxima visita</th><th>Logro</th><th>Pendientes</th><th>Observación</th><th>Ubicación</th></tr>${l.slice(0,100).map(x=>`<tr><td>${esc(x.fh.slice(0,16))}</td><td>${esc(x.asesor)}</td><td><b>${esc(x.cliente)}</b></td><td>${esc(x.atiende)}</td><td>${esc(x.res)||'—'}</td><td class="nov">${x.acc?x.acc.split(' | ').map(a=>'✓ '+esc(a)).join('<br>'):'—'}</td><td>${esc(x.prox)||'—'}</td><td class="nov">${esc(x.logro)}</td><td class="nov">${esc(x.pend)}</td><td class="nov">${esc(x.obs)}</td><td><a href="https://www.google.com/maps?q=${x.lat},${x.lng}" target="_blank" rel="noopener">Ver mapa</a><br><small>±${esc(x.prec)} m</small></td></tr>`).join('')}</table></div>${l.length>100?'<p class="nota">Se muestran las 100 más recientes.</p>':''}`:'<p>Todavía no hay visitas registradas.</p>'}</div>`;
}
document.addEventListener('click',e=>{
  if(e.target.closest('[data-vr]')){visErr='';if(VIS)VIS.t=0;else render(true);cargarVisitas()}
  if(e.target.closest('[data-vc]')){const i=$('#venlace');i.select();navigator.clipboard?.writeText(i.value).catch(()=>document.execCommand('copy'));e.target.textContent='Copiado ✓'}
  if(e.target.closest('[data-vx]'))csv('visitas.csv',[['Fecha y hora','Asesor','Cliente','Atendió','Logro','Pendientes','Observación','Latitud','Longitud','Precisión (m)','Resultado','Acciones realizadas','Próxima visita'],...VIS.registros.map(vfila).filter(x=>!UI.va||x.asesor===UI.va).map(x=>[x.fh,x.asesor,x.cliente,x.atiende,x.logro,x.pend,x.obs,String(x.lat),String(x.lng),x.prec,x.res,x.acc,x.prox])]);
});
/* ---------- v28: accesos por persona, promesas de pago, cierres de mes y vista del asesor ---------- */
let YO=null,PROM=null,promCarg=false,promErr='',CIE=null,cieCarg=false,cieErr='',USR=null,ACC=null,usrCarg=false,usrErr='',RES=null,nuevaClave=null,pubMsg=null;
const esAdmin=()=>!YO||YO.rol==='admin',esGestor=()=>!YO||YO.rol!=='asesor';
const hoyBog=(mas=0)=>new Date(Date.now()+mas*864e5).toLocaleDateString('en-CA',{timeZone:'America/Bogota'});
const ERRK={permiso:'Su acceso no permite esta acción',datos:'Revise los datos del formulario',clave:'Su clave ya no es válida',grande:'El resumen es demasiado grande',accion:'El servicio aún no está actualizado',existe:'Ya existe una persona con esa cédula',credenciales:'La clave actual no es correcta',corta:'La clave debe tener mínimo 6 caracteres',bloqueado:'Demasiados intentos. Espere 15 minutos.'};
async function enviarK(d){
  const r=await fetch(SERV(),{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({k:clave,...d})});
  const j=await r.json();if(j.error)throw new Error(ERRK[j.error]||j.error);return j;
}
const enlaceBase=()=>location.origin+location.pathname.replace(/[^/]*$/,'');
async function identificar(){
  if(YO||!clave||!SERV())return;
  const y=await pedir({accion:'yo'});
  if(!y.rol)return; // servicio anterior: se comporta como llave maestra
  YO=y;try{$('#salir').title='Sesión de '+y.nombre}catch{}
  if(y.rol==='asesor'){document.body.classList.add('asesor');await copia('clear');M=null;CAR=null;HS=null}
}
async function modoAsesor(){
  const [r,p]=await Promise.all([pedir({accion:'resumen'}),pedir({accion:'promesas'})]);
  PROM=p.promesas||[];RES=r;
  $('#empty').hidden=true;$('#app').hidden=false;
  $('#view').innerHTML=vAsesor();
  status(`Sesión de ${YO.nombre} · resumen del ${RES.actualizado||'—'} · revisado ${new Date().toLocaleTimeString('es-CO',{hour:'2-digit',minute:'2-digit'})}`);
}
/* ----- promesas ----- */
function cargarProm(){if(promCarg)return;promCarg=true;pedir({accion:'promesas'}).then(d=>{PROM=d.promesas||[];promErr=''}).catch(e=>{promErr=e.message}).finally(()=>{promCarg=false;if(YO&&YO.rol==='asesor')$('#view').innerHTML=vAsesor();else render(true)})}
function clientesProm(){
  if(YO&&YO.rol==='asesor'){const r=RES&&RES.resumen;return r?[...(r.car||[]).map(c=>({k:c.k,t:c.t,v:c.neto})),...(r.plan||[]).filter(c=>c.k).map(c=>({k:c.k,t:c.t,v:0}))]:[]}
  if(!CAR)return [];return cclientes(cdocs(['ka','kv','ke','ks','kc','kn'])).filter(c=>c.neto>0).map(c=>({k:c.k,t:c.t,v:c.neto}));
}
function vPromForm(){
  const cl=clientesProm(),vistos=new Set();
  return `<div class="card"><h3>🤝 Registrar promesa de pago</h3><p>Quedan guardadas en la hoja “Promesas” del archivo de gestión.</p>
  <div class="frm"><label>Cliente<input id="pm-cli" list="pm-lista" placeholder="Escriba el nombre o el NIT" autocomplete="off"></label>
  <datalist id="pm-lista">${cl.filter(c=>!vistos.has(c.k)&&vistos.add(c.k)).map(c=>`<option value="${esc(c.k)} · ${esc(c.t.replace(/^\d+\s*/,''))}">${c.v?'Debe '+esc(short(c.v)):''}</option>`).join('')}</datalist>
  <label>Valor prometido<input id="pm-val" type="number" min="1" inputmode="numeric" placeholder="Ej. 1500000"></label>
  <label>Fecha prometida<input id="pm-fec" type="date" value="${hoyBog(3)}" min="${hoyBog()}"></label>
  <label>Nota<input id="pm-nota" maxlength="300" placeholder="Quién promete, cómo pagará…"></label></div>
  <p><button data-pm="crear" class="pri">Guardar promesa</button> <span id="pm-msg"></span></p></div>`;
}
function vPromTabla(){
  if(promErr)return `<div class="card warn"><p>No pude leer las promesas: ${esc(promErr)} <button data-pm="recargar">Reintentar</button></p></div>`;
  if(!PROM){cargarProm();return `<div class="card"><p>Cargando promesas…</p></div>`}
  const h=hoyBog(),l=[...PROM].sort((a,b)=>(a[8]==='Pendiente'?0:1)-(b[8]==='Pendiente'?0:1)||String(a[6]).localeCompare(String(b[6])));
  return `<div class="card"><h3>Promesas registradas <small>(${l.length})</small></h3>${l.length?`<div class="sc"><table><tr><th>Cliente</th><th>Valor</th><th>Fecha prometida</th><th>Registró</th><th>Nota</th><th>Estado</th><th></th></tr>
  ${l.map(r=>{const pend=r[8]==='Pendiente',venc=pend&&String(r[6])<h,hoy=pend&&String(r[6])===h;
    return `<tr><td>${esc(r[4])}<br><small>${esc(r[3])}</small></td><td>${money(r[5])}</td><td>${esc(r[6])} ${venc?'<span class="b r">Vencida</span>':hoy?'<span class="b y">Vence hoy</span>':''}</td><td>${esc(r[2])}<br><small>${esc(String(r[1]).slice(0,10))}</small></td><td>${esc(r[7])}</td>
    <td><span class="b ${r[8]==='Cumplida'?'g':r[8]==='Incumplida'?'r':'y'}">${esc(r[8])}</span></td>
    <td>${pend?`<button data-pm="Cumplida" data-id="${esc(r[0])}">✓ Cumplió</button> <button data-pm="Incumplida" data-id="${esc(r[0])}">✕ Incumplió</button> <button data-pm="Reprogramada" data-id="${esc(r[0])}">⏭ +3 días</button>`:''}</td></tr>`}).join('')}</table></div>`:'<p>Aún no hay promesas registradas.</p>'}</div>`;
}
function vPromesas(){
  if(!CAR)return sinCar();
  const l=PROM||[],h=hoyBog(),pend=l.filter(r=>r[8]==='Pendiente'),venc=pend.filter(r=>String(r[6])<h),cum=l.filter(r=>r[8]==='Cumplida'),inc=l.filter(r=>r[8]==='Incumplida');
  return `<div class="hero">${kpi('Promesas pendientes',pend.length,short(sum(pend,r=>+r[5]))+' prometidos')}${kpi('Vencidas sin cerrar',venc.length,short(sum(venc,r=>+r[5])),venc.length?'r':'')}${kpi('Cumplidas',cum.length,short(sum(cum,r=>+r[5])))}${kpi('Nivel de cumplimiento',cum.length+inc.length?pct(cum.length/(cum.length+inc.length)):'—',inc.length+' incumplidas')}</div>${vPromForm()}${vPromTabla()}${vMiClave()}`;
}
/* ----- vista del asesor ----- */
function vAsesor(){
  const r=RES&&RES.resumen;
  if(!r)return `<div class="card warn"><h3>Hola, ${esc(YO.nombre)}</h3><p>Todavía no hay un resumen publicado para usted. Coordinación lo publica después de cada actualización.</p></div>${vPromForm()}${vPromTabla()}${vMiClave()}`;
  return `<div class="card"><h3>Hola, ${esc(YO.nombre)} <small>${esc(r.p)} · datos al ${esc(r.corte)}</small></h3></div>
  <div class="hero">${kpi('Su meta',short(r.meta),esc(r.p))}${kpi('Lleva vendido',short(r.venta),pct(r.av)+' de su meta')}${kpi('Proyección al cierre',short(r.proy),pct(r.pp)+' de su meta')}${kpi('Necesita por día',short(r.dia),r.rest+' días hábiles por delante')}</div>
  <div class="card"><h3>🗺️ Clientes para visitar</h3>${(r.plan||[]).length?`<div class="sc"><table><tr><th>#</th><th>Cliente</th><th>Por qué visitarlo</th><th>Compra al mes</th><th>Última visita</th></tr>${r.plan.map((x,i)=>`<tr><td>${i+1}</td><td>${esc(x.t)}${x.tel?'<br><small>Tel. '+esc(x.tel)+'</small>':''}</td><td>${(x.m||[]).map(m=>`<div>${esc(m)}</div>`).join('')}</td><td>${short(x.prom)}</td><td>${x.dv==null?'Sin visita registrada':'hace '+x.dv+' d'}</td></tr>`).join('')}</table></div>`:'<p>No hay clientes priorizados por ahora.</p>'}</div>
  <div class="card"><h3>🧾 Sus clientes con deuda</h3>${(r.car||[]).length?`<div class="sc"><table><tr><th>Cliente</th><th>Debe</th><th>Días vencido</th><th>Teléfono</th></tr>${r.car.map(c=>`<tr><td>${esc(c.t)}</td><td>${money(c.neto)}</td><td>${c.dias>0?c.dias:'Al día'}</td><td>${esc(c.tel||'')}</td></tr>`).join('')}</table></div>`:'<p>Ninguno de sus clientes tiene deuda registrada.</p>'}</div>
  ${vPromForm()}${vPromTabla()}${vMiClave()}`;
}
/* ----- cierres de mes ----- */
function mesCierre(){const v=ym(M.corte);return Math.floor(v/12)+'-'+String(v%12+1).padStart(2,'0')}
function modeloCierre(){const d0=UI.day,sn=UI.sinSub;UI.day=null;UI.sinSub=false;setDay();const m=model();UI.day=d0;UI.sinSub=sn;setDay();return m}
function cargarCie(){if(cieCarg)return;cieCarg=true;pedir({accion:'cierres'}).then(d=>{CIE=d.cierres||[];cieErr=''}).catch(e=>{cieErr=e.message}).finally(()=>{cieCarg=false;render(true)})}
function filasCierre(){
  const m=modeloCierre();
  return [['total','Total','',m.t.meta,m.t.venta,m.t.av,m.t.com,m.t.comx],...m.puntos.filter(p=>p.meta).map(p=>['area',p.p,p.p,p.meta,p.venta,p.av,p.com,p.comx]),...m.lineas.filter(l=>l.meta&&!/vacante/i.test(l.n)).map(l=>['asesor',l.n,l.p,l.meta,l.venta,l.av,l.com,l.comx])];
}
function matrizCierres(tipo,meses){
  const nom=[...new Set(CIE.filter(r=>r[1]===tipo).map(r=>r[2]+'|'+r[3]))];
  return `<div class="sc"><table><tr><th>${tipo==='area'?'Área':'Asesor'}</th>${meses.map(m=>`<th>${m}</th>`).join('')}</tr>${nom.map(k=>{const [n,a]=k.split('|');return `<tr><td>${esc(n)}${tipo==='asesor'?'<br><small>'+esc(a)+'</small>':''}</td>${meses.map(m=>{const r=CIE.find(x=>x[0]===m&&x[1]===tipo&&x[2]===n&&x[3]===a);return `<td>${r?pct(+r[6]):'—'}</td>`}).join('')}</tr>`}).join('')}</table></div>`;
}
function vCierres(){
  if(!esGestor())return `<div class="card warn"><p>Esta sección es solo para coordinación.</p></div>`;
  if(cieErr)return `<div class="card warn"><p>No pude leer los cierres: ${esc(cieErr)} <button data-ci="recargar">Reintentar</button></p></div>`;
  if(!CIE){cargarCie();return `<div class="card"><p>Cargando cierres…</p></div>`}
  const meses=[...new Set(CIE.map(r=>String(r[0])))].sort(),tot=meses.map(m=>CIE.find(r=>String(r[0])===m&&r[1]==='total')).filter(Boolean),mes=mesCierre(),ya=meses.includes(mes);
  return `<div class="card"><h3>📚 Cierre de mes</h3><p>Guarda la foto del mes (meta, venta, cumplimiento y comisión por área y por asesor) para comparar mes contra mes. Si guarda otra vez el mismo mes, se reemplaza.</p>
  <p>Mes en pantalla: <b>${mes}</b> · corte ${dlabel(M.corte)} · día hábil ${M.trans} de ${M.total}. ${M.trans<M.total?'<span class="b y">El mes aún no termina</span>':'<span class="b g">Mes completo</span>'}${ya?' <span class="b n">Ya hay un cierre guardado de este mes</span>':''}</p>
  <p><button data-ci="guardar" class="pri">💾 Guardar cierre de ${mes}</button> <span id="ci-msg"></span></p></div>
  ${tot.length?`<div class="card"><h3>Comportamiento mensual</h3><div class="sc"><table><tr><th>Mes</th><th>Meta</th><th>Vendido</th><th>Cumplimiento</th><th>Variación de venta</th><th>Comisión real</th><th>Corte</th></tr>${tot.map((r,i)=>{const p=tot[i-1],v=p&&+p[5]?(+r[5]-+p[5])/+p[5]:null;return `<tr><td>${esc(r[0])}</td><td>${money(r[4])}</td><td>${money(r[5])}</td><td>${pct(+r[6])}</td><td>${v==null?'—':`<span style="color:${v>=0?'#0f6b52':'#d03b3b'}">${v>=0?'▲':'▼'} ${pct(Math.abs(v))}</span>`}</td><td>${money(r[7])}</td><td>${esc(r[9])}</td></tr>`}).join('')}</table></div></div>
  <div class="card"><h3>Cumplimiento por área</h3>${matrizCierres('area',meses)}</div><div class="card"><h3>Cumplimiento por asesor</h3>${matrizCierres('asesor',meses)}</div>`:'<div class="card"><p>Todavía no hay cierres guardados.</p></div>'}`;
}
/* ----- accesos (solo administrador) ----- */
function cargarUsr(){if(usrCarg)return;usrCarg=true;Promise.all([pedir({accion:'usuarios'}),pedir({accion:'accesos'})]).then(([u,a])=>{USR=u.usuarios||[];ACC=a.accesos||[];usrErr=''}).catch(e=>{usrErr=e.message}).finally(()=>{usrCarg=false;render(true)})}
const enlacePersona=k=>enlaceBase()+'#k='+k;
function armarResumenes(){
  const pls=planVisitas(8),debt=new Map(),res={};
  if(CAR)cclientes(cdocs(['ka','kv','ke','ks','kc','kn'])).forEach(c=>{if(c.neto>0)debt.set(c.k,c)});
  const cl=clientes();
  pls.forEach(pl=>{const l=pl.l,rest=M.rest||0;
    res[l.key]={n:l.n,p:l.p,meta:Math.round(l.meta),venta:Math.round(l.venta),av:l.av,proy:Math.round(l.proy),pp:l.pp,dia:Math.round(rest?Math.max(l.meta-l.venta,0)/rest:0),rest,corte:dlabel(M.corte),
      plan:pl.lista.map(x=>({k:x.c.k,t:x.c.t.replace(/^\d+\s*/,''),m:x.motivos.map(s=>s.replace(/[🟠🔴📉⏰🧾]/gu,'').trim()),prom:Math.round(x.c.prom),dv:x.dv,tel:x.d&&x.d.tel||''})),
      car:cl.filter(c=>c.linea===l.key&&debt.has(c.k)).map(c=>debt.get(c.k)).sort((a,b)=>b.neto-a.neto).slice(0,15).map(c=>({k:c.k,t:c.t.replace(/^\d+\s*/,''),neto:Math.round(c.neto),dias:c.dias,tel:c.tel||''}))}});
  return res;
}
/* ----- acciones ----- */
document.addEventListener('click',async e=>{
  const b=e.target.closest('[data-pm],[data-us],[data-ci],[data-pub]');if(!b)return;
  const msg=(id,t,mal)=>{const s=$('#'+id);if(s){s.textContent=t;s.style.color=mal?'#d03b3b':'#0f6b52'}else status(t,mal)};
  try{
    if(b.dataset.pm){
      const a=b.dataset.pm;
      if(a==='recargar'){promErr='';PROM=null;return YO&&YO.rol==='asesor'?cargarProm():render(true)}
      if(a==='crear'){
        const v=$('#pm-cli').value.trim(),i=v.indexOf(' · '),nit=i>0?v.slice(0,i):v,cli=i>0?v.slice(i+3):v;
        b.disabled=true;await enviarK({accion:'promesa_crear',nit,cliente:cli,valor:+$('#pm-val').value,fecha:$('#pm-fec').value,nota:$('#pm-nota').value});
        msg('pm-msg','Promesa guardada ✓');PROM=null;promErr='';cargarProm();return;
      }
      const o={accion:'promesa_estado',id:b.dataset.id,estado:a};if(a==='Reprogramada'){o.fecha=hoyBog(3)}
      b.disabled=true;await enviarK(o);PROM=null;cargarProm();return;
    }
    if(b.dataset.ci){
      if(b.dataset.ci==='recargar'){cieErr='';CIE=null;return render(true)}
      b.disabled=true;const r=await enviarK({accion:'cierre_guardar',mes:mesCierre(),corte:fecha(M.corte),filas:filasCierre()});
      msg('ci-msg','Cierre guardado ✓ ('+r.n+' filas)');CIE=null;cargarCie();return;
    }
    if(b.dataset.pub){
      b.disabled=true;const r=armarResumenes(),n=Object.keys(r).length;await enviarK({accion:'publicar_resumenes',resumenes:r});
      const us=(USR||[]).filter(u=>u.rol==='asesor'&&u.activo&&u.asesor&&r[u.asesor]);
      pubMsg=`<p><b>✓ ${n} resúmenes publicados.</b> Avise a cada asesor:</p><p>${us.length?us.map(u=>{const x=r[u.asesor],t=u.tel?u.tel.replace(/\D/g,'').replace(/^57/,''):'';
        return `<a class="btn" target="_blank" rel="noopener" href="https://wa.me/${t?'57'+t:''}?text=${encodeURIComponent(`Hola ${u.nombre}, ya está actualizado su seguimiento (corte ${x.corte}). Lleva ${pct(x.av)} de su meta y necesita vender ${short(x.dia)} por día. Su plan de visitas y su cartera están en su enlace personal. ¡A vender! 💪`)}">💬 ${esc(u.nombre)}</a> `}).join(''):'No hay asesores con acceso personal creados todavía.'}</p>`;
      USR=null;return cargarUsr();
    }
    if(b.dataset.us){
      const a=b.dataset.us;
      if(a==='recargar'){usrErr='';USR=null;return render(true)}
      if(a==='copiar'){const i=$('#uenlace');i.select();navigator.clipboard?.writeText(i.value).catch(()=>document.execCommand('copy'));b.textContent='Copiado ✓';return}
      if(a==='cerrar'){nuevaClave=null;return render(true)}
      if(a==='crear'){
        const o={accion:'usuario_crear',cedula:$('#u-ced').value,nombre:$('#u-nom').value,rol:$('#u-rol').value,asesor:$('#u-ase').value,tel:$('#u-tel').value};
        b.disabled=true;const r=await enviarK(o);nuevaClave={nombre:o.nombre,ced:r.id,codigo:r.codigo,tel:o.tel};USR=null;return cargarUsr();
      }
      const u=(USR||[]).find(x=>x.id===b.dataset.id);if(!u)return;
      b.disabled=true;
      if(a==='rotar'){const r=await enviarK({accion:'usuario_reset',id:u.id});nuevaClave={nombre:u.nombre,ced:u.id,codigo:r.codigo,tel:u.tel}}
      else await enviarK({accion:'usuario_editar',id:u.id,activo:a==='on'});
      USR=null;return cargarUsr();
    }
  }catch(x){b.disabled=false;msg(b.dataset.pm?'pm-msg':b.dataset.ci?'ci-msg':b.dataset.pub?'pub-msg':'us-msg',x.message,true)}
});
const nuevoAcc=()=>nuevaClave?`<div class="card lect" style="--c:#1baf7a"><h3>🔑 Acceso creado para ${esc(nuevaClave.nombre)}</h3><p>Entregue estos datos solo a esa persona. El código sirve <b>una sola vez</b> y no queda guardado en ninguna parte (solo su huella): con él la persona define su propia clave.</p>
  <p><b>Usuario (cédula):</b> ${esc(nuevaClave.ced)} &nbsp; <b>Código de activación:</b> <span style="font-size:1.4em;letter-spacing:3px">${esc(nuevaClave.codigo)}</span></p>
  <p>Debe entrar a <b>${esc(enlaceBase())}</b>, pulsar «Primera vez: activar mi cuenta», escribir su cédula, este código y elegir su clave.</p>
  <p>${nuevaClave.tel?`<a class="btn" target="_blank" rel="noopener" href="https://wa.me/57${esc(nuevaClave.tel.replace(/\D/g,'').replace(/^57/,''))}?text=${encodeURIComponent('Hola '+nuevaClave.nombre+', ya tiene acceso a su seguimiento de metas. Ingrese a '+enlaceBase()+' > "Primera vez: activar mi cuenta". Su usuario es su cédula ('+nuevaClave.ced+') y su código de activación es '+nuevaClave.codigo+'. Allí elige su propia clave.')}">💬 Enviar por WhatsApp</a> `:''}<button data-us="cerrar">Ya lo entregué</button></p></div>`:'';
function vMiClave(){
  if(!YO||!YO.id||YO.id==='maestra')return '';
  return `<div class="card"><h3>🔒 Cambiar mi clave</h3><div class="frm"><label>Clave actual<input id="mc-act" type="password" autocomplete="current-password"></label><label>Clave nueva (mínimo 6 caracteres)<input id="mc-nue" type="password" autocomplete="new-password"></label><label>Repetir clave nueva<input id="mc-rep" type="password" autocomplete="new-password"></label></div><p><button data-mc="1" class="pri">Cambiar clave</button> <span id="mc-msg"></span></p></div>`;
}
function vAccesos(){
  if(!esAdmin())return `<div class="card warn"><p>Esta sección es solo para el administrador.</p></div>`;
  if(usrErr)return `<div class="card warn"><p>No pude leer los accesos: ${esc(usrErr)} <button data-us="recargar">Reintentar</button></p></div>`;
  if(!USR){cargarUsr();return `<div class="card"><p>Cargando accesos…</p></div>`}
  const ls=model().lineas.filter(l=>l.meta&&!/vacante/i.test(l.n));
  return `${nuevoAcc()}<div class="card"><h3>🔐 Accesos por persona</h3><p>El <b>usuario es la cédula</b> y la <b>clave la define cada persona</b> la primera vez, con un código de activación que usted le entrega. <b>Administrador:</b> ve y gestiona todo. <b>Coordinación:</b> ve todo y guarda cierres y promesas. <b>Asesor:</b> solo ve su resumen, su plan de visitas, su cartera y sus promesas (el servidor no le entrega nada más). Cinco intentos fallidos bloquean la cédula 15 minutos.</p>
  <div class="frm"><label>Cédula (usuario)<input id="u-ced" inputmode="numeric" maxlength="15"></label><label>Nombre<input id="u-nom" maxlength="60"></label><label>Rol<select id="u-rol"><option value="asesor">Asesor</option><option value="coord">Coordinación</option><option value="admin">Administrador</option></select></label>
  <label>Asesor en el Panel (solo asesores)<select id="u-ase"><option value="">—</option>${ls.map(l=>`<option value="${esc(l.key)}">${esc(l.n)} · ${esc(l.p)}</option>`).join('')}</select></label><label>WhatsApp (opcional)<input id="u-tel" inputmode="tel" placeholder="3001234567"></label></div>
  <p><button data-us="crear" class="pri">Crear acceso</button> <span id="us-msg"></span></p></div>
  <div class="card"><h3>Personas con acceso <small>(${USR.length})</small></h3>${USR.length?`<div class="sc"><table><tr><th>Cédula</th><th>Nombre</th><th>Rol</th><th>Asesor</th><th>Estado</th><th>Último acceso</th><th></th></tr>${USR.map(u=>`<tr><td>${esc(u.id)}</td><td>${esc(u.nombre)}${u.tel?'<br><small>'+esc(u.tel)+'</small>':''}</td><td>${{admin:'Administrador',coord:'Coordinación',asesor:'Asesor'}[u.rol]||esc(u.rol)}</td><td>${esc((ls.find(l=>l.key===u.asesor)||{n:u.asesor}).n||'')}</td><td><span class="b ${!u.activo?'r':u.pendiente?'y':'g'}">${!u.activo?'Desactivado':u.pendiente?'Pendiente de activar':'Activo'}</span></td><td>${esc(u.ultimo||'Nunca')}</td><td><button data-us="rotar" data-id="${esc(u.id)}">🔄 Restablecer clave</button> <button data-us="${u.activo?'off':'on'}" data-id="${esc(u.id)}">${u.activo?'⏸ Desactivar':'▶ Activar'}</button></td></tr>`).join('')}</table></div>`:'<p>Aún no hay personas creadas. Mientras tanto sigue funcionando el enlace general.</p>'}</div>
  <div class="card"><h3>📤 Resumen para los asesores</h3><p>Después de actualizar la información, publique el resumen: cada asesor verá solo lo suyo y puede avisarles por WhatsApp.</p><p><button data-pub="1" class="pri">Publicar resúmenes ahora</button> <span id="pub-msg"></span></p>${pubMsg||''}</div>
  <div class="card"><h3>Últimos accesos</h3>${ACC&&ACC.length?`<div class="sc"><table><tr><th>Fecha</th><th>Persona</th><th>Rol</th><th>Acción</th></tr>${ACC.slice(0,30).map(a=>`<tr><td>${esc(a[0])}</td><td>${esc(a[2])}</td><td>${esc(a[3])}</td><td>${esc(a[4])}</td></tr>`).join('')}</table></div>`:'<p>Sin registros todavía.</p>'}</div>${vMiClave()}`;
}
/* ----- ingreso con cédula y clave ----- */
const ERRL={credenciales:'Cédula o clave incorrecta.',bloqueado:'Demasiados intentos fallidos. Espere 15 minutos.',pendiente:'Su cuenta aún no tiene clave: use «Primera vez: activar mi cuenta».',corta:'La clave debe tener mínimo 6 caracteres.',datos:'Revise los datos.'};
function pantallaLogin(msg,activar){
  $('#app').hidden=true;$('#empty').hidden=true;
  let L=$('#login');if(!L){L=document.createElement('div');L.id='login';L.className='card';$('#empty').before(L)}
  L.hidden=false;
  L.innerHTML=activar?`<h3>Activar mi cuenta</h3><p>Escriba su cédula, el código de activación que le entregó la administración y elija su clave.</p>${msg?`<p style="color:#d03b3b">${esc(msg)}</p>`:''}
  <div class="frm" style="max-width:460px"><label>Cédula<input id="lg-ced" inputmode="numeric" autocomplete="username"></label><label>Código de activación<input id="lg-cod" inputmode="numeric" autocomplete="off"></label><label>Elija su clave (mínimo 6 caracteres)<input id="lg-cla" type="password" autocomplete="new-password"></label><label>Repita su clave<input id="lg-rep" type="password" autocomplete="new-password"></label></div>
  <p><button class="pri" data-lg="activar">Activar e ingresar</button> <a href="#" data-lg="volver">Volver</a></p>`
  :`<h3>Ingrese a su seguimiento</h3>${msg?`<p style="color:#d03b3b">${esc(msg)}</p>`:'<p>Su usuario es su número de cédula.</p>'}
  <div class="frm" style="max-width:460px"><label>Cédula (usuario)<input id="lg-ced" inputmode="numeric" autocomplete="username"></label><label>Clave<input id="lg-cla" type="password" autocomplete="current-password"></label></div>
  <p><button class="pri" data-lg="entrar">Ingresar</button> <a href="#" data-lg="act">Primera vez: activar mi cuenta</a></p>`;
  L.querySelectorAll('input').forEach(i=>i.onkeydown=e=>{if(e.key==='Enter')L.querySelector('button.pri').click()});
}
async function enviarPub(d){const r=await fetch(SERV(),{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify(d)});return r.json()}
document.addEventListener('click',async e=>{
  const b=e.target.closest('[data-lg],[data-mc]');if(!b)return;e.preventDefault();
  if(b.dataset.mc){
    const m=t=>{const s=$('#mc-msg');s.textContent=t;s.style.color='#d03b3b'};
    try{
      if($('#mc-nue').value!==$('#mc-rep').value)return m('Las claves nuevas no coinciden.');
      b.disabled=true;const r=await enviarK({accion:'clave_cambiar',actual:$('#mc-act').value,nueva:$('#mc-nue').value});
      store.set('clave',r.token);clave=r.token;const s=$('#mc-msg');s.textContent='Clave cambiada ✓';s.style.color='#0f6b52';$('#mc-act').value=$('#mc-nue').value=$('#mc-rep').value='';b.disabled=false;
    }catch(x){b.disabled=false;m(x.message)}
    return;
  }
  const a=b.dataset.lg;
  if(a==='act')return pantallaLogin('',true);
  if(a==='volver')return pantallaLogin('');
  const ced=$('#lg-ced').value.replace(/\D/g,'');
  try{
    if(a==='activar'&&$('#lg-cla').value!==$('#lg-rep').value)return pantallaLogin('Las claves no coinciden.',true);
    b.disabled=true;
    const r=await enviarPub(a==='activar'?{accion:'activar',cedula:ced,codigo:$('#lg-cod').value,clave:$('#lg-cla').value}:{accion:'login',cedula:ced,clave:$('#lg-cla').value});
    if(!r.ok){pantallaLogin(ERRL[r.error]||'No fue posible ingresar.',a==='activar');return}
    store.set('clave',r.token);location.reload();
  }catch(x){b.disabled=false;pantallaLogin('No hay conexión con el servicio. Intente de nuevo.',a==='activar')}
});
/* ----- carta de metas ----- */
const CART={p:'0',m:'',cfg:Object.assign({empresa:'Distribuciones Johnson',lema:'Desde 1993',direccion:'',ciudad:'Medellín',firmante:'',cargoF:'Gerencia Comercial',escala:false,compromisos:[
  'Alcanzar o superar la meta de ventas asignada para el mes, realizando seguimiento diario a su avance.',
  'Brindar a sus clientes una atención oportuna y de calidad, cuidando la relación comercial de largo plazo.',
  'Gestionar activamente la cartera de sus clientes, procurando que los pagos se realicen dentro de los plazos acordados.',
  'Registrar de manera completa y oportuna sus visitas y gestiones comerciales en las herramientas dispuestas por la compañía.',
  'Reactivar a los clientes que han dejado de comprar y desarrollar nuevos clientes.',
  'Participar en las reuniones de seguimiento y comunicar con anticipación cualquier dificultad que afecte el cumplimiento.',
  'Actuar con ética, transparencia y espíritu de trabajo en equipo.'].join('\n')},store.get('carta',{}))};
function personasCarta(){
  const h=M&&M.metasHoja;if(!h)return [];
  const out=[];
  h.filas.forEach(f=>{
    const tot=/^total del punto/i.test(f.n),mm=f.n.match(/\(([^)]+)\)/);
    if(tot){if(!mm)return;out.push({nombre:mm[1].replace(/\s*\(líder\)/i,'').trim(),area:f.p,cargo:'Responsable del punto de venta '+f.p,v:f.v,punto:null});return}
    if(/vacante/i.test(f.n))return;
    const lid=/\(líder\)/i.test(f.n),tp=h.filas.find(x=>x.p===f.p&&/^total del punto/i.test(x.n));
    out.push({nombre:f.n.replace(/\s*\(líder\)/i,'').trim(),area:f.p,cargo:(lid?'Líder del equipo ':'Asesor comercial ')+'· '+f.p,v:f.v,punto:tp?tp.v:null});
  });
  return out.filter(p=>p.v.some(x=>x>0));
}
const MESES_ES=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
const fechaLarga=()=>{const d=new Date(new Date().toLocaleString('en-US',{timeZone:'America/Bogota'}));return d.getDate()+' de '+MESES_ES[d.getMonth()]+' de '+d.getFullYear()};
const mayus=t=>t.charAt(0).toUpperCase()+t.slice(1);
function cartaHTML(p,mi,c,logo){
  const h=M.metasHoja,mes=h.meses[mi],meta=p.v[mi],actual=mes.toLowerCase()===MESES_ES[ym(M.corte)%12]+' '+Math.floor(ym(M.corte)/12);
  const filas=[['Meta de ventas asignada a usted',money(meta)]];
  if(p.punto&&p.punto[mi])filas.push(['Meta total del punto de venta '+p.area,money(p.punto[mi])]);
  if(actual&&M.total){filas.push(['Días hábiles del mes',String(M.total)]);filas.push(['Venta diaria promedio requerida',money(meta/M.total)])}
  const esc_=(M.escala[p.area]||[]).filter(([t,r])=>r>0);
  const comp=c.compromisos.split('\n').map(s=>s.trim()).filter(Boolean);
  return `<div class="carta"><div class="mem">${logo?`<img src="${logo}" alt="">`:''}<div><b>${esc(c.empresa)}</b><span>${esc(c.lema)}</span></div></div>
  <p class="der">${esc(c.ciudad)}, ${fechaLarga()}</p>
  <p>Señor(a)<br><b>${esc(p.nombre.toUpperCase())}</b><br>${esc(p.cargo)}<br>${esc(c.empresa)}<br>Ciudad</p>
  <p><b>Asunto: Socialización de metas comerciales — ${esc(mayus(mes))}</b></p>
  <p>Respetado(a) ${esc(p.nombre)}:</p>
  <p>Reciba un cordial saludo. Con el propósito de mantener una comunicación clara y transparente sobre los objetivos de la compañía, nos permitimos socializar formalmente la meta de ventas asignada a usted para el mes de <b>${esc(mes)}</b>, la cual constituye el referente para el seguimiento de su gestión comercial durante el período.</p>
  <table class="mt">${filas.map(f=>`<tr><td>${esc(f[0])}</td><td><b>${esc(f[1])}</b></td></tr>`).join('')}</table>
  <p>Para el logro de este objetivo, la compañía espera de usted los siguientes compromisos:</p>
  <ol>${comp.map(s=>`<li>${esc(s)}</li>`).join('')}</ol>
  ${c.escala&&esc_.length?`<p>El reconocimiento por cumplimiento se liquidará conforme a la escala vigente para su área:</p><table class="mt"><tr><td><b>Cumplimiento de la meta</b></td><td><b>Reconocimiento sobre la venta</b></td></tr>${esc_.map(([t,r])=>`<tr><td>Desde el ${pct(t)}</td><td>${(r*100).toLocaleString('es-CO',{maximumFractionDigits:2})}%</td></tr>`).join('')}</table>`:''}
  <p>Su gestión es fundamental para alcanzar los resultados del período. Reiteramos nuestra disposición para acompañarle y apoyarle en lo que requiera, y agradecemos su compromiso y dedicación con la compañía.</p>
  <p>Atentamente,</p><div class="fir"><span></span><b>${esc(c.firmante||'______________________')}</b><br>${esc(c.cargoF)}<br>${esc(c.empresa)}</div>
  <div class="rec">Recibido y aceptado:<br><br>Firma: ______________________________ &nbsp; C.C.: ________________ &nbsp; Fecha: ____________</div>
  <div class="pie">${esc(c.empresa)}${c.direccion?' · '+esc(c.direccion):''}</div></div>`;
}
const CSS_CARTA=`.carta{font:13px/1.5 Georgia,'Times New Roman',serif;color:#1d2733;background:#fff;padding:36px 48px;max-width:780px;margin:0 auto;box-sizing:border-box}.carta .mem{display:flex;align-items:center;gap:16px;border-bottom:3px solid #104281;padding-bottom:10px;margin-bottom:22px}.carta .mem img{height:64px}.carta .mem b{display:block;font-size:22px;color:#104281;letter-spacing:.5px}.carta .mem span{font-size:12px;color:#6b7785;font-style:italic}.carta .der{text-align:right}.carta p{margin:0 0 12px;text-align:justify}.carta ol{margin:0 0 12px;padding-left:22px}.carta li{margin-bottom:4px;text-align:justify}.carta table.mt{border-collapse:collapse;margin:4px 0 14px;width:100%}.carta .mt td{border:1px solid #b9c3cf;padding:6px 10px}.carta .mt tr td:first-child{background:#eef3f9;width:60%}.carta .fir{margin-top:34px}.carta .fir span{display:block;width:240px;border-top:1px solid #1d2733;margin-bottom:4px}.carta .rec{margin-top:26px;border:1px dashed #9aa6b4;padding:10px 12px;font-size:12px}.carta .pie{margin-top:22px;border-top:1px solid #b9c3cf;padding-top:6px;text-align:center;font-size:11px;color:#6b7785}`;
let logoURL=null;
async function logoData(){if(logoURL!==null)return logoURL;try{const b=await (await fetch('logo.jpg')).blob();logoURL=await new Promise(r=>{const f=new FileReader();f.onload=()=>r(f.result);f.readAsDataURL(b)})}catch{logoURL=''}return logoURL}
function leerCarta(){
  const c=CART.cfg;['empresa','lema','direccion','ciudad','firmante','cargoF','compromisos'].forEach(k=>{const el=$('#ct-'+k);if(el)c[k]=el.value});const e=$('#ct-escala');if(e)c.escala=e.checked;store.set('carta',c);
  CART.p=$('#ct-p').value;CART.m=$('#ct-m').value;
}
function seleccionCarta(){
  const ps=personasCarta(),mes=+CART.m;
  const lista=CART.p==='all'?ps.map((p,i)=>({p,i})).filter(x=>x.p.v[mes]>0):[{p:ps[+CART.p],i:+CART.p}].filter(x=>x.p&&x.p.v[mes]>0);
  return lista.map(x=>x.p);
}
async function pintarCarta(){
  leerCarta();const lg=await logoData(),sel=seleccionCarta(),box=$('#ct-prev');if(!box)return;
  box.innerHTML=sel.length?`<style>${CSS_CARTA}</style>${cartaHTML(sel[0],+CART.m,CART.cfg,lg)}${sel.length>1?`<p class="np"><b>Se generarán ${sel.length} cartas</b> (una por persona, cada una en su hoja). Arriba ve la primera como muestra.</p>`:''}`:'<p>Esa persona no tiene meta asignada para el mes elegido.</p>';
}
function vCarta(){
  const h=M.metasHoja;
  if(!h)return `<div class="card warn"><h3>✉️ Carta de metas</h3><p>No encontré la hoja «metas» en el archivo de seguimiento, que es la fuente de las metas de cada persona.</p></div>`;
  const ps=personasCarta(),c=CART.cfg;
  if(!CART.m){const hoy=MESES_ES[ym(M.corte)%12]+' '+Math.floor(ym(M.corte)/12);const i=h.meses.findIndex(x=>x.toLowerCase()===hoy);CART.m=String(i>=0?i:0)}
  setTimeout(pintarCarta,0);
  return `<div class="card"><h3>✉️ Carta de metas del mes</h3><p>Genera una carta formal con membrete que socializa la meta de la persona elegida para el mes elegido, tomada de la hoja «metas», junto con los compromisos. Puede editar todo el texto antes de imprimir.</p>
  <div class="frm" id="ct-form"><label>Persona<select id="ct-p"><option value="all" ${CART.p==='all'?'selected':''}>— Todo el equipo (una carta por persona) —</option>${ps.map((p,i)=>`<option value="${i}" ${String(i)===CART.p?'selected':''}>${esc(p.nombre)} · ${esc(p.area)}</option>`).join('')}</select></label>
  <label>Mes<select id="ct-m">${h.meses.map((m,i)=>`<option value="${i}" ${String(i)===CART.m?'selected':''}>${esc(m)}</option>`).join('')}</select></label>
  <label>Empresa (membrete)<input id="ct-empresa" value="${esc(c.empresa)}"></label><label>Lema<input id="ct-lema" value="${esc(c.lema)}"></label><label>Dirección / teléfono (pie, opcional)<input id="ct-direccion" value="${esc(c.direccion)}"></label><label>Ciudad<input id="ct-ciudad" value="${esc(c.ciudad)}"></label>
  <label>Firma: nombre<input id="ct-firmante" value="${esc(c.firmante)}" placeholder="Nombre de quien firma"></label><label>Firma: cargo<input id="ct-cargoF" value="${esc(c.cargoF)}"></label></div>
  <label style="display:block;margin:8px 0">Compromisos (uno por línea)<textarea id="ct-compromisos" rows="7" style="width:100%;padding:9px;border:1px solid #c7d0db;border-radius:8px;font:inherit">${esc(c.compromisos)}</textarea></label>
  <label><input type="checkbox" id="ct-escala" ${c.escala?'checked':''}> Incluir la escala de reconocimiento (comisión) de su área</label>
  <p><button class="pri" data-ct="imprimir">🖨️ Imprimir / guardar PDF</button> <button data-ct="word">⬇ Descargar para Word</button></p></div>
  <div class="card"><div id="ct-prev" style="background:#e8edf3;padding:12px;border-radius:8px;overflow:auto"><p>Preparando la carta…</p></div></div>`;
}
document.addEventListener('input',e=>{if(e.target.closest('#ct-form,#ct-compromisos,#ct-escala'))pintarCarta()});
document.addEventListener('change',e=>{if(e.target.closest('#ct-form,#ct-escala'))pintarCarta()});
document.addEventListener('click',async e=>{
  const b=e.target.closest('[data-ct]');if(!b)return;
  leerCarta();const lg=await logoData(),sel=seleccionCarta();if(!sel.length)return;
  const cuerpo=sel.map(p=>cartaHTML(p,+CART.m,CART.cfg,lg)).join('<div style="page-break-after:always"></div>');
  const doc=`<!DOCTYPE html><html><head><meta charset="utf-8"><title>Carta de metas</title><style>@page{size:letter;margin:14mm}body{margin:0}${CSS_CARTA}.carta{max-width:none;padding:0}</style></head><body>${cuerpo}</body></html>`;
  if(b.dataset.ct==='word'){
    const a=document.createElement('a');a.href=URL.createObjectURL(new Blob(['﻿',doc],{type:'application/msword'}));a.download='Carta de metas '+(sel.length>1?'equipo':sel[0].nombre)+' '+M.metasHoja.meses[+CART.m]+'.doc';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),5000);return;
  }
  const f=document.createElement('iframe');f.style.cssText='position:fixed;right:0;bottom:0;width:0;height:0;border:0';document.body.append(f);
  f.contentDocument.open();f.contentDocument.write(doc);f.contentDocument.close();
  setTimeout(()=>{f.contentWindow.focus();f.contentWindow.print();setTimeout(()=>f.remove(),60000)},400);
});
arrancar();
