/* Maestro Agro — Manejo agronómico (antes "bitácora").
 * Muestra lo que se va registrando en la planilla "Registro de campo"
 * (Registro, Movimientos de rollos, Stand de plantas) y las aplicaciones
 * del Excel MAESTRO_APLICACIONES, por campo y por lote. Solo lectura. */
(function(){
  const C_KEY='mecchia_manejo_cache_v1';
  const REG_URL='https://docs.google.com/spreadsheets/d/149F_DpES6fHazGFucA8TuK7mwej1BJTz2mEnZ6aJ7-o/edit';
  const $=id=>document.getElementById(id);
  const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const norm=s=>String(s??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').toLowerCase().trim();
  const num=v=>{if(typeof v==='number')return v;let s=String(v??'').trim().replace(/\s/g,'').replace(/[^\d,.\-]/g,'');if(!s)return NaN;
    if(s.includes(',')&&s.includes('.'))s=s.lastIndexOf(',')>s.lastIndexOf('.')?s.replace(/\./g,'').replace(',','.'):s.replace(/,/g,'');
    else if(s.includes(','))s=s.replace(',','.');const n=Number(s);return isFinite(n)?n:NaN;};
  const nf=(v,d=0)=>isFinite(v)?v.toLocaleString('es-AR',{minimumFractionDigits:d,maximumFractionDigits:d}):'–';
  const nq=v=>isFinite(v)?v.toLocaleString('es-AR',{maximumFractionDigits:v<10?2:1}):'–';
  function pd(v){
    if(v==null||v==='')return null;
    let m=String(v).match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);if(m)return new Date(+m[1],m[2]-1,+m[3]);
    m=String(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);if(m)return new Date(+m[3]<100?2000+ +m[3]:+m[3],m[2]-1,+m[1]);
    return null;
  }
  const fd=d=>d?d.toLocaleDateString('es-AR',{day:'2-digit',month:'2-digit',year:'2-digit'}):'s/f';
  const cap=s=>{s=String(s||'').trim().toLowerCase();return s.charAt(0).toUpperCase()+s.slice(1);};
  const loteL=l=>{l=String(l||'').trim();return /^\d+$/.test(l)?'L'+l:l.toUpperCase();};
  const key=(campo,lote)=>lote?`${cap(campo)} ${loteL(lote)}`:`${cap(campo)} · Establecimiento`;
  const kind=t=>{const n=norm(t);return n.startsWith('aplic')?'apl':n.startsWith('monit')?'mon':'otra';};
  const isOpen=r=>!!r.pend&&(!r.estado||norm(r.estado)==='pendiente');

  // Lee una hoja (primera fila = encabezados) a objetos por nombre de columna.
  function hoja(values){
    if(!Array.isArray(values)||values.length<2)return[];
    const h=values[0].map(norm);
    return values.slice(1).filter(r=>r&&r.some(c=>String(c).trim()!=='')).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]);return o;});
  }
  const g=(o,...ks)=>{for(const k of ks){const n=norm(k);if(o[n]!==undefined&&o[n]!=='')return o[n];const f=Object.keys(o).find(x=>x.startsWith(n));if(f&&o[f]!=='')return o[f];}return'';};

  let D=null;try{D=JSON.parse(localStorage.getItem(C_KEY)||'null');}catch(e){D=null;}
  const S={campo:'Todos',tarea:'Todas',lote:null};

  function datos(){
    const reg=hoja(D&&D.registro).map((o,i)=>({i,fecha:pd(g(o,'Fecha')),campo:cap(g(o,'Campo')),lote:loteL(g(o,'Lote')),cultivo:g(o,'Cultivo'),tarea:g(o,'Tarea'),fen:g(o,'Estado fenológico'),obs:g(o,'Observaciones'),pend:g(o,'Tarea pendiente'),estado:String(g(o,'Estado')).trim(),cierre:pd(g(o,'Fecha cierre'))})).filter(r=>r.fecha||r.campo);
    reg.forEach(r=>r.k=key(r.campo,r.lote));
    const rol=hoja(D&&D.rollos).map(o=>({fecha:pd(g(o,'Fecha')),campo:cap(g(o,'Campo')),lote:loteL(g(o,'Lote')),mov:g(o,'Tipo de movimiento','Movimiento'),cant:g(o,'Cantidad'),tipo:g(o,'Tipo de rollo'),obs:g(o,'Observaciones')}));
    const std=hoja(D&&D.stand).map(o=>({fecha:pd(g(o,'Fecha')),campo:cap(g(o,'Campo')),lote:loteL(g(o,'Lote')),cultivo:g(o,'Cultivo'),dds:num(g(o,'DDS')),siembra:pd(g(o,'Fecha siembra')),surco:num(g(o,'Distancia surcos')),dens:num(g(o,'Densidad sembrada')),punto:g(o,'Punto'),srk:g(o,'Surco'),m:num(g(o,'Metros evaluados')),pl:num(g(o,'Plantas')),cv:num(g(o,'CV')),normales:num(g(o,'Dist. normales')),obs:g(o,'Observaciones')})).filter(r=>r.fecha&&isFinite(r.pl)&&isFinite(r.m));
    std.forEach(r=>r.k=key(r.campo,r.lote));
    const mo=window.MAESTRO_ONLINE&&window.MAESTRO_ONLINE();
    const apl=((mo&&mo.filas)||[]).map(f=>({...f,campo:cap(f.estab),k:key(f.estab,f.lote),fechaD:pd(f.fecha)}));
    return{reg,rol,std,apl};
  }

  function chips(el,opts,cur,on){el.innerHTML=opts.map(o=>`<button type="button" class="${o===cur?'on':''}" data-v="${esc(o)}">${esc(o)}</button>`).join('');el.onclick=e=>{const b=e.target.closest('button');if(b)on(b.dataset.v);};}

  window.mjRender=function(){
    if(!$('manejo'))return;
    const {reg,rol,std,apl}=datos();
    const campos=['Todos',...[...new Set(reg.map(r=>r.campo).concat(apl.map(a=>a.campo)).filter(Boolean))].sort()];
    const tareas=['Todas',...[...new Set(reg.map(r=>r.tarea).filter(Boolean))].sort()];
    chips($('mj-campo'),campos,S.campo,v=>{S.campo=v;S.lote=null;mjRender();});
    chips($('mj-tarea'),tareas,S.tarea,v=>{S.tarea=v;mjRender();});
    const enCampo=r=>S.campo==='Todos'||r.campo===S.campo;
    const enLote=r=>!S.lote||r.k===S.lote;
    const rows=reg.filter(r=>enCampo(r)&&(S.tarea==='Todas'||norm(r.tarea)===norm(S.tarea)));

    // Resumen
    const apps=new Set(apl.filter(a=>enCampo(a)&&enLote(a)).map(a=>a.camp+'|'+a.fecha+'|'+a.nap+'|'+a.k)).size;
    const vis=rows.filter(enLote);
    $('mj-kpis').innerHTML=[[vis.length,'Registros'],[vis.filter(r=>kind(r.tarea)==='mon').length,'Monitoreos'],[apps,'Aplic. en el Excel'],[reg.filter(r=>enCampo(r)&&enLote(r)&&isOpen(r)).length,'Pendientes']]
      .map(([v,t],i)=>`<div class="mj-kpi${i===3&&v?' warn':''}"><b>${v}</b><span>${t}</span></div>`).join('');

    // Lotes
    const lotes={};
    reg.filter(enCampo).forEach(r=>{(lotes[r.k]=lotes[r.k]||{reg:[],apl:new Set(),cult:new Set()}).reg.push(r);if(r.cultivo)lotes[r.k].cult.add(r.cultivo);});
    apl.filter(enCampo).forEach(a=>{const L=lotes[a.k]=lotes[a.k]||{reg:[],apl:new Set(),cult:new Set()};L.apl.add(a.camp+'|'+a.fecha+'|'+a.nap);if(a.cult)L.cult.add(a.cult);});
    const ks=Object.keys(lotes).sort((a,b)=>a.localeCompare(b,'es',{numeric:true}));
    const hoy=new Date();hoy.setHours(0,0,0,0);
    $('mj-lotes').innerHTML=ks.map(k=>{const L=lotes[k];const ult=L.reg.slice().sort((a,b)=>(b.fecha||0)-(a.fecha||0))[0];const p=L.reg.filter(isOpen).length;
      return`<button type="button" class="mj-lote${S.lote===k?' on':''}" data-k="${esc(k)}"><b>${esc(k)}</b><small>${esc([...L.cult].join(' · '))}</small>
        <span class="mj-cnt">${L.reg.filter(r=>kind(r.tarea)==='mon').length} monit. · ${L.apl.size} aplic.</span>
        <span class="mj-ult">${ult?'Último registro '+fd(ult.fecha):'Sin registros de campo'}</span>${p?`<span class="mj-pill">${p} pendiente${p>1?'s':''}</span>`:''}</button>`;}).join('')||'<div class="hist-empty">Sin lotes con registros.</div>';
    $('mj-lotes').onclick=e=>{const b=e.target.closest('[data-k]');if(b){S.lote=S.lote===b.dataset.k?null:b.dataset.k;mjRender();}};
    $('mj-todos').style.display=S.lote?'':'none';

    // Pendientes
    const pl=reg.filter(r=>enCampo(r)&&enLote(r)&&isOpen(r)).sort((a,b)=>(a.fecha||0)-(b.fecha||0));
    $('mj-pend').innerHTML=pl.map(r=>`<div class="mj-pend"><b>${esc(r.pend)}</b><small>${esc(r.k)} · anotado el ${fd(r.fecha)}</small></div>`).join('')||'<div class="mj-empty">Sin pendientes.</div>';

    // Registros
    const tl=rows.filter(enLote).sort((a,b)=>(b.fecha||0)-(a.fecha||0)||b.i-a.i);
    $('mj-hist-t').textContent=S.lote?'Registros de '+S.lote:'Registros de campo';
    $('mj-hist').innerHTML=tl.slice(0,S.lote?500:80).map(r=>{const k=kind(r.tarea);return`<div class="mj-it"><div class="mj-d">${fd(r.fecha)}</div><div class="mj-w">
      <span class="mj-tag ${k}">${esc(r.tarea||'Registro')}</span>${S.lote?'':`<b>${esc(r.k)}${r.cultivo?' · '+esc(r.cultivo):''}</b>`}
      ${r.fen?`<span>Estado fenológico: ${esc(r.fen)}</span>`:''}${r.obs?`<span>${esc(r.obs)}</span>`:''}
      ${r.pend?(isOpen(r)?`<span class="mj-venc">Pendiente: ${esc(r.pend)}</span>`:`<span class="mj-ok">${esc(r.estado)}${r.cierre?' '+fd(r.cierre):''}: ${esc(r.pend)}</span>`):''}</div></div>`;}).join('')
      +(!S.lote&&tl.length>80?'<div class="mj-empty">Se muestran los 80 más recientes. Tocá un lote para ver todo.</div>':'')||'<div class="mj-empty">Sin registros para este filtro.</div>';

    // Aplicaciones del Excel
    const mo=window.MAESTRO_ONLINE&&window.MAESTRO_ONLINE();
    const ga={};apl.filter(a=>enCampo(a)&&enLote(a)).forEach(a=>{const kk=a.camp+'|'+a.fecha+'|'+a.nap+'|'+a.k;(ga[kk]=ga[kk]||[]).push(a);});
    const gl=Object.values(ga).sort((a,b)=>(b[0].fecha||'').localeCompare(a[0].fecha||''));
    $('mj-apl-t').textContent=S.lote?'Aplicaciones de '+S.lote:'Aplicaciones (Excel MAESTRO)';
    $('mj-apl').innerHTML=!mo?'<div class="mj-empty">Las aplicaciones aparecen cuando la app lee el Excel MAESTRO_APLICACIONES.</div>'
      :gl.slice(0,S.lote?300:40).map(x=>{const a=x[0];const est=norm(a.est);return`<div class="mj-it"><div class="mj-d">${fd(a.fechaD)}</div><div class="mj-w">
        <span class="mj-tag apl">${esc(a.obj||'Aplicación')} · N° ${esc(a.nap)} · <span class="mj-est ${est.startsWith('realiz')?'ok':est.startsWith('anul')?'anu':'pen'}">${esc(a.est||'s/estado')}</span></span>
        ${S.lote?'':`<b>${esc(a.k)}${a.cult?' · '+esc(a.cult):''}</b>`}<span>${nq(a.sup)} ha</span>
        <span>${x.slice().sort((p,q)=>(p.orden||99)-(q.orden||99)).map(p=>`${esc(p.prod)} ${nq(p.dosis)} ${esc(p.uni)}`).join(' + ')}</span></div></div>`;}).join('')
        +(!S.lote&&gl.length>40?'<div class="mj-empty">Se muestran las 40 más recientes. Tocá un lote para ver todas.</div>':'')||'<div class="mj-empty">Sin aplicaciones del Excel para este filtro.</div>';

    // Stand de plantas
    const sg={};std.filter(r=>enCampo(r)&&enLote(r)).forEach(r=>{const kk=+r.fecha+'|'+r.k;(sg[kk]=sg[kk]||[]).push(r);});
    $('mj-stand').innerHTML=Object.keys(sg).sort((a,b)=>+b.split('|')[0]-+a.split('|')[0]).map(kk=>{const s=sg[kk],f=s[0];
      const prom=s.reduce((a,r)=>a+r.pl,0)/(s.reduce((a,r)=>a+r.m,0)*(f.surco/100))*1e4;const pct=prom/f.dens*100;
      const cls=p=>p>=90?'ok':p>=70?'mid':'low';
      const cv=s.reduce((a,r)=>a+(isFinite(r.cv)?r.cv:0),0)/s.length;
      return`<div class="mj-std"><b>${esc(f.k)} · ${esc(f.cultivo)} · ${fd(f.fecha)}</b><small>DDS ${nf(f.dds)} · surcos a ${nf(f.surco)} cm · sembrado ${nf(f.dens)} sem/ha · ${s.length} surcos</small>
        <div class="mj-std-k"><span><b class="${cls(pct)}">${nf(prom)}</b>pl/ha logradas</span><span><b class="${cls(pct)}">${nf(pct)}%</b>de lo sembrado</span><span><b>${nf(cv)}%</b>CV medio</span></div>
        <div class="qwrap"><table class="qtbl"><thead><tr><th>Punto</th><th class="num">Pl/ha</th><th class="num">%</th><th class="num">CV</th><th class="num">Normales</th></tr></thead><tbody>${s.map(r=>{const v=r.pl/(r.m*(r.surco/100))*1e4;return`<tr><td>${esc(r.punto)}${esc(r.srk)}</td><td class="num">${nf(v)}</td><td class="num ${cls(v/f.dens*100)}">${nf(v/f.dens*100)}%</td><td class="num">${nf(r.cv)}%</td><td class="num">${nf(r.normales,1)}%</td></tr>`;}).join('')}</tbody></table></div></div>`;}).join('')||'<div class="mj-empty">Sin conteos de stand para este filtro.</div>';

    // Rollos
    const rl=rol.filter(r=>enCampo(r)&&(!S.lote||key(r.campo,r.lote)===S.lote)).sort((a,b)=>(b.fecha||0)-(a.fecha||0));
    $('mj-rollos').innerHTML=rl.map(r=>`<div class="fz-mov"><div class="q ${norm(r.mov).startsWith('carga')||norm(r.mov).startsWith('venta')?'out':'in'}">${esc(r.cant)}</div><div class="m"><b>${fd(r.fecha)} · ${esc(r.mov)} · ${esc(r.tipo)}</b><br>${esc(key(r.campo,r.lote))}${r.obs?'<br>'+esc(r.obs):''}</div></div>`).join('')||'<div class="mj-empty">Sin movimientos para este filtro.</div>';

    if(D&&D.at&&!$('mj-info').dataset.busy)$('mj-info').textContent='Datos al '+new Date(D.at).toLocaleString('es-AR',{day:'2-digit',month:'2-digit',hour:'2-digit',minute:'2-digit'})+' · tocá ↻ para actualizar';
  };

  window.mjTodos=function(){S.lote=null;mjRender();};
  window.mjCargar=async function(){
    const inf=$('mj-info');
    if(!window.MAESTRO_API){inf.textContent='Falta conectar la planilla Registro de campo (se configura una sola vez).';mjRender();return;}
    const clave=window.maestroClave?window.maestroClave(true):'';
    if(!clave){inf.textContent='Falta la clave de Maestro Agro: tocá ↻ e ingresala.';mjRender();return;}
    inf.dataset.busy='1';inf.textContent='Actualizando…';
    try{
      const [r]=await Promise.all([fetch(window.MAESTRO_API+'?accion=registro&clave='+encodeURIComponent(clave)),window.maestroSync?window.maestroSync(false):null]);
      const j=await r.json();if(!j.ok){if(/clave/i.test(j.error||'')&&window.maestroClaveMala)window.maestroClaveMala();throw new Error(j.error);}
      j.at=new Date().toISOString();D=j;try{localStorage.setItem(C_KEY,JSON.stringify(j));}catch(e){}
      delete inf.dataset.busy;mjRender();
    }catch(e){delete inf.dataset.busy;mjRender();inf.textContent=(e&&/clave/i.test(e.message||'')?'La clave no es correcta; tocá ↻ para escribirla de nuevo. ':'')+(D?'Sin conexión: se muestran los últimos datos descargados.':'No se pudo leer la planilla Registro de campo.');}
  };
  window.MJ_REG_URL=REG_URL;
})();
