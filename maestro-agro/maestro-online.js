/* Maestro Agro — Recetas fitosanitarias en línea con MAESTRO_APLICACIONES.xlsx (Drive).
 * Lee el Excel a través del Apps Script (config.js: MAESTRO_API / MAESTRO_CLAVE),
 * actualiza Productos y Lotes, y reemplaza las recetas "del Excel" del historial,
 * consultas y costos. Las recetas armadas en la app no se tocan.
 * Sin señal usa la última lectura guardada en el celular. */
(function(){
  const CACHE_KEY='mecchia_maestro_online_v1';
  const LOTE_IDS_KEY='mecchia_lotes_excel_ids_v1';
  const XLSX_URLS=['https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js','https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js'];
  const $=id=>document.getElementById(id);
  const norm=s=>String(s??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').toLowerCase().trim();
  const num=v=>{if(typeof v==='number')return v;let s=String(v??'').trim().replace(/\s/g,'').replace(/[^\d,.\-]/g,'');if(!s)return NaN;
    if(s.includes(',')&&s.includes('.'))s=s.lastIndexOf(',')>s.lastIndexOf('.')?s.replace(/\./g,'').replace(',','.'):s.replace(/,/g,'');
    else if(s.includes(','))s=s.replace(',','.');const n=Number(s);return isFinite(n)?n:NaN;};
  function dkey(v){
    if(v==null||v==='')return '';
    if(typeof v==='number'){const d=new Date(Date.UTC(1899,11,30)+Math.round(v)*864e5);return d.toISOString().slice(0,10);}
    if(v instanceof Date&&!isNaN(v))return `${v.getFullYear()}-${String(v.getMonth()+1).padStart(2,'0')}-${String(v.getDate()).padStart(2,'0')}`;
    let m=String(v).match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);if(m)return `${m[1]}-${m[2].padStart(2,'0')}-${m[3].padStart(2,'0')}`;
    m=String(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);if(m){const y=+m[3]<100?2000+ +m[3]:+m[3];return `${y}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`;}
    return '';
  }

  /* ---------- lectura del Excel ---------- */
  let XL=null;
  function loadLib(){
    if(window.XLSX)return Promise.resolve(window.XLSX);
    if(XL)return XL;
    const add=u=>new Promise((ok,ko)=>{const s=document.createElement('script');s.src=u;s.onload=()=>window.XLSX?ok(window.XLSX):ko(new Error('lib'));s.onerror=()=>ko(new Error('lib'));document.head.appendChild(s);});
    XL=add(XLSX_URLS[0]).catch(()=>add(XLSX_URLS[1])).catch(e=>{XL=null;throw e;});
    return XL;
  }
  function table(X,ws,test){
    if(!ws)return{h:[],rows:[]};
    const a=X.utils.sheet_to_json(ws,{header:1,raw:true,defval:''});
    const hi=a.findIndex(test);if(hi<0)return{h:[],rows:[]};
    return{h:a[hi].map(norm),rows:a.slice(hi+1)};
  }
  const col=(h,...names)=>{for(const n of names){let i=h.findIndex(x=>x===norm(n));if(i<0)i=h.findIndex(x=>x.startsWith(norm(n)));if(i>=0)return i;}return -1;};
  const cell=(r,i)=>i<0?'':r[i];
  const txt=(r,i)=>String(cell(r,i)??'').trim();

  function parseWorkbook(X,wb){
    const ws=n=>wb.Sheets[wb.SheetNames.find(s=>norm(s)===norm(n))];
    // Productos
    const P=table(X,ws('Productos'),r=>r.some(c=>norm(c)==='nombre en planilla'));
    const pi={nom:col(P.h,'Nombre en planilla'),pa:col(P.h,'Principio activo'),form:col(P.h,'Formulación'),tipo:col(P.h,'Tipo'),dosis:col(P.h,'Dosis usada'),uni:col(P.h,'Unidad'),paso:col(P.h,'Paso de carga'),clase:col(P.h,'Clase tox'),banda:col(P.h,'Banda toxicol'),senasa:col(P.h,'N° SENASA'),precio:col(P.h,'Precio (US$'),um:col(P.h,'U.M. precio')};
    const productos=[];
    P.rows.forEach(r=>{const n=txt(r,pi.nom);if(!n)return;const pr=num(cell(r,pi.precio)),paso=num(cell(r,pi.paso));
      productos.push({n,pa:txt(r,pi.pa),f:txt(r,pi.form),t:txt(r,pi.tipo),d:txt(r,pi.dosis),u:txt(r,pi.uni),paso:isFinite(paso)?paso:null,tox:txt(r,pi.clase),banda:txt(r,pi.banda),senasa:txt(r,pi.senasa),pr:isFinite(pr)?pr:null,um:txt(r,pi.um)});});
    // Lotes
    const L=table(X,ws('Lotes'),r=>r.some(c=>norm(c)==='establecimiento')&&r.some(c=>norm(c).startsWith('superficie')));
    const li={e:col(L.h,'Establecimiento'),l:col(L.h,'Lote'),s:col(L.h,'Superficie'),c:col(L.h,'Cultivo')};
    const lotes=L.rows.filter(r=>txt(r,li.e)&&txt(r,li.l)).map(r=>({estab:txt(r,li.e),lote:txt(r,li.l),sup:num(cell(r,li.s)),cult:txt(r,li.c)}));
    // Maestro
    const M=table(X,ws('Maestro'),r=>r.some(c=>norm(c)==='producto')&&r.some(c=>norm(c)==='campana'));
    const h=M.h,mi={camp:col(h,'Campaña'),fecha:col(h,'Fecha'),syn:col(h,'SYNAGRO'),est:col(h,'Estado'),estab:col(h,'Establecimiento'),lote:col(h,'Lote'),cult:col(h,'Cultivo'),obj:col(h,'Objetivo'),nap:col(h,'N° aplic'),sup:col(h,'Sup. Aplic'),orden:col(h,'Orden'),prod:col(h,'Producto'),dosis:col(h,'Dosis/ha'),uni:col(h,'Unidad'),caudal:col(h,'Caudal'),rfd:col(h,'N° RFD')};
    const filas=[];
    M.rows.forEach(r=>{const pr=txt(r,mi.prod);if(!pr||(cell(r,mi.fecha)===''&&!txt(r,mi.lote)))return;
      filas.push({camp:txt(r,mi.camp),fecha:dkey(cell(r,mi.fecha)),syn:txt(r,mi.syn),est:txt(r,mi.est),estab:txt(r,mi.estab),lote:txt(r,mi.lote),cult:txt(r,mi.cult),obj:txt(r,mi.obj),nap:txt(r,mi.nap),sup:num(cell(r,mi.sup)),orden:num(cell(r,mi.orden)),prod:pr,dosis:num(cell(r,mi.dosis)),uni:txt(r,mi.uni),caudal:num(cell(r,mi.caudal)),rfd:txt(r,mi.rfd)});});
    return{productos,lotes,filas};
  }

  /* ---------- aplicar a la app ---------- */
  const BASE=PRODUCTOS_DB.slice();
  const FORM_MAP=f=>{if(typeof FT!=='undefined'&&FT.includes(f))return f;const n=norm(f);
    if(n.includes('corrector'))return 'Corrector/pH';if(/adj|aceite|adyuv|coadyuv|surfact|adherente/.test(n))return 'Adj/Aceite';if(/foliar|fertil/.test(n))return 'Fertilizante foliar';return f;};
  const CAT=t=>{const n=norm(t);if(n.startsWith('herbic'))return 'Herbicidas';if(n.startsWith('insectic'))return 'Insecticidas';if(n.startsWith('fungic'))return 'Fungicidas';if(/adyuv|coadyuv|corrector/.test(n))return 'Coadyuvantes';return 'Otros';};
  const loteNom=(e,l)=>`${String(e).trim().toUpperCase()}_${/^\d+$/.test(String(l).trim())?'L'+String(l).trim():String(l).trim().toUpperCase()}`;
  const ESTX=e=>{const n=norm(e);if(n.startsWith('realiz'))return 'realizada';if(n.startsWith('pend'))return 'pendiente';if(n.startsWith('anul'))return 'anulada';return 'programada';};
  const sval=v=>isFinite(v)?String(Math.round(v*10000)/10000):'';

  function loteIdMap(){try{return JSON.parse(localStorage.getItem(LOTE_IDS_KEY)||'{}');}catch(e){return{};}}
  function loteExcel(name,sup,cult,ids){
    let l=allLotes.find(x=>x.name===name);
    if(l)return l;
    if(ids[name]==null){const used=Object.values(ids);ids[name]=Math.max(999,...used)+1;}
    l={id:ids[name],name,ha:isFinite(sup)?sup:0,haM:isFinite(sup)?sup:undefined,cult:cult||'',f:name.startsWith('IRAZUSTA')?'i':'h',excel:true};
    allLotes.push(l);return l;
  }

  function aplicar(data){
    if(!data)return;
    // Productos: se reemplaza la lista (la del Excel es la vigente)
    if(data.productos&&data.productos.length){
      const nuevos=data.productos.map(p=>({n:p.n,pa:p.pa,f:FORM_MAP(p.f),t:p.t,d:p.d,u:p.u,paso:p.paso,tox:p.tox,banda:p.banda||'',senasa:p.senasa,pr:p.pr,um:p.um,c:CAT(p.t)}));
      // Los productos que la app traía y no están en el Excel quedan al final (nombres viejos de recetas guardadas).
      const ya=new Set(nuevos.map(x=>x.n.toLowerCase()));
      BASE.forEach(x=>{if(!ya.has(x.n.toLowerCase()))nuevos.push(x);});
      PRODUCTOS_DB.splice(0,PRODUCTOS_DB.length,...nuevos);
      PR.splice(0,PR.length,...nuevos.map(x=>x.n));
      const dl=$('dl-prod');if(dl&&dl.parentNode){dl.parentNode.remove();if(typeof ensureDatalists==='function')ensureDatalists();}
    }
    // Lotes: superficie y cultivo del Excel; los lotes nuevos del Excel se suman
    const ids=loteIdMap();
    (data.lotes||[]).forEach(x=>{const name=loteNom(x.estab,x.lote);const l=allLotes.find(z=>z.name===name);
      if(l){if(x.cult)l.cult=x.cult;if(isFinite(x.sup))l.haM=x.sup;}else loteExcel(name,x.sup,x.cult,ids);});
    // Recetas del Excel: una por Campaña + Fecha + Estado, un grupo por N° de aplicación
    const filas=data.filas||[];
    const by={};
    filas.forEach(f=>{const k=`${f.camp}|${f.fecha}|${ESTX(f.est)}`;(by[k]=by[k]||[]).push(f);});
    const arr=dbLoad();
    const previas=arr.filter(r=>r.origen==='maestro');
    const propias=arr.filter(r=>r.origen!=='maestro');
    const prevKey={},prevFecha={};previas.forEach(r=>{if(r.mkey)prevKey[r.mkey]=r;const k2=(r.campana||'')+'|'+(r.fecha||'');(prevFecha[k2]=prevFecha[k2]||[]).push(r);});
    const usados=new Set();
    let maxN=arr.reduce((a,r)=>Math.max(a,numVal(r.numReceta)),0);
    let t=Date.now();
    const ahora=new Date().toISOString();
    const nuevas=Object.keys(by).map(k=>{
      const fs=by[k],f0=fs[0],estado=ESTX(f0.est);
      let prev=prevKey[k];
      if(!prev||usados.has(prev.id))prev=(prevFecha[f0.camp+'|'+f0.fecha]||[]).find(r=>!usados.has(r.id));
      if(prev)usados.add(prev.id);
      const gmap={};fs.forEach(f=>{(gmap[f.nap||'1']=gmap[f.nap||'1']||[]).push(f);});
      const extra=[];
      const grupos=Object.keys(gmap).sort((a,b)=>a.localeCompare(b,'es',{numeric:true})).map((nap,gi)=>{
        const g=gmap[nap];const sel=[],sup={},cult={};
        g.forEach(f=>{const l=loteExcel(loteNom(f.estab,f.lote),f.sup,f.cult,ids);if(!sel.includes(l.id)){sel.push(l.id);if(isFinite(f.sup))sup[l.id]=sval(f.sup);cult[l.id]=f.cult||l.cult||'';if(l.excel&&!extra.find(e=>e.id===l.id))extra.push({id:l.id,name:l.name,ha:l.ha,f:l.f,cult:l.cult});}});
        const pm={};g.slice().sort((a,b)=>(a.orden||99)-(b.orden||99)).forEach(f=>{const kk=f.prod+'|'+f.dosis+'|'+f.uni;if(!pm[kk])pm[kk]=f;});
        const objs=[...new Set(g.map(f=>f.obj).filter(Boolean))];
        return{id:gi,nombre:'Aplicación '+nap,open:false,sel,sup,cult,objetivo:objs.join(' / '),nAplic:nap,rfd:(g.find(f=>f.rfd)||{}).rfd||'',synagro:g.some(f=>f.syn&&f.syn!=='0'),
          prods:Object.values(pm).map((f,pi)=>{const i=prodInfo(f.prod);return{id:pi,nombre:f.prod,dosis:sval(f.dosis),unidad:f.uni,form:(i&&FT.includes(i.f))?i.f:'',pc:'',pu:'L'};})};
      });
      const caudal=(fs.find(f=>isFinite(f.caudal))||{}).caudal;
      return{id:prev?prev.id:t++,savedAt:prev?prev.savedAt:ahora,creadaAt:prev?(prev.creadaAt||prev.savedAt):ahora,origen:'maestro',mkey:k,
        numReceta:prev&&prev.numReceta?prev.numReceta:String(++maxN).padStart(4,'0'),fecha:f0.fecha,campana:f0.camp,
        tipo:[...new Set(grupos.map(g=>g.objetivo).filter(Boolean))].join(' / '),boquilla:'',cono:isFinite(caudal)?sval(caudal):'',equipo:'',operario:'',asesor:'',indicaciones:'',
        observaciones:'Del Excel MAESTRO_APLICACIONES (se actualiza solo)',estado,
        aplicacion:estado==='realizada'?((prev&&prev.aplicacion)||{fecha:f0.fecha}):null,anulacion:estado==='anulada'?((prev&&prev.anulacion)||{fecha:f0.fecha,motivo:''}):null,
        grupos,lotesExtra:extra};
    }).sort((a,b)=>(b.fecha||'').localeCompare(a.fecha||''));
    try{localStorage.setItem(LOTE_IDS_KEY,JSON.stringify(ids));}catch(e){}
    if(filas.length)dbSave(propias.concat(nuevas));
    refrescarVistas();
  }

  function refrescarVistas(){
    // Si se está armando una receta nueva y su N° quedó tomado por una del Excel, se pasa al siguiente libre.
    try{const inp=$('num-receta');if(inp&&recetaActualId==null&&dbLoad().some(r=>r.numReceta===inp.value))inp.value=siguienteNumero();}catch(e){}
    try{actualizarBadge();}catch(e){}
    try{if(!$('modal-historial').classList.contains('hidden'))renderHistorial();}catch(e){}
    try{if(!$('modal-cons').classList.contains('hidden'))renderConsultas();}catch(e){}
    if(window.mjRender)try{window.mjRender();}catch(e){}
  }

  /* ---------- estado y sincronización ---------- */
  let D=null;try{D=JSON.parse(localStorage.getItem(CACHE_KEY)||'null');}catch(e){D=null;}
  window.MAESTRO_ONLINE=()=>D;
  const fdt=s=>s?new Date(s).toLocaleString('es-AR',{day:'2-digit',month:'2-digit',hour:'2-digit',minute:'2-digit'}):'';
  function info(t,kind){const el=$('mo-info');if(!el)return;el.innerHTML=t;el.className='mo-info'+(kind?' '+kind:'');}
  function infoBase(){
    if(!D)return window.MAESTRO_API?'Todavía no se leyó el Excel MAESTRO_APLICACIONES.':'Falta conectar el Excel MAESTRO_APLICACIONES (se configura una sola vez).';
    return `En línea con el Excel MAESTRO_APLICACIONES · guardado ${fdt(D.modificado)} · leído ${fdt(D.at)}`;
  }

  const CLAVE_KEY='mecchia_maestro_clave';
  window.maestroClave=function(pedir){
    let c=window.MAESTRO_CLAVE||localStorage.getItem(CLAVE_KEY)||'';
    if(!c&&pedir){c=(prompt('Clave de Maestro Agro (la que pusiste en el Apps Script):')||'').trim();if(c)try{localStorage.setItem(CLAVE_KEY,c);}catch(e){}}
    return c;
  };
  window.maestroClaveMala=function(){try{localStorage.removeItem(CLAVE_KEY);}catch(e){}};
  let corriendo=null;
  window.maestroSync=function(manual){
    if(corriendo)return corriendo;
    if(!window.MAESTRO_API){info(infoBase(),D?'':'warn');return Promise.resolve(false);}
    const clave=window.maestroClave(!!manual);
    if(!clave){info((D?'Se muestra la última lectura. ':'')+'Tocá <b>Actualizar del Excel</b> e ingresá la clave para leer el Excel en línea.','warn');return Promise.resolve(false);}
    info('Leyendo el Excel MAESTRO_APLICACIONES…');
    corriendo=(async()=>{
      try{
        const u=window.MAESTRO_API+'?accion=maestro&clave='+encodeURIComponent(clave)+(D&&D.modificado&&!manual?'&desde='+encodeURIComponent(D.modificado):'');
        const r=await fetch(u);const j=await r.json();
        if(!j.ok){if(/clave/i.test(j.error||''))window.maestroClaveMala();throw new Error(j.error||'error');}
        if(j.sinCambios){D.at=new Date().toISOString();guardar();info(infoBase(),'ok');return true;}
        const X=await loadLib();
        const wb=X.read(j.xlsx,{type:'base64'});
        const d=parseWorkbook(X,wb);
        if(!d.filas.length&&!d.productos.length)throw new Error('El Excel no tiene las hojas Maestro y Productos como se esperaba');
        D={...d,modificado:j.modificado,at:new Date().toISOString()};
        guardar();aplicar(D);info(infoBase(),'ok');return true;
      }catch(e){
        const m=e&&e.message==='lib'?'No se pudo cargar el lector de Excel.':(e&&e.message?e.message:'Sin conexión');
        info((D?'Sin conexión con el Excel: se muestra la última lectura ('+fdt(D.at)+').':'No se pudo leer el Excel MAESTRO_APLICACIONES.')+' <small>'+String(m).replace(/[<>&]/g,'')+'</small>','warn');
        return false;
      }finally{corriendo=null;}
    })();
    return corriendo;
  };
  function guardar(){try{localStorage.setItem(CACHE_KEY,JSON.stringify(D));}catch(e){}}

  // Al abrir: aplicar la última lectura guardada y pedir la versión vigente.
  if(D)try{aplicar(D);}catch(e){console.warn(e);}
  info(infoBase());
  window.maestroSync(false);
  // Volver a leer cuando la app vuelve a primer plano (máx. cada 2 minutos).
  let ultimo=Date.now();
  document.addEventListener('visibilitychange',()=>{if(document.visibilityState==='visible'&&Date.now()-ultimo>120000){ultimo=Date.now();window.maestroSync(false);}});
})();
