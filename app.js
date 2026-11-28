/* Sala / OPS v5.1. HTML/CSS/JS nativo, sin frameworks ni dependencias CDN.
 * En web, lee cada 30 segundos data-la-calera.json y data-bajo-del-choique.json.
 * Contrato: cada archivo tiene {id, lastUpdate, items:[...]}.
 * Cada items[] contiene formato compatible con la salida original del Excel:
 * Fila, SecuenciaPozoN, TPNPozoN y FechaFracPozoN.
 */
'use strict';
const KPI_CATALOG = [
  {id:'wells', label:'Pozos', unit:'configurados', glyph:'◎', hint:'Pozos con configuración en las hojas'},
  {id:'planned', label:'Etapas planificadas', unit:'etapas de diseño', glyph:'▦', hint:'Suma de etapas declaradas en Excel'},
  {id:'done', label:'Etapas realizadas', unit:'con fecha de fractura', glyph:'✓', hint:'Fracturado con fecha válida'},
  {id:'pending', label:'Etapas pendientes', unit:'por ejecutar', glyph:'◷', hint:'Planificadas menos realizadas'},
  {id:'progress', label:'Avance fractura', unit:'del programa', glyph:'◉', hint:'Etapas realizadas / etapas planificadas'},
  {id:'today', label:'Etapas del día', unit:'día de referencia del Excel', glyph:'◴', hint:'Fracturas fechadas el día de referencia'},
  {id:'yesterday', label:'Etapas día anterior', unit:'día anterior al Excel', glyph:'◶', hint:'Fracturas fechadas el día anterior'},
  {id:'velocity5', label:'Velocidad 5 días', unit:'etapas/día · 5 días cerrados', glyph:'↗', hint:'Etapas de los 5 días calendario cerrados previos a la fecha de corte / 5'},
  {id:'velocityCal', label:'Velocidad acumulada', unit:'etapas/día calendario', glyph:'≋', hint:'Etapas / días desde primera fractura hasta fecha de referencia'},
  {id:'forecast', label:'Fin estimado', unit:'proyección por velocidad 5 d', glyph:'◈', hint:'Días restantes = etapas pendientes / velocidad últimos 5 días'},
  {id:'lastFrac', label:'Última fractura', unit:'último registro realizado', glyph:'◉', hint:'Fecha más reciente de fractura'}
];
const DEFAULT_KPI = ['wells','planned','done','pending','progress','today','velocity5','forecast'];
const fmtN = n => Number.isFinite(n) ? new Intl.NumberFormat('es-AR',{maximumFractionDigits:0}).format(n) : '—';
const fmtDec = n => Number.isFinite(n) ? new Intl.NumberFormat('es-AR',{minimumFractionDigits:1,maximumFractionDigits:1}).format(n) : '—';
const esc = v => String(v ?? '').replace(/[&<>"']/g, c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const storage = {
  get(key, fallback){try{const s=localStorage.getItem(key);return s===null?fallback:JSON.parse(s)}catch{return fallback}},
  set(key,val){try{localStorage.setItem(key,JSON.stringify(val))}catch{}}
};
const params=new URLSearchParams(location.search);
const requestedMetrics=(params.get('metricas')||'').split(',').filter(k=>KPI_CATALOG.some(m=>m.id===k));
const state={
  raw:null, model:[], view:['pozos','kpi','movil'].includes(params.get('vista'))?params.get('vista'):(params.get('modo')==='gerencial'?'movil':'pozos'),
  yard:params.get('yacimiento')||'todos',
  sidebarCollapsed:storage.get('sala_sidebar_collapsed_v3',false),
  metrics:requestedMetrics.length?requestedMetrics:storage.get('sala_metrics_v1',DEFAULT_KPI),
  hidden:storage.get('sala_wells_hidden_v1',{}),
  autoScroll:storage.get('sala_scroll_v1',true),
  light:storage.get('sala_light_v1',false),
  lastRead:null,lastError:null,lastSignature:'',refreshSeconds:30, dataMode:'', manualUpload:false
};

function dayFromExcel(value){
  if(value===null||value===undefined||value==='')return null;
  if(typeof value==='number'||/^\d{5}(?:[.,]\d+)?$/.test(String(value).trim())){
    const n=Number(String(value).replace(',','.'));
    if(n<25000||n>80000)return null;
    return new Date(Date.UTC(1899,11,30)+Math.round(n*86400000));
  }
  if(typeof value!=='string')return null;
  const s=value.trim();
  const m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?/);
  if(m){
    const y=+m[3],mo=+m[2],d=+m[1],h=+(m[4]||0),min=+(m[5]||0);
    if(y<2000||y>2100||mo<1||mo>12||d<1||d>31||h>23||min>59)return null;
    const date=new Date(Date.UTC(y,mo-1,d,h,min));
    return date.getUTCFullYear()===y&&date.getUTCMonth()===mo-1&&date.getUTCDate()===d?date:null;
  }
  if(/^\d{4}-\d{2}-\d{2}/.test(s)){
    const d=new Date(s.slice(0,10)+'T'+(s.match(/T(\d{2}:\d{2})/)?.[1]||'00:00')+':00Z');
    return Number.isFinite(d.getTime())?d:null;
  }
  return null;
}
const dayKey = d => d?`${d.getUTCFullYear()}-${String(d.getUTCMonth()+1).padStart(2,'0')}-${String(d.getUTCDate()).padStart(2,'0')}`:'';
const dateLabel = (d,withTime=false) => d ? new Intl.DateTimeFormat('es-AR',{timeZone:'UTC',day:'2-digit',month:'2-digit',year:'2-digit',...(withTime?{hour:'2-digit',minute:'2-digit',hour12:false}:{})}).format(d) : '—';
const addDays=(date,n)=>new Date(date.getTime()+n*86400000);
function stageDateLabel(value, includeTime=false){
  const dt=dayFromExcel(value);
  if(dt)return dateLabel(dt,includeTime);
  return value===null||value===undefined||value===''?'—':String(value).trim();
}
function parseYard(y){
  const items=Array.isArray(y.items)?y.items:[];
  if(items.length<1)return {...y,wells:[],events:[],hasData:false};
  const info=items[0]||{};
  const indexes=Object.keys(info).flatMap(k=>{const m=k.match(/^SecuenciaPozo(\d+)$/);return m?[+m[1]]:[]}).sort((a,b)=>a-b);
  const wells=[];
  for(const i of indexes){
    const rawName=String(info[`FechaFracPozo${i}`]||'').trim();
    const plan=Number(info[`SecuenciaPozo${i}`])||0;
    // Don't show empty well slots in the second yard template.
    if(plan<=0 || !rawName)continue;
    const full=rawName;
    const nameMatch=full.match(/\b([A-Za-z]{2,5}-?\d{2,6})(?:\(h\))?/i);
    const name=nameMatch?nameMatch[1]:full;
    const desc=nameMatch?full.replace(nameMatch[0],'').trim():'';
    const stages=[];
    for(const row of items.slice(2)){
      const id=String(row.Fila??'').match(/^#(\d+)$/);
      if(!id)continue;
      const number=Number(id[1]);
      const sequence=row[`SecuenciaPozo${i}`];
      const tpn=row[`TPNPozo${i}`];
      const frac=row[`FechaFracPozo${i}`];
      const completed=Boolean(dayFromExcel(frac));
      const annotation=!completed&&String(frac??'').trim()?String(frac).trim():'';
      if(number<=plan){stages.push({number,sequence,tpn,fractured:frac,completed,annotation,fracDate:completed?dayFromExcel(frac):null})}
    }
    const done=stages.filter(s=>s.completed).length;
    wells.push({id:`w${i}`,name,full,desc,plan,stages,done,pending:Math.max(0,plan-done),progress:plan?done/plan:0,
      latest:stages.filter(s=>s.completed).map(s=>s.fracDate).sort((a,b)=>b-a)[0]||null});
  }
  const events=wells.flatMap(w=>w.stages.filter(s=>s.completed).map(s=>({date:s.fracDate,well:w.name,stage:s.number})));
  const ref=dayFromExcel(y.fechaReferencia)||events.map(x=>x.date).sort((a,b)=>b-a)[0]||null;
  return {...y,wells,events,reference:ref,hasData:wells.length>0};
}
function validYards(){return state.model.filter(x=>x.hasData)}
function selectedYards(){return state.yard==='todos'?state.model:state.model.filter(y=>y.id===state.yard)}
function computeStats(yards){
  const active=yards.filter(y=>y.hasData);
  const allWells=active.flatMap(y=>y.wells);
  const events=active.flatMap(y=>y.events);
  const planned=allWells.reduce((a,w)=>a+w.plan,0);
  const done=allWells.reduce((a,w)=>a+w.done,0);
  const reference=active.map(y=>y.reference).filter(Boolean).sort((a,b)=>b-a)[0]||null;
  const perDay={};for(const e of events){const k=dayKey(e.date);perDay[k]=(perDay[k]||0)+1}
  const countForOffset=(n)=>reference?(perDay[dayKey(addDays(reference,n))]||0):0;
  // Últimos 5 días calendario cerrados: excluir el día de corte en curso.
  let last5=0;for(let n=-5;n<=-1;n++)last5+=countForOffset(n);
  const velocity5=reference?last5/5:null;
  const first=events.map(e=>e.date).sort((a,b)=>a-b)[0];
  const calDays=reference&&first?Math.max(1,(Date.UTC(reference.getUTCFullYear(),reference.getUTCMonth(),reference.getUTCDate())-Date.UTC(first.getUTCFullYear(),first.getUTCMonth(),first.getUTCDate()))/86400000+1):0;
  const velocityCal=calDays?done/calDays:null;
  const latest=events.map(e=>e.date).sort((a,b)=>b-a)[0]||null;
  const daysToEnd=velocity5>0?Math.max(0,planned-done)/velocity5:null;
  const forecast=reference&&daysToEnd!==null?addDays(reference,daysToEnd):null;
  return {wells:allWells.length,planned,done,pending:Math.max(0,planned-done),progress:planned?done/planned:0,
    today:reference?countForOffset(0):null,yesterday:reference?countForOffset(-1):null,
    velocity5,velocityCal,forecast,lastFrac:latest,reference,perDay,allWells,events};
}
function metricValue(id,s){
  switch(id){
    case'wells':return fmtN(s.wells);
    case'planned':return fmtN(s.planned);
    case'done':return fmtN(s.done);
    case'pending':return fmtN(s.pending);
    case'progress':return s.planned?fmtDec(s.progress*100)+'%':'—';
    case'today':return s.today===null?'—':fmtN(s.today);
    case'yesterday':return s.yesterday===null?'—':fmtN(s.yesterday);
    case'velocity5':return fmtDec(s.velocity5);
    case'velocityCal':return fmtDec(s.velocityCal);
    case'forecast':return dateLabel(s.forecast);
    case'lastFrac':return dateLabel(s.lastFrac);
    default:return '—';
  }
}
function metricCard(item, stats){
  const isDate=['forecast','lastFrac'].includes(item.id);
  const value=metricValue(item.id,stats);
  return `<article class="metric-card" title="${esc(item.hint)}">
    <div class="metric-top"><span>${esc(item.label)}</span><span class="metric-glyph">${item.glyph}</span></div>
    <div class="metric-value${isDate?' date':''}">${esc(value)}</div>
    ${item.id==='progress'?`<div class="progress-track"><span style="width:${Math.min(100,stats.progress*100).toFixed(1)}%"></span></div>`:''}
    <div class="metric-foot${item.id==='done'?' emph':''}">${esc(item.unit)}</div></article>`;
}
function renderMetricGrid(stats,ids=state.metrics){
  const valid=ids.map(id=>KPI_CATALOG.find(k=>k.id===id)).filter(Boolean);
  return `<div class="metric-grid">${valid.map(m=>metricCard(m,stats)).join('')||'<div class="empty-state">No hay KPI seleccionados.</div>'}</div>`;
}
function titleTop(eyebrow,title,subtitle,actions=''){
  return `<div class="page-top"><div><p class="eyebrow">${eyebrow}</p><h1 class="page-title">${title}</h1><p class="page-subtitle">${subtitle}</p></div>${actions?`<div class="page-actions">${actions}</div>`:''}</div>`;
}
function filterButtons(){
  return `<div class="filter-group" role="group" aria-label="Filtrar yacimiento">
    <button class="filter-chip ${state.yard==='todos'?'active':''}" data-yard="todos">Ambos yacimientos</button>
    ${state.model.map(y=>`<button class="filter-chip ${state.yard===y.id?'active':''}" data-yard="${esc(y.id)}">${esc(y.nombre)}</button>`).join('')}
  </div>`;
}
function alertBanner(message,type='warn'){
  return `<div class="note-banner ${type==='info'?'info':''}"><span>${type==='info'?'ⓘ':'⚠'}</span><div>${message}</div></div>`;
}
function yardCard(y){
  const stats=computeStats([y]);
  const missing=!y.hasData;
  return `<article class="yard-card"><div class="yard-cardtop"><div class="yard-title"><span class="yard-dot" style="background:${safeColor(y.color)}"></span>${esc(y.nombre)}</div><span class="status-badge ${missing?'pending':''}">${missing?'Sin datos':'Datos cargados'}</span></div>
    <div class="yard-stats"><div><strong>${missing?'—':fmtN(stats.wells)}</strong><small>Pozos</small></div><div><strong>${missing?'—':fmtN(stats.done)}</strong><small>Etapas realizadas</small></div><div><strong>${missing?'—':fmtDec(stats.progress*100)+'%'}</strong><small>Avance</small></div></div>
    <div class="yard-actions"><span>${missing?'Pendiente de hoja de Excel':'Fuente: '+esc(y.hoja||'JSON')}</span><button class="inline-link" data-open-yard="${esc(y.id)}">${missing?'Ver estado':'Ver pozos'} →</button></div></article>`;
}
function safeColor(s){return /^#[0-9a-fA-F]{6}$/.test(String(s))?s:'#79aaff'}
function dailyChart(stats){
  if(!stats.reference)return '<div class="empty-state">Sin registros para calcular la tendencia.</div>';
  const dates=Array.from({length:7},(_,i)=>addDays(stats.reference,i-6));
  const nums=dates.map(x=>stats.perDay[dayKey(x)]||0);
  const max=Math.max(1,...nums);
  return `<div class="bar-chart-wrap"><div class="bar-chart">${dates.map((d,i)=>{
    const count=nums[i];const pct=Math.max(2,(count/max)*124);
    return `<div class="bar-item" title="${esc(dateLabel(d))}: ${count} etapas"><span class="bar-count">${count}</span><div class="bar" style="height:${pct}px"></div><span class="bar-label">${new Intl.DateTimeFormat('es-AR',{timeZone:'UTC',day:'2-digit',month:'2-digit'}).format(d)}</span></div>`;
  }).join('')}</div></div>`;
}
function compactWellList(stats){
  if(!stats.allWells.length)return '<p class="muted small">No hay pozos configurados.</p>';
  return `<div class="well-list">${stats.allWells.map(w=>`<div class="well-row"><span class="wellname">${esc(w.name)}</span><div class="progress-track"><span style="width:${Math.min(100,w.progress*100)}%"></span></div><span class="wellvalue">${fmtN(w.done)}/${fmtN(w.plan)}</span></div>`).join('')}</div>`;
}
function referenceText(stats){return stats.reference?`Fecha de corte de datos: ${dateLabel(stats.reference)}`:'Sin fecha de corte disponible'}
function renderGeneral(){
  const stats=computeStats(selectedYards());
  const noActive=selectedYards().every(y=>!y.hasData);
  let html=titleTop('CENTRO DE OPERACIONES','Resumen de operaciones',`Visualización integrada. ${referenceText(stats)}.`,
    `<button class="btn subtle" data-nav="pozos">Ver estado de pozos</button><button class="btn primary" data-nav="kpi">Ver tablero KPI</button>`);
  html+=`<div class="controls-row">${filterButtons()}<span class="pill-note">${state.dataMode==='web'?`Origen: JSON por yacimiento · consulta cada ${state.refreshSeconds} s`:'Origen: copia local · sin actualización automática'}</span></div>`;
  if(noActive)html+=alertBanner('No hay datos cargados para el yacimiento seleccionado. Cargá la hoja de Excel y regenerá el archivo JSON.','info');
  html+=renderMetricGrid(stats,['wells','planned','done','progress']);
  html+=`<section class="section"><div class="section-head"><h2>Estado por yacimiento</h2><p>Un archivo JSON · dos operaciones</p></div><div class="yard-grid">${state.model.map(yardCard).join('')}</div></section>`;
  html+=`<section class="section two-col"><article class="panel"><h3>Etapas realizadas · Últimos 7 días del registro</h3><p class="muted small">Conteo por fecha de fractura, no en tiempo real</p>${dailyChart(stats)}</article><article class="panel"><h3>Avance por pozo</h3><p class="muted small">Realizadas / planificadas</p>${compactWellList(stats)}</article></section>`;
  return html;
}
function columnCell(value,kind){
  if(kind==='fractured'){
    const d=dayFromExcel(value);
    if(d)return `<td class="done" title="Fractura registrada el ${esc(dateLabel(d))}"><span class="done-symbol">✓</span> ${esc(dateLabel(d))}</td>`;
    if(value===null||value===undefined||String(value).trim()==='')return '<td class="pending">—</td>';
    return `<td class="flag" title="Estado informado, no contabilizado como etapa realizada">${esc(value)}</td>`;
  }
  if(value===null||value===undefined||String(value).trim()==='')return '<td class="empty-cell">—</td>';
  if(kind==='date'){
    const d=dayFromExcel(value);
    if(d){const hm=String(d.getUTCHours()).padStart(2,'0')+':'+String(d.getUTCMinutes()).padStart(2,'0');
      return `<td class="entry"><div class="cell-date"><span>${esc(dateLabel(d))}</span><small>${esc(hm)}</small></div></td>`;}
    return `<td class="entry">${esc(stageDateLabel(value,true))}</td>`;
  }
  const n=Number(String(value).replace(',','.'));
  return `<td>${Number.isFinite(n)?esc(new Intl.NumberFormat('es-AR',{maximumFractionDigits:1}).format(n)):esc(value)}</td>`;
}
function stageTable(y){
  if(!y.hasData){
    return `<div class="empty-state"><div class="empty-symbol">▥</div><h3>${esc(y.nombre)} todavía no tiene datos</h3><p>La aplicación ya contempla este yacimiento. Agregá al libro la hoja <code>${esc(y.hoja||'')}</code> con las mismas cabeceras que <code>LA_CALERA</code> y ejecutá el conversor.</p></div>`;
  }
  const hidden=state.hidden[y.id]||[];
  let wells=y.wells.filter(w=>!hidden.includes(w.name));
  if(!wells.length)wells=[y.wells[0]];
  const max=Math.max(1,...wells.map(w=>w.plan));
  const dataMax=Math.max(0,...wells.flatMap(w=>w.stages.filter(s=>s.sequence!==''&&s.sequence!==null&&s.sequence!==undefined).map(s=>s.number)));
  const dateHeader=`<tr><th class="stage-n" rowspan="2">ETAPA</th>${wells.map(w=>`<th colspan="3" class="well-head" style="box-shadow:inset 0 3px 0 ${safeColor(y.color)}">${esc(w.name)}<span class="well-sub">${esc(w.desc||'')} · ${w.plan} etapas</span></th>`).join('')}</tr>`;
  const subHeader=`<tr>${wells.map(()=>' <th>FECHA / HORA</th><th>TPN (m)</th><th>FRACTURADO</th>').join('')}</tr>`;
  const rows=[];
  for(let num=1;num<=max;num++){
    const cells=wells.map(w=>{
      if(num>w.plan)return '<td class="empty-cell">—</td><td class="empty-cell">—</td><td class="empty-cell">—</td>';
      const s=w.stages.find(st=>st.number===num);
      if(!s)return '<td class="empty-cell">—</td><td class="empty-cell">—</td><td class="pending">Pendiente</td>';
      return columnCell(s.sequence,'date')+columnCell(s.tpn,'tpn')+columnCell(s.fractured,'fractured');
    }).join('');
    rows.push(`<tr class="${num===dataMax?'last-filled':''}"><td class="stage-n">#${String(num).padStart(2,'0')}</td>${cells}</tr>`);
  }
  return `<div class="table-shell"><div class="table-bar"><div><h3>${esc(y.nombre)} · Secuencia de etapas</h3><div class="table-meta">${wells.length} pozos visibles · ${fmtN(max)} etapas de rango</div></div><button class="btn" data-action="config">Configurar pozos</button></div><div class="table-scroll" data-table="${esc(y.id)}"><table class="stage-table fit-stage-table" style="--visible-wells:${wells.length}; --detail-cols:${wells.length*3};"><thead>${dateHeader}${subHeader}</thead><tbody>${rows.join('')}</tbody></table></div></div>
  <div class="legend-row"><span><i class="legend-dot" style="background:var(--success)"></i> Realizada: fecha de fractura válida</span><span><i class="legend-dot" style="background:var(--warn)"></i> Estado especial informado</span><span>TPN en metros, según Excel</span></div>`;
}
function renderPozos(){
  const selected=selectedYards();
  let html=titleTop('SEGUIMIENTO DE FRACTURA','Estado de pozos','Detalle operativo por etapa. Lectura de datos JSON; no hay carga ni edición desde esta pantalla.',
    `<button class="btn subtle" data-action="config">Configurar columnas</button><button class="btn primary" data-nav="kpi">Ver KPI</button>`);
  html+=`<div class="controls-row">${filterButtons()}<span class="pill-note">En PC se ajustan todos los pozos a la ventana · usá ☰ para ganar ancho</span></div>`;
  for(const y of selected){
    html+=`<section class="section"><div class="section-head"><h2>${esc(y.nombre)}</h2><p>${y.hasData?esc(y.wells.length+' pozos · '+referenceText(computeStats([y]))):'Datos pendientes'}</p></div>${stageTable(y)}`;
    if(y.advertencias&&y.advertencias.length&&y.hasData){
      html+=alertBanner(`<strong>Revisión del Excel:</strong> ${y.advertencias.length} pozo(s) declaran más etapas que las filas disponibles. El tablero muestra las etapas faltantes como pendientes, sin inventar fechas.`);
    }
    html+='</section>';
  }
  return html;
}
function renderKpi(){
  const stats=computeStats(selectedYards());
  const mobile=state.view==='movil';
  let actions=`<button class="btn subtle" data-action="config">Elegir indicadores</button><button class="btn primary" data-action="share">Copiar enlace</button>`;
  let html=titleTop('INDICADORES DE FRACTURA',mobile?'Vista móvil':'Tableros KPI',
     `Indicadores configurables. ${referenceText(stats)}.`,actions);
  html+=`<div class="controls-row">${filterButtons()}<button class="btn ${mobile?'active':''}" data-nav="${mobile?'kpi':'movil'}">${mobile?'Volver a KPI':'Abrir vista móvil ↗'}</button></div>`;
  if(selectedYards().every(y=>!y.hasData))html+=alertBanner('No hay datos para los filtros seleccionados. Los KPI se muestran sin valores hasta que exista la hoja del yacimiento.','info');
  html+=renderMetricGrid(stats);
  if(!mobile){
    html+=`<section class="section two-col"><article class="panel"><h3>Ritmo de fractura</h3><p class="muted small">Últimos 7 días de la fecha de corte del Excel</p>${dailyChart(stats)}</article><article class="panel"><h3>Detalle del avance</h3><p class="muted small">Pozos asociados al filtro activo</p>${compactWellList(stats)}</article></section>`;
  }else{
    html+=`<section class="section"><article class="panel mobile-well-panel"><h3>Avance de pozos</h3>${compactWellList(stats)}</article></section>`;
  }
  html+=`<p class="kpi-description">Los valores se calculan a partir del JSON publicado. La velocidad de 5 días utiliza los cinco días calendario completos anteriores a la fecha de corte. «Fin estimado» es una extrapolación matemática. Los estados especiales no se consideran etapas realizadas sin fecha válida. Al compartir el enlace también se comparte la selección de tarjetas.</p>`;
  return html;
}
function updateStatus(){
  const err=Boolean(state.lastError);
  const offline=location.protocol==='file:';
  const isLocal=state.dataMode==='local' || state.dataMode==='manual';
  const ok=Boolean(state.raw)&&!err;
  const text=err?(state.raw?'Error de actualización':'Sin datos JSON'):ok?(isLocal?'DATOS LOCALES · NO LIVE':`JSON ${new Intl.DateTimeFormat('es-AR',{hour:'2-digit',minute:'2-digit'}).format(state.lastRead)}`):'Consultando…';
  document.getElementById('syncLabel').textContent=text;
  document.getElementById('sideStatus').textContent=err?'Error de lectura':ok?(isLocal?'Archivo local · sin sincronización':'JSON disponible · automático'):'Consultando JSON';
  for(const id of ['sideDot','topDot'])document.getElementById(id).className='live-dot'+(err?' err':ok?' ok':'');
  document.getElementById('syncPill').title=err?state.lastError:(state.raw?`Generado: ${state.raw.generadoEn||'sin fecha'}`:'');
  if(state.raw){document.getElementById('footerDate').textContent=`Fuente: ${state.raw.origenLibro||'JSON'} · ${isLocal?'Copia local · sin actualización automática':`Refresco JSON: ${state.refreshSeconds}s`}`}
  document.getElementById('refreshBtn').title=offline?'Recargar datos locales (no consulta JSON en file://)':'Volver a consultar JSON de ambos yacimientos';
}
function renderNav(){
  document.body.classList.toggle('light',state.light);
  document.body.classList.toggle('mobile-mode',state.view==='movil');
  document.body.classList.toggle('sidebar-collapsed',state.sidebarCollapsed);
  document.querySelectorAll('[data-nav]').forEach(b=>b.classList.toggle('active',b.dataset.nav===state.view));
  const yardNav=document.getElementById('yardNav');
  yardNav.innerHTML=`<button class="yard-link ${state.yard==='todos'?'active':''}" data-yard="todos"><span class="yard-dot" style="background:#99b3d0"></span><span class="yard-name">Ambos yacimientos</span></button>`+
    state.model.map(y=>`<button class="yard-link ${state.yard===y.id?'active':''}" data-yard="${esc(y.id)}"><span class="yard-dot" style="background:${safeColor(y.color)}"></span><span class="yard-name">${esc(y.nombre)}</span><span class="yard-count">${y.hasData?y.wells.length:'—'}</span></button>`).join('');
  document.getElementById('currentBreadcrumb').textContent={pozos:'Estado de pozos',kpi:'Tableros KPI',movil:'Vista móvil'}[state.view];
  const toggle=document.getElementById('sidebarToggle');
  toggle.setAttribute('aria-expanded',String(!state.sidebarCollapsed));
  toggle.setAttribute('title',state.sidebarCollapsed?'Mostrar menú lateral':'Ocultar menú lateral');
}
function render(){
  renderNav();updateStatus();
  const main=document.getElementById('mainContent');
  if(!state.raw){
    main.innerHTML=state.lastError?`<div class="empty-dashboard">${alertBanner('<strong>No hay datos para mostrar.</strong> Verificá los archivos incluidos y probá cargar un JSON desde el ícono ⇪.')}</div>`:'<div class="loading"><div class="spinner"></div><h2>Cargando información…</h2><p>Consultando JSON por yacimiento</p></div>';
    return;
  }
  if(state.yard!=='todos'&&!state.model.some(y=>y.id===state.yard))state.yard='todos';
  main.innerHTML=state.view==='pozos'?renderPozos():renderKpi();
  if(state.view==='pozos'&&state.autoScroll){
    requestAnimationFrame(()=>document.querySelectorAll('.table-scroll').forEach(sc=>{
      const last=sc.querySelector('tr.last-filled');
      if(last)sc.scrollTop=Math.max(0,last.offsetTop-sc.offsetTop-sc.clientHeight+last.clientHeight+60);
    }));
  }
}
function urlForCurrent(){
  const url=new URL(location.href);
  url.searchParams.set('vista',state.view);
  url.searchParams.set('yacimiento',state.yard);
  if(state.view==='kpi'||state.view==='movil')url.searchParams.set('metricas',state.metrics.join(','));
  else url.searchParams.delete('metricas');
  url.searchParams.delete('modo');
  return url.toString();
}
function updateAddress(replace=false){
  try { history[replace?'replaceState':'pushState']({},'',urlForCurrent()); } catch(err) { /* Algunos navegadores bloquean history en file://. */ }
}
function gotoView(view, yard){
  state.view=view;if(yard!==undefined)state.yard=yard;
  updateAddress();render();scrollTo({top:0,behavior:'smooth'});
}
function showToast(msg){
  const toast=document.getElementById('toast');toast.textContent=msg;toast.hidden=false;
  clearTimeout(showToast.timeout);showToast.timeout=setTimeout(()=>toast.hidden=true,3500);
}
async function copyCurrentUrl(){
  if(location.protocol==='file:'){showToast('Para compartir enlaces desde un celular, primero hay que publicar el visualizador en GitHub Pages.');return;}
  const url=urlForCurrent();
  try{await navigator.clipboard.writeText(url);showToast('Enlace copiado. Al abrirlo se verá esta selección de KPI y filtros.');}
  catch{
    const text=document.createElement('textarea');text.value=url;document.body.appendChild(text);text.select();
    try{document.execCommand('copy');showToast('Enlace copiado.')}catch{showToast('No se pudo copiar automáticamente. URL: '+url)}
    text.remove();
  }
}
function openSettings(){
  const dialog=document.getElementById('settingsDialog');
  document.getElementById('metricSettings').innerHTML=KPI_CATALOG.map(k=>`<label class="setting-check"><input type="checkbox" data-kpi="${k.id}" ${state.metrics.includes(k.id)?'checked':''}><span>${esc(k.label)}</span></label>`).join('');
  const wells=state.model.flatMap(y=>y.wells.map(w=>({y,w})));
  document.getElementById('wellSettings').innerHTML=wells.length?wells.map(({y,w})=>{
    const hidden=(state.hidden[y.id]||[]).includes(w.name);
    return `<label class="setting-check"><input type="checkbox" data-well="${esc(w.name)}" data-well-yard="${esc(y.id)}" ${hidden?'':'checked'}><span>${esc(w.name)} <span class="tiny-note">· ${esc(y.nombre)}</span></span></label>`;
  }).join(''):'<p class="muted small">Sin pozos configurados.</p>';
  document.getElementById('autoScrollToggle').checked=state.autoScroll;
  dialog.showModal();
}
function saveSettings(){
  const ms=[...document.querySelectorAll('#metricSettings input:checked')].map(e=>e.dataset.kpi);
  if(!ms.length){showToast('Elegí al menos un KPI.');return}
  const hidden={};
  for(const y of state.model){
    const cbs=[...document.querySelectorAll(`#wellSettings input[data-well-yard="${CSS.escape(y.id)}"]`)];
    const checked=cbs.filter(x=>x.checked);
    if(cbs.length&&!checked.length){showToast('Dejá al menos un pozo visible por yacimiento.');return}
    hidden[y.id]=cbs.filter(x=>!x.checked).map(x=>x.dataset.well);
  }
  state.metrics=ms;state.hidden=hidden;
  state.autoScroll=document.getElementById('autoScrollToggle').checked;
  storage.set('sala_metrics_v1',ms);storage.set('sala_wells_hidden_v1',hidden);storage.set('sala_scroll_v1',state.autoScroll);
  document.getElementById('settingsDialog').close();
  updateAddress(true);render();showToast('Configuración guardada en este dispositivo.');
}
function resetSettings(){
  state.metrics=DEFAULT_KPI.slice();state.hidden={};state.autoScroll=true;
  document.getElementById('metricSettings').querySelectorAll('input').forEach(x=>x.checked=DEFAULT_KPI.includes(x.dataset.kpi));
  document.getElementById('wellSettings').querySelectorAll('input').forEach(x=>x.checked=true);
  document.getElementById('autoScrollToggle').checked=true;
}
function receiveData(data, mode){
  if(!data||!Array.isArray(data.yacimientos))throw new Error('Falta el arreglo yacimientos en el JSON.');
  const signature=JSON.stringify(data);
  state.lastRead=new Date();state.lastError=null;state.dataMode=mode;
  if(signature!==state.lastSignature){
    state.raw=data;state.model=data.yacimientos.map(parseYard);state.lastSignature=signature;
    render();
  }else updateStatus();
}
async function importLocalJson(file){
  try{
    if(!file)return;
    const data=JSON.parse(await file.text());
    receiveData(data,'manual');
    showToast('JSON cargado: '+file.name+' (solo en esta sesión).');
  }catch(err){showToast('Error al leer JSON: '+(err.message||err));}
}
async function fetchData(manual=false){
  const refresh=document.getElementById('refreshBtn');refresh.disabled=true;
  try{
    // Abrir index.html local mantiene la demostración existente sin Python.
    if(location.protocol==='file:'){
      if(state.dataMode==='manual' && state.raw){
        if(manual)showToast('Mostrando JSON importado. Para actualizar, cargá otro JSON con ⇪.');
      }else if(window.SALA_DATOS_LOCALES){
        receiveData(window.SALA_DATOS_LOCALES,'local');
        if(manual)showToast('Copia local: sin conexión a Teams/GitHub.');
      }else throw new Error('No se encontró datos_locales.js.');
      return;
    }
    // Dos archivos independientes: evita el límite de tamaño del repository_dispatch.
    // Se leen ambos cada 30 s (valor de state.refreshSeconds).
    const archivos=[
      {id:'la-calera',archivo:'data-la-calera.json',nombre:'La Calera',color:'#5d94ff',hoja:'LA_CALERA'},
      {id:'bajo-del-choique',archivo:'data-bajo-del-choique.json',nombre:'Bajo del Choique',color:'#42b6ad',hoja:'BAJO_DEL_CHOIQUE'}
    ];
    const datos=await Promise.all(archivos.map(async meta=>{
      try{
        const response=await fetch(`./${meta.archivo}?ts=${Date.now()}`,{cache:'no-store'});
        if(!response.ok)throw new Error(`HTTP ${response.status}`);
        const obj=await response.json();
        if(!obj || obj.id!==meta.id || !Array.isArray(obj.items))throw new Error('Estructura de JSON incorrecta');
        return {meta,obj,error:null};
      }catch(error){return {meta,obj:null,error:String(error.message||error)};}
    }));
    const prev=state.raw?.yacimientos||[];
    const errores=[];
    const yacimientos=datos.map(({meta,obj,error})=>{
      if(obj)return {...meta,estado:obj.estado||'con_datos',...obj};
      errores.push(`${meta.nombre}: ${error}`);
      // Conservar la información anteriormente recibida si un archivo falla.
      const previo=prev.find(y=>y.id===meta.id);
      return previo||{...meta,estado:'sin_datos',items:[]};
    });
    // Si ambos archivos faltan, intentar compatibilidad con el JSON anterior.
    if(datos.every(d=>d.error)){
      const legacy=await fetch(`./data.json?ts=${Date.now()}`,{cache:'no-store'});
      if(!legacy.ok)throw new Error('No se pudieron leer los JSON por yacimiento: '+errores.join(' · '));
      receiveData(await legacy.json(),'web');
      if(manual)showToast('Actualización desde JSON anterior.');
      return;
    }
    const timestamps=datos.filter(d=>d.obj?.lastUpdate).map(d=>String(d.obj.lastUpdate)).sort();
    const consolidado={schemaVersion:2,generadoEn:timestamps.at(-1)||null,
      origenLibro:'Excel Teams → Power Automate → GitHub',yacimientos};
    receiveData(consolidado,'web');
    if(errores.length){state.lastError='Sin actualizar '+errores.join(' · ');updateStatus();}
    if(manual)showToast(errores.length?'Actualización parcial: revisá estado de lectura.':'JSON de ambos yacimientos actualizado.');
  }catch(err){
    state.lastError=String(err.message||err);
    updateStatus();
    if(!state.raw)render();
    if(manual)showToast('No fue posible leer los datos: '+state.lastError);
  }finally{refresh.disabled=false}
}

function init(){
  document.getElementById('sidebarToggle').addEventListener('click',()=>{
    state.sidebarCollapsed=!state.sidebarCollapsed;
    storage.set('sala_sidebar_collapsed_v3',state.sidebarCollapsed);
    renderNav();
  });
  document.getElementById('themeBtn').addEventListener('click',()=>{
    state.light=!state.light;storage.set('sala_light_v1',state.light);render();
  });
  document.getElementById('refreshBtn').addEventListener('click',()=>fetchData(true));
  document.getElementById('importJsonBtn').addEventListener('click',()=>document.getElementById('jsonFileInput').click());
  document.getElementById('jsonFileInput').addEventListener('change',async e=>{await importLocalJson(e.target.files[0]);e.target.value='';});
  document.getElementById('configBtn').addEventListener('click',openSettings);
  document.getElementById('closeDialog').addEventListener('click',()=>document.getElementById('settingsDialog').close());
  document.getElementById('resetPrefs').addEventListener('click',resetSettings);
  document.getElementById('savePrefs').addEventListener('click',saveSettings);
  document.addEventListener('click',event=>{
    const el=event.target.closest('[data-nav],[data-yard],[data-open-yard],[data-action]');
    if(!el)return;
    if(el.dataset.nav){gotoView(el.dataset.nav);return}
    if(el.dataset.yard){state.yard=el.dataset.yard;updateAddress();render();return}
    if(el.dataset.openYard){gotoView('pozos',el.dataset.openYard);return}
    switch(el.dataset.action){
      case'config':openSettings();break;
      case'share':copyCurrentUrl();break;
      case'manager':gotoView(state.view==='movil'?'kpi':'movil');break;
    }
  });
  window.addEventListener('popstate',()=>{
    const p=new URLSearchParams(location.search);
    state.view=['pozos','kpi','movil'].includes(p.get('vista'))?p.get('vista'):(p.get('modo')==='gerencial'?'movil':'pozos');
    state.yard=p.get('yacimiento')||'todos';
    const ids=(p.get('metricas')||'').split(',').filter(id=>KPI_CATALOG.some(k=>k.id===id));
    if(ids.length)state.metrics=ids;
    render();
  });
  updateAddress(true);
  render();fetchData();
  if(location.protocol!=='file:')setInterval(()=>fetchData(),state.refreshSeconds*1000);
}
document.addEventListener('DOMContentLoaded',init);
