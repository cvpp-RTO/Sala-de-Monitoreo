/* Sala / OPS v6.3.18, base operativa v6.1. HTML/CSS/JS nativo, sin frameworks ni dependencias CDN.
 * En web, lee cada 10 segundos data-frente-1.json y data-frente-2.json.
 * Contrato: cada archivo tiene {id, lastUpdate, items:[...]}.
 * Cada items[] contiene formato compatible con la salida original del Excel:
 * Fila, SecuenciaPozoN, TPNPozoN y FechaFracPozoN.
 */
'use strict';
const KPI_CATALOG = [
  {id:'planned',label:'Etapas programadas',unit:'etapas de diseño',glyph:'▦',hint:'Suma de las etapas programadas en el Excel'},
  {id:'done',label:'Etapas realizadas',unit:'con fecha de fractura válida',glyph:'✓',hint:'Cantidad de etapas con fecha de fractura válida'},
  {id:'pending',label:'Etapas pendientes',unit:'por ejecutar',glyph:'◷',hint:'Programadas menos realizadas'},
  {id:'progress',label:'Avance del PAD',unit:'del programa',glyph:'◉',hint:'Realizadas / programadas × 100'},
  {id:'yesterday',label:'Etapas del día anterior',unit:'ayer · hora argentina',glyph:'◶',hint:'Etapas fechadas en el día calendario anterior'},
  {id:'today',label:'Etapas del día',unit:'hoy · parcial · hora argentina',glyph:'◴',hint:'Etapas fechadas en el día calendario actual'},
  {id:'velocity7',label:'Velocidad últimos 7 días',unit:'etapas/día · 7 días completos',glyph:'↗',hint:'Etapas de ayer y seis días anteriores / 7, incluidos ceros en períodos con cobertura'},
  {id:'remainingDays',label:'Días restantes estimados',unit:'días · ritmo 7 d',glyph:'◷',hint:'Pendientes / velocidad últimos siete días completos'},
  {id:'forecast',label:'Fecha estimada de finalización',unit:'al ritmo de los últimos 7 días',glyph:'◈',hint:'Fecha y hora actual + días restantes estimados'},
];
const DEFAULT_KPI = ['planned','done','pending','yesterday','today','velocity7','progress','remainingDays','forecast'];
const DEFAULT_MOBILE_KPI = ['progress','planned','done','pending','yesterday','today','velocity7','remainingDays','forecast'];
const COMPONENTS=[{id:'weekly',label:'Etapas por día · 7 días o PAD completo'},{id:'wells',label:'Etapas ejecutadas vs. plan por pozo'},{id:'simulation',label:'Simulador de finalización'},{id:'sensitivity',label:'Tabla de sensibilidad de fechas'}];
const DEFAULT_COMPONENTS=['weekly','wells','simulation','sensitivity'];
const DEFAULT_MOBILE_COMPONENTS=DEFAULT_COMPONENTS.slice();
// Solo actualizar la selección predeterminada anterior. Respetar listas personalizadas.
function mobileSelection(ids,version){
  return !version && ids.join(',')==='weekly,simulation,sensitivity' ? DEFAULT_MOBILE_COMPONENTS.slice() : ids;
}
const KNOWN_KPI=new Set(KPI_CATALOG.map(k=>k.id));
function normalizeMetrics(raw,fallback){if(!Array.isArray(raw))return fallback.slice();const ids=[...new Set(raw.filter(id=>KNOWN_KPI.has(id)))];return ids.length?ids:fallback.slice()}
function normalizeComponents(raw,fallback){return Array.isArray(raw)?[...new Set(raw.filter(id=>COMPONENTS.some(c=>c.id===id)))]:fallback.slice()}
function currentMetrics(){return state.view==='movil'?state.mobileMetrics:state.metrics;}
function currentComponents(){return state.view==='movil'?state.mobileComponents:state.components;}
const fmtN = n => Number.isFinite(n) ? new Intl.NumberFormat('es-AR',{maximumFractionDigits:0}).format(n) : '—';
const fmtDec = n => Number.isFinite(n) ? new Intl.NumberFormat('es-AR',{minimumFractionDigits:1,maximumFractionDigits:1}).format(n) : '—';
const esc = v => String(v ?? '').replace(/[&<>"']/g, c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const storage = {
  get(key, fallback){try{const s=localStorage.getItem(key);return s===null?fallback:JSON.parse(s)}catch{return fallback}},
  set(key,val){try{localStorage.setItem(key,JSON.stringify(val))}catch{}}
};
function frontParam(p){const v=p.get('frente')||p.get('yacimiento')||'todos';return ({'la-calera':'frente-1','bajo-del-choique':'frente-2'})[v]||v;}
const params=new URLSearchParams(location.search);
const requestedMetrics=(params.get('metricas')||'').split(',').filter(k=>KPI_CATALOG.some(m=>m.id===k));
const state={
  raw:null, model:[], view:['pozos','kpi','movil'].includes(params.get('vista'))?params.get('vista'):(params.get('modo')==='gerencial'?'movil':'pozos'),
  yard:frontParam(params),
  // Preferencias separadas: Estado de pozos conserva su filtro; KPI y móvil comparten un frente.
  pozosYard:params.get('vista')==='kpi'||params.get('vista')==='movil'||params.get('modo')==='gerencial'?'todos':frontParam(params),
  kpiYard:storage.get('sala_kpi_front_v634',null),
  sidebarCollapsed:storage.get('sala_sidebar_collapsed_v3',false),
  metrics:normalizeMetrics(storage.get('sala_metrics_desktop_v61',DEFAULT_KPI),DEFAULT_KPI),
  mobileMetrics:normalizeMetrics(storage.get('sala_metrics_mobile_v61',DEFAULT_MOBILE_KPI),DEFAULT_MOBILE_KPI),
  components:normalizeComponents(storage.get('sala_components_desktop_v61',DEFAULT_COMPONENTS),DEFAULT_COMPONENTS),
  mobileComponents:mobileSelection(normalizeComponents(storage.get('sala_components_mobile_v61',DEFAULT_MOBILE_COMPONENTS),DEFAULT_MOBILE_COMPONENTS),storage.get('sala_mobile_layout',null)),
  targets:storage.get('sala_targets_v61',{})||{}, kpiSection:'avance', pumpingDate:'',
  hidden:storage.get('sala_wells_hidden_v1',{}),
  autoScroll:storage.get('sala_scroll_v1',true),
  light:storage.get('sala_light_v1',false),
  lastRead:null,lastError:null,lastSignature:'',refreshSeconds:10, dataMode:'', manualUpload:false
};

if(requestedMetrics.length && state.view!=='pozos') {if(state.view==='movil')state.mobileMetrics=requestedMetrics;else state.metrics=requestedMetrics;}
if(params.has('componentes')&&state.view!=='pozos'){const ids=normalizeComponents((params.get('componentes')||'').split(','),[]);if(state.view==='movil')state.mobileComponents=mobileSelection(ids,params.get('vm'));else state.components=ids;}
// Excel representa fechas locales sin zona. Trabajamos con reloj argentino en UTC ficticio,
// de manera compatible con el parser operativo original.
const AR_ZONE='America/Argentina/Buenos_Aires', DAY_MS=86400000;
function argentinaWall(date=new Date()){
  const parts=new Intl.DateTimeFormat('en-CA',{timeZone:AR_ZONE,year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',second:'2-digit',hourCycle:'h23'}).formatToParts(date);
  const d=Object.fromEntries(parts.map(x=>[x.type,x.value]));return new Date(Date.UTC(+d.year,+d.month-1,+d.day,+d.hour,+d.minute,+d.second));
}
function strictWall(y,mo,d,h=0,min=0,sec=0,ms=0){
  if(y<2000||y>2100||mo<1||mo>12||d<1||d>31||h<0||h>23||min<0||min>59||sec<0||sec>59)return null;
  const dt=new Date(Date.UTC(y,mo-1,d,h,min,sec,ms));
  return dt.getUTCFullYear()===y&&dt.getUTCMonth()===mo-1&&dt.getUTCDate()===d?dt:null;
}
function dayFromExcel(value){
  if(value===null||value===undefined||value==='')return null;
  if(typeof value==='number'||/^\d{5}(?:[.,]\d+)?$/.test(String(value).trim())){
    const n=Number(String(value).replace(',','.'));
    if(!Number.isFinite(n)||n<36526||n>=73416)return null;
    const d=new Date(Date.UTC(1899,11,30)+Math.round(n*DAY_MS));return Number.isFinite(d.getTime())?d:null;
  }
  if(typeof value!=='string')return null;
  const s=value.trim();
  let m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if(m)return strictWall(+m[3],+m[2],+m[1],+(m[4]||0),+(m[5]||0),+(m[6]||0));
  // Excel Online serializes local wall dates as ISO; Z is a transport suffix, not a timezone conversion.
  m=s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,9}))?)?Z?)?$/);
  if(m)return strictWall(+m[1],+m[2],+m[3],+(m[4]||0),+(m[5]||0),+(m[6]||0),+((m[7]||'').padEnd(3,'0').slice(0,3)||0));
  return null;
}
function looksLikeDate(v){return typeof v==='number'||/^\d{1,2}\/\d{1,2}\/|^\d{4}-\d{2}-|^\d{5}(?:[.,]\d+)?$/.test(String(v??'').trim());}
const dayKey = d => d?`${d.getUTCFullYear()}-${String(d.getUTCMonth()+1).padStart(2,'0')}-${String(d.getUTCDate()).padStart(2,'0')}`:'';
const dateLabel = (d,withTime=false) => d ? new Intl.DateTimeFormat('es-AR',{timeZone:'UTC',day:'2-digit',month:'2-digit',year:'2-digit',...(withTime?{hour:'2-digit',minute:'2-digit',hour12:false}:{})}).format(d) : '—';
const addDays=(date,n)=>new Date(date.getTime()+n*86400000);
function stageDateLabel(value, includeTime=false){
  const dt=dayFromExcel(value);
  if(dt)return dateLabel(dt,includeTime);
  return value===null||value===undefined||value===''?'—':String(value).trim();
}
// Equivalencia del diseño de etapa, independiente de la modalidad de ejecución.
// Configuración de Ingeniería: enviada con la fila de identificación del mismo snapshot.
// Sin una configuración única y coincidente con los pozos activos, no hay equivalentes.
function designConfig(y,wells){
  const rows=y.items?.[0]?.DisenoPAD;
  if(!Array.isArray(rows)||rows.length!==1)return {ok:false,reason:'configuración ausente o duplicada'};
  const c=rows[0];
  if(!c||typeof c!=='object'||Array.isArray(c)||String(c.Frente??'').trim()!==y.id||String(c.EstadoOperativo??'').trim().toLowerCase()!=='activo'||!String(c.Yacimiento??'').trim()||!String(c.PAD??'').trim())return {ok:false,reason:'identificación de PAD incompleta'};
  const design=String(c.Diseno??'').trim().toLowerCase();
  const raw=String(c.Factor??'').trim();
  const factor=/^\d+(?:[.,]\d+)?$/.test(raw)?Number(raw.replace(',','.')):NaN;
  if(!Number.isFinite(factor)||!((design==='convencional'&&factor===1)||(design==='simulfrac'&&factor>0&&factor<1)))return {ok:false,reason:'diseño o factor inválido'};
  const names=Array.from({length:6},(_,i)=>wellKey(c['Pozo'+(i+1)]));
  const actual=Array.from({length:6},(_,i)=>wellKey(wells.find(w=>w.id==='w'+(i+1))?.name));
  if(!actual.some(Boolean)||new Set(names.filter(Boolean)).size!==names.filter(Boolean).length||names.some((n,i)=>n!==actual[i]))return {ok:false,reason:'los pozos no coinciden con el PAD activo'};
  return {ok:true,pad:String(c.PAD).trim(),design,factor};
}
function equivalentStats(active,stats,now){
  const missing=active.filter(y=>!y.designConfig?.ok);
  const show=active.length>0&&!missing.length&&active.some(y=>y.designConfig.factor!==1);
  const values={};
  if(show){
    for(const key of EQUIV_METRICS){
      values[key]=Number.isFinite(stats[key])?active.reduce((acc,y)=>{
        const count=key==='velocity7'?y.events.filter(e=>dayKey(e.date)>=dayKey(addDays(now,-7))&&dayKey(e.date)<dayKey(now)).length/7:key==='planned'?y.wells.reduce((a,w)=>a+w.plan,0):key==='done'?y.events.length:key==='pending'?y.wells.reduce((a,w)=>a+w.pending,0):y.events.filter(e=>dayKey(e.date)===dayKey(addDays(now,key==='today'?0:-1))).length;
        return acc+count*y.designConfig.factor;
      },0):null;
    }
  }
  return {show,values,missing};
}
const EQUIV_METRICS=new Set(['planned','done','pending','yesterday','today','velocity7']);
const ENABLE_SEQUENCE=false; // postergada, motor conservado
const ENABLE_BOMBEO=false;
function normalizeMode(v){const t=String(v??'').trim().toLowerCase();return t==='zipper'?'zipper':t==='simulfrac'?'simulfrac':'unknown';}
function modeLabel(v){return v==='zipper'?'Zipper':v==='simulfrac'?'Simulfrac':'Sin modalidad';}
function parseYard(y){
  const items=Array.isArray(y.items)?y.items:[];
  const cfgRows=items[0]?.DisenoPAD;
  const cfg=Array.isArray(cfgRows)&&cfgRows.length===1&&cfgRows[0]?.Frente===y.id?cfgRows[0]:null;
  const status=String(cfg?.EstadoOperativo??'').trim().toLowerCase();
  const operation={status:status==='activo'?'active':status==='inactivo'?'inactive':'unknown',pad:String(cfg?.PAD??'').trim(),field:String(cfg?.Yacimiento??'').trim()};
  if(operation.status==='inactive'||items.length<1)return {...y,operation,wells:[],events:[],issues:[],hasData:false,designConfig:{ok:false}};
  const info=items[0]||{};
  const indexes=Object.keys(info).flatMap(k=>{const m=k.match(/^SecuenciaPozo(\d+)$/);return m?[+m[1]]:[]}).sort((a,b)=>a-b);
  const wells=[], issues=[]; const now=argentinaWall(); const seenWells=new Set();
  for(const i of indexes){
    const rawName=String(info[`FechaFracPozo${i}`]||'').trim();
    const plan=Number(info[`SecuenciaPozo${i}`])||0;
    // Don't show empty well slots in the second yard template.
    if(plan<=0 || !rawName)continue;
    const full=rawName;
    
    const nameMatch=full.match(/\b([A-Za-z]{2,5}-?\d{2,6})(?:\(h\))?/i);
    const name=nameMatch?nameMatch[1]:full;
    const desc=nameMatch?full.replace(nameMatch[0],'').trim():'';
    const identity=wellKey(name);if(seenWells.has(identity)){issues.push({kind:'conflict',text:'Pozo duplicado: '+full});continue;}seenWells.add(identity);
    const stages=[]; const byStage=new Map();
    for(const row of items.slice(2)){
      const id=String(row.Fila??'').match(/^#(\d+)$/);
      if(!id)continue;
      const number=Number(id[1]);
      const sequence=row[`SecuenciaPozo${i}`];
      const tpn=row[`TPNPozo${i}`];
      const frac=row[`FechaFracPozo${i}`];
      if(number<1||number>plan)continue;
      const parsed=dayFromExcel(frac), future=parsed&&parsed>now;
      const completed=Boolean(parsed&&!future);
      const annotation=!completed&&String(frac??'').trim()?String(frac).trim():'';
      if(future||(looksLikeDate(frac)&&!parsed))issues.push({kind:'date',text:`${full} E${number}: ${future?'fecha futura':'fecha inválida'}`});
      const candidate={number,sequence,tpn,fractured:frac,completed,annotation,fracDate:completed?parsed:null,mode:normalizeMode(row[`ModalidadPozo${i}`])};
      const prior=byStage.get(number);
      if(prior){
        const equal=String(prior.fractured??'').trim()===String(frac??'').trim()||(prior.completed&&completed&&+prior.fracDate===+parsed);
        issues.push({kind:equal?'duplicate':'conflict',text:`${full} E${number}: ${equal?'fila duplicada (contada una sola vez)':'fechas/estados contradictorios; etapa excluida'}`});
        if(equal&&prior.mode!==candidate.mode)prior.mode='unknown';
        if(!equal){prior.completed=false;prior.fracDate=null;prior.fractured='REVISAR DUPLICADO';prior.annotation='REVISAR DUPLICADO';}
      }else{byStage.set(number,candidate);stages.push(candidate);}
    }
    const done=stages.filter(s=>s.completed).length;
    wells.push({id:`w${i}`,name,full,desc,plan,stages,done,pending:Math.max(0,plan-done),progress:plan?done/plan:0,
      latest:stages.filter(s=>s.completed).map(s=>s.fracDate).sort((a,b)=>b-a)[0]||null});
  }
  const events=wells.flatMap(w=>w.stages.filter(s=>s.completed).map(s=>({date:s.fracDate,well:w.name,stage:s.number,mode:s.mode})));
  const ref=dayFromExcel(y.fechaReferencia)||events.map(x=>x.date).sort((a,b)=>b-a)[0]||null;
  return {...y,operation,wells,events,issues,reference:ref,hasData:wells.length>0,designConfig:designConfig(y,wells)};
}
function validYards(){return state.model.filter(x=>x.hasData)}
function individualKpiView(){return state.view==='kpi'||state.view==='movil';}
function normalizeYardSelection(){
  if(!state.raw)return false; // Esperar ambos JSON antes de elegir el primer frente activo.
  const before=state.yard;
  const exists=id=>id!=='todos'&&state.model.some(y=>y.id===id);
  if(individualKpiView()){
    if(!exists(state.yard))state.yard=exists(state.kpiYard)?state.kpiYard:(state.model.find(y=>y.operation?.status==='active'&&!y.readError)||state.model.find(y=>y.hasData&&!y.readError)||state.model[0])?.id||'';
    if(exists(state.yard)){state.kpiYard=state.yard;storage.set('sala_kpi_front_v634',state.yard);}
  }else{
    if(!exists(state.yard))state.yard='todos';
    state.pozosYard=state.yard;
  }
  return before!==state.yard;
}
function selectedYards(){
  // Nunca permitir que una selección antigua «todos» llegue al motor KPI.
  if(individualKpiView())return state.model.filter(y=>y.id===state.yard&&y.id!=='todos').slice(0,1);
  return state.yard==='todos'?state.model:state.model.filter(y=>y.id===state.yard);
}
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
function kpiStats(yards, now=argentinaWall()){
  const s=computeStats(yards), active=yards.filter(y=>y.hasData), today=new Date(dayKey(now)+'T00:00:00Z');
  const dates=Array.from({length:7},(_,i)=>addDays(today,i-7));
  const coverage=active.map(y=>{
    const first=y.events.map(e=>e.date).sort((a,b)=>a-b)[0];
    const t=Date.parse(y.lastUpdate||''); const published=Number.isFinite(t)&&t<=Date.now()+120000?argentinaWall(new Date(t)):null;
    const last=y.events.map(e=>e.date).sort((a,b)=>b-a)[0];
    return {first:first?dayKey(first):null,through:published?dayKey(published):last?dayKey(last):null,published,perDay:computeStats([y]).perDay};
  });
  function count(d,closed){
    const key=dayKey(d), next=dayKey(addDays(d,1));
    if(!coverage.length)return null;
    if(!coverage.every(c=>c.first&&c.first<=key&&c.through&&(closed?c.through>=next:c.through>=key)))return null;
    return s.perDay[key]||0;
  }
  const weekly=dates.map(d=>{
    const total=count(d,true), modes={zipper:0,simulfrac:0,unknown:0};
    if(total!==null)for(const e of s.events)if(dayKey(e.date)===dayKey(d))modes[e.mode==='zipper'||e.mode==='simulfrac'?e.mode:'unknown']++;
    return {date:d,count:total,...modes};
  });
  const invalid=active.some(y=>(y.issues||[]).some(i=>i.kind!=='duplicate'));
  const rate=!invalid&&weekly.every(d=>d.count!==null)?weekly.reduce((a,x)=>a+x.count,0)/7:null;
  let days=invalid?null:s.planned&&s.pending===0?0:rate>0?s.pending/rate:null;
  // Dos frentes pueden trabajar en paralelo: el último en terminar define el plazo conjunto.
  if(active.length>1){const individual=active.map(y=>kpiStats([y],now).days);days=individual.every(n=>n!==null)?Math.max(...individual):null;}
  const forecast=days===0?s.lastFrac:days!==null?addDays(now,days):null;
  const result={...s,now,weekly,velocity7:rate,today:count(today,false),yesterday:weekly[6].count,days,forecast,
    active,invalid,partial:yards.some(y=>y.operation?.status!=='inactive'&&(!y.hasData||y.readError||y.operation?.status==='unknown'))};
  return {...result,equivalents:equivalentStats(active,result,now)};
}
function validTarget(value){return typeof value==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(value)&&Number.isFinite(Date.parse(value+'T00:00:00Z'))&&dayKey(new Date(value+'T00:00:00Z'))===value}
function targetKey(y){return JSON.stringify([y.id,y.operation?.field,y.operation?.pad,...y.wells.map(w=>wellKey(w.name))]);}
function getTarget(y){const t=state.targets[targetKey(y)];return validTarget(t)?t:'';}
function scenario(s,target){
  const available=validTarget(target)?(new Date(target+'T00:00:00Z').getTime()+DAY_MS-s.now.getTime())/DAY_MS:null;
  return {available,required:!s.invalid&&s.planned&&available>0?s.pending/available:null};
}
const fmt2=n=>Number.isFinite(n)?new Intl.NumberFormat('es-AR',{minimumFractionDigits:2,maximumFractionDigits:2}).format(n):'—';
function metricValue(id,s){
  if(!s.planned)return '—';
  switch(id){
    case'planned':return fmtN(s.planned);
    case'done':return fmtN(s.done);
    case'pending':return fmtN(s.pending);
    case'progress':return fmtDec(s.progress*100)+'%';
    case'today':return fmtN(s.today);
    case'yesterday':return fmtN(s.yesterday);
    case'velocity7':return fmtDec(s.velocity7);
    case'remainingDays':return fmtDec(s.days);
    case'forecast':return dateLabel(s.forecast);
    case'required':return s.active.length===1?fmt2(scenario(s,getTarget(s.active[0])).required):'Por frente';
    default:return '—';
  }
}
function metricCard(item, stats){
  const value=metricValue(item.id,stats);
  const equivalent=EQUIV_METRICS.has(item.id)&&stats.equivalents?.show?`<div class="metric-equivalent"><span>${item.id==='velocity7'?'Equivalentes/día':'Equivalentes'}</span><strong>${item.id==='velocity7'?fmt2(stats.equivalents.values[item.id]):fmtDec(stats.equivalents.values[item.id])}</strong></div>`:'';
  return `<article class="metric-card ${item.id==='progress'?'progress-card':''}" data-metric-id="${item.id}" title="${esc(item.hint)}">
    <div class="metric-top"><span>${esc(item.label)}</span><span class="metric-glyph">${item.glyph}</span></div>
    <div class="metric-value${['forecast','required'].includes(item.id)?' date':''}">${esc(value)}</div>
    ${item.id==='progress'?`<div class="progress-track"><span style="width:${Math.min(100,stats.progress*100).toFixed(1)}%"></span></div>`:''}
    <div class="metric-foot${item.id==='done'?' emph':''}">${esc(item.unit)}</div>${equivalent}${item.id==='velocity7'?'<button type="button" class="inline-link" data-audit-velocity>Ver cálculo</button>':''}</article>`;
}
function renderMetricGrid(stats,ids=currentMetrics()){
  const valid=ids.map(id=>KPI_CATALOG.find(k=>k.id===id)).filter(Boolean);
  return `<div class="metric-grid">${valid.map(m=>metricCard(m,stats)).join('')||'<div class="empty-state">No hay KPI seleccionados.</div>'}</div>`;
}
function titleTop(eyebrow,title,subtitle,actions=''){
  return `<div class="page-top"><div><p class="eyebrow">${eyebrow}</p><h1 class="page-title">${title}</h1><p class="page-subtitle">${subtitle}</p></div>${actions?`<div class="page-actions">${actions}</div>`:''}</div>`;
}
function filterButtons(){
  return `<div class="filter-group" role="group" aria-label="Filtrar frente">
    ${individualKpiView()?'':`<button class="filter-chip ${state.yard==='todos'?'active':''}" data-yard="todos">Todos los frentes</button>`}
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
  const nums=stats.weekly.map(x=>x.count), max=Math.max(4,Math.ceil(Math.max(0,...nums.map(n=>n||0))/4)*4);
  const y=n=>136-n/max*112;
  const xs=i=>43+i*43;
  const groups=[['zipper','Zipper'],['simulfrac','Simulfrac'],['unknown','Sin modalidad']];
  const hasUnknown=stats.weekly.some(d=>d.count!==null&&d.unknown>0);
  function bars(d,i){
    if(d.count===null)return '';
    if(d.count===0)return `<rect x="${xs(i)-14}" y="135" width="28" height="1" class="chart-zero"/>`;
    let cumulative=0;
    return groups.map(([key])=>{const n=d[key]||0;if(!n)return '';const base=cumulative;cumulative+=n;const h=y(base)-y(cumulative);return `<rect x="${xs(i)-14}" y="${y(cumulative)}" width="28" height="${h}" class="chart-bar-${key}"/>${h>=11?`<text x="${xs(i)}" y="${y(cumulative)+h/2+3}" text-anchor="middle" class="chart-segment-number">${n}</text>`:''}`;}).join('');
  }
  const describe=d=>d.count===null?'Sin datos':`${d.count} etapas · Zipper: ${d.zipper} · Simulfrac: ${d.simulfrac} · Sin modalidad: ${d.unknown}`;
  return `<div class="weekly-chart"><svg viewBox="0 0 350 166" role="img" aria-label="Etapas por día: ${esc(stats.weekly.map(d=>dateLabel(d.date)+': '+describe(d)).join('; '))}">
    ${Array.from({length:5},(_,i)=>i*max/4).map(t=>`<line x1="28" x2="344" y1="${y(t)}" y2="${y(t)}" class="chart-grid"/><text x="23" y="${y(t)+4}" text-anchor="end" class="chart-axis">${t}</text>`).join('')}
    ${stats.weekly.map((d,i)=>`<g><title>${esc(dateLabel(d.date))}: ${esc(describe(d))}</title>${bars(d,i)}<text x="${xs(i)}" y="${d.count===null?127:y(d.count)-5}" text-anchor="middle" class="chart-number">${d.count??'—'}</text><text x="${xs(i)}" y="153" text-anchor="middle" class="chart-axis">${dayKey(d.date).slice(8,10)}/${dayKey(d.date).slice(5,7)}</text></g>`).join('')}
    ${stats.velocity7===null?'':`<line x1="28" x2="344" y1="${y(stats.velocity7)}" y2="${y(stats.velocity7)}" class="chart-average"/>`}</svg>
    <div class="chart-legend"><span><i class="chart-key zipper"></i> Zipper</span><span><i class="chart-key simulfrac"></i> Simulfrac</span>${hasUnknown?'<span><i class="chart-key unknown"></i> Sin modalidad</span>':''}<span><i class="chart-key avg"></i> Promedio: ${fmtDec(stats.velocity7)} e/d</span></div><p class="muted small">Total físico por día. Ayer y los seis días anteriores. — = cobertura no confirmada.${hasUnknown?' Gris: etapas realizadas sin modalidad válida.':''}</p></div>`;
}
// Período independiente del cálculo de los KPI. Un estado por frente y PAD.
const chartOptions=new Map();
let plotObserver;
function padHistory(stats){
  const start=stats.events.reduce((first,e)=>Math.min(first,+e.date),Infinity);
  if(!Number.isFinite(start))return {rows:[],avg:null};
  const first=new Date(dayKey(new Date(start))+'T00:00:00Z');
  const today=new Date(dayKey(stats.now)+'T00:00:00Z');
  const rows=Array.from({length:Math.max(0,(today-first)/86400000)},(_,i)=>({
    date:addDays(first,i),count:0,zipper:0,simulfrac:0,unknown:0
  }));
  for(const e of stats.events){
    const row=rows[Math.floor((e.date-first)/86400000)];
    if(row){row.count++;row[e.mode==='zipper'||e.mode==='simulfrac'?e.mode:'unknown']++;}
  }
  // Un día se cierra cuando la publicación alcanza el día siguiente.
  const published=Date.parse(stats.active[0]?.lastUpdate||'');
  const through=Number.isFinite(published)&&published<=Date.now()+120000?argentinaWall(new Date(published)):stats.lastFrac;
  const end=dayKey(through);
  for(const row of rows)if(dayKey(row.date)>=end)row.count=null;
  const avg=rows.length&&!stats.invalid&&rows.every(r=>r.count!==null)?rows.reduce((a,r)=>a+r.count,0)/rows.length:null;
  return {rows,avg};
}
function dailyPanel(stats){
  const key=JSON.stringify([state.yard,stats.active[0]?.operation?.pad]);
  if(!chartOptions.has(key))chartOptions.set(key,{full:false,fit:false,left:null});
  const opt=chartOptions.get(key);
  return {key,opt,stats};
}
let currentDaily;
function dailyMarkup(panel){
  const {stats,opt}=panel;
  const history=panel.history=opt.full?padHistory(stats):null;
  const rows=history?.rows;
  const subtitle=!opt.full?'Ventana móvil de 7 días calendario completos':rows.length?
    'PAD completo · '+dateLabel(rows[0].date)+' al '+dateLabel(rows.at(-1).date)+' · '+rows.length+(rows.length===1?' día':' días'):'PAD completo · Sin días cerrados desde la primera etapa';
  return `<div class="day-head"><h3>Etapas por día</h3><div class="day-tools">
    <label><input type="checkbox" data-days="full" ${opt.full?'checked':''}>Ver PAD completo</label>
    ${opt.full?'<label><input type="checkbox" data-days="fit" '+(opt.fit?'checked':'')+'>Mostrar todos los días sin desplazar</label>':''}</div></div>
    <p class="muted small">${subtitle}</p>${opt.full?historyMarkup(history):dailyChart(stats)}`;
}
function historyMarkup({rows,avg}){
  if(!rows.length)return '';
  const unknown=rows.some(r=>r.count!==null&&r.unknown);
  return `<div class="weekly-chart pad-days">
    <div class="days-frame"><div class="days-axis"></div><div class="days-window"></div></div>
    <input class="days-slider" type="range" aria-label="Desplazar fechas del PAD" min="0" hidden>
    <div class="chart-legend"><span><i class="chart-key zipper"></i> Zipper</span><span><i class="chart-key simulfrac"></i> Simulfrac</span>${unknown?'<span><i class="chart-key unknown"></i> Sin modalidad</span>':''}
    <span><i class="chart-key avg"></i> Promedio del PAD: ${avg===null?'—':fmtDec(avg)+' e/d'}</span></div>
    <div class="small muted days-info" aria-live="polite">${avg===null?'Promedio no disponible. Revisá la cobertura y los datos. — = cobertura no confirmada.':'Total físico por día hasta ayer. Seleccioná una barra para ver el detalle.'}</div></div>`;
}
function dayInfo(r){
  return dateLabel(r.date)+' · '+(r.count===null?'Cobertura no confirmada':r.count+' etapas · Zipper: '+r.zipper+' · Simulfrac: '+r.simulfrac+(r.unknown?' · Sin modalidad: '+r.unknown:''));
}
function historySvg({rows,avg},width,fit){
  const scale=Math.min(1.86,Math.max(1.12,(width+40)/350));
  const height=Math.round(166*scale);
  const span=width/scale, step=fit?span/rows.length:Math.max(43,span/rows.length);
  const w=Math.min(28,step*.65), length=Math.max(span,step*rows.length);
  const max=Math.max(4,Math.ceil(rows.reduce((a,r)=>Math.max(a,r.count||0),0)/4)*4);
  const y=n=>136-n/max*112;
  const text=(x,y,v,cls,anchor='middle')=>`<text x="${x}" y="${y}" text-anchor="${anchor}" class="${cls}">${v}</text>`;
  const line=(n,cls)=>`<line x1="0" x2="${length}" y1="${y(n)}" y2="${y(n)}" class="${cls}"/>`;
  let axis='',plot='';
  for(let i=0;i<5;i++){
    const n=i*max/4;
    axis+=text(23,y(n)+4,n,'chart-axis','end');
    plot+=line(n,'chart-grid');
  }
  let lastLabel=-Infinity;
  rows.forEach((r,i)=>{
    const x=(i+.5)*step;
    plot+='<g data-day="'+i+'"><title>'+esc(dayInfo(r))+'</title>';
    let sum=0;
    if(r.count===0)plot+=`<rect x="${x-w/2}" y="135" width="${w}" height="1" class="chart-zero"/>`;
    if(r.count!==null)for(const mode of ['zipper','simulfrac','unknown']){
      const n=r[mode];if(!n)continue;
      const base=y(sum); sum+=n;
      const top=y(sum),h=base-top;
      plot+=`<rect x="${x-w/2}" y="${top}" width="${w}" height="${h}" class="chart-bar-${mode}"/>`;
      if(h>=11&&w>=String(n).length*6+2)plot+=text(x,top+h/2+3,n,'chart-segment-number');
    }
    if(step>=17)plot+=text(x,r.count===null?127:y(r.count)-5,r.count??'—','chart-number');
    const labelX=Math.max(14,Math.min(length-14,x));
    if(labelX-lastLabel>=32){
      lastLabel=labelX;
      const k=dayKey(r.date);
      plot+=text(labelX,153,k.slice(8)+'/'+k.slice(5,7),'chart-axis');
    }
    plot+=`<rect x="${i*step}" y="0" width="${step}" height="162" fill="transparent"/></g>`;
  });
  if(avg!==null)plot+=line(avg,'chart-average');
  const svg=(size,body,label)=>`<svg style="width:${size}px;height:${height}px" width="${size}" height="${height}" viewBox="0 0 ${size/scale} 166" preserveAspectRatio="none" ${label}>${body}</svg>`;
  return {axis:svg(28*scale,axis,'aria-hidden="true"'),plot:svg(fit?width:Math.round(length*scale),plot,'role="img" aria-label="Etapas diarias del PAD"')};
}
function mountDaily(){
  plotObserver?.disconnect();
  const root=document.getElementById('dailyPanel');
  if(!root)return;
  const panel=currentDaily, {opt,history}=panel;
  root.onchange=e=>{
    const field=e.target.dataset.days;
    if(field!=='fit'&&field!=='full')return;
    opt[field]=e.target.checked;
    root.innerHTML=dailyMarkup(panel);
    mountDaily();
    root.querySelector('[data-days="'+field+'"]').focus({preventScroll:true});
  };
  if(!history?.rows.length)return;
  const win=root.querySelector('.days-window'), axis=root.querySelector('.days-axis'), slider=root.querySelector('.days-slider');
  const info=root.querySelector('.days-info');
  let lastWidth=0;
  function draw(){
    const width=win.clientWidth;
    if(!width||width===lastWidth)return;
    lastWidth=width;
    const svg=historySvg(history,width,opt.fit);
    axis.innerHTML=svg.axis;
    win.innerHTML=svg.plot;
    const limit=Math.max(0,win.scrollWidth-width);
    slider.hidden=opt.fit||!limit;
    slider.max=limit;
    win.scrollLeft=opt.fit?0:Math.min(limit,opt.left??limit);
    slider.value=win.scrollLeft;
  }
  win.onscroll=()=>{
    if(slider.hidden)return;
    slider.value=win.scrollLeft;
    opt.left=win.scrollLeft>=Number(slider.max)-1?null:Math.max(0,win.scrollLeft);
  };
  slider.oninput=()=>{win.scrollLeft=Number(slider.value);win.onscroll();};
  win.onclick=e=>{const g=e.target.closest('[data-day]');if(g)info.textContent=dayInfo(history.rows[g.dataset.day]);};
  draw();
  if(typeof ResizeObserver!=='undefined'){
    plotObserver=new ResizeObserver(draw);
    plotObserver.observe(win);
  }
}

function padStageChart(stats){
  const wellNumber=w=>Number(w.name.match(/\d+/)?.[0] ?? Infinity);
  const wells=stats.allWells.slice().sort((a,b)=>wellNumber(a)-wellNumber(b));
  if(!wells.length)return '<p class="muted small">No hay pozos configurados.</p>';
  const max=Math.max(...wells.map(w=>w.plan));
  const labels=['Zipper','Simulfrac','Sin modalidad','Restantes'];
  const sums=[0,0,0,0];
  const rows=wells.map(w=>{
    const nums=[0,0,0,w.plan-w.done];
    for(const s of w.stages)if(s.completed)nums[s.mode==='zipper'?0:s.mode==='simulfrac'?1:2]++;
    nums.forEach((n,i)=>sums[i]+=n);
    return {w,nums};
  });
  const visible=i=>i!==2||sums[2]>0;
  const keys=['zipper','simulfrac','unknown','remaining'];
  const pct=n=>100*n/max+'%';
  const step=[1,2,5,10,15,20,25,50,100].find(n=>n>=max/5)||Math.ceil(max/5);
  let axis='';
  for(let t=0;t<=max;t+=step)axis+='<span style="left:'+pct(t)+'">'+t+'</span>';
  const bars=rows.map(({w,nums})=>{
    const desc=labels.map((l,k)=>visible(k)?l+' '+nums[k]:'').filter(Boolean).join(' · ');
    const parts=nums.map((n,k)=>n?'<div class="pad-seg chart-bar-'+keys[k]+'" style="width:'+pct(n)+'"><span class="d'+String(n).length+'">'+fmtN(n)+'</span></div>':'').join('');
    const level=(w.desc||'').replace(/^\s*(?:\(h\)\s*)?[-–—·:|\s]*/i,'').trim();
    const label=level ? w.name+' · '+level : w.name;
    return '<div class="pad-row"><div class="pad-name">'+esc(label)+'</div><div class="pad-track" role="img" aria-label="'+desc+' · Plan '+w.plan+'" title="'+desc+' · Plan '+w.plan+'">'+parts+'<strong style="left:'+pct(w.plan)+'">'+fmtN(w.plan)+'</strong></div></div>';
  }).join('');
  const legend=labels.map((l,i)=>visible(i)?'<span><i class="chart-key '+keys[i]+'"></i> '+l+' · '+fmtN(sums[i])+'</span>':'').join('');
  return '<p class="muted small">Acumulado del PAD · '+fmtN(stats.done)+' de '+fmtN(stats.planned)+' etapas ejecutadas</p><div class="pad-plot"><div class="pad-body">'+bars+'<div class="pad-axis">'+axis+'</div></div><div class="chart-legend">'+legend+'</div><p class="muted small">El número al final de cada barra indica las etapas programadas del pozo.</p></div>';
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
  html+=`<div class="controls-row">${filterButtons()}<span class="pill-note">${state.dataMode==='web'?`Origen: JSON por frente · consulta cada ${state.refreshSeconds} s`:'Origen: copia local · sin actualización automática'}</span></div>`;
  if(noActive)html+=alertBanner('No hay datos cargados para el frente seleccionado. Cargá la hoja de Excel y regenerá el archivo JSON.','info');
  html+=renderMetricGrid(stats,['wells','planned','done','progress']);
  html+=`<section class="section"><div class="section-head"><h2>Estado por frente</h2><p>Un archivo JSON · dos operaciones</p></div><div class="yard-grid">${state.model.map(yardCard).join('')}</div></section>`;
  html+=`<section class="section two-col"><article class="panel"><h3>Etapas realizadas · Últimos 7 días del registro</h3><p class="muted small">Conteo por fecha de fractura, no en tiempo real</p>${dailyChart(stats)}</article><article class="panel"><h3>Avance por pozo</h3><p class="muted small">Realizadas / planificadas</p>${compactWellList(stats)}</article></section>`;
  return html;
}
function columnCell(value,kind){
  if(kind==='fractured'){
    const d=dayFromExcel(value);
    if(d&&d<=argentinaWall())return `<td class="done" title="Fractura registrada el ${esc(dateLabel(d))}"><span class="done-symbol">✓</span> ${esc(dateLabel(d))}</td>`;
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
    return `<div class="empty-state"><div class="empty-symbol">▥</div><h3>${esc(y.nombre)} · ${esc(frontStatus(y))}</h3><p>${y.operation?.status==='inactive'&&!y.readError?'Sin operación asignada; registros conservados en Excel.':'Verificar configuración y publicación del Excel.'}</p></div>`;
  }
  const hidden=state.hidden[y.id]||[];
  let wells=y.wells.filter(w=>!hidden.includes(w.name));
  if(!wells.length)wells=[y.wells[0]];
  const max=Math.max(1,...wells.map(w=>w.plan));
  const dataMax=Math.max(0,...wells.flatMap(w=>w.stages.filter(s=>s.sequence!==''&&s.sequence!==null&&s.sequence!==undefined).map(s=>s.number)));
  const dateHeader=`<tr><th class="stage-n" rowspan="2">ETAPA</th>${wells.map(w=>`<th colspan="3" class="well-head" style="${wellStyle(w)}" data-well-head>${esc(w.name)}<span class="well-sub">${esc(w.desc||'')} · ${w.plan} etapas</span></th>`).join('')}</tr>`;
  const subHeader=`<tr>${wells.map(w=>`<th data-well-sub style="${wellStyle(w)}">FECHA / HORA</th><th data-well-sub style="${wellStyle(w)}">TPN (m)</th><th data-well-sub style="${wellStyle(w)}">FRACTURADO</th>`).join('')}</tr>`;
  const rows=[];
  for(let num=1;num<=max;num++){
    const cells=wells.map(w=>{const tint=html=>html.replaceAll('<td','<td data-well-cell style="'+wellStyle(w)+'"');
      if(num>w.plan)return tint('<td class="empty-cell">—</td><td class="empty-cell">—</td><td class="empty-cell">—</td>');
      const s=w.stages.find(st=>st.number===num);
      if(!s)return tint('<td class="empty-cell">—</td><td class="empty-cell">—</td><td class="pending">Pendiente</td>');
      return tint(columnCell(s.sequence,'date')+columnCell(s.tpn,'tpn')+columnCell(s.fractured,'fractured'));
    }).join('');
    rows.push(`<tr class="${num===dataMax?'last-filled':''}"><td class="stage-n">#${String(num).padStart(2,'0')}</td>${cells}</tr>`);
  }
  return `<div class="table-shell"><div class="table-bar"><div><h3>${esc(y.nombre)} · Secuencia de etapas</h3><div class="table-meta">${wells.length} pozos visibles · ${fmtN(max)} etapas de rango</div></div><div class="well-toolbar">${ENABLE_SEQUENCE?`<label class="responsive-toggle"><input type="checkbox" data-seq-toggle="${esc(y.id)}" ${seqState.show[y.id]?'checked':''}> Mostrar secuencia</label>`:''}<button class="btn" data-action="config">Configurar pozos</button></div></div><div class="table-scroll" data-table="${esc(y.id)}"><table class="stage-table fit-stage-table" style="--visible-wells:${wells.length}; --detail-cols:${wells.length*3};"><thead>${dateHeader}${subHeader}</thead><tbody>${rows.join('')}</tbody></table></div></div>
  <div class="legend-row"><span><i class="legend-dot" style="background:var(--success)"></i> Realizada: fecha de fractura válida</span><span><i class="legend-dot" style="background:var(--warn)"></i> Estado especial informado</span><span>TPN en metros, según Excel</span></div>`;
}
function frontStatus(y){return y.readError?'Error de actualización':y.operation?.status==='inactive'?'Sin operación':y.operation?.status==='unknown'?'Configuración no confirmada':y.hasData?'En operación':'Sin datos';}
function frontLabel(y){const f=y.operation?.field,p=y.operation?.pad;return [f==='la-calera'?'La Calera':f==='bajo-del-choique'?'Bajo del Choique':f,p?'PAD '+p:'',frontStatus(y)].filter(Boolean).join(' · ');}
function renderPozos(){
  const selected=selectedYards();
  let html=titleTop('SEGUIMIENTO DE FRACTURA','Estado de pozos','Detalle operativo por etapa. Lectura de datos JSON; no hay carga ni edición desde esta pantalla.',
    `<button class="btn subtle" data-action="config">Configurar columnas</button><button class="btn primary" data-nav="kpi">Ver KPI</button>`);
  html+=`<div class="controls-row">${filterButtons()}<span class="pill-note">En PC se ajustan todos los pozos a la ventana · usá ☰ para ganar ancho</span></div>`;
  for(const y of selected){
    html+=`<section class="section"><div class="section-head"><h2>${esc(y.nombre)}</h2><p>${esc(frontLabel(y))}${y.hasData?' · '+esc(y.wells.length+' pozos · '+referenceText(computeStats([y]))):''}</p></div>${stageTable(y)}`;
    if(y.advertencias&&y.advertencias.length&&y.hasData){
      html+=alertBanner(`<strong>Revisión del Excel:</strong> ${y.advertencias.length} pozo(s) declaran más etapas que las filas disponibles. El tablero muestra las etapas faltantes como pendientes, sin inventar fechas.`);
    }
    if(ENABLE_SEQUENCE)html+=sequenceContainer(y);
    html+='</section>';
  }
  return html;
}
function simulationPanel(y,stats,showSensitivity=false,onlyTable=false){
  const target=getTarget(y), {available,required}=scenario(stats,target), rate=stats.velocity7;
  const eq=stats.equivalents.show, factor=y.designConfig?.factor;
  const eqRate=v=>Number.isFinite(v)?fmt2(v*factor):'—';
  const comparable=required!==null&&rate!==null&&stats.pending>0;
  const scale=Math.max(0.001,rate||0,required||0);
  const expired=available!==null&&available<=0;
  const status=stats.pending===0?'PAD finalizado':!target?'Seleccioná una fecha para evaluar el escenario.':expired?'Fecha objetivo vencida.':rate===null?'Sin velocidad histórica suficiente para comparar.':rate>=required?'Al ritmo actual, el objetivo es alcanzable.':'Se requiere incrementar el ritmo de fractura.';
  const table=`<div class="sensitivity-wrap"><h4>Sensibilidad · ${esc(y.nombre)}</h4><p class="muted small">Objetivo ±3 días. Horas restantes incluidas.</p>${!target?'<p class="muted">Elegí una fecha en el simulador.</p>':`<table class="scenario-table"><thead><tr><th>Fecha objetivo</th><th>Días disp.</th><th>Etapas/día</th>${eq?'<th>Equiv./día</th>':''}</tr></thead><tbody>${[-3,-2,-1,0,1,2,3].map(i=>{const d=dayKey(addDays(new Date(target+'T00:00:00Z'),i)),sc=scenario(stats,d);return `<tr class="${i===0?'scenario-selected':''}"><td><button class="scenario-date" data-target-yard="${esc(y.id)}" data-target-date="${d}">${dateLabel(new Date(d+'T00:00:00Z'))}${i===0?' •':''}</button></td><td>${sc.available>0?fmt2(sc.available):'—'}</td><td class="${sc.required!==null&&rate!==null?(sc.required>rate?'scenario-bad':'scenario-good'):''}">${fmt2(sc.required)}</td>${eq?`<td>${eqRate(sc.required)}</td>`:''}</tr>`}).join('')}</tbody></table>`}</div>`;
  if(onlyTable)return `<article class="panel">${table}</article>`;
  return `<article class="panel simulation-panel"><h3>Simulador de finalización · ${esc(y.nombre)}</h3><p class="muted small">Escenario individual. No modifica Excel ni GitHub.</p><div class="sim-summary"><div><small>Fin estimado al ritmo real</small><strong>${dateLabel(stats.forecast)}</strong></div><div><small>Etapas pendientes</small><strong>${fmtN(stats.pending)}</strong></div></div>
    <div class="target-controls"><label for="target-${esc(y.id)}">Fecha objetivo</label><input type="date" id="target-${esc(y.id)}" data-target-input="${esc(y.id)}" min="${dayKey(stats.now)}" value="${esc(target)}"><button type="button" class="btn subtle" data-target-clear="${esc(y.id)}">Limpiar</button></div>
    <div class="target-offsets">${[-3,-1,1,3].map(n=>`<button class="btn subtle" data-target-yard="${esc(y.id)}" data-target-offset="${n}" ${target?'':'disabled'}>${n>0?'+':''}${n} d</button>`).join('')}</div>
    <div class="sim-summary sim-output"><div><small>Días disponibles</small><strong>${available>0?fmt2(available):'—'}</strong></div><div><small>Velocidad requerida</small><strong>${fmt2(required)} <small>e/d</small></strong>${eq?`<small>Equivalentes/día: ${eqRate(required)}</small>`:''}</div></div>
    ${comparable?`<div class="sim-bars"><div><span>Velocidad real · 7 días</span><strong>${fmt2(rate)} e/d</strong></div><div class="progress-track"><span style="width:${rate/scale*100}%;background:var(--accent)"></span></div><div><span>Velocidad requerida</span><strong>${fmt2(required)} e/d</strong></div><div class="progress-track"><span style="width:${required/scale*100}%;background:${required>rate?'var(--danger)':'var(--success)'}"></span></div></div>`:''}
    <p class="scenario-status ${comparable?(required>rate?'scenario-bad':'scenario-good'):''}">${esc(status)}</p><p class="muted small">Límite: fin del día objetivo (hora argentina). Se consideran fracciones del día. La proyección supone ritmo constante.</p>${showSensitivity?table:''}</article>`;
}
function renderKpi(){
  const selected=selectedYards(),stats=kpiStats(selected),mobile=state.view==='movil',components=currentComponents();
  const pub=selected.filter(y=>y.hasData).map(y=>Date.parse(y.lastUpdate||'')).filter(Number.isFinite).sort((a,b)=>a-b)[0];
  let html=titleTop(mobile?'CONSULTA RÁPIDA · CELULAR':'INDICADORES DE FRACTURA',mobile?'Vista móvil':'Tableros KPI',`Día operativo: ${dateLabel(stats.now)} · hora argentina.`, `<button class="btn subtle" data-action="config">Configurar vista</button><button class="btn primary" data-action="share">Copiar enlace</button>${!mobile?'<button class="btn subtle" data-action="fullscreen">Pantalla completa</button>':''}`);
  html+=`<div class="controls-row">${filterButtons()}<button class="btn" data-nav="${mobile?'kpi':'movil'}">${mobile?'Volver a KPI':'Abrir vista móvil ↗'}</button></div><div class="data-caption">Última publicación${stats.active.length>1?' (más antigua de la selección)':''}: <strong>${Number.isFinite(pub)?dateLabel(argentinaWall(new Date(pub)),true):'—'}</strong> · ${state.dataMode==='web'?`Consulta JSON cada ${state.refreshSeconds} s`:'Copia local / manual'}</div>`;
  html+=`<div class="data-caption">${selected.map(y=>'<strong>'+esc(y.nombre)+'</strong> · '+esc(frontLabel(y))).join(' &nbsp; | &nbsp; ')}</div>`;
  if(!stats.planned)html+=alertBanner(selected.every(y=>y.operation?.status==='inactive'&&!y.readError)?'Sin operación activa.':'Sin pozos configurados para esta selección. No se muestran ceros ficticios.','info');
  else if(stats.partial)html+=alertBanner('La selección incluye un frente con datos o configuración no confirmados. Resultados provisionales; verificar con Sala.','info');
  if(stats.planned&&stats.velocity7===null)html+=alertBanner('No se puede confirmar la cobertura de los siete días completos. Las proyecciones de ritmo quedan sin valor.','info');
  const warnings=selected.flatMap(y=>(y.issues||[]).map(i=>y.nombre+': '+i.text));
  if(warnings.length)html+=alertBanner('<strong>Control de calidad de datos:</strong> '+esc(warnings.slice(0,5).join(' · '))+(warnings.length>5?' · '+(warnings.length-5)+' más; ver cálculo.':'')+'. '+(stats.invalid?'Los conteos son provisionales; velocidad y proyecciones bloqueadas hasta corregir las inconsistencias.':'Duplicados idénticos descontados.'));
  const stale=selected.filter(y=>y.hasData&&(!Number.isFinite(Date.parse(y.lastUpdate||''))||Date.now()-Date.parse(y.lastUpdate)>6*3600000));
  const selectedErrors=selected.filter(y=>y.readError).map(y=>y.nombre+': '+y.readError);
  if(stale.length||selectedErrors.length)html+=alertBanner('Datos posiblemente desactualizados: '+esc([...new Set([...stale.map(y=>y.nombre),...selectedErrors])].join(' · '))+'. Umbral orientativo: 6 h desde la publicación; verificar con Sala.');
  if(stats.equivalents.missing.length)html+=alertBanner('Equivalentes no disponibles: '+esc(stats.equivalents.missing.map(y=>y.nombre+' ('+(y.designConfig?.reason||'sin configuración')+')').join(' · '))+'. Verificar configuración de Ingeniería en Excel. Los indicadores físicos se mantienen.','info');
  const missingModes=stats.events.filter(e=>e.mode==='unknown').length;
  if(missingModes)html+=alertBanner(`${fmtN(missingModes)} etapas realizadas sin modalidad informada o consistente. Se incluyen en los totales físicos y, cuando corresponde, en equivalentes; no se atribuyen a Zipper ni Simulfrac.`,'info');
  if(ENABLE_BOMBEO){
    html+=`<div class="filter-group" role="group" aria-label="Tipo de indicadores"><button class="filter-chip ${state.kpiSection==='avance'?'active':''}" data-kpi-section="avance">Avance operativo</button><button class="filter-chip ${state.kpiSection==='bombeo'?'active':''}" data-kpi-section="bombeo">Eficiencia operativa</button></div>`;
    if(state.kpiSection==='bombeo')return html+renderBombeo(selected);
  }
  html+=renderMetricGrid(stats);
  const ordered=components.slice();
  // Ubicar bombeo junto al avance acumulado; respetar las preferencias de los otros paneles.
  const pumpAfter=ordered.includes('wells')?'wells':ordered.includes('weekly')?'weekly':null;
  if(!pumpAfter)html+=pumpPanel(selected[0],stats.now);
  // Si el KPI requerido es visible, el selector de fecha sigue disponible aunque se oculte su panel.
  if((currentMetrics().includes('required')||ordered.includes('sensitivity'))&&!ordered.includes('simulation'))ordered.unshift('targetOnly');
  for(const id of ordered){
    if(id==='weekly'){
      currentDaily=dailyPanel(stats);
      html+='<section class="section"><article id="dailyPanel" class="panel">'+dailyMarkup(currentDaily)+'</article></section>';
    }
    if(id==='wells')html+=`<section class="section"><article class="panel"><h3>Etapas ejecutadas vs. plan por pozo</h3>${padStageChart(stats)}</article></section>`;
    if(id===pumpAfter)html+=pumpPanel(selected[0],stats.now);
    if(id==='targetOnly')html+=`<section class="section scenario-grid">${stats.active.map(y=>`<article class="panel"><h3>Fecha objetivo · ${esc(y.nombre)}</h3><div class="target-controls"><label for="target-${esc(y.id)}">Escenario individual</label><input type="date" id="target-${esc(y.id)}" data-target-input="${esc(y.id)}" min="${dayKey(stats.now)}" value="${esc(getTarget(y))}"><button type="button" class="btn subtle" data-target-clear="${esc(y.id)}">Limpiar</button></div></article>`).join('')}</section>`;
    if(id==='simulation')html+=`<section class="section scenario-grid">${stats.active.map(y=>simulationPanel(y,kpiStats([y],stats.now))).join('')||'<article class="panel muted">Simulador: sin etapas programadas.</article>'}</section>`;
    if(id==='sensitivity')html+=`<section class="section scenario-grid">${stats.active.map(y=>simulationPanel(y,kpiStats([y],stats.now),false,true)).join('')}</section>`;
  }
  html+=`<p class="kpi-description">Días completos: 00:00–24:00 hora argentina. Los días sin fractura cuentan como cero dentro del período cubierto; antes del primer registro o después del último día confirmado de publicación se indica —. La última publicación no certifica que el reporte esté completo. La velocidad se divide por 7; el día actual se excluye. ${stats.equivalents.show?'Equivalentes = suma de etapas físicas de cada PAD × su factor de diseño configurado por Ingeniería, independiente de la modalidad. ':''} Las proyecciones permanecen en etapas físicas; la velocidad equivalente es informativa. Las proyecciones usan la fecha actual y el ritmo de 7 días. Cada indicador corresponde únicamente al frente seleccionado. Los escenarios se guardan solo en este navegador, por frente. La configuración del escenario no se incluye al copiar el enlace.</p>`;
  return html;
}
function updateStatus(){
  const err=Boolean(state.lastError);
  const offline=location.protocol==='file:';
  const isLocal=state.dataMode==='local' || state.dataMode==='manual';
  const ok=Boolean(state.raw)&&!err;
  const text=err?(state.raw?'Error de actualización':'Sin datos JSON'):ok?(isLocal?'DATOS LOCALES · NO LIVE':`JSON ${new Intl.DateTimeFormat('es-AR',{timeZone:AR_ZONE,hour:'2-digit',minute:'2-digit',hourCycle:'h23'}).format(state.lastRead)}`):'Consultando…';
  document.getElementById('syncLabel').textContent=text;
  document.getElementById('sideStatus').textContent=err?'Error de lectura':ok?(isLocal?'Archivo local · sin sincronización':'JSON disponible · automático'):'Consultando JSON';
  for(const id of ['sideDot','topDot'])document.getElementById(id).className='live-dot'+(err?' err':ok?' ok':'');
  document.getElementById('syncPill').title=err?state.lastError:(state.raw?`Generado: ${state.raw.generadoEn||'sin fecha'}`:'');
  if(state.raw){document.getElementById('footerDate').textContent=`Fuente: ${state.raw.origenLibro||'JSON'} · ${isLocal?'Copia local · sin actualización automática':`Refresco JSON: ${state.refreshSeconds}s`}`}
  document.getElementById('refreshBtn').title=offline?'Recargar datos locales (no consulta JSON en file://)':'Volver a consultar JSON de ambos frentes';
}
function renderNav(){
  document.body.classList.toggle('light',state.light);
  document.body.classList.toggle('mobile-mode',state.view==='movil');
  document.body.classList.toggle('sidebar-collapsed',state.sidebarCollapsed);
  document.querySelectorAll('[data-nav]').forEach(b=>b.classList.toggle('active',b.dataset.nav===state.view));
  const yardNav=document.getElementById('yardNav');
  yardNav.innerHTML=(individualKpiView()?'':`<button class="yard-link ${state.yard==='todos'?'active':''}" data-yard="todos"><span class="yard-dot" style="background:#99b3d0"></span><span class="yard-name">Todos los frentes</span></button>`)+
    state.model.map(y=>`<button class="yard-link ${state.yard===y.id?'active':''}" data-yard="${esc(y.id)}"><span class="yard-dot" style="background:${safeColor(y.color)}"></span><span class="yard-name">${esc(y.nombre)}</span><span class="yard-count">${y.hasData?y.wells.length:'—'}</span></button>`).join('');
  document.getElementById('currentBreadcrumb').textContent={pozos:'Estado de pozos',kpi:'Tableros KPI',movil:'Vista móvil'}[state.view];
  const toggle=document.getElementById('sidebarToggle');
  toggle.setAttribute('aria-expanded',String(!state.sidebarCollapsed));
  toggle.setAttribute('title',state.sidebarCollapsed?'Mostrar menú lateral':'Ocultar menú lateral');
}
function render(){
  if(normalizeYardSelection())updateAddress(true);
  renderNav();updateStatus();
  const main=document.getElementById('mainContent');
  if(!state.raw){
    main.innerHTML=state.lastError?`<div class="empty-dashboard">${alertBanner('<strong>No hay datos para mostrar.</strong> Verificá los archivos incluidos y probá cargar un JSON desde el ícono ⇪.')}</div>`:'<div class="loading"><div class="spinner"></div><h2>Cargando información…</h2><p>Consultando JSON por frente</p></div>';
    return;
  }
  main.innerHTML=state.view==='pozos'?renderPozos():renderKpi();
  mountDaily();mountPump();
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
  url.searchParams.delete('yacimiento');url.searchParams.set('frente',state.yard);
  if(state.view==='kpi'||state.view==='movil'){url.searchParams.set('metricas',currentMetrics().join(','));url.searchParams.set('componentes',currentComponents().join(','));}
  else {url.searchParams.delete('metricas');url.searchParams.delete('componentes');}
  url.searchParams.delete('modo');
  if(state.view==='movil')url.searchParams.set('vm','2');
  else url.searchParams.delete('vm');
  return url.toString();
}
function updateAddress(replace=false){
  try { history[replace?'replaceState':'pushState']({},'',urlForCurrent()); } catch(err) { /* Algunos navegadores bloquean history en file://. */ }
}
function gotoView(view, yard){
  const wasKpi=individualKpiView();
  if(!wasKpi)state.pozosYard=state.yard;
  state.view=view;
  if(yard!==undefined)state.yard=yard;
  else if(wasKpi!==individualKpiView())state.yard=individualKpiView()?(state.kpiYard||'todos'):state.pozosYard;
  normalizeYardSelection();updateAddress();render();scrollTo({top:0,behavior:'smooth'});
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
function kpiRow(k, checked, scope){
  return `<div class="kpi-option" data-kpi-row="${k.id}" data-scope="${scope}">
    <label class="kpi-option-label"><input type="checkbox" data-kpi="${k.id}" ${checked?'checked':''}><span>${esc(k.label)}</span></label>
    <div class="order-arrows"><button type="button" data-move-kpi="up" aria-label="Subir ${esc(k.label)}" title="Subir">↑</button><button type="button" data-move-kpi="down" aria-label="Bajar ${esc(k.label)}" title="Bajar">↓</button></div>
  </div>`;
}
function drawKpiSettings(containerId, selected, scope){
  const catalog=containerId.includes('Component')?COMPONENTS:KPI_CATALOG;
  const byId=new Map(catalog.map(k=>[k.id,k]));
  const ordered=[...selected,...catalog.map(k=>k.id).filter(id=>!selected.includes(id))];
  document.getElementById(containerId).innerHTML=ordered.map(id=>kpiRow(byId.get(id),selected.includes(id),scope)).join('');
}
function configuredMetrics(containerId){
  return [...document.querySelectorAll(`#${containerId} .kpi-option`)]
    .filter(row=>row.querySelector('input[type="checkbox"]').checked)
    .map(row=>row.dataset.kpiRow);
}
function moveMetric(button){
  const row=button.closest('.kpi-option');if(!row)return;
  const adjacent=button.dataset.moveKpi==='up'?row.previousElementSibling:row.nextElementSibling;
  if(!adjacent)return;
  if(button.dataset.moveKpi==='up')adjacent.before(row);else adjacent.after(row);
}
function openSettings(){
  const dialog=document.getElementById('settingsDialog');
  drawKpiSettings('metricSettings',state.metrics,'desktop');
  drawKpiSettings('mobileMetricSettings',state.mobileMetrics,'mobile');
  drawKpiSettings('desktopComponentSettings',state.components,'desktop-components');
  drawKpiSettings('mobileComponentSettings',state.mobileComponents,'mobile-components');
  const wells=state.model.flatMap(y=>y.wells.map(w=>({y,w})));
  document.getElementById('wellSettings').innerHTML=wells.length?wells.map(({y,w})=>{
    const hidden=(state.hidden[y.id]||[]).includes(w.name);
    return `<label class="setting-check"><input type="checkbox" data-well="${esc(w.name)}" data-well-yard="${esc(y.id)}" ${hidden?'':'checked'}><span>${esc(w.name)} <span class="tiny-note">· ${esc(y.nombre)}</span></span></label>`;
  }).join(''):'<p class="muted small">Sin pozos configurados.</p>';
  document.getElementById('autoScrollToggle').checked=state.autoScroll;
  dialog.showModal();
}
function saveSettings(){
  const ms=configuredMetrics('metricSettings');
  const mobileMs=configuredMetrics('mobileMetricSettings');
  if(!ms.length||!mobileMs.length){showToast('Elegí al menos un indicador por vista.');return}
  const hidden={};
  for(const y of state.model){
    const cbs=[...document.querySelectorAll(`#wellSettings input[data-well-yard="${CSS.escape(y.id)}"]`)];
    const checked=cbs.filter(x=>x.checked);
    if(cbs.length&&!checked.length){showToast('Dejá al menos un pozo visible por frente.');return}
    hidden[y.id]=cbs.filter(x=>!x.checked).map(x=>x.dataset.well);
  }
  state.metrics=ms;state.mobileMetrics=mobileMs;state.hidden=hidden;
  state.components=configuredMetrics('desktopComponentSettings');state.mobileComponents=configuredMetrics('mobileComponentSettings');
  storage.set('sala_components_desktop_v61',state.components);storage.set('sala_components_mobile_v61',state.mobileComponents);storage.set('sala_mobile_layout',2);
  state.autoScroll=document.getElementById('autoScrollToggle').checked;
  storage.set('sala_metrics_desktop_v61',ms);storage.set('sala_metrics_mobile_v61',mobileMs);storage.set('sala_wells_hidden_v1',hidden);storage.set('sala_scroll_v1',state.autoScroll);
  document.getElementById('settingsDialog').close();
  updateAddress(true);render();showToast('Configuración guardada en este dispositivo.');
}
function resetSettings(){
  state.metrics=DEFAULT_KPI.slice();state.mobileMetrics=DEFAULT_MOBILE_KPI.slice();state.hidden={};state.autoScroll=true;
  drawKpiSettings('metricSettings',DEFAULT_KPI,'desktop');
  drawKpiSettings('mobileMetricSettings',DEFAULT_MOBILE_KPI,'mobile');
  drawKpiSettings('desktopComponentSettings',DEFAULT_COMPONENTS,'desktop-components');
  drawKpiSettings('mobileComponentSettings',DEFAULT_MOBILE_COMPONENTS,'mobile-components');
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
  }else {state.model=data.yacimientos.map(parseYard);updateStatus();refreshKpiClock();}
}
function refreshKpiClock(){if(state.raw&&state.view!=='pozos'&&!document.activeElement?.matches('input[type="date"]')&&!document.getElementById('settingsDialog').open){document.getElementById('mainContent').innerHTML=renderKpi();mountDaily();mountPump();}}
async function importLocalJson(file){
  try{
    if(!file)return;
    const data=JSON.parse(await file.text());
    receiveData(data,'manual');
    showToast('JSON cargado: '+file.name+' (solo en esta sesión).');
  }catch(err){showToast('Error al leer JSON: '+(err.message||err));}
}
async function fetchData(manual=false){
  if(seqState.reading)return;
  seqState.reading=true;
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
    // Se leen ambos cada 10 s (valor de state.refreshSeconds).
    const archivos=[
      {id:'frente-1',archivo:'data-frente-1.json',nombre:'Frente 1',color:'#5d94ff',hoja:'ESTADO_POZOS'},
      {id:'frente-2',archivo:'data-frente-2.json',nombre:'Frente 2',color:'#42b6ad',hoja:'ESTADO_POZOS'}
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
      return {...(previo||{...meta,estado:'sin_datos',items:[]}),readError:error};
    });
    const timestamps=datos.filter(d=>d.obj?.lastUpdate).map(d=>String(d.obj.lastUpdate)).sort();
    const consolidado={schemaVersion:2,generadoEn:timestamps.at(-1)||null,
      origenLibro:'Excel Teams → Power Automate → GitHub',yacimientos};
    receiveData(consolidado,'web');
    if(errores.length){state.lastError='Sin actualizar '+errores.join(' · ');updateStatus();}
    if(manual)showToast(errores.length?'Actualización parcial: revisá estado de lectura.':'JSON de ambos frentes actualizado.');
  }catch(err){
    state.lastError=String(err.message||err);
    updateStatus();
    if(!state.raw)render();
    if(manual)showToast('No fue posible leer los datos: '+state.lastError);
  }finally{refresh.disabled=false;seqState.reading=false;if(ENABLE_SEQUENCE&&location.protocol!=='file:')void refreshSequences();}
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
  document.getElementById('settingsDialog').addEventListener('click',e=>{const btn=e.target.closest('[data-move-kpi]');if(btn)moveMetric(btn);});
  function storeTarget(id,value){const y=state.model.find(y=>y.id===id);if(!y)return;const key=targetKey(y);if(validTarget(value))state.targets[key]=value;else delete state.targets[key];storage.set('sala_targets_v61',state.targets);render();}
  document.addEventListener('change',e=>{if(e.target.matches('[data-bombeo-date]')){state.pumpingDate=e.target.value;render();return;}const input=e.target.closest('[data-target-input]');if(input)storeTarget(input.dataset.targetInput,input.value);const toggle=e.target.closest('[data-seq-toggle]');if(toggle){seqState.show[toggle.dataset.seqToggle]=toggle.checked;storage.set('sala_seq_show_v62',seqState.show);updateSequencePanels();}});
  document.addEventListener('input',e=>{if(e.target.matches('[data-seq-range]')){const id=e.target.dataset.yardId;seqState.manualRange[id]=true;seqState.ranges[id]??={};seqState.ranges[id][e.target.dataset.seqRange]=e.target.value;updatePrintButton(id);}});
  document.addEventListener('click',event=>{
    const section=event.target.closest('[data-kpi-section]');if(section&&ENABLE_BOMBEO){state.kpiSection=section.dataset.kpiSection;render();return;}
    const next=event.target.closest('[data-seq-next]');if(next){delete seqState.manualRange[next.dataset.seqNext];updateSequencePanels();return;}
    const print=event.target.closest('[data-seq-print]');if(print){void printSequence(print.dataset.seqPrint);return;}
    if(event.target.closest('[data-audit-velocity]')){openVelocityAudit();return;}
    const target=event.target.closest('[data-target-yard],[data-target-clear]');
    if(target){if(target.dataset.targetClear){storeTarget(target.dataset.targetClear,'');return;}
      const id=target.dataset.targetYard, old=getTarget(state.model.find(y=>y.id===id));let date=target.dataset.targetDate;
      if(!date&&validTarget(old))date=dayKey(addDays(new Date(old+'T00:00:00Z'),Number(target.dataset.targetOffset)));
      if(validTarget(date)&&date>=dayKey(argentinaWall()))storeTarget(id,date);return;}
    const el=event.target.closest('[data-nav],[data-yard],[data-open-yard],[data-action]');
    if(!el)return;
    if(el.dataset.nav){gotoView(el.dataset.nav);return}
    if(el.dataset.yard){if(individualKpiView()&&el.dataset.yard==='todos')return;state.yard=el.dataset.yard;normalizeYardSelection();updateAddress();render();return}
    if(el.dataset.openYard){gotoView('pozos',el.dataset.openYard);return}
    switch(el.dataset.action){
      case'config':openSettings();break;
      case'fullscreen':if(document.fullscreenElement)document.exitFullscreen?.();else document.documentElement.requestFullscreen?.().catch(()=>showToast('Pantalla completa no disponible.'));break;
      case'share':copyCurrentUrl();break;
      case'manager':gotoView(state.view==='movil'?'kpi':'movil');break;
    }
  });
  window.addEventListener('popstate',()=>{
    const p=new URLSearchParams(location.search);
    state.view=['pozos','kpi','movil'].includes(p.get('vista'))?p.get('vista'):(p.get('modo')==='gerencial'?'movil':'pozos');
    state.yard=frontParam(p);
    const ids=(p.get('metricas')||'').split(',').filter(id=>KPI_CATALOG.some(k=>k.id===id));
    if(ids.length){if(state.view==='movil')state.mobileMetrics=ids;else if(state.view==='kpi')state.metrics=ids;}
    if(p.has('componentes')){const c=normalizeComponents((p.get('componentes')||'').split(','),[]);if(state.view==='movil')state.mobileComponents=mobileSelection(c,p.get('vm'));else if(state.view==='kpi')state.components=c;}
    render();
  });
  updateAddress(true);
  render();fetchData();
  if(location.protocol!=='file:')setInterval(()=>fetchData(),state.refreshSeconds*1000);else setInterval(refreshKpiClock,state.refreshSeconds*1000);
}
document.addEventListener('DOMContentLoaded',init);

// v6.2 — color fijo por posición y módulo de secuencia independiente.
const WELL_COLORS=['#ffff00','#92d050','#396593','#ff0000','#ffffff','#bfbfbf'];
const WELL_TINTS=['#fffbd2','#eef8df','#e5eef8','#ffe8e8','#fafafa','#eeeeee'];
function wellKey(v){return String(v??'').trim().replace(/\(h\)/ig,'').replace(/\s+/g,'').toLowerCase();}
function wellStyle(w){const i=Math.max(0,Math.min(5,Number(String(w.id).slice(1))-1||0));return `--well-color:${WELL_COLORS[i]};--well-tint:${WELL_TINTS[i]};--well-ink:${[2,3].includes(i)?'#ffffff':'#15334b'}`;}
const seqState={show:storage.get('sala_seq_show_v62',{})||{},ranges:{},manualRange:{},data:{},reading:false,seqReading:false,printing:false};
const SEQ_IDS=['frente-1','frente-2'];
const seqFile=id=>`secuencia-${id}.json`;
function integerStage(v){if(v===null||v===undefined||String(v).trim()==='')return null;const m=String(v).trim().match(/^E?([1-9]\d*)$/i);return m?Number(m[1]):NaN;}
function normalizeSequence(obj,id){
  if(!obj||obj.id!==id||!obj.control||!Array.isArray(obj.items))throw Error('Estructura de secuencia no válida');
  const c=obj.control, status=String(c.Estado||'').trim().toUpperCase();
  if(!['VIGENTE','EN REVISIÓN','DESACTUALIZADA'].includes(status))throw Error('Estado no reconocido');
  const names=Array.from({length:6},(_,i)=>String(c[`Pozo${i+1}`]??'').trim());
  const rows=[]; const seen=new Set(),stages=new Set();
  for(const item of obj.items){
    if(!Array.isArray(item)||item.length!==9)throw Error('Fila sin las nueve columnas OSIRIS');
    const sec=Number(item[0]);if(!Number.isInteger(sec)||sec<1||seen.has(sec))throw Error('Secuencia duplicada o inválida');seen.add(sec);
    const values=item.slice(1,7).map(integerStage);if(values.some(Number.isNaN)||values.filter(x=>x!==null).length<1||values.filter(x=>x!==null).length>2)throw Error('Etapas inválidas: Sec '+sec);
    values.forEach((v,i)=>{if(v===null)return;if(!names[i])throw Error('Falta nombre de pozo');const k=wellKey(names[i])+':'+v;if(stages.has(k))throw Error('Etapa repetida en la secuencia');stages.add(k);});
    rows.push({sec,values,activity:String(item[7]??''),condition:String(item[8]??'')});
  }
  if(rows.some((r,i)=>i>0&&r.sec!==rows[i-1].sec+1)||rows.length&&rows[0].sec!==1)throw Error('La secuencia completa debe iniciar en 1 y ser correlativa');
  const named=names.filter(Boolean).map(wellKey);if(new Set(named).size!==named.length)throw Error('Nombres de pozos repetidos');
  const published=Date.parse(obj.lastUpdate||'');if(!Number.isFinite(published)||published>Date.now()+120000)throw Error('Fecha de publicación inválida');
  return {raw:obj,c,status,names,rows,published,signature:JSON.stringify({control:c,items:obj.items})};
}
async function readSequence(id){
  const res=await fetch(`./${seqFile(id)}?ts=${Date.now()}`,{cache:'no-store',signal:AbortSignal.timeout(12000)});if(!res.ok)throw Error('HTTP '+res.status);
  const obj=normalizeSequence(await res.json(),id);return {...obj,readAt:Date.now(),error:null};
}
function seqEligibility(y,entry){
  if(!entry)return {ok:false,reason:'Sin secuencia publicada',label:'SIN DATOS'};
  if(entry.error||Date.now()-entry.readAt>75000)return {ok:false,reason:'No se pudo confirmar la lectura de la secuencia',label:'SIN CONFIRMACIÓN'};
  if(state.dataMode!=='web'||state.lastError||!state.lastRead||Date.now()-state.lastRead.getTime()>75000)return {ok:false,reason:'Estado de pozos sin conexión o con error de lectura',label:'SIN CONFIRMACIÓN'};
  if(entry.status!=='VIGENTE')return {ok:false,reason:'Aguardar nueva publicación de Ingeniería',label:entry.status};
  // Los campos de revisión, responsable y fechas son informativos. Ingeniería define Estado.
  if(!y?.hasData||!entry.rows.length)return {ok:false,reason:'Sin pozos o filas de secuencia',label:'SIN DATOS'};
  // El tablero original no tiene un campo PAD separado: coincidencia exacta del conjunto de pozos.
  const byName=new Map(y.wells.map(w=>[wellKey(w.name),w]));
  const keys=entry.names.filter(Boolean).map(wellKey);
  if(keys.length!==byName.size||keys.some(k=>!byName.has(k)))return {ok:false,reason:'Los pozos de la secuencia no coinciden con el PAD visualizado',label:'PAD NO COINCIDENTE'};
  for(const r of entry.rows)for(let i=0;i<6;i++)if(r.values[i]!==null&&r.values[i]>(byName.get(wellKey(entry.names[i]))?.plan||0))return {ok:false,reason:'Etapa fuera del programa de pozos: Sec '+r.sec,label:'REVISAR SECUENCIA'};
  return {ok:true,reason:'Marcada vigente por Ingeniería',label:'VIGENTE'};
}
function sequenceContainer(y){return `<div class="sequence-container" data-seq-panel="${esc(y.id)}" ${seqState.show[y.id]?'':'hidden'}>${seqState.show[y.id]?sequencePanel(y):''}</div>`;}
function sequenceRows(y,entry,rows,printing=false){
  const map=new Map(y.wells.map(w=>[wellKey(w.name),w]));
  const isDone=(r,i)=>r.values[i]!==null&&map.get(wellKey(entry.names[i]))?.stages.find(s=>s.number===r.values[i])?.completed;
  const slots=entry.names.map((n,i)=>({n,i,w:map.get(wellKey(n))})).filter(x=>x.n);
  return `<table class="seq-grid"><thead><tr><th>Sec</th>${slots.map(({n,i,w})=>`<th style="${wellStyle(w||{id:'w'+(i+1)})}">${esc(n)}<small>FRAC</small></th>`).join('')}<th>Actividad</th></tr></thead><tbody>${rows.map(r=>{const vals=r.values.filter(v=>v!==null),done=vals.length&&r.values.every((v,i)=>v===null||isDone(r,i));return `<tr class="${done?'seq-done':''}"><td>${r.sec}</td>${slots.map(({i})=>`<td>${r.values[i]===null?'':esc(r.values[i])}${!printing&&isDone(r,i)?' <span class="seq-check" title="Realizada según Excel">✓</span>':''}</td>`).join('')}<td>${esc(r.activity)}</td></tr>`;}).join('')}</tbody></table>`;
}
function defaultRange(y,entry){const map=new Map(y.wells.map(w=>[wellKey(w.name),w]));const next=entry.rows.find(r=>r.values.some((v,i)=>v!==null&&!map.get(wellKey(entry.names[i]))?.stages.find(s=>s.number===v)?.completed));const start=next?.sec??entry.rows[0]?.sec??1;return {from:String(start),to:String(Math.min(start+9,entry.rows.at(-1)?.sec??start))};}
function rangeRows(id,entry){const r=seqState.ranges[id]||{},from=Number(r.from),to=Number(r.to);if(!Number.isInteger(from)||!Number.isInteger(to)||from<1||to<from||!entry?.rows?.length||to>entry.rows.at(-1).sec)return null;const rows=entry.rows.filter(x=>x.sec>=from&&x.sec<=to);return rows.length===to-from+1?rows:null;}
function sequencePanel(y){
  const entry=seqState.data[y.id], e=seqEligibility(y,entry), c=entry?.c||{};
  if(entry?.rows?.length&&!seqState.manualRange[y.id])seqState.ranges[y.id]=defaultRange(y,entry);
  const r=seqState.ranges[y.id]||{from:'',to:''}, range=rangeRows(y.id,entry);
  return `<article class="panel seq-panel"><div class="section-head"><div><h3>Secuencia PAD${c.PAD?' '+esc(c.PAD):''}</h3><p class="muted small">${esc([c.Revision?'Rev. '+c.Revision:'',c.ValidadoPor||'',c.ValidadoEn?'Validada: '+stageDateLabel(c.ValidadoEn,true):''].filter(Boolean).join(' · '))}</p><p class="muted small">Última publicación: ${entry?.published?esc(dateLabel(argentinaWall(new Date(entry.published)),true)):'—'}${c.Comentario?' · '+esc(c.Comentario):''}</p></div><span class="seq-status ${e.ok?'seq-ok':'seq-blocked'}">${esc(e.label)}</span></div>${e.ok?'':alertBanner('<strong>No utilizar como referencia operativa.</strong> '+esc(e.reason))}${entry?.rows?.length?`<div class="seq-range"><label>Desde Sec. <input type="number" min="1" max="${entry.rows.at(-1).sec}" data-seq-range="from" data-yard-id="${esc(y.id)}" value="${esc(r.from)}"></label><label>Hasta Sec. <input type="number" min="1" max="${entry.rows.at(-1).sec}" data-seq-range="to" data-yard-id="${esc(y.id)}" value="${esc(r.to)}"></label><button type="button" class="btn subtle" data-seq-next="${esc(y.id)}">Ir a próxima</button><button type="button" class="btn primary" data-seq-print="${esc(y.id)}" ${e.ok&&range?'':'disabled'}>Imprimir rango</button><span class="muted small" data-seq-range-label="${esc(y.id)}">${range?range.length+' filas':'Rango no válido'}</span></div><div class="seq-preview ${e.ok?'':'seq-invalid'}" data-seq-preview="${esc(y.id)}">${range?sequenceRows(y,entry,range):'<p class="muted small">Elegí un rango válido.</p>'}${e.ok?'':'<div class="seq-watermark">NO VIGENTE</div>'}</div>`:'<p class="muted small">No hay secuencia disponible. Ingeniería debe publicarla desde Teams.</p>'}</article>`;
}
function updatePrintButton(id){const y=state.model.find(x=>x.id===id),entry=seqState.data[id],rows=rangeRows(id,entry),e=seqEligibility(y,entry);const btn=document.querySelector(`[data-seq-print="${id}"]`);if(btn)btn.disabled=!e.ok||!rows||seqState.printing;const label=document.querySelector(`[data-seq-range-label="${id}"]`);if(label)label.textContent=rows?rows.length+' filas':'Rango no válido';const preview=document.querySelector(`[data-seq-preview="${id}"]`);if(preview)preview.innerHTML=(rows?sequenceRows(y,entry,rows):'<p class="muted small">Elegí un rango válido.</p>')+(e.ok?'':'<div class="seq-watermark">NO VIGENTE</div>');}
function updateSequencePanels(){if(state.view!=='pozos')return;for(const node of document.querySelectorAll('[data-seq-panel]')){const id=node.dataset.seqPanel,y=state.model.find(x=>x.id===id);if(!y)continue;node.hidden=!seqState.show[id];if(!node.hidden)node.innerHTML=sequencePanel(y);}}
async function refreshSequences(){if(seqState.seqReading||seqState.printing)return;seqState.seqReading=true;try{await Promise.all(SEQ_IDS.map(async id=>{try{const n=await readSequence(id),old=seqState.data[id];if(old?.c?.PAD!==n.c.PAD||old?.c?.Revision!==n.c.Revision){delete seqState.manualRange[id];delete seqState.ranges[id];}seqState.data[id]=n;}catch(err){seqState.data[id]={...seqState.data[id],error:String(err.message||err)};}}));updateSequencePanels();}finally{seqState.seqReading=false;}}
async function printSequence(id){
  if(seqState.printing||seqState.seqReading){showToast('Consultando secuencia. Intentá de nuevo.');return;}
  const y=state.model.find(x=>x.id===id), old=seqState.data[id];if(!seqEligibility(y,old).ok||!rangeRows(id,old)){showToast('Impresión no autorizada: revisá vigencia y rango.');return;}
  seqState.printing=true;updatePrintButton(id);
  try{
    const current=await readSequence(id);seqState.data[id]=current;
    if(current.signature!==old.signature)throw Error('La secuencia cambió. Revisá la nueva revisión antes de imprimir.');
    const eligibility=seqEligibility(y,current),rows=rangeRows(id,current);if(!eligibility.ok||!rows)throw Error(eligibility.reason||'Rango inválido');
    const c=current.c, area=document.createElement('section');area.id='seq-print-area';area.innerHTML=`<h1>Secuencia de fractura · ${esc(y.nombre)}${c.PAD?' · PAD '+esc(c.PAD):''}</h1><p>${esc([c.Revision?'Rev. '+c.Revision:'','Vigente al consultar antes de imprimir',c.ValidadoEn?'Validado: '+stageDateLabel(c.ValidadoEn,true):'',c.ValidadoPor||''].filter(Boolean).join(' | '))}</p><p>Impresión: ${esc(dateLabel(argentinaWall(),true))} · Sec ${rows[0].sec} a ${rows.at(-1).sec}. Verificar vigencia en SALA / OPS antes de utilizar.</p>${sequenceRows(y,current,rows,true)}`;
    document.getElementById('seq-print-area')?.remove();document.body.append(area);document.body.classList.add('seq-printing');
    try{window.print();}finally{document.body.classList.remove('seq-printing');area.remove();}
  }catch(err){if(!seqState.data[id]?.readAt||seqState.data[id]===old)seqState.data[id]={...old,error:String(err.message||err)};showToast('Impresión bloqueada: '+err.message);}finally{seqState.printing=false;updateSequencePanels();}
}
function openVelocityAudit(){
  const yards=selectedYards(), stats=kpiStats(yards);document.getElementById('velocityAudit')?.remove();const dlg=document.createElement('dialog');dlg.id='velocityAudit';dlg.className='settings-dialog';
  const events=stats.events;
  const rows=stats.weekly.map(d=>{const ev=events.filter(e=>dayKey(e.date)===dayKey(d.date));return `<tr><td>${esc(dateLabel(d.date))}</td><td>${d.count===null?'Sin datos':d.count}</td><td>${d.count===null?'—':`${d.zipper} / ${d.simulfrac} / ${d.unknown}`}</td><td>${esc(ev.map(e=>e.well+' E'+e.stage+' · '+modeLabel(e.mode)).join(', ')||'—')}</td></tr>`;}).join('');
  const issues=yards.flatMap(y=>(y.issues||[]).map(i=>y.nombre+': '+i.text));
  dlg.innerHTML=`<div class="dialog-head"><div><p class="eyebrow">TRAZABILIDAD DE KPI</p><h2>Velocidad últimos 7 días</h2></div><button class="icon-button" type="button" aria-label="Cerrar">×</button></div><div class="dialog-body"><p>Ventana: ${esc(dateLabel(stats.weekly[0].date))} a ${esc(dateLabel(stats.weekly[6].date))} · hora argentina · hoy excluido.</p><p><strong>Total: ${stats.weekly.every(d=>d.count!==null)?stats.weekly.reduce((a,d)=>a+d.count,0):'No confirmado'} etapas · divisor: 7 · resultado: ${fmtDec(stats.velocity7)} e/d</strong></p><table class="audit-table"><thead><tr><th>Día</th><th>Etapas</th><th>Zipper / Simulfrac / Sin modalidad</th><th>Detalle pozo / etapa / modalidad</th></tr></thead><tbody>${rows}</tbody></table><p class="muted small">La publicación del JSON no certifica el cierre diario; cotejar con registros oficiales. Los días sin datos confirmados no se tratan como cero. Fechas inválidas/futuras y duplicados contradictorios bloquean la velocidad. Duplicados idénticos se cuentan una sola vez.</p>${issues.length?'<h3>Observaciones</h3>'+issues.map(x=>'<p class="small">'+esc(x)+'</p>').join(''):''}</div>`;
  dlg.querySelector('button').onclick=()=>dlg.close();dlg.addEventListener('close',()=>dlg.remove(),{once:true});document.body.append(dlg);dlg.showModal();
}

// v6.3.3: contrato de bombeo opcional. No se publica ni muestra por defecto.
// Una fila por fecha argentina / SET / operación, ya recortada a día y clase P.
function pumpingRows(y){
  const b=y.bombeo, op=y.operation;
  if(op?.status!=='active'||!y.designConfig?.ok||y.readError||!b||b.schemaVersion!==1||!Array.isArray(b.items)||!Number.isFinite(Date.parse(b.lastUpdate||'')))return {ok:false,rows:[],reason:'Fuente o configuración no confirmada'};
  const keys=new Set(), rows=[];
  for(const r of b.items){
    if(!r||r.Frente!==y.id||r.Yacimiento!==op.field||r.PAD!==op.pad||!String(r.SET??'').trim()||!validTarget(r.Fecha)||r.Fecha>=dayKey(argentinaWall())||r.EstadoCierre!=='Cerrado')return {ok:false,rows:[],reason:'Identidad, fecha o cierre inválidos'};
    const key=r.Fecha+'|'+String(r.SET).trim().toLowerCase();
    if(keys.has(key))return {ok:false,rows:[],reason:'SET/día duplicado'};keys.add(key);
    const raw=['HsSimulfrac','HsZB','HsZT','HsZP'].map(k=>String(r[k]??'').trim());
    if(raw.some(v=>!/^\d+(?:[.,]\d+)?$/.test(v)))return {ok:false,rows:[],reason:'Horas faltantes o inválidas'};
    const [s,zb,zt,zp]=raw.map(v=>Number(v.replace(',','.'))),cal=s/2+zb+zt+zp,rec=cal-zb/2;
    if(!Number.isFinite(cal)||cal>24+1e-8)return {ok:false,rows:[],reason:'Revisar balance >24 h por SET/día'};
    rows.push({date:r.Fecha,set:String(r.SET).trim(),s:s/2,zb,zt,zp,cal,rec,pen:zb/2});
  }
  return {ok:true,rows,lastUpdate:b.lastUpdate};
}
function pumpingStats(yards,date){
  const active=yards.filter(y=>y.operation?.status==='active'&&y.hasData);
  if(yards.some(y=>y.operation?.status==='unknown'||y.readError||(y.operation?.status==='active'&&!y.hasData)))return {ok:false,reason:'Selección con datos de frente no confirmados'};
  if(!active.length)return {ok:false,reason:'Sin frente activo'};
  const sources=active.map(pumpingRows);
  if(sources.some(x=>!x.ok))return {ok:false,reason:sources.filter(x=>!x.ok).map(x=>x.reason).join(' · ')};
  const rows=sources.flatMap(x=>x.rows.filter(r=>r.date===date));
  if(sources.some(x=>!x.rows.some(r=>r.date===date)))return {ok:false,reason:'Falta cierre diario de un frente'};
  const sets=new Set(rows.map(r=>r.set.toLowerCase()));
  if(sets.size!==rows.length)return {ok:false,reason:'SET duplicado entre frentes'};
  const sum=k=>rows.reduce((a,r)=>a+r[k],0), available=24*rows.length;
  return {ok:true,rows,available,cal:sum('cal'),rec:sum('rec'),pen:sum('pen'),s:sum('s'),zb:sum('zb'),zt:sum('zt'),zp:sum('zp'),lastUpdate:sources.map(x=>x.lastUpdate).sort()[0]};
}
function renderBombeo(yards){
  const maxDate=dayKey(addDays(argentinaWall(),-1)), date=validTarget(state.pumpingDate)&&state.pumpingDate<=maxDate?state.pumpingDate:maxDate, b=pumpingStats(yards,date);
  const control=`<section class="section"><div class="target-controls"><label for="bombeo-date">Día calendario cerrado</label><input type="date" id="bombeo-date" data-bombeo-date max="${maxDate}" value="${date}"></div></section>`;
  const h=v=>fmt2(v)+' h';
  if(!b.ok)return control+`<section class="section"><article class="panel"><h3>Eficiencia operativa · ${esc(date)}</h3><p class="muted">${esc(b.reason)}. Sin datos confirmados; no se muestran ceros.</p></article></section>`;
  const cards=[['Bombeo calendario',h(b.cal)],['Bombeo reconocido',h(b.rec)],['Penalización Bundle',h(b.pen)],['Utilización física',fmtDec(100*b.cal/b.available)+'%'],['Utilización reconocida',fmtDec(100*b.rec/b.available)+'%'],['Participación Simulfrac',b.cal?fmtDec(100*b.s/b.cal)+'%':'—']];
  const breakdown=[['Simulfrac calendario',b.s],['Zipper Bundle',b.zb],['Zipper Terceros / Pozo',b.zt],['Zipper planificado',b.zp],['Resto sin bombeo',b.available-b.cal]];
  return control+`<section class="section"><div class="section-head"><h2>Eficiencia operativa · ${esc(date)}</h2><p>Último cierre diario · ${esc(b.lastUpdate)} · ${b.available} h-set</p></div><div class="metric-grid">${cards.map(([k,v])=>`<article class="metric-card"><div class="metric-top">${esc(k)}</div><div class="metric-value">${esc(v)}</div></article>`).join('')}</div><article class="panel"><h3>Distribución diaria de horas</h3>${breakdown.map(([k,v])=>`<p>${esc(k)} · ${h(v)}</p>`).join('')}<p class="muted small">El resto sin bombeo no representa necesariamente NPT.</p></article>${pumpingChart(yards,date)}</section>`;
}

function pumpingChart(yards,date){
  const days=Array.from({length:7},(_,i)=>dayKey(addDays(new Date(date+'T00:00:00Z'),i-6)));
  const rows=days.map(d=>({date:d,...pumpingStats(yards,d)}));
  const max=Math.max(24,...rows.filter(r=>r.ok).map(r=>r.available));
  return `<article class="panel"><h3>Horas de bombeo · últimos 7 días cerrados</h3><p class="muted small">Horas calendario por código; línea de horas reconocidas. Los días faltantes no equivalen a cero.</p><div class="weekly-chart"><svg viewBox="0 0 380 190" role="img" aria-label="Horas calendario y reconocidas por día">${[0,0.25,0.5,0.75,1].map(f=>`<line x1="30" y1="${155-f*130}" x2="374" y2="${155-f*130}" class="chart-grid"/><text x="25" y="${158-f*130}" text-anchor="end" class="chart-axis">${fmtN(max*f)}</text>`).join('')}${rows.map((r,i)=>{const x=40+i*48;if(!r.ok)return `<text x="${x+13}" y="148" text-anchor="middle" class="chart-number">—</text><text x="${x+13}" y="172" text-anchor="middle" class="chart-axis">${r.date.slice(8)}/${r.date.slice(5,7)}</text>`;let cum=0;return [['s','#168b9a'],['zb','#da9c3a'],['zt','#5085c9'],['zp','#8b79b3']].map(([k,c])=>{const h=r[k]/max*130;cum+=h;return `<rect x="${x}" y="${155-cum}" width="26" height="${h}" fill="${c}"/>`;}).join('')+`<line x1="${x-2}" x2="${x+28}" y1="${155-r.rec/max*130}" y2="${155-r.rec/max*130}" stroke="currentColor" stroke-width="2"/><text x="${x+13}" y="172" text-anchor="middle" class="chart-axis">${r.date.slice(8)}/${r.date.slice(5,7)}</text>`;}).join('')}</svg></div><div class="chart-legend">${[['Simulfrac','#168b9a'],['Zipper Bundle','#da9c3a'],['Zipper Terceros / Pozo','#5085c9'],['Zipper planificado','#8b79b3']].map(([n,c])=>`<span><i class="chart-key" style="background:${c}"></i>${n}</span>`).join('')}<span>— horas reconocidas</span></div></article>`;
}

// Frente 2 · utilizar los totales diarios de Power Query sin recalcular Simulfrac.
const pumpPrefs=new Map();
let pumpObserver, pumpRequest=null, pumpCache=null, pumpTime=0;
function pumpNumber(v){
  const t=String(v??'').trim();
  return /^\d+(?:[.,]\d+)?$/.test(t)?Number(t.replace(',','.')):NaN;
}
function pumpPad(p){return String(p??'').trim().toUpperCase().replace(/^PAD\s+/,'');}
const pumpParts=[
  ['HsSimulfrac','Simulfrac','#158779','#fff'],
  ['HsZipper','Zipper','#528fce','#fff'],
  ['NPT_set_identificado','NPT total','#cb4852','#fff'],
  ['HsComplementarias','Sin bombeo · complementarias','#aab4c0','#192b40'],
  ['HsSinClasificar','Sin clasificar','#e4e9f1','#25354d']
];
function pumpSeries(b,pad,today,full){
  if(!b||b.id!=='frente-2'||!Array.isArray(b.items)||b.schemaVersion!==2)return {error:'Sin datos de Bombeo_Diario para el Frente 2.'};
  if(!pumpPad(pad)||pumpPad(b.pad)!==pumpPad(pad))return {error:'El PAD de bombeo no coincide con el PAD activo.'};
  const map=new Map();
  for(const row of b.items){
    const d=dayFromExcel(row?.Fecha);
    if(!d||d>=today)continue;
    const key=dayKey(d), hours=pumpParts.map(([k])=>pumpNumber(row[k]));
    const sum=hours.reduce((a,v)=>a+v,0),total=pumpNumber(row.HsPeriodo);
    const status=String(row.EstadoBalance??'').trim().toLowerCase();
    const reason=map.has(key)?'Fecha duplicada':status==='parcial'||total<23.999999?'Día parcial':
      !Number.isFinite(sum+total)||Math.abs(total-24)>.000001||Math.abs(sum-total)>.00001?'Revisar el balance de horas':'';
    map.set(key,{hours,cal:hours[0]+hours[1],reason,review:status==='revisar'||hours[4]>.000001});
  }
  if(!map.size)return {error:'Sin días anteriores a hoy en Bombeo_Diario.'};
  const first=full?dayFromExcel([...map.keys()].sort()[0]):addDays(today,-7);
  const rows=Array.from({length:Math.round((today-first)/DAY_MS)},(_,i)=>{
    const date=addDays(first,i);
    return {date,...(map.get(dayKey(date))||{reason:'Sin dato'})};
  });
  return {rows,stamp:b.lastUpdate};
}
function partText(r,i){return fmtDec(r.hours[i]);}
function pumpDetails(r){
  if(r.reason)return dateLabel(r.date)+' · '+r.reason;
  return dateLabel(r.date)+' · Bombeo '+fmtDec(r.cal)+' h · '+pumpParts.map(([,name],i)=>r.hours[i]>0.000001?name+' '+partText(r,i):'').filter(Boolean).join(' · ')+(r.review?' · Balance en revisión':'');
}
// Medir en píxeles de pantalla y reservar márgenes dentro de cada segmento.
let pumpMeasure;
function pumpLabelWidth(line){
  if(pumpMeasure===undefined){
    pumpMeasure=document.createElement?.('canvas')?.getContext('2d')||null;
    if(pumpMeasure)pumpMeasure.font='700 100px Inter,system-ui,sans-serif';
  }
  return pumpMeasure?pumpMeasure.measureText(line).width/100:
    [...line].reduce((n,c)=>n+(c===','?.32:c==='%'?.95:'() '.includes(c)?.41:.67),0);
}
function pumpFitLabel(r,j,a,top,bw,height,scale){
  const widthPx=bw*scale-3,heightPx=height*scale-2;
  const hours=partText(r,j),width=pumpLabelWidth(hours),center=top+height/2;
  let size=Math.min(13.5,widthPx/width,heightPx/1.12);
  const vertical=size<9;
  if(vertical)size=Math.min(13.5,heightPx/width,widthPx/1.12);
  if(size<9)return '';
  const font=size/scale;
  const rotate=vertical?' transform="rotate(-90 '+a+' '+center+')"':'';
  return `<text x="${a}" y="${center+.34*font}" text-anchor="middle" font-size="${font}" font-weight="700" fill="${pumpParts[j][3]}" textLength="${font*width}" lengthAdjust="spacingAndGlyphs"${rotate}>${hours}</text>`;
}
function pumpPlot(rows,width,fit,weekly){
  const scale=weekly?Math.min(1.86,width/322):Math.min(1.86,Math.max(1.12,width/322));
  const step=fit?width/scale/rows.length:Math.max(52,width/scale/rows.length);
  const px=fit?width:Math.round(step*rows.length*scale),w=px/scale;
  const y=h=>136-120*h/24,x=i=>(i+.5)*step,bw=Math.min(54,step*.83);
  const label=(a,b,t,cl='chart-axis')=>`<text x="${a}" y="${b}" text-anchor="middle" class="${cl}">${t}</text>`;
  let axis='',plot='',last=-100;
  for(const h of [0,6,12,18,24]){
    axis+=label(16,y(h)+3,h);
    plot+=`<line x1="0" x2="${w}" y1="${y(h)}" y2="${y(h)}" class="chart-grid"/>`;
  }
  rows.forEach((r,i)=>{
    const a=x(i),key=dayKey(r.date);
    plot+=`<g data-i="${i}" tabindex="0" aria-label="${esc(pumpDetails(r))}"><title>${esc(pumpDetails(r))}</title>`;
    if(r.reason){if(step>=10)plot+=label(a,126,'—','chart-number');}
    else{
      let base=0;
      r.hours.forEach((v,j)=>{
        if(v<=.000001)return;
        const top=y(base+v),height=y(base)-top;
        base+=v;
        plot+=`<rect x="${a-bw/2}" y="${top}" width="${bw}" height="${height}" fill="${pumpParts[j][2]}"/>`;
        if(fit&&!weekly){
          plot+=pumpFitLabel(r,j,a,top,bw,height,scale);
        }else if(height>=9&&bw>=19){
          plot+=`<text x="${a}" y="${top+height/2+2.5}" fill="${pumpParts[j][3]}" font-size="${bw<26?6.5:7.4}" font-weight="700" text-anchor="middle">${partText(r,j)}</text>`;
        }
      });
    }
    const dx=Math.min(w-14,Math.max(14,a));
    if(dx-last>=32){plot+=label(dx,153,key.slice(8)+'/'+key.slice(5,7));last=dx;}
    plot+=`<rect x="${i*step}" width="${step}" height="165" fill="transparent"/></g>`;
  });
  const svg=(size,s)=>`<svg style="width:${size}px;height:${Math.round(166*scale)}px" viewBox="0 0 ${size/scale} 166" preserveAspectRatio="none">${s}</svg>`;
  return [svg(28*scale,axis),svg(px,plot)];
}
function pumpPanel(y,now){
  if(y?.id!=='frente-2'||y.operation?.status==='inactive')return '';
  return `<section class="section"><article class="panel" id="pumpBeta" data-pad="${esc(y.operation?.pad)}" data-today="${dayKey(now)}" data-readerror="${y.readError?'1':'0'}">
  <div class="day-head"><h3>Horas de bombeo y NPT por día <span class="pump-badge">BETA · Datos en validación</span></h3><div class="day-tools"></div></div>
  <div class="pump-content"><p class="muted small">Consultando el resumen diario…</p></div></article></section>`;
}
function drawPump(root,b){
  pumpObserver?.disconnect();
  const pad=root.dataset.pad,content=root.querySelector('.pump-content'),tools=root.querySelector('.day-tools');
  if(!pumpPrefs.has(pad))pumpPrefs.set(pad,{full:false,fit:false,left:null});
  const p=pumpPrefs.get(pad);
  const series=pumpSeries(b,pad,dayFromExcel(root.dataset.today),p.full);
  tools.innerHTML='';
  if(series.error||root.dataset.readerror==='1'){
    content.innerHTML='<p class="muted small">'+(root.dataset.readerror==='1'?'No se pudo confirmar el frente activo.':series.error)+'</p>';return;
  }
  const {rows,stamp}=series;
  tools.innerHTML='<label><input type="checkbox" data-pump="full" '+(p.full?'checked':'')+'>Ver PAD completo</label>'+(p.full?'<label><input type="checkbox" data-pump="fit" '+(p.fit?'checked':'')+'>Mostrar todos los días sin desplazar</label>':'');
  tools.onchange=e=>{
    const k=e.target.dataset.pump;
    if(k!=='fit'&&k!=='full')return;
    p[k]=e.target.checked;drawPump(root,b);tools.querySelector('[data-pump="'+k+'"]').focus({preventScroll:true});
  };
  const period=p.full?'PAD completo · '+dateLabel(rows[0].date)+' al '+dateLabel(rows.at(-1).date):'Ventana móvil de 7 días calendario completos';
  const published=Number.isFinite(Date.parse(stamp))?' · Publicación '+dateLabel(argentinaWall(new Date(stamp)),true):'';
  const review=rows.filter(r=>r.review&&!r.reason).length;
  content.innerHTML=`<p class="muted small">${period}${published}</p>
  <div class="weekly-chart pad-days"><div class="days-frame ${p.full?'':'pump-week'}"><div class="days-axis"></div><div class="days-window" role="group" aria-label="Horas de bombeo y NPT por día"></div></div>
  <input class="days-slider" type="range" min="0" aria-label="Recorrer días de bombeo" hidden>
  <div class="chart-legend">${pumpParts.map(([,name,color],i)=>i===4&&!rows.some(r=>!r.reason&&r.hours[4]>0.000001)?'':'<span><i class="chart-key" style="background:'+color+'"></i>'+name+'</span>').join('')}</div>
  <div class="days-info small muted" aria-live="polite"></div>
  <div class="small muted">Horas por día. Seleccioná una barra para ver el detalle. — = día parcial, sin datos o con balance inválido.${review?' Días con balance en revisión: '+review+'.':''}</div></div>`;
  const win=content.querySelector('.days-window'),axis=content.querySelector('.days-axis'),slider=content.querySelector('.days-slider'),info=content.querySelector('.days-info');
  info.textContent=pumpDetails(rows.at(-1));
  let size=0;
  function paint(){
    const width=win.clientWidth;
    if(!width||width===size)return;
    size=width;
    [axis.innerHTML,win.innerHTML]=pumpPlot(rows,width,!p.full||p.fit,!p.full);
    const limit=win.scrollWidth-width;
    slider.hidden=!p.full||p.fit||limit<=0;
    slider.max=Math.max(0,limit);
    slider.value=win.scrollLeft=slider.hidden?0:Math.min(limit,p.left??limit);
  }
  win.onscroll=()=>{if(!slider.hidden){slider.value=win.scrollLeft;p.left=win.scrollLeft>=slider.max-1?null:Math.max(0,win.scrollLeft);}};
  slider.oninput=()=>{win.scrollLeft=Number(slider.value);win.onscroll();};
  win.onfocusin=win.onclick=win.onpointerover=e=>{const g=e.target.closest('[data-i]');if(g)info.textContent=pumpDetails(rows[g.dataset.i]);};
  paint();
  if(typeof ResizeObserver!=='undefined'){pumpObserver=new ResizeObserver(paint);pumpObserver.observe(win);}
}
function mountPump(){
  pumpObserver?.disconnect();
  const root=document.getElementById('pumpBeta');
  if(!root)return;
  if(pumpTime)drawPump(root,pumpCache);
  if(Date.now()-pumpTime<9000||pumpRequest)return;
  pumpRequest=fetch('./bombeo-frente-2.json?ts='+Date.now(),{cache:'no-store'})
    .then(r=>r.ok?r.json():null).catch(()=>null).then(data=>{
      pumpTime=Date.now();pumpRequest=null;
      const active=document.getElementById('pumpBeta');
      if(active&&(!pumpCache||JSON.stringify(data)!==JSON.stringify(pumpCache)))drawPump(active,data);
      pumpCache=data;
    });
}
