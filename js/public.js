'use strict';
const $=id=>document.getElementById(id);
const TZ=window.AUDITORIO_CONFIG.timezone;
const dateFmt=new Intl.DateTimeFormat('en-CA',{timeZone:TZ,year:'numeric',month:'2-digit',day:'2-digit'});
const timeFmt=new Intl.DateTimeFormat('pt-BR',{timeZone:TZ,hour:'2-digit',minute:'2-digit',hourCycle:'h23'});
const longFmt=new Intl.DateTimeFormat('pt-BR',{timeZone:TZ,dateStyle:'full'});
function dayKey(d){const p=Object.fromEntries(dateFmt.formatToParts(d).map(v=>[v.type,v.value]));return p.year+'-'+p.month+'-'+p.day;}
function midnight(k){const probe=new Date(k+'T12:00:00Z');const offset=new Intl.DateTimeFormat('en-US',{timeZone:TZ,timeZoneName:'longOffset'}).formatToParts(probe).find(x=>x.type==='timeZoneName').value.replace('GMT','')||'+00:00';return new Date(k+'T00:00:00'+offset);}
function nextDay(k){const d=new Date(k+'T00:00:00Z');d.setUTCDate(d.getUTCDate()+1);return d.toISOString().slice(0,10);}
let clockAnchor=null;
function nowMs(){return clockAnchor?clockAnchor.serverTime+Math.max(0,performance.now()-clockAnchor.receivedAt):Date.now();}
let selected=dayKey(new Date(nowMs())),month=selected.slice(0,7),events=[],loaded=false,updated=null,receivedAt=null,serial=0,current=null,loading=false,failed=false,followToday=true;
const MAX_AGE=120000;
let failureCode='',currentFailureCode='';
function queryError(code){const err=new Error(code);err.queryCode=code;return err;}
function codeOf(err){return err?.queryCode||(err?.name==='AbortError'?'P02':'P01');}
const failureMessages={P01:'Falha de rede ou bloqueio de acesso à API.',P02:'A consulta excedeu o tempo limite.',P03:'A API retornou um erro HTTP.',P04:'A API não retornou JSON; confira o acesso público da implantação.',P05:'O Apps Script não conseguiu ler a base ou retornou dados inválidos.',P06:'A API não informou uma data de atualização válida.',P07:'A base retornou um intervalo inválido.',P08:'Endereço da API não configurado.'};
function failureText(code){return code?'Código '+code+' — '+(failureMessages[code]||'Falha na consulta.') : '';}
// A idade da consulta usa o relógio monotônico do navegador, não a diferença entre relógios.
const fresh=t=>Number.isFinite(t)&&performance.now()-t>=0&&performance.now()-t<MAX_AGE;
const verified=()=>loaded&&navigator.onLine&&fresh(receivedAt);
const overlaps=(e,a,b)=>e.start<b&&e.end>a;
function element(tag,text,cls){const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;}
function changeMonth(n){followToday=false;const [y,m]=month.split('-').map(Number);const d=new Date(Date.UTC(y,m-1+n,1));if(d.getUTCFullYear()<2000||d.getUTCFullYear()>2100)return;month=d.toISOString().slice(0,7);selected=month+'-01';load();}
function occupiedMs(rows,a,b){let cursor=a,total=0;for(const e of rows.slice().sort((x,y)=>x.start-y.start)){const start=Math.max(a,e.start,cursor),end=Math.min(b,e.end);if(end>start){total+=end-start;cursor=end;}}return total;}
function calendar(){const [y,m]=month.split('-').map(Number),first=new Date(Date.UTC(y,m-1,1)),count=new Date(Date.UTC(y,m,0)).getUTCDate();
$('monthLabel').textContent=new Intl.DateTimeFormat('pt-BR',{month:'long',year:'numeric',timeZone:'UTC'}).format(first);
const grid=$('calendar');grid.replaceChildren();for(let i=0;i<first.getUTCDay();i++)grid.append(element('span','','cell blank'));
for(let i=1;i<=count;i++){const key=month+'-'+String(i).padStart(2,'0'),a=+midnight(key),b=+midnight(nextDay(key));const rows=verified()?events.filter(e=>overlaps(e,a,b)):[],n=rows.length,fraction=occupiedMs(rows,a,b)/(b-a);
const cell=element('button',String(i),'cell'+(key===selected?' selected':'')+(key===dayKey(new Date(nowMs()))?' current':''));cell.type='button';cell.setAttribute('aria-pressed',String(key===selected));cell.setAttribute('aria-label',key+(verified()?', '+n+' reservas':''));
const flag=element('span',undefined,n?'day-flag':'flag-space');flag.setAttribute('aria-hidden','true');if(n)flag.style.setProperty('--flag-color',fraction>=2/3?'#dc2626':fraction>=1/3?'#d97706':'#059669');cell.append(flag);cell.title=key+(verified()?' · '+n+' reserva(s) · '+Math.round(fraction*100)+'% ocupado':' · disponibilidade não verificada');cell.onclick=()=>{followToday=false;selected=key;render();};grid.append(cell);}}
function addSlot(root,start,end,title,free,color,dayEnd,detail=''){if(end<=start)return;const slot=element('div',undefined,'slot'+(free?' free':''));if(color)slot.style.borderLeftColor=color;slot.append(element('small',timeFmt.format(start)+' – '+(end===dayEnd?'24:00':timeFmt.format(end))),element('strong',title));if(detail)slot.append(element('small',detail));root.append(slot);}
function currentState(rows,now){
  const ordered=rows.slice().sort((a,b)=>a.start-b.start);
  const active=ordered.filter(e=>e.start<=now&&e.end>now);
  const next=ordered.find(e=>e.start>now);
  if(!active.length)return {active,next,release:null};
  let release=Math.max(...active.map(e=>e.end));
  for(const e of ordered){if(e.start>release)break;if(e.end>release)release=e.end;}
  return {active,next,release};
}
function dateTimeLabel(ms){const day=dayKey(new Date(ms)),today=dayKey(new Date(nowMs()));return (day===today?'':day.slice(8,10)+'/'+day.slice(5,7)+' às ')+timeFmt.format(ms);}
function renderStatus(){
  const status=$('status');status.className='status';status.replaceChildren();
  const now=nowMs(),today=dayKey(new Date(now));
  if(!navigator.onLine||!current||current.month!==today.slice(0,7)||!fresh(current.receivedAt)){
    status.append(element('strong',!navigator.onLine?'Sem conexão':loading?'Consultando disponibilidade…':'Disponibilidade não verificada'),element('span','Não considere o auditório disponível sem uma consulta atualizada.'));
    if(currentFailureCode&&!loading&&navigator.onLine)status.append(element('small',failureText(currentFailureCode),'muted'));
    return;
  }
  const {active,next,release}=currentState(current.events,now);
  status.classList.add(active.length?'busy':'free');
  status.append(element('strong',active.length?(active.some(e=>e.bloqueado)?'Indisponível agora':'Ocupado agora'):'Disponível agora'));
  if(active.length)status.append(element('span','Previsão de liberação: '+dateTimeLabel(release)));
  else if(next)status.append(element('span','Livre até '+dateTimeLabel(next.start)));
  else status.append(element('span','Sem novas reservas até o fim do mês atual.'));
  if(active.length)status.append(element('small',active[0].bloqueado?'Auditório indisponível':active[0].tema||active[0].tipo||'Evento em andamento','muted'));
  else if(next)status.append(element('small','Próximo evento: '+(next.bloqueado?'Bloqueio':next.tema||next.tipo||'Evento'),'muted'));
}
function render(){
  calendar();renderStatus();
  const root=$('schedule');root.replaceChildren();const a=+midnight(selected),b=+midnight(nextDay(selected));$('dayLabel').textContent=longFmt.format(a);
  if(!verified()){root.append(element('p',loading?'Consultando programação…':!navigator.onLine?'Sem conexão. Não é possível confirmar os horários.':failed?'Não foi possível consultar a programação. Toque em Atualizar para tentar novamente.':'Programação ainda não verificada.','muted'));$('updated').textContent=failed&&navigator.onLine?failureText(failureCode):'';return;}
  const dayEvents=events.filter(e=>overlaps(e,a,b)).sort((x,y)=>x.start-y.start);let cursor=a;
  for(const e of dayEvents){const start=Math.max(a,e.start),end=Math.min(b,e.end);if(start>cursor)addSlot(root,cursor,start,'Horário disponível',true,null,b);
    addSlot(root,start,end,e.bloqueado?'Auditório indisponível':e.tema||e.tipo||'Ocupado',false,e.cor,b,e.tema&&!e.bloqueado?e.tipo:'');cursor=Math.max(cursor,end);}
  if(cursor<b)addSlot(root,cursor,b,'Horário disponível',true,null,b);
  $('updated').textContent='Atualizado em '+new Intl.DateTimeFormat('pt-BR',{timeZone:TZ,dateStyle:'short',timeStyle:'short'}).format(updated);
}
async function readMonth(target){
  const u=new URL(window.AUDITORIO_CONFIG.apiUrl);u.searchParams.set('action','agenda');u.searchParams.set('month',target);u.searchParams.set('_',String(Date.now())+'-'+Math.random().toString(36).slice(2));
  const controller=new AbortController(),timeout=setTimeout(()=>controller.abort(),18000);
  try{
    const r=await fetch(u,{cache:'no-store',credentials:'omit',signal:controller.signal});if(!r.ok)throw queryError('P03');
    let data;try{data=await r.json();}catch(e){if(e.name==='AbortError')throw e;throw queryError('P04');}
    if(!data?.ok||data.month!==target||!Array.isArray(data.events))throw queryError('P05');
    const serverTime=Date.parse(data.updatedAt),receipt=performance.now();
    // A resposta vem de uma requisição exclusiva, sem cache. Aceitar diferenças de relógio.
    if(!Number.isFinite(serverTime))throw queryError('P06');
    const rows=data.events.map(e=>{const start=Date.parse(e.inicio),end=Date.parse(e.fim);if(!Number.isFinite(start)||!Number.isFinite(end)||end<=start)throw queryError('P07');
      return {start,end,tema:String(e.tema||''),tipo:String(e.tipo||''),cor:/^#[0-9a-f]{6}$/i.test(e.cor)?e.cor:'#64748b',bloqueado:e.bloqueado===true};}).sort((a,b)=>a.start-b.start);
    return {month:target,updated:serverTime,receivedAt:receipt,events:rows};
  }finally{clearTimeout(timeout);}
}
let lastLoadedMonth=null;
async function load(){
  const token=++serial,target=month,todayMonth=dayKey(new Date(nowMs())).slice(0,7);
  if(lastLoadedMonth!==target){events=[];loaded=false;updated=null;receivedAt=null;}
  loading=true;failed=false;failureCode='';currentFailureCode='';render();
  if(!window.AUDITORIO_CONFIG.apiUrl||!navigator.onLine){loading=false;loaded=false;current=null;failed=true;failureCode=currentFailureCode=!window.AUDITORIO_CONFIG.apiUrl?'P08':'';render();return;}
  const primary=readMonth(target),nowMonth=target===todayMonth?primary:readMonth(todayMonth);
  const [p,c]=await Promise.allSettled([primary,nowMonth]);if(token!==serial)return;
  loading=false;
  if(p.status==='fulfilled'){events=p.value.events;updated=p.value.updated;receivedAt=p.value.receivedAt;loaded=true;lastLoadedMonth=target;}
  else{loaded=false;events=[];updated=null;receivedAt=null;failed=true;failureCode=codeOf(p.reason);}
  const anchor=c.status==='fulfilled'?c.value:p.status==='fulfilled'?p.value:null;
  if(anchor)clockAnchor={serverTime:anchor.updated,receivedAt:anchor.receivedAt};
  current=c.status==='fulfilled'?c.value:null;currentFailureCode=c.status==='fulfilled'?'':codeOf(c.reason);
  const actualToday=dayKey(new Date(nowMs())),actualMonth=actualToday.slice(0,7);
  if(anchor&&followToday&&selected!==actualToday){selected=actualToday;month=actualMonth;if(target!==month){load();return;}}
  if(anchor&&current&&current.month!==actualMonth){current=null;load();return;}
  render();
}
$('prev').onclick=()=>changeMonth(-1);$('next').onclick=()=>changeMonth(1);$('today').onclick=()=>{followToday=true;selected=dayKey(new Date(nowMs()));month=selected.slice(0,7);load();};$('refresh').onclick=load;
window.addEventListener('offline',()=>{++serial;loaded=false;loading=false;current=null;events=[];render();});window.addEventListener('online',load);
setInterval(()=>{if(!document.hidden&&!loading)load();},60000);setInterval(()=>{if(!document.hidden)render();},15000);document.addEventListener('visibilitychange',()=>{if(!document.hidden)load();});
let installPrompt=null;window.addEventListener('beforeinstallprompt',e=>{e.preventDefault();installPrompt=e;$('install').hidden=false;});$('install').onclick=async()=>{if(installPrompt){await installPrompt.prompt();installPrompt=null;$('install').hidden=true;}};window.addEventListener('appinstalled',()=>{$('install').hidden=true;});
if('serviceWorker' in navigator){
  let hadController=Boolean(navigator.serviceWorker.controller),reloading=false;
  navigator.serviceWorker.addEventListener('controllerchange',()=>{if(hadController&&!reloading){reloading=true;location.reload();}hadController=true;});
  navigator.serviceWorker.register('./sw.js',{updateViaCache:'none'}).then(reg=>reg.update()).catch(()=>{});
}
load();