'use strict';
const $=id=>document.getElementById(id);
const TZ=window.AUDITORIO_CONFIG.timezone;
const dateFmt=new Intl.DateTimeFormat('en-CA',{timeZone:TZ,year:'numeric',month:'2-digit',day:'2-digit'});
const timeFmt=new Intl.DateTimeFormat('pt-BR',{timeZone:TZ,hour:'2-digit',minute:'2-digit',hourCycle:'h23'});
const longFmt=new Intl.DateTimeFormat('pt-BR',{timeZone:TZ,dateStyle:'full'});
function dayKey(d){const p=Object.fromEntries(dateFmt.formatToParts(d).map(v=>[v.type,v.value]));return p.year+'-'+p.month+'-'+p.day;}
function midnight(k){const probe=new Date(k+'T12:00:00Z');const offset=new Intl.DateTimeFormat('en-US',{timeZone:TZ,timeZoneName:'longOffset'}).formatToParts(probe).find(x=>x.type==='timeZoneName').value.replace('GMT','')||'+00:00';return new Date(k+'T00:00:00'+offset);}
function nextDay(k){const d=new Date(k+'T00:00:00Z');d.setUTCDate(d.getUTCDate()+1);return d.toISOString().slice(0,10);}
let selected=dayKey(new Date()),month=selected.slice(0,7),events=[],loaded=false,updated=null,serial=0,demo=false;
const overlaps=(e,a,b)=>e.start<b&&e.end>a;
function element(tag,text,cls){const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;}
function changeMonth(n){const [y,m]=month.split('-').map(Number);const d=new Date(Date.UTC(y,m-1+n,1));if(d.getUTCFullYear()<2000||d.getUTCFullYear()>2100)return;month=d.toISOString().slice(0,7);selected=month+'-01';load();}
function occupiedMs(rows,a,b){let cursor=a,total=0;for(const e of rows.slice().sort((x,y)=>x.start-y.start)){const start=Math.max(a,e.start,cursor),end=Math.min(b,e.end);if(end>start){total+=end-start;cursor=end;}}return total;}
function calendar(){const [y,m]=month.split('-').map(Number),first=new Date(Date.UTC(y,m-1,1)),count=new Date(Date.UTC(y,m,0)).getUTCDate();
$('monthLabel').textContent=new Intl.DateTimeFormat('pt-BR',{month:'long',year:'numeric',timeZone:'UTC'}).format(first);
const grid=$('calendar');grid.replaceChildren();for(let i=0;i<first.getUTCDay();i++)grid.append(element('span','','cell blank'));
for(let i=1;i<=count;i++){const key=month+'-'+String(i).padStart(2,'0'),a=+midnight(key),b=+midnight(nextDay(key));const rows=loaded?events.filter(e=>overlaps(e,a,b)):[],n=rows.length,fraction=occupiedMs(rows,a,b)/(b-a);
const cell=element('button',String(i),'cell'+(key===selected?' selected':'')+(key===dayKey(new Date())?' current':''));cell.type='button';cell.setAttribute('aria-pressed',String(key===selected));cell.setAttribute('aria-label',key+(loaded?', '+n+' reservas':''));
const flag=element('span',undefined,n?'day-flag':'flag-space');flag.setAttribute('aria-hidden','true');if(n)flag.style.setProperty('--flag-color',fraction>=2/3?'#dc2626':fraction>=1/3?'#d97706':'#059669');cell.append(flag);cell.title=key+(loaded?' · '+n+' reserva(s) · '+Math.round(fraction*100)+'% ocupado':' · disponibilidade não verificada');cell.onclick=()=>{selected=key;render();};grid.append(cell);}}
function addSlot(root,start,end,title,free,color,dayEnd){if(end<=start)return;const slot=element('div',undefined,'slot'+(free?' free':''));if(color)slot.style.borderLeftColor=color;slot.append(element('small',timeFmt.format(start)+' – '+(end===dayEnd?'24:00':timeFmt.format(end))),element('strong',title));root.append(slot);}
function render(){calendar();const root=$('schedule');root.replaceChildren();const a=+midnight(selected),b=+midnight(nextDay(selected));$('dayLabel').textContent=longFmt.format(a);const status=$('status');status.className='status';status.replaceChildren();
if(!loaded){root.append(element('p','Não há dados verificados para esta data.','muted'));status.append(element('strong',navigator.onLine?'Disponibilidade não verificada':'Sem conexão'),element('span','Não considere horários livres sem consultar a agenda.'));$('updated').textContent='';return;}
const dayEvents=events.filter(e=>overlaps(e,a,b)).sort((x,y)=>x.start-y.start);let cursor=a;
for(const e of dayEvents){const start=Math.max(a,e.start),end=Math.min(b,e.end);if(start>cursor)addSlot(root,cursor,start,'Horário disponível',true,null,b);addSlot(root,start,end,e.bloqueado?'Auditório indisponível':e.tema||e.tipo||'Ocupado',false,e.cor,b);cursor=Math.max(cursor,end);}
if(cursor<b)addSlot(root,cursor,b,'Horário disponível',true,null,b);
const now=Date.now(),today=dayKey(new Date());const verified=!demo&&navigator.onLine&&updated&&now-updated<120000&&month===today.slice(0,7);
if(demo){status.append(element('strong','Modo demonstração'),element('span','Dados fictícios. Nenhuma reserva real.'));}
else if(!verified){status.append(element('strong','Situação atual não verificada'),element('span','Atualize ou retorne ao mês atual para consultar agora.'));}
else{const active=events.filter(e=>e.start<=now&&e.end>now),next=events.find(e=>e.start>now);
status.classList.add(active.length?'busy':'free');status.append(element('strong',active.length?(active.some(e=>e.bloqueado)?'Indisponível agora':'Ocupado agora'):'Disponível agora'),element('span',active.length?'Previsão de liberação: '+timeFmt.format(Math.max(...active.map(e=>e.end))):next?'Próximo evento: '+timeFmt.format(next.start)+' · '+dayKey(new Date(next.start)):'Sem nova reserva neste mês.'));}
$('updated').textContent=demo?'Demonstração local':('Atualizado em '+new Intl.DateTimeFormat('pt-BR',{timeZone:TZ,dateStyle:'short',timeStyle:'short'}).format(updated));}
async function load(){const token=++serial;loaded=false;updated=null;events=[];render();
if(demo){const key=month+'-03',start=+midnight(key);events=[{start:start+8*3600000,end:start+9.5*3600000,tipo:'Treinamento',tema:'Matriz de riscos',cor:'#2563eb'},{start:start+14*3600000,end:start+15*3600000,tipo:'Reunião',cor:'#7c3aed'}];loaded=true;updated=Date.now();render();return;}
const api=window.AUDITORIO_CONFIG.apiUrl;if(!api||!navigator.onLine){$('status').append(element('span',api?'Conecte-se à internet.':'Integração em configuração. Use a demonstração para conhecer a interface.'));return;}
try{const u=new URL(api);u.searchParams.set('action','agenda');u.searchParams.set('month',month);u.searchParams.set('_',String(Date.now()));const r=await fetch(u,{cache:'no-store',credentials:'omit'});if(!r.ok)throw Error('HTTP');const data=await r.json();if(token!==serial)return;if(!data.ok||data.month!==month||!Array.isArray(data.events))throw Error('Resposta inválida');const serverTime=Date.parse(data.updatedAt);if(!Number.isFinite(serverTime)||Math.abs(Date.now()-serverTime)>120000)throw Error('Dados desatualizados');
events=data.events.map(e=>{const start=Date.parse(e.inicio),end=Date.parse(e.fim);if(!Number.isFinite(start)||!Number.isFinite(end)||end<=start)throw Error('Intervalo inválido');return {start,end,tema:String(e.tema||''),tipo:String(e.tipo||''),cor:/^#[0-9a-f]{6}$/i.test(e.cor)?e.cor:'#64748b',bloqueado:e.bloqueado===true};}).sort((a,b)=>a.start-b.start);loaded=true;updated=serverTime;render();
}catch(e){if(token!==serial)return;loaded=false;events=[];render();$('status').classList.add('error');$('status').append(element('span','Falha na consulta. Tente atualizar.'));}}
$('prev').onclick=()=>changeMonth(-1);$('next').onclick=()=>changeMonth(1);$('today').onclick=()=>{selected=dayKey(new Date());month=selected.slice(0,7);load();};$('refresh').onclick=load;
$('demo').onclick=()=>{demo=!demo;$('demo').textContent=demo?'Sair da demonstração':'Experimentar demonstração';if(demo)selected=month+'-03';load();};
window.addEventListener('offline',()=>{if(!demo){++serial;loaded=false;events=[];render();}});window.addEventListener('online',load);
setInterval(()=>{if(!demo&&!document.hidden)load();},60000);document.addEventListener('visibilitychange',()=>{if(!document.hidden&&!demo)load();});
let installPrompt=null;window.addEventListener('beforeinstallprompt',e=>{e.preventDefault();installPrompt=e;$('install').hidden=false;});$('install').onclick=async()=>{if(installPrompt){await installPrompt.prompt();installPrompt=null;$('install').hidden=true;}};window.addEventListener('appinstalled',()=>{$('install').hidden=true;});
if('serviceWorker' in navigator)navigator.serviceWorker.register('./sw.js').catch(()=>{});
load();