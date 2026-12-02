'use strict';
const $=id=>document.getElementById(id);
const tz='America/Campo_Grande';
const dateFmt=new Intl.DateTimeFormat('en-CA',{timeZone:tz,year:'numeric',month:'2-digit',day:'2-digit'});
const timeFmt=new Intl.DateTimeFormat('pt-BR',{timeZone:tz,hour:'2-digit',minute:'2-digit',hourCycle:'h23'});
function key(d){const p=Object.fromEntries(dateFmt.formatToParts(d).map(x=>[x.type,x.value]));return p.year+'-'+p.month+'-'+p.day;}
function parse(k,t='00:00'){const probe=new Date(k+'T12:00:00Z');const offset=new Intl.DateTimeFormat('en-US',{timeZone:tz,timeZoneName:'longOffset'}).formatToParts(probe).find(x=>x.type==='timeZoneName').value.replace('GMT','')||'+00:00';return +new Date(k+'T'+t+':00'+offset);}
function next(k){const d=new Date(k+'T00:00:00Z');d.setUTCDate(d.getUTCDate()+1);return d.toISOString().slice(0,10);}
function mk(tag,txt,cls){const e=document.createElement(tag);if(txt!==undefined)e.textContent=txt;if(cls)e.className=cls;return e;}
const today=key(new Date());$('date').value=today;
const colors={'Treinamento':'#2563eb','Reunião':'#7c3aed','Integração':'#059669','Palestra':'#ea580c','Evento institucional':'#0891b2','Manutenção / Bloqueio':'#dc2626','Outros':'#64748b'};
let events=[{id:'demo-1',theme:'Padronização de matriz de riscos',type:'Treinamento',start:parse(today,'08:00'),end:parse(today,'09:30'),audience:'Coordenadores',owner:'Equipe fictícia'},{id:'demo-2',theme:'Integração de colaboradores',type:'Integração',start:parse(today,'10:00'),end:parse(today,'11:00'),audience:'Novos colaboradores',owner:'Equipe fictícia'},{id:'demo-3',theme:'Reunião administrativa',type:'Reunião',start:parse(today,'14:00'),end:parse(today,'15:00'),audience:'Lideranças',owner:'Equipe fictícia'}];
let editing=null,counter=3;
function clash(start,end,id){return events.find(e=>e.id!==id&&e.start<end&&e.end>start);}
function range(e,a,b){return timeFmt.format(Math.max(a,e.start))+' – '+(e.end>=b?'23:59':timeFmt.format(e.end));}
function render(scroll=false){const k=$('date').value;if(!k)return;const a=parse(k),b=parse(next(k));if(!Number.isFinite(a)||!Number.isFinite(b))return;const timeline=$('timeline'),list=$('list');timeline.replaceChildren();list.replaceChildren();const dayEvents=events.filter(e=>e.start<b&&e.end>a).sort((x,y)=>x.start-y.start);
for(let i=0;i<48;i++){const tick=mk('span',String(Math.floor(i/2)).padStart(2,'0')+':'+(i%2?'30':'00'),'tick');tick.style.top=i*40+'px';timeline.append(tick);}
for(const e of dayEvents){const top=(Math.max(a,e.start)-a)/1800000*40,height=(Math.min(b,e.end)-Math.max(a,e.start))/1800000*40;
const card=mk('button',undefined,'event');card.type='button';card.id='event-'+e.id;card.style.top=top+'px';card.style.height=Math.max(height-1,1)+'px';card.style.borderLeftColor=colors[e.type]||'#64748b';card.append(mk('strong',e.theme),mk('div',range(e,a,b)+' · '+e.type));card.title=e.theme+' | '+range(e,a,b)+' | '+e.audience;card.draggable=true;card.onclick=()=>openEditor(e);card.ondragstart=ev=>{ev.dataTransfer.setData('text/plain',e.id);ev.dataTransfer.effectAllowed='move';};timeline.append(card);
const button=mk('button',undefined,'list-button');button.append(mk('strong',e.theme),mk('small',range(e,a,b)+' · '+e.type),mk('small',e.audience));button.onclick=()=>{card.scrollIntoView({block:'center',behavior:'smooth'});card.focus({preventScroll:true});};list.append(button);}
if(!dayEvents.length)list.append(mk('p','Nenhum agendamento nesta data.','muted'));
const total=dayEvents.reduce((n,e)=>n+Math.min(b,e.end)-Math.max(a,e.start),0)/60000;
$('summary').textContent=dayEvents.length+' evento(s) · '+Math.floor(total/60)+'h '+total%60+'min ocupados';
if(scroll)$('wrap').scrollTop=7*80;
}
function openEditor(e=null,start=null){editing=e?.id||null;const a=start??parse($('date').value,'08:00');const s=e?.start??a,end=e?.end??(a+3600000);$('formTitle').textContent=e?'Editar agendamento':'Novo agendamento';$('theme').value=e?.theme||'';$('type').value=e?.type||'Treinamento';$('startDate').value=key(new Date(s));$('startTime').value=timeFmt.format(s);$('endDate').value=key(new Date(end));$('endTime').value=timeFmt.format(end);$('audience').value=e?.audience||'';$('owner').value=e?.owner||'';$('err').textContent='';$('cancelEvent').hidden=!e;$('editor').showModal();}
$('form').onsubmit=ev=>{ev.preventDefault();const start=parse($('startDate').value,$('startTime').value),end=parse($('endDate').value,$('endTime').value);if(!Number.isFinite(start)||!Number.isFinite(end)||end<=start){$('err').textContent='O término precisa ser posterior ao início.';return;}const conflict=clash(start,end,editing);if(conflict){$('err').textContent='Conflito com '+conflict.theme+'. Selecione outro horário.';return;}const theme=$('theme').value.trim(),owner=$('owner').value.trim();if(!theme||!owner){$('err').textContent='Preencha tema e responsável.';return;}const e={id:editing||'demo-'+(++counter),theme,type:$('type').value,start,end,audience:$('audience').value.trim(),owner};events=events.filter(x=>x.id!==e.id).concat(e);$('date').value=key(new Date(start));$('editor').close();render();};
$('close').onclick=()=>$('editor').close();$('cancelEvent').onclick=()=>{if(editing&&confirm('Cancelar esta reserva fictícia?')){events=events.filter(e=>e.id!==editing);$('editor').close();render();}};
$('add').onclick=()=>openEditor();$('date').onchange=()=>render(true);$('today').onclick=()=>{$('date').value=key(new Date());render(true);};$('print').onclick=()=>window.print();
function dropStart(ev){const i=Math.max(0,Math.min(47,Math.floor((ev.clientY-$('timeline').getBoundingClientRect().top)/40)));return parse($('date').value)+i*1800000;}
$('timeline').ondblclick=ev=>{if(ev.target.closest('.event'))return;openEditor(null,dropStart(ev));};
$('timeline').ondragover=ev=>{ev.preventDefault();ev.dataTransfer.dropEffect='move';};
$('timeline').ondrop=ev=>{ev.preventDefault();const e=events.find(x=>x.id===ev.dataTransfer.getData('text/plain'));if(!e)return;const start=dropStart(ev),end=start+e.end-e.start;const c=clash(start,end,e.id);if(c){alert('Conflito com '+c.theme);return;}if(confirm('Alterar o horário fictício para '+timeFmt.format(start)+'?')){e.start=start;e.end=end;render();}};
render(true);