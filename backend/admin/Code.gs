// Projeto administrativo SEPARADO do Apps Script público. v0.2.2
const TZ = 'America/Campo_Grande';
const BOOK = 'AGENDAMENTOS', AUDIT = 'HISTORICO';
const BOOK_HEADERS = ['id','solicitacao_id','tema','tipo_id','inicio_iso','fim_iso','publico_alvo','responsavel','setor','email','contato','observacoes','privado','status','criado_por','criado_em','atualizado_em','versao'];
const AUDIT_HEADERS = ['id','entidade','entidade_id','acao','autor','data_iso','antes_json','depois_json'];
// v0.2.2: diagnóstico por etapa, sem revelar endereços ou dados privados.
function accessError_(code,message) {
  const err=new Error(code+' — '+message);err.accessCode=code;return err;
}
function auth_() {
  const p=PropertiesService.getScriptProperties();
  const allowed=String(p.getProperty('ADMIN_EMAILS')||'').split(/[,;\n]/).map(s=>s.trim().toLowerCase()).filter(Boolean);
  const id=String(p.getProperty('SPREADSHEET_ID')||'').trim();
  if(!allowed.length||!id)throw accessError_('R01','Propriedades administrativas ausentes.');
  let email='',effective='';
  try {
    email=String(Session.getActiveUser().getEmail()||'').trim().toLowerCase();
    effective=String(Session.getEffectiveUser().getEmail()||'').trim().toLowerCase();
  }catch(e){throw accessError_('R02','Permissão de identificação Google não concedida.');}
  // Não aceitar apenas o usuário efetivo: em implantação como proprietário, ele não identifica o visitante.
  if(!email||!effective)throw accessError_('R02','O Google não identificou a conta da sessão.');
  if(email!==effective)throw accessError_('R03','Identidade da sessão diferente da identidade de execução.');
  if(!allowed.includes(email))throw accessError_('R04','Conta Google não autorizada para a Recepção.');
  let ss;
  try{ss=SpreadsheetApp.openById(id);if(!ss.getSheetByName(BOOK))throw Error('Aba ausente');}
  catch(e){console.error('R05: '+String(e));throw accessError_('R05','Não foi possível abrir a base de dados autorizada.');}
  return {email,ss};
}
function verificarConfiguracao() {
  const ctx=auth_();
  table_(ctx.ss,BOOK,BOOK_HEADERS);table_(ctx.ss,AUDIT,AUDIT_HEADERS);
  if(typeof Sheets==='undefined')throw accessError_('R07','Serviço Google Sheets API ausente.');
  const rendered=renderAdmin_().getContent();
  if(!rendered.includes('Gestão de agendamentos'))throw accessError_('R06','Interface incompleta.');
  console.log('R00 — Identidade, acesso à base e interface confirmados (v0.2.2).');
  return {ok:true,version:'0.2.2'};
}
function doGet() {
  try {
    auth_();
    try{return renderAdmin_();}
    catch(e){console.error(String(e));throw accessError_('R06','O serviço HTML não conseguiu renderizar a interface integrada.');}
  }catch(e){
    console.error(String(e));
    const messages={R01:'Configuração administrativa incompleta.',R02:'Não foi possível identificar sua conta Google. Entre com a conta autorizada e conceda as permissões solicitadas.',R03:'A configuração de execução não corresponde à conta que está acessando.',R04:'A conta Google utilizada não está autorizada.',R05:'A conta autorizada não conseguiu abrir a base de dados.',R06:'O serviço HTML não conseguiu renderizar a interface integrada.'};
    const code=Object.prototype.hasOwnProperty.call(messages,e.accessCode)?e.accessCode:'R99';
    const msg=messages[code]||'Falha inesperada ao carregar o aplicativo.';
    return HtmlService.createHtmlOutput('<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><style>body{font:16px system-ui;background:#f3f6f8;color:#193449;margin:0}main{max-width:520px;margin:8vh auto;padding:28px;background:white;border:1px solid #dce5ea;border-radius:16px}small{color:#647686}h1{font-size:22px}a{color:#176b8b}</style></head><body><main><small>AGENDA DO AUDITÓRIO · RECEPÇÃO</small><h1>Não foi possível abrir a administração</h1><p>'+msg+'</p><p><strong>Código de diagnóstico: '+code+'</strong></p><p>Informe esse código ao responsável pelo sistema. Não compartilhe senhas ou tokens.</p><a href="https://gestaodecustohrdjsn.github.io/agenda_auditorio/" target="_top">Voltar à consulta pública</a><p><small>Versão 0.2.2</small></p></main></body></html>').setTitle('Recepção | Agenda do Auditório').addMetaTag('viewport','width=device-width, initial-scale=1');
  }
}
function table_(ss,name,expected) {
  const sh=ss.getSheetByName(name);
  if(!sh) throw new Error('Aba ausente: '+name);
  const values=sh.getDataRange().getValues(),headers=values.shift().map(String);
  if(expected.some((h,i)=>h!==headers[i])) throw new Error('Estrutura da aba '+name+' foi alterada.');
  return {sh,headers:expected,rows:values.map((r,i)=>({index:i+1,data:Object.fromEntries(expected.map((h,j)=>[h,r[j]]))})).filter(r=>r.data[expected[0]]!=='')};
}
function iso_(v) {
  if(v instanceof Date && Number.isFinite(+v))return v.toISOString();
  if(typeof v!=='string'||!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?(?:Z|[+-]\d{2}:\d{2})$/.test(v)||!Number.isFinite(Date.parse(v)))throw new Error('Data inválida.');
  return new Date(v).toISOString();
}
function txt_(x,max,required=false) {
  if(x==null)x='';
  if(typeof x!=='string')throw new Error('Campo inválido.');
  x=x.trim();
  if(x.length>max||required&&!x)throw new Error('Verifique os campos obrigatórios e seus limites.');
  return x;
}
function dateInput_(v) {
  if(typeof v!=='string'||!/^(20\d{2}|2100)-\d{2}-\d{2}T\d{2}:\d{2}$/.test(v))throw new Error('Data ou horário inválido.');
  const d=Utilities.parseDate(v,TZ,"yyyy-MM-dd'T'HH:mm");
  if(Utilities.formatDate(d,TZ,"yyyy-MM-dd'T'HH:mm")!==v)throw new Error('Data ou horário inválido.');
  return d.toISOString();
}
function types_(ss) {return table_(ss,'TIPOS_EVENTOS',['id','nome','cor','ativo']).rows.map(r=>r.data).map(t=>({id:String(t.id),nome:String(t.nome),cor:/^#[0-9a-f]{6}$/i.test(t.cor)?String(t.cor):'#64748b',ativo:String(t.ativo).toUpperCase()==='SIM'}));}
function config_(ss){return Object.fromEntries(table_(ss,'CONFIGURACOES',['chave','valor','descricao']).rows.map(r=>[r.data.chave,r.data.valor]));}
function clean_(r) {
  const out={};BOOK_HEADERS.forEach(k=>{out[k]=r[k] instanceof Date?r[k].toISOString():r[k];});
  out.inicio_iso=iso_(r.inicio_iso);out.fim_iso=iso_(r.fim_iso);
  if(Date.parse(out.fim_iso)<=Date.parse(out.inicio_iso))throw new Error('Intervalo inválido na base.');
  out.versao=Number(r.versao);if(!Number.isInteger(out.versao)||out.versao<1)throw new Error('Versão inválida na base.');
  if(!['CONFIRMADO','BLOQUEADO','CANCELADO'].includes(out.status))throw new Error('Status inválido na base.');
  return out;
}
function snapshot_(ctx,month) {
  if(typeof month!=='string'||!/^(20\d{2}|2100)-(0[1-9]|1[0-2])$/.test(month))throw new Error('Mês inválido.');
  const [y,m]=month.split('-').map(Number);
  const from=+Utilities.parseDate(month+'-01',TZ,'yyyy-MM-dd'),to=+Utilities.parseDate(new Date(Date.UTC(y,m,1)).toISOString().slice(0,10),TZ,'yyyy-MM-dd');
  const events=table_(ctx.ss,BOOK,BOOK_HEADERS).rows.map(r=>clean_(r.data)).filter(r=>r.status!=='CANCELADO'&&Date.parse(r.inicio_iso)<to&&Date.parse(r.fim_iso)>from);
  return {email:ctx.email,month,types:types_(ctx.ss),events,updatedAt:new Date().toISOString()};
}
function listAgenda(month){return snapshot_(auth_(),month);}
function conflict_(events,start,end,exclude,buffer) {
  return events.find(r=>r.id!==exclude&&r.status!=='CANCELADO'&&Date.parse(r.inicio_iso)<end+buffer&&Date.parse(r.fim_iso)+buffer>start);
}
function row_(headers,data){return {values:headers.map(k=>({userEnteredValue:typeof data[k]==='number'?{numberValue:data[k]}:{stringValue:String(data[k]??'')}}))};}
function append_(table,data){return {appendCells:{sheetId:table.sh.getSheetId(),rows:[row_(table.headers,data)],fields:'userEnteredValue'}};}
function write_(ctx,book,audit,old,record,action) {
  const change=old?{updateCells:{start:{sheetId:book.sh.getSheetId(),rowIndex:old.index,columnIndex:0},rows:[row_(BOOK_HEADERS,record)],fields:'userEnteredValue'}}:append_(book,record);
  const log={id:Utilities.getUuid(),entidade:'AGENDAMENTO',entidade_id:record.id,acao:action,autor:ctx.email,data_iso:new Date().toISOString(),antes_json:old?JSON.stringify(clean_(old.data)):'',depois_json:JSON.stringify(record)};
  // A API aplica os dois pedidos atomicamente. O lock protege todos os escritores deste projeto.
  Sheets.Spreadsheets.batchUpdate({requests:[change,append_(audit,log)]},ctx.ss.getId());
  return {ok:true,id:record.id,version:record.versao};
}
function mutate_(input,cancel) {
  const ctx=auth_();const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const book=table_(ctx.ss,BOOK,BOOK_HEADERS),audit=table_(ctx.ss,AUDIT,AUDIT_HEADERS);
    if(!input||typeof input!=='object')throw new Error('Dados inválidos.');
    const id=txt_(input.id,100);const old=id?book.rows.find(r=>r.data.id===id):null;
    if(id&&!old||cancel&&!old)throw new Error('Reserva não encontrada.');
    const before=old?clean_(old.data):null;
    if(before&&(before.status==='CANCELADO'||Number(input.version)!==before.versao))throw new Error('Reserva alterada por outro usuário. Atualize a agenda.');
    const now=new Date().toISOString();
    if(cancel)return write_(ctx,book,audit,old,{...before,status:'CANCELADO',atualizado_em:now,versao:before.versao+1},'CANCELAR');
    const type=types_(ctx.ss).find(t=>t.id===input.tipo_id&&(t.ativo||before&&before.tipo_id===t.id));
    if(!type)throw new Error('Tipo de evento inválido.');
    const start=dateInput_(input.inicio),end=dateInput_(input.fim);
    const a=Date.parse(start),b=Date.parse(end);
    if(b<=a||b-a>31*86400000)throw new Error('Término deve ser posterior ao início; limite de 31 dias.');
    const raw=Number(config_(ctx.ss).intervalo_min||0);
    if(!Number.isFinite(raw)||raw<0||raw>1440)throw new Error('Intervalo de configuração inválido.');
    const occupied=book.rows.map(r=>clean_(r.data));
    if(conflict_(occupied,a,b,id,raw*60000))throw new Error('Horário em conflito com outra reserva ou bloqueio.');
    const email=txt_(input.email,150);
    if(email&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw new Error('E-mail inválido.');
    const record={id:id||'AUD-'+Utilities.formatDate(new Date(),TZ,'yyyy')+'-'+Utilities.getUuid().toUpperCase(),solicitacao_id:before?before.solicitacao_id:'',tema:txt_(input.tema,160,true),tipo_id:type.id,inicio_iso:start,fim_iso:end,publico_alvo:txt_(input.publico_alvo,200),responsavel:txt_(input.responsavel,120,true),setor:txt_(input.setor,120),email,contato:txt_(input.contato,80),observacoes:txt_(input.observacoes,1000),privado:input.privado===false?'NAO':'SIM',status:type.id==='bloqueio'?'BLOQUEADO':'CONFIRMADO',criado_por:before?before.criado_por:ctx.email,criado_em:before?before.criado_em:now,atualizado_em:now,versao:before?before.versao+1:1};
    return write_(ctx,book,audit,old,record,old?'EDITAR':'CRIAR');
  }finally{lock.releaseLock();}
}
function saveBooking(input){return mutate_(input,false);}
function cancelBooking(input){return mutate_(input,true);}

// Interface estática incorporada: não depende de um arquivo Index no editor.
// Fonte de manutenção: backend/admin/Index.html. Regenerar após mudanças.
function renderAdmin_() {
  const html = [
    "<!DOCTYPE html><html lang=\"pt-BR\"><head><base target=\"_top\"><meta charset=\"utf-8\"><style>*{box-sizing:border-box} :root{font-family:system-ui,-apple-system,BlinkMacSystemFont,\"Segoe UI\",sans-serif;color:#193449;background:#f3f6f8;font-size:16px;--ink:#193449;--blue:#176b8b;--line:#dce5ea}body{margin:0}button,a,input,select,textarea{font:inherit}button{cursor:pointer;border:1px solid var(--line);background:white;color:var(--ink);border-radius:9px;padding:.6rem .85rem;font-weight:600}button:hover:not(:disabled){background:#e7f3f7}button:disabled{opacity:.5;cursor:not-allowed}button:focus-visible,a:focus-visible,input:focus-visible{outline:3px solid #2ca9bb;outline-offset:2px}a{color:var(--blue)}[hidden]{display:none!important}.top{background:#163b53;color:white;display:flex;justify-content:space-between;align-items:center;gap:1rem;padding:1rem max(4vw,1rem)}.brand{display:flex;align-items:center;gap:.75rem;font-size:1.1rem;font-weight:750;color:white;text-decoration:none}.brand small{display:block;font-size:.75rem;color:#b5d0db;font-weight:400}.mark{background:#267a92;border-radius:12px;width:42px;height:42px;display:grid;place-items:center;font-size:1.8rem}.top nav{display:flex;align-items:center;gap:.7rem}.top nav a{color:#fff;font-size:.9rem}main{max-width:1300px;margin:auto;padding:clamp(1rem,4vw,3rem)}h1{font-size:clamp(1.65rem,3vw,2.6rem);margin:.25rem 0}h2{font-size:1.15rem;margin:0}p{line-height:1.5}.eyebrow{color:var(--blue);font-size:.72rem;font-weight:800;letter-spacing:.14em}.muted{color:#647686;font-size:.88rem}.status,.panel{background:white;border:1px solid var(--line);border-radius:16px;padding:1.25rem;box-shadow:0 4px 14px #173b5309}.status{margin:1.3rem 0;display:grid;gap:.3rem;border-left:5px solid #64748b}.status strong{font-size:1.35rem}.status.free{border-left-color:#059669;background:#f1fcf7}.status.busy{border-left-color:#b45309;background:#fff9ed}.status.error{border-left-color:#b91c1c}.layout{display:grid;grid-template-columns:minmax(0,1.1fr) minmax(0,1fr);gap:1rem;align-items:start}.bar{display:flex;justify-content:space-between;align-items:center;gap:.75rem;margin-bottom:1rem;flex-wrap:wrap}.actions{display:flex;gap:.35rem}.week,.calendar{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:4px}.week{color:#647686;font-size:.75rem;text-align:center;margin-bottom:8px}.cell{min-height:72px;text-align:left;display:flex;flex-direction:column;align-items:flex-start;gap:.35rem;padding:.55rem;min-width:0}.cell.selected{outline:2px solid var(--blue);background:#e5f4f8}.cell.current{font-weight:800}.cell .count{font-size:.65rem;line-height:1.2;color:#176b8b;overflow-wrap:anywhere}.cell.blank{border:0;min-height:0}.legend{margin-bottom:0}.slot{border-left:4px solid #64748b;background:#f5f7f9;border-radius:7px;padding:.7rem .9rem;margin:.5rem 0;display:grid;gap:.15rem}.slot.free{border-left-color:#059669;background:#f0faf5}.slot small{color:#526878;font-size:.8rem}.bottom{margin-top:1rem}.bottom button{margin-right:.4rem}.primary{background:#176b8b;color:white;border-color:#176b8b}.primary:hover:not(:disabled){background:#12546e}.notice{padding:.85rem;background:#fff5de;color:#815517;border-radius:8px;margin:1rem 0}.timeline{position:relative;height:1920px;background:repeating-linear-gradient(to bottom,#fff 0,#fff 39px,#dce5ea 39px,#dce5ea 40px);margin-left:56px;border-right:1px solid var(--line)}.timeline-wrap{height:520px;overflow:auto;padding:0 4px 0 0}.tick{position:absolute;left:-56px;width:50px;font-size:.74rem;color:#647686}.event{position:absolute;left:5px;right:5px;border:0;border-left:5px solid #176b8b;border-radius:8px;background:#e3f2f6;overflow:hidden;text-align:left;padding:.3rem .5rem;font-size:.8rem;z-index:1}.event:focus,.event.highlight{outline:2px solid #176b8b;z-index:2}.form-grid{display:grid;grid-template-columns:1fr 1fr;gap:.7rem}label{display:grid;gap:.3rem;font-size:.85rem;font-weight:600}input,select,textarea{min-width:0;width:100%;padding:.6rem;border:1px solid #b9cbd6;border-radius:7px;color:var(--ink);background:white}dialog{max-width:540px;width:calc(100% - 2rem);border:0;border-radius:15px;padding:1.5rem;color:var(--ink);box-shadow:0 12px 50px #0003}dialog::backdrop{background:#102b4166}dialog form{display:grid;gap:.8rem}.error-text{color:#b91c1c;font-size:.85rem}.list-button{display:block;width:100%;text-align:left;margin:.5rem 0}.list-button small{display:block;font-weight:400;color:#647686}footer{padding:1rem;text-align:center;color:#647686;font-size:.8rem}@media(max-width:760px){.layout{grid-template-columns:1fr}.cell{min-height:54px;padding:.35rem}.panel{padding:.9rem}.top{padding:.8rem}.top nav{gap:.4rem}.top nav a{font-size:.8rem}.brand{font-size:.95rem}.cell .count{font-size:.6rem}}@media print{.top,footer,button,.notice{display:none!important}main{padding:0}.layout{display:block}.panel{box-shadow:none;break-inside:avoid}}",
    ".admin-grid{display:grid;grid-template-columns:minmax(260px,.8fr) minmax(0,1.1fr) minmax(230px,.7fr);gap:1rem;align-items:start}.admin-grid .cell{min-height:48px}.notice{overflow-wrap:anywhere}.checkline{display:flex;align-items:center;gap:8px}.checkline input{width:auto}dialog{max-height:90vh;overflow:auto}#receiptArea{display:none}@media(max-width:1050px){.admin-grid{grid-template-columns:1fr 1fr}.admin-grid>section:first-child{grid-column:1/-1}}@media(max-width:650px){.admin-grid{grid-template-columns:1fr}.form-grid{grid-template-columns:1fr}}@media print{.timeline-wrap{display:none}.admin-grid>section:first-child,.admin-grid>section:nth-child(2){display:none}.admin-grid{display:block}dialog{display:none!important}.receipt-print main,.receipt-print header,.receipt-print footer{display:none!important}.receipt-print #receiptArea{display:block!important;padding:2rem}}",
    "</style></head><body><header class=\"top\"><a class=\"brand\" href=\"https://gestaodecustohrdjsn.github.io/agenda_auditorio/\"><span class=\"mark\">▦</span><span>Agenda do Auditório<small>Recepção · administração</small></span></a><nav><a href=\"https://gestaodecustohrdjsn.github.io/agenda_auditorio/\">Consulta pública</a></nav></header><main><div class=\"eyebrow\">PORTAL ADMINISTRATIVO</div><h1>Gestão de agendamentos</h1><p class=\"muted\" id=\"account\"></p><p id=\"notice\" class=\"notice\" aria-live=\"polite\"></p><div class=\"bar\"><label>Data da agenda<input id=\"date\" type=\"date\"></label><div class=\"actions\"><button id=\"today\">Hoje</button><button id=\"refresh\">Atualizar</button><button id=\"print\">Imprimir lista</button><button class=\"primary\" id=\"add\" disabled=\"disabled\">+ Agendamento</button></div></div><div class=\"admin-grid\"><section class=\"panel\"><div class=\"bar\"><h2 id=\"monthLabel\"></h2><div class=\"actions\"><button id=\"prev\" aria-label=\"Mês anterior\">‹</button><button id=\"next\" aria-label=\"Próximo mês\">›</button></div></div><div class=\"week\"><span>Dom</span><span>Seg</span><span>Ter</span><span>Qua</span><span>Qui</span><span>Sex</span><span>Sáb</span></div><div class=\"calendar\" id=\"calendar\"></div></section><section class=\"panel\"><div class=\"bar\"><h2 id=\"dayLabel\"></h2><small class=\"muted\">24 horas · 30 minutos</small></div><div class=\"timeline-wrap\" id=\"wrap\"><div class=\"timeline\" id=\"timeline\"></div></div><p class=\"muted\">Duplo clique em horário livre para cadastrar. Arraste um evento para propor novo horário.</p></section><section class=\"panel\"><h2>Eventos do dia</h2><p id=\"summary\" class=\"muted\"></p><div id=\"list\"></div></section></div><dialog id=\"editor\"><form id=\"form\"><h2 id=\"formTitle\"></h2><label>Tema<input id=\"tema\" maxlength=\"160\" required=\"required\"></label><label>Tipo<select id=\"type\" required></select></label><div class=\"form-grid\"><label>Início<input id=\"start\" type=\"datetime-local\" required=\"required\"></label><label>Término<input id=\"end\" type=\"datetime-local\" required=\"required\"></label></div><label>Público-alvo<input id=\"publico_alvo\" maxlength=\"200\"></label><label>Responsável<input id=\"responsavel\" maxlength=\"120\" required=\"required\"></label><div class=\"form-grid\"><label>Setor<input id=\"setor\" maxlength=\"120\"></label><label>Contato<input id=\"contato\" maxlength=\"80\"></label></div><label>E-mail<input id=\"email\" type=\"email\" maxlength=\"150\"></label><label>Observações<textarea id=\"observacoes\" maxlength=\"1000\" rows=\"2\"></textarea></label><label class=\"checkline\"><input id=\"privado\" type=\"checkbox\" checked=\"checked\"> Evento reservado (ocultar detalhes públicos)</label><p id=\"err\" class=\"error-text\" role=\"alert\"></p><div class=\"actions\" style=\"flex-wrap:wrap\"><button type=\"button\" id=\"cancelEvent\" hidden=\"hidden\">Cancelar reserva</button><button type=\"button\" id=\"receipt\" hidden=\"hidden\">Comprovante</button><button type=\"button\" id=\"close\">Voltar</button><button class=\"primary\" id=\"save\" type=\"submit\">Salvar</button></div></form></dialog></main><section id=\"receiptArea\"></section><footer>Agenda do Auditório · v0.2.2 · Horário oficial de Mato Grosso do Sul</footer><script>'use strict';",
    "const $=id=>document.getElementById(id),tz='America/Campo_Grande';",
    "const df=new Intl.DateTimeFormat('en-CA',{timeZone:tz,year:'numeric',month:'2-digit',day:'2-digit'}),tf=new Intl.DateTimeFormat('pt-BR',{timeZone:tz,hour:'2-digit',minute:'2-digit',hourCycle:'h23'});",
    "function key(d){const p=Object.fromEntries(df.formatToParts(d).map(x=>[x.type,x.value]));return p.year+'-'+p.month+'-'+p.day;}",
    "function parse(k,t='00:00'){const off=new Intl.DateTimeFormat('en-US',{timeZone:tz,timeZoneName:'longOffset'}).formatToParts(new Date(k+'T12:00:00Z')).find(x=>x.type==='timeZoneName').value.replace('GMT','')||'+00:00';return +new Date(k+'T'+t+':00'+off);}",
    "function next(k){const d=new Date(k+'T00:00:00Z');d.setUTCDate(d.getUTCDate()+1);return d.toISOString().slice(0,10);}",
    "function local(ms){return key(new Date(ms))+'T'+tf.format(ms);}",
    "function mk(tag,txt,cls){const e=document.createElement(tag);if(txt!==undefined)e.textContent=txt;if(cls)e.className=cls;return e;}",
    "function rpc(name,...args){return new Promise((resolve,reject)=>google.script.run.withSuccessHandler(resolve).withFailureHandler(reject)[name](...args));}",
    "let selected=key(new Date()),month=selected.slice(0,7),events=[],types=[],editing=null,busy=false,ready=false,request=0;",
    "function notice(s,error=false){$('notice').textContent=s;$('notice').className=error?'notice error-text':'notice';}",
    "function lockUi(b){busy=b;['add','refresh','save','cancelEvent','prev','next','today','date'].forEach(k=>$(k).disabled=b||(['add','save','cancelEvent'].includes(k)&&!ready));}",
    "function label(e){return types.find(t=>t.id===e.tipo_id)?.nome||e.tipo_id;}",
    "function color(e){return types.find(t=>t.id===e.tipo_id)?.cor||'#64748b';}",
    "function dayEvents(k){const a=parse(k),b=parse(next(k));return events.filter(e=>e.start<b&&e.end>a).sort((x,y)=>x.start-y.start);}",
    "function range(e,a,b){return tf.format(Math.max(a,e.start))+' – '+(e.end>=b?'24:00':tf.format(e.end));}",
    "function render(scroll=false){$('date').value=selected;$('monthLabel').textContent=new Intl.DateTimeFormat('pt-BR',{month:'long',year:'numeric',timeZone:'UTC'}).format(new Date(month+'-01T12:00Z'));",
    "const grid=$('calendar');grid.replaceChildren();const [y,m]=month.split('-').map(Number),first=new Date(Date.UTC(y,m-1,1));",
    "for(let i=0;i<first.getUTCDay();i++)grid.append(mk('span','','cell blank'));",
    "for(let i=1;i<=new Date(Date.UTC(y,m,0)).getUTCDate();i++){const k=month+'-'+String(i).padStart(2,'0'),n=ready?dayEvents(k).length:0,btn=mk('button',String(i),'cell'+(k===selected?' selected':'')+(k===key(new Date())?' current':''));btn.type='button';btn.disabled=busy;btn.setAttribute('aria-pressed',String(k===selected));if(n)btn.append(mk('span','● '+n+' reserva(s)','count'));btn.onclick=()=>{selected=k;render(true);};grid.append(btn);}",
    "const a=parse(selected),b=parse(next(selected)),timeline=$('timeline'),list=$('list');timeline.replaceChildren();list.replaceChildren();",
    "for(let i=0;i<48;i++){const tick=mk('span',String(Math.floor(i/2)).padStart(2,'0')+':'+(i%2?'30':'00'),'tick');tick.style.top=i*40+'px';timeline.append(tick);}",
    "$('dayLabel').textContent=new Intl.DateTimeFormat('pt-BR',{timeZone:tz,dateStyle:'full'}).format(a);",
    "const rows=ready?dayEvents(selected):[];$('summary').textContent=ready?rows.length+' evento(s) · '+Math.round(rows.reduce((n,e)=>n+Math.min(b,e.end)-Math.max(a,e.start),0)/60000)+' min ocupados':'Disponibilidade não verificada';",
    "for(const e of rows){const card=mk('button',undefined,'event');card.type='button';card.style.top=(Math.max(a,e.start)-a)/1800000*40+'px';card.style.height=Math.max((Math.min(b,e.end)-Math.max(a,e.start))/1800000*40-1,1)+'px';card.style.borderLeftColor=color(e);card.append(mk('strong',e.tema),mk('div',range(e,a,b)+' · '+label(e)));card.title=e.tema+' | '+range(e,a,b);card.draggable=!busy;card.onclick=()=>openEditor(e);card.ondragstart=ev=>{ev.dataTransfer.setData('text/plain',e.id);ev.dataTransfer.effectAllowed='move';};timeline.append(card);",
    "const button=mk('button',undefined,'list-button');button.type='button';button.append(mk('strong',e.tema),mk('small',range(e,a,b)+' · '+label(e)),mk('small',e.publico_alvo||'Público não informado'));button.onclick=()=>{card.scrollIntoView({block:'center',behavior:'smooth'});card.focus({preventScroll:true});};list.append(button);",
    "const details=mk('button','Editar / comprovante');details.type='button';details.onclick=()=>openEditor(e);list.append(details);}",
    "if(!rows.length)list.append(mk('p',ready?'Nenhuma reserva nesta data.':'Atualize para consultar a agenda.','muted'));if(scroll)$('wrap').scrollTop=7*80;}",
    "async function load(scroll=false){const token=++request;ready=false;events=[];lockUi(true);notice('Consultando a base de dados…');render(scroll);",
    "try{const d=await rpc('listAgenda',month);if(token!==request)return;if(d.month!==month)throw Error('Resposta inválida.');types=d.types;events=d.events.map(e=>({...e,start:Date.parse(e.inicio_iso),end:Date.parse(e.fim_iso)}));ready=true;$('account').textContent=d.email;notice('Agenda sincronizada · '+new Intl.DateTimeFormat('pt-BR',{timeZone:tz,timeStyle:'short'}).format(new Date(d.updatedAt)));}",
    "catch(e){if(token!==request)return;notice('Não foi possível consultar: '+(e.message||e),true);}finally{if(token===request){lockUi(false);render(scroll);}}}",
    "function go(k){if(!k||!/^\\d{4}-\\d{2}-\\d{2}$/.test(k)||+k.slice(0,4)<2000||+k.slice(0,4)>2100)return;selected=k;if(month!==k.slice(0,7)){month=k.slice(0,7);load(true);}else render(true);}",
    "function nav(n){const [y,m]=month.split('-').map(Number);go(new Date(Date.UTC(y,m-1+n,1)).toISOString().slice(0,10));}",
    "function openEditor(e=null,start=null){if(!ready||busy)return;editing=e;$('formTitle').textContent=e?'Editar agendamento':'Novo agendamento';$('type').replaceChildren();for(const t of types.filter(t=>t.ativo||t.id===e?.tipo_id)){const o=mk('option',t.nome);o.value=t.id;$('type').append(o);}",
    "$('type').value=e?.tipo_id||types.find(t=>t.ativo)?.id||'';const a=e?.start??start??parse(selected,'08:00'),b=e?.end??(a+3600000);$('start').value=local(a);$('end').value=local(b);for(const k of ['tema','publico_alvo','responsavel','setor','email','contato','observacoes'])$(k).value=e?.[k]||'';$('privado').checked=e?e.privado!=='NAO':true;$('err').textContent='';$('cancelEvent').hidden=!e;$('receipt').hidden=!e;$('editor').showModal();}",
    "function fields(){const d={id:editing?.id||'',version:editing?.versao||0,tipo_id:$('type').value,inicio:$('start').value,fim:$('end').value,privado:$('privado').checked};for(const k of ['tema','publico_alvo','responsavel','setor','email','contato','observacoes'])d[k]=$(k).value;return d;}",
    "async function mutate(name,payload){if(busy)return;lockUi(true);$('err').textContent='';try{await rpc(name,payload);if($('editor').open)$('editor').close();if(name==='saveBooking'){selected=payload.inicio.slice(0,10);month=selected.slice(0,7);}await load();}catch(e){const msg=e.message||String(e);if($('editor').open)$('err').textContent=msg;else notice(msg,true);lockUi(false);}}",
    "$('form').onsubmit=e=>{e.preventDefault();mutate('saveBooking',fields());};$('close').onclick=()=>{if(!busy)$('editor').close();};$('editor').addEventListener('cancel',e=>{if(busy)e.preventDefault();});$('cancelEvent').onclick=()=>{if(editing&&!busy&&confirm('Cancelar esta reserva? O histórico será mantido.'))mutate('cancelBooking',{id:editing.id,version:editing.versao});};",
    "$('add').onclick=()=>openEditor();$('refresh').onclick=()=>load();$('date').onchange=()=>go($('date').value);$('today').onclick=()=>go(key(new Date()));$('prev').onclick=()=>nav(-1);$('next').onclick=()=>nav(1);$('print').onclick=()=>window.print();",
    "function dropStart(ev){const i=Math.max(0,Math.min(47,Math.floor((ev.clientY-$('timeline').getBoundingClientRect().top)/40)));return parse(selected)+i*1800000;}",
    "$('timeline').ondblclick=e=>{if(!e.target.closest('.event'))openEditor(null,dropStart(e));};$('timeline').ondragover=e=>{if(ready&&!busy)e.preventDefault();};$('timeline').ondrop=ev=>{ev.preventDefault();if(busy||!ready)return;const e=events.find(x=>x.id===ev.dataTransfer.getData('text/plain'));if(!e)return;const a=dropStart(ev),b=a+e.end-e.start;openEditor(e);$('start').value=local(a);$('end').value=local(b);$('err').textContent='Confira o novo horário e confirme para salvar.';};",
    "$('receipt').onclick=()=>{if(!editing)return;const e=editing,area=$('receiptArea');area.replaceChildren(mk('h1','Comprovante de agendamento'),mk('p','Protocolo: '+e.id),mk('h2',e.tema),mk('p',label(e)+' · '+local(e.start).replace('T',' ')+' até '+local(e.end).replace('T',' ')),mk('p','Responsável: '+e.responsavel),mk('p','Público-alvo: '+(e.publico_alvo||'Não informado')),mk('p','Situação: '+e.status),mk('p','Horário oficial de Mato Grosso do Sul.'));document.body.classList.add('receipt-print');window.print();document.body.classList.remove('receipt-print');};",
    "load(true);</script></body></html>"
  ].join('\n');
  return HtmlService.createHtmlOutput(html).setTitle('Recepção | Agenda do Auditório').addMetaTag('viewport','width=device-width, initial-scale=1');
}
