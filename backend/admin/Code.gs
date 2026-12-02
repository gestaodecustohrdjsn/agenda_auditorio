// Projeto administrativo SEPARADO do Apps Script público. v0.3.0
const TZ = 'America/Campo_Grande';
const BOOK = 'AGENDAMENTOS', AUDIT = 'HISTORICO';
const BOOK_HEADERS = ['id','solicitacao_id','tema','tipo_id','inicio_iso','fim_iso','publico_alvo','responsavel','setor','email','contato','observacoes','privado','status','criado_por','criado_em','atualizado_em','versao'];
const AUDIT_HEADERS = ['id','entidade','entidade_id','acao','autor','data_iso','antes_json','depois_json'];
// v0.3.0: diagnóstico por etapa, sem revelar endereços ou dados privados.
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
  console.log('R00 — Identidade, acesso à base e interface confirmados (v0.3.0).');
  return {ok:true,version:'0.3.0'};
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
    return HtmlService.createHtmlOutput('<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><style>body{font:16px system-ui;background:#f3f6f8;color:#193449;margin:0}main{max-width:520px;margin:8vh auto;padding:28px;background:white;border:1px solid #dce5ea;border-radius:16px}small{color:#647686}h1{font-size:22px}a{color:#176b8b}</style></head><body><main><small>AGENDA DO AUDITÓRIO · RECEPÇÃO</small><h1>Não foi possível abrir a administração</h1><p>'+msg+'</p><p><strong>Código de diagnóstico: '+code+'</strong></p><p>Informe esse código ao responsável pelo sistema. Não compartilhe senhas ou tokens.</p><p><small>Versão 0.3.0</small></p></main></body></html>').setTitle('Recepção | Agenda do Auditório').addMetaTag('viewport','width=device-width, initial-scale=1');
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
  return {email:ctx.email,canManage:isManager_(ctx),grade:Number(config_(ctx.ss).grade_min||30),month,types:types_(ctx.ss),events,updatedAt:new Date().toISOString()};
}
function listAgenda(month){return snapshot_(auth_(),month);}
function bookingInterval_(input) {
  if(!input||typeof input!=='object')throw new Error('Dados inválidos.');
  const start=dateInput_(input.inicio),end=dateInput_(input.fim);
  const a=Date.parse(start),b=Date.parse(end);
  if(b<=a||b-a>31*86400000)throw new Error('Término deve ser posterior ao início; limite de 31 dias.');
  return {start,end,a,b};
}
function bufferMs_(ss) {
  const raw=Number(config_(ss).intervalo_min||0);
  if(!Number.isFinite(raw)||raw<0||raw>1440)throw new Error('Intervalo de configuração inválido.');
  return raw*60000;
}
function conflicts_(events,start,end,exclude,buffer) {
  return events.filter(r=>r.id!==exclude&&r.status!=='CANCELADO'&&Date.parse(r.inicio_iso)<end+buffer&&Date.parse(r.fim_iso)+buffer>start)
    .sort((a,b)=>a.inicio_iso.localeCompare(b.inicio_iso))
    .map(r=>({tema:String(r.tema||'Evento sem título'),inicio:r.inicio_iso,fim:r.fim_iso}));
}
function checkBookingConflict(input) {
  const ctx=auth_(),interval=bookingInterval_(input),id=txt_(input.id,100);
  const occupied=table_(ctx.ss,BOOK,BOOK_HEADERS).rows.map(r=>clean_(r.data));
  const buffer=bufferMs_(ctx.ss);
  return {ok:true,conflicts:conflicts_(occupied,interval.a,interval.b,id,buffer),bufferMin:buffer/60000};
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
    const {start,end,a,b}=bookingInterval_(input);
    const buffer=bufferMs_(ctx.ss);
    const occupied=book.rows.map(r=>clean_(r.data));
    const conflicts=conflicts_(occupied,a,b,id,buffer);
    if(conflicts.length)return {ok:false,code:'CONFLICT',conflicts,bufferMin:buffer/60000};
    const email=txt_(input.email,150);
    if(email&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw new Error('E-mail inválido.');
    const record={id:id||'AUD-'+Utilities.formatDate(new Date(),TZ,'yyyy')+'-'+Utilities.getUuid().toUpperCase(),solicitacao_id:before?before.solicitacao_id:'',tema:txt_(input.tema,160,true),tipo_id:type.id,inicio_iso:start,fim_iso:end,publico_alvo:txt_(input.publico_alvo,200),responsavel:txt_(input.responsavel,120,true),setor:before?before.setor:'',email,contato:txt_(input.contato,80),observacoes:txt_(input.observacoes,1000),privado:input.privado===false?'NAO':'SIM',status:type.id==='bloqueio'?'BLOQUEADO':'CONFIRMADO',criado_por:before?before.criado_por:ctx.email,criado_em:before?before.criado_em:now,atualizado_em:now,versao:before?before.versao+1:1};
    return write_(ctx,book,audit,old,record,old?'EDITAR':'CRIAR');
  }finally{lock.releaseLock();}
}
function saveBooking(input){return mutate_(input,false);}
function cancelBooking(input){return mutate_(input,true);}




const CONFIG_HEADERS=['chave','valor','descricao'], TYPE_HEADERS=['id','nome','cor','ativo'];
const TEMPLATE_VARS=['nome','tema','tipo','inicio','fim','protocolo','motivo','alternativas','link'];
const DEFAULT_TEMPLATES={
  recebimento:{nome:'Recebimento da solicitação',assunto:'Solicitação recebida — {{protocolo}}',corpo:'Olá, {{nome}}!\n\nRecebemos sua solicitação para {{tema}}, de {{inicio}} até {{fim}}. A Recepção analisará o pedido.\nProtocolo: {{protocolo}}.\n\nAgenda do Auditório'},
  aprovacao:{nome:'Aprovação / confirmação',assunto:'Agendamento confirmado — {{tema}}',corpo:'Olá, {{nome}}!\n\nSeu agendamento foi confirmado.\nEvento: {{tema}}\nTipo: {{tipo}}\nInício: {{inicio}}\nTérmino: {{fim}}\nProtocolo: {{protocolo}}.\n\nAgenda do Auditório'},
  alternativas:{nome:'Proposta de outros horários',assunto:'Alternativas de horário — {{tema}}',corpo:'Olá, {{nome}}!\n\nNão foi possível atender ao horário solicitado. Confira as alternativas:\n{{alternativas}}\n\nAcompanhe: {{link}}\nProtocolo: {{protocolo}}.\n\nAgenda do Auditório'},
  recusa:{nome:'Recusa',assunto:'Devolutiva — {{protocolo}}',corpo:'Olá, {{nome}}!\n\nSua solicitação para {{tema}} não pôde ser atendida.\nMotivo: {{motivo}}\n\nAgenda do Auditório'},
  informacoes:{nome:'Informações adicionais',assunto:'Precisamos de informações — {{protocolo}}',corpo:'Olá, {{nome}}!\n\nPara analisar {{tema}}, precisamos das seguintes informações:\n{{motivo}}\n\nAcompanhe: {{link}}\n\nAgenda do Auditório'},
  alteracao:{nome:'Alteração de reserva',assunto:'Agendamento alterado — {{tema}}',corpo:'Olá, {{nome}}!\n\nSeu agendamento foi atualizado.\nEvento: {{tema}}\nNovo início: {{inicio}}\nNovo término: {{fim}}\nProtocolo: {{protocolo}}.\n\nAgenda do Auditório'},
  cancelamento:{nome:'Cancelamento',assunto:'Agendamento cancelado — {{tema}}',corpo:'Olá, {{nome}}!\n\nO agendamento de {{tema}}, de {{inicio}} até {{fim}}, foi cancelado.\nMotivo: {{motivo}}\nProtocolo: {{protocolo}}.\n\nAgenda do Auditório'}
};
function allowedEmails_(){return String(PropertiesService.getScriptProperties().getProperty('ADMIN_EMAILS')||'').split(/[,;\n]/).map(s=>s.trim().toLowerCase()).filter(Boolean);}
function managerEmails_(){const p=PropertiesService.getScriptProperties(),explicit=String(p.getProperty('MANAGER_EMAILS')||'').split(/[,;\n]/).map(s=>s.trim().toLowerCase()).filter(Boolean);return explicit.length?explicit:allowedEmails_().slice(0,1);}
function isManager_(ctx){return managerEmails_().includes(ctx.email);}
function requireManager_(){const ctx=auth_();if(!isManager_(ctx))throw Error('Somente administradores podem alterar configurações.');return ctx;}
function settingsData_(ss){const c=config_(ss),templates={};Object.keys(DEFAULT_TEMPLATES).forEach(k=>{const d=DEFAULT_TEMPLATES[k];let value=d;if(c['email_template_'+k]){try{const parsed=JSON.parse(String(c['email_template_'+k]));if(typeof parsed.assunto==='string'&&typeof parsed.corpo==='string')value=parsed;}catch(e){throw Error('Modelo de e-mail inválido na base: '+k);}}templates[k]={nome:d.nome,assunto:value.assunto,corpo:value.corpo};});
return {general:{intervalo_min:Number(c.intervalo_min||0),grade_min:Number(c.grade_min||30),tema_publico:String(c.tema_publico||'NAO')==='SIM',dominio_institucional:String(c.dominio_institucional||'')},templates,types:types_(ss)};}
function getManagement(){const ctx=requireManager_(),data=settingsData_(ctx.ss);return {...data,variables:TEMPLATE_VARS,users:allowedEmails_().map(email=>({email,perfil:managerEmails_().includes(email)?'Administrador':'Recepção'}))};}
function auditRequest_(ctx,audit,entity,id,action,before,after){return append_(audit,{id:Utilities.getUuid(),entidade:entity,entidade_id:id,acao:action,autor:ctx.email,data_iso:new Date().toISOString(),antes_json:before==null?'':JSON.stringify(before),depois_json:JSON.stringify(after)});}
function upsert_(table,old,record){return old?{updateCells:{start:{sheetId:table.sh.getSheetId(),rowIndex:old.index,columnIndex:0},rows:[row_(table.headers,record)],fields:'userEnteredValue'}}:append_(table,record);}
function configChange_(table,key,value,desc){const old=table.rows.find(r=>r.data.chave===key);return upsert_(table,old,{chave:key,valor:String(value),descricao:old?String(old.data.descricao||desc):desc});}
function managementWrite_(fn){const ctx=requireManager_(),lock=LockService.getScriptLock();lock.waitLock(20000);try{const audit=table_(ctx.ss,AUDIT,AUDIT_HEADERS);return fn(ctx,audit);}finally{lock.releaseLock();}}
function saveGeneralSettings(input){return managementWrite_((ctx,audit)=>{
  if(!input||typeof input!=='object')throw Error('Dados inválidos.');
  const before=settingsData_(ctx.ss).general;
  if(JSON.stringify(input.expected)!==JSON.stringify(before))throw Error('Configurações alteradas. Atualize a tela.');
  const interval=Number(input.intervalo_min),grade=Number(input.grade_min),domain=txt_(input.dominio_institucional,253).toLowerCase();
  if(!Number.isInteger(interval)||interval<0||interval>1440||![15,30,60].includes(grade)||typeof input.tema_publico!=='boolean')throw Error('Parâmetros inválidos.');
  if(domain&&!/^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}$/.test(domain))throw Error('Informe apenas o domínio, sem @ ou https.');
  const after={intervalo_min:interval,grade_min:grade,tema_publico:input.tema_publico,dominio_institucional:domain};
  const table=table_(ctx.ss,'CONFIGURACOES',CONFIG_HEADERS);
  const desc={intervalo_min:'Intervalo entre reservas em minutos',grade_min:'Escala inicial da agenda',tema_publico:'Exibir tema dos eventos não reservados',dominio_institucional:'Domínio institucional para futuras solicitações'};
  const req=Object.keys(after).filter(k=>before[k]!==after[k]).map(k=>configChange_(table,k,typeof after[k]==='boolean'?(after[k]?'SIM':'NAO'):after[k],desc[k]));
  if(req.length){req.push(auditRequest_(ctx,audit,'CONFIGURACAO','geral','EDITAR',before,after));Sheets.Spreadsheets.batchUpdate({requests:req},ctx.ss.getId());}
  return {ok:true};
});}
function saveEventType(input){return managementWrite_((ctx,audit)=>{
  const t=table_(ctx.ss,'TIPOS_EVENTOS',TYPE_HEADERS),id=txt_(input.id,100),old=id?t.rows.find(r=>String(r.data.id)===id):null;
  if(id&&!old)throw Error('Categoria não encontrada.');
  const before=old?types_(ctx.ss).find(x=>x.id===id):null;
  if(before&&JSON.stringify(input.expected)!==JSON.stringify(before))throw Error('Categoria alterada. Atualize a tela.');
  const nome=txt_(input.nome,80,true),cor=txt_(input.cor,7,true);
  if(!/^#[0-9a-f]{6}$/i.test(cor)||typeof input.ativo!=='boolean')throw Error('Categoria inválida.');
  if(id==='bloqueio'&&!input.ativo)throw Error('A categoria de bloqueio deve permanecer ativa.');
  if(t.rows.some(r=>String(r.data.id)!==id&&String(r.data.nome).trim().toLowerCase()===nome.toLowerCase()))throw Error('Já existe uma categoria com esse nome.');
  const record={id:id||'tipo-'+Utilities.getUuid(),nome,cor,ativo:input.ativo?'SIM':'NAO'};
  Sheets.Spreadsheets.batchUpdate({requests:[upsert_(t,old,record),auditRequest_(ctx,audit,'TIPO_EVENTO',record.id,old?'EDITAR':'CRIAR',before,record)]},ctx.ss.getId());return {ok:true};
});}
function validateTemplate_(assunto,corpo){
  if(/[\r\n]/.test(assunto))throw Error('O assunto deve ter apenas uma linha.');
  for(const value of [assunto,corpo]){const stripped=value.replace(/\{\{([a-z_]+)\}\}/g,(full,k)=>{if(!TEMPLATE_VARS.includes(k))throw Error('Variável desconhecida: '+k);return '';});if(/\{\{|\}\}/.test(stripped))throw Error('Confira a sintaxe das variáveis.');}
}
function saveEmailTemplate(input){return managementWrite_((ctx,audit)=>{
  const key=txt_(input.key,40,true);if(!Object.prototype.hasOwnProperty.call(DEFAULT_TEMPLATES,key))throw Error('Modelo inválido.');
  const before=settingsData_(ctx.ss).templates[key];if(JSON.stringify(input.expected)!==JSON.stringify(before))throw Error('Modelo alterado. Atualize a tela.');
  const def=DEFAULT_TEMPLATES[key],assunto=input.reset===true?def.assunto:txt_(input.assunto,180,true),corpo=input.reset===true?def.corpo:txt_(input.corpo,6000,true);validateTemplate_(assunto,corpo);
  const after={nome:def.nome,assunto,corpo},table=table_(ctx.ss,'CONFIGURACOES',CONFIG_HEADERS);
  Sheets.Spreadsheets.batchUpdate({requests:[configChange_(table,'email_template_'+key,JSON.stringify(after),'Modelo de e-mail: '+def.nome),auditRequest_(ctx,audit,'MODELO_EMAIL',key,input.reset?'RESTAURAR':'EDITAR',before,after)]},ctx.ss.getId());return {ok:true};
});}
function auditValue_(r){return Object.fromEntries(Object.entries(r).map(([k,v])=>[k,v instanceof Date?v.toISOString():v]));}
function historyPage(input){
  const ctx=auth_();input=input||{};
  const mode=input.mode==='audit'?'audit':'bookings',q=txt_(input.q,150).toLowerCase(),month=txt_(input.month,7),status=txt_(input.status,30);
  if(month&&!/^(20\d{2}|2100)-(0[1-9]|1[0-2])$/.test(month))throw Error('Mês inválido.');
  const offset=Math.max(0,Math.floor(Number(input.offset)||0)),size=40;
  let rows;
  if(mode==='bookings'){rows=table_(ctx.ss,BOOK,BOOK_HEADERS).rows.map(r=>clean_(r.data)).filter(r=>(!month||Utilities.formatDate(new Date(r.inicio_iso),TZ,'yyyy-MM')===month)&&(!status||r.status===status)&&(!q||[r.tema,r.responsavel,r.id,r.tipo_id].some(v=>String(v).toLowerCase().includes(q)))).sort((a,b)=>b.inicio_iso.localeCompare(a.inicio_iso));}
  else{rows=table_(ctx.ss,AUDIT,AUDIT_HEADERS).rows.map(r=>auditValue_(r.data)).filter(r=>(isManager_(ctx)||r.entidade==='AGENDAMENTO')&&(!month||Utilities.formatDate(new Date(r.data_iso),TZ,'yyyy-MM')===month)&&(!status||r.acao===status)&&(!q||[r.entidade,r.entidade_id,r.acao,r.autor,r.antes_json,r.depois_json].some(v=>String(v).toLowerCase().includes(q)))).sort((a,b)=>String(b.data_iso).localeCompare(String(a.data_iso)));}
  return {mode,total:rows.length,offset,items:rows.slice(offset,offset+size),types:types_(ctx.ss)};
}

// Interface estática incorporada: não depende de um arquivo Index no editor.
// Fonte de manutenção: backend/admin/Index.html. Regenerar após mudanças.
function renderAdmin_() {
  const html = [
    "<!DOCTYPE html><html lang=\"pt-BR\"><head><base target=\"_top\"><meta charset=\"utf-8\"><style>*{box-sizing:border-box} :root{font-family:system-ui,-apple-system,BlinkMacSystemFont,\"Segoe UI\",sans-serif;color:#193449;background:#f3f6f8;font-size:16px;--ink:#193449;--blue:#176b8b;--line:#dce5ea}body{margin:0}button,a,input,select,textarea{font:inherit}button{cursor:pointer;border:1px solid var(--line);background:white;color:var(--ink);border-radius:9px;padding:.6rem .85rem;font-weight:600}button:hover:not(:disabled){background:#e7f3f7}button:disabled{opacity:.5;cursor:not-allowed}button:focus-visible,a:focus-visible,input:focus-visible{outline:3px solid #2ca9bb;outline-offset:2px}a{color:var(--blue)}[hidden]{display:none!important}.top{background:#163b53;color:white;display:flex;justify-content:space-between;align-items:center;gap:1rem;padding:1rem max(4vw,1rem)}.brand{display:flex;align-items:center;gap:.75rem;font-size:1.1rem;font-weight:750;color:white;text-decoration:none}.brand small{display:block;font-size:.75rem;color:#b5d0db;font-weight:400}.mark{background:#267a92;border-radius:12px;width:42px;height:42px;display:grid;place-items:center;font-size:1.8rem}.top nav{display:flex;align-items:center;gap:.7rem}.top nav a{color:#fff;font-size:.9rem}main{max-width:1300px;margin:auto;padding:clamp(1rem,4vw,3rem)}h1{font-size:clamp(1.65rem,3vw,2.6rem);margin:.25rem 0}h2{font-size:1.15rem;margin:0}p{line-height:1.5}.eyebrow{color:var(--blue);font-size:.72rem;font-weight:800;letter-spacing:.14em}.muted{color:#647686;font-size:.88rem}.status,.panel{background:white;border:1px solid var(--line);border-radius:16px;padding:1.25rem;box-shadow:0 4px 14px #173b5309}.status{margin:1.3rem 0;display:grid;gap:.3rem;border-left:5px solid #64748b}.status strong{font-size:1.35rem}.status.free{border-left-color:#059669;background:#f1fcf7}.status.busy{border-left-color:#b45309;background:#fff9ed}.status.error{border-left-color:#b91c1c}.layout{display:grid;grid-template-columns:minmax(0,1.1fr) minmax(0,1fr);gap:1rem;align-items:start}.bar{display:flex;justify-content:space-between;align-items:center;gap:.75rem;margin-bottom:1rem;flex-wrap:wrap}.actions{display:flex;gap:.35rem}.week,.calendar{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:4px}.week{color:#647686;font-size:.75rem;text-align:center;margin-bottom:8px}.cell{min-height:72px;text-align:left;display:flex;flex-direction:column;align-items:flex-start;gap:.35rem;padding:.55rem;min-width:0}.cell.selected{outline:2px solid var(--blue);background:#e5f4f8}.cell.current{font-weight:800}.cell .count{font-size:.65rem;line-height:1.2;color:#176b8b;overflow-wrap:anywhere}.cell.blank{border:0;min-height:0}.legend{margin-bottom:0}.slot{border-left:4px solid #64748b;background:#f5f7f9;border-radius:7px;padding:.7rem .9rem;margin:.5rem 0;display:grid;gap:.15rem}.slot.free{border-left-color:#059669;background:#f0faf5}.slot small{color:#526878;font-size:.8rem}.bottom{margin-top:1rem}.bottom button{margin-right:.4rem}.primary{background:#176b8b;color:white;border-color:#176b8b}.primary:hover:not(:disabled){background:#12546e}.notice{padding:.85rem;background:#fff5de;color:#815517;border-radius:8px;margin:1rem 0}.timeline{position:relative;height:1920px;background:repeating-linear-gradient(to bottom,#fff 0,#fff 39px,#dce5ea 39px,#dce5ea 40px);margin-left:56px;border-right:1px solid var(--line)}.timeline-wrap{height:520px;overflow:auto;padding:0 4px 0 0}.tick{position:absolute;left:-56px;width:50px;font-size:.74rem;color:#647686}.event{position:absolute;left:5px;right:5px;border:0;border-left:5px solid #176b8b;border-radius:8px;background:#e3f2f6;overflow:hidden;text-align:left;padding:.3rem .5rem;font-size:.8rem;z-index:1}.event:focus,.event.highlight{outline:2px solid #176b8b;z-index:2}.form-grid{display:grid;grid-template-columns:1fr 1fr;gap:.7rem}label{display:grid;gap:.3rem;font-size:.85rem;font-weight:600}input,select,textarea{min-width:0;width:100%;padding:.6rem;border:1px solid #b9cbd6;border-radius:7px;color:var(--ink);background:white}dialog{max-width:540px;width:calc(100% - 2rem);border:0;border-radius:15px;padding:1.5rem;color:var(--ink);box-shadow:0 12px 50px #0003}dialog::backdrop{background:#102b4166}dialog form{display:grid;gap:.8rem}.error-text{color:#b91c1c;font-size:.85rem}.list-button{display:block;width:100%;text-align:left;margin:.5rem 0}.list-button small{display:block;font-weight:400;color:#647686}footer{padding:1rem;text-align:center;color:#647686;font-size:.8rem}@media(max-width:760px){.layout{grid-template-columns:1fr}.cell{min-height:54px;padding:.35rem}.panel{padding:.9rem}.top{padding:.8rem}.top nav{gap:.4rem}.top nav a{font-size:.8rem}.brand{font-size:.95rem}.cell .count{font-size:.6rem}}@media print{.top,footer,button,.notice{display:none!important}main{padding:0}.layout{display:block}.panel{box-shadow:none;break-inside:avoid}}",
    ".admin-grid{display:grid;grid-template-columns:minmax(260px,.8fr) minmax(0,1.1fr) minmax(230px,.7fr);gap:1rem;align-items:start}.admin-grid .cell{min-height:48px}.notice{overflow-wrap:anywhere}.checkline{display:flex;align-items:center;gap:8px}.checkline input{width:auto}dialog{max-height:90vh;overflow:auto}#receiptArea{display:none}@media(max-width:1050px){.admin-grid{grid-template-columns:1fr 1fr}.admin-grid>section:first-child{grid-column:1/-1}}@media(max-width:650px){.admin-grid{grid-template-columns:1fr}.form-grid{grid-template-columns:1fr}}@media print{.timeline-wrap{display:none}.admin-grid>section:first-child,.admin-grid>section:nth-child(2){display:none}.admin-grid{display:block}dialog{display:none!important}.receipt-print main,.receipt-print header,.receipt-print footer{display:none!important}.receipt-print #receiptArea{display:block!important;padding:2rem}}",
    "",
    "/* Refinamentos da Recepção v0.2.3 */",
    ".top .brand{min-width:0}.top .profile{display:flex;align-items:center;gap:.55rem;color:#fff;font-size:.85rem;min-width:0;overflow-wrap:anywhere}.profile-dot{display:grid;place-items:center;flex:0 0 32px;width:32px;height:32px;border-radius:50%;background:#ffffff20;font-weight:700;color:white}.profile #account{font-weight:500}",
    ".admin-grid .calendar{grid-auto-rows:48px}.admin-grid .cell{height:48px;min-height:48px;padding:.45rem .3rem;align-items:center;justify-content:center;gap:4px;position:relative;line-height:1}.admin-grid .cell.blank{height:48px}.day-flag{display:block;width:9px;height:9px;border-radius:50%;flex:0 0 9px;background:var(--flag-color,#059669)}.flag-space{display:block;height:9px;width:9px;flex:0 0 9px}.occupancy-legend{display:flex;gap:.5rem .8rem;flex-wrap:wrap;margin:.8rem 0 0;font-size:.72rem;color:#647686}.occupancy-legend span{display:inline-flex;align-items:center;gap:4px}.occupancy-legend i{width:8px;height:8px;border-radius:50%;display:inline-block;background:var(--flag-color)}",
    ".timeline{height:var(--timeline-height,2880px);background:repeating-linear-gradient(to bottom,#fff 0,#fff calc(var(--slot-height,60px) - 1px),#dce5ea calc(var(--slot-height,60px) - 1px),#dce5ea var(--slot-height,60px))}.scale-control{display:flex;align-items:center;gap:.4rem;font-size:.75rem;white-space:nowrap;font-weight:400}.scale-control select{width:auto;padding:.35rem .4rem;font-size:.8rem}.event{display:flex;flex-direction:column;justify-content:center;gap:2px;min-height:0;padding:2px 8px;line-height:1.15;font-size:.8rem;white-space:nowrap}.event strong,.event div{display:block;min-width:0;max-width:100%;overflow:hidden;text-overflow:ellipsis}.event div{font-weight:400;font-size:.72rem;color:#405b6b}.event.compact{flex-direction:row;align-items:center;justify-content:flex-start;padding:0 7px;gap:.5rem;font-size:.75rem}.event.compact strong{flex:0 1 auto;min-width:0}.event.compact div{flex:0 1 auto;min-width:0;white-space:nowrap;font-size:.68rem}.event.tiny{padding:0 4px;font-size:10px}.event.tiny div{display:none}.list-button{white-space:normal;overflow-wrap:anywhere;line-height:1.4}.list-button strong{display:block;overflow-wrap:anywhere}.list-button small{white-space:normal;overflow-wrap:anywhere}.event-actions{display:flex;flex-wrap:wrap;gap:.4rem;margin:0 0 .75rem}.event-actions button{font-size:.8rem;padding:.45rem .65rem}.notice[hidden]{display:none!important}.notice.error-text{background:#fff0f0;color:#9b1c1c}",
    "dialog form{gap:.7rem}dialog .actions{position:sticky;bottom:-1.5rem;background:#fff;padding:.7rem 0 .25rem;margin-top:.15rem;border-top:1px solid var(--line)}dialog #err:empty{display:none}",
    "@media(max-width:650px){.top{flex-wrap:wrap}.top .profile{font-size:.75rem}.admin-grid .calendar{grid-auto-rows:44px}.admin-grid .cell,.admin-grid .cell.blank{height:44px;min-height:44px}}",
    "",
    "/* Conflitos de horário no formulário */",
    ".conflict-panel{border:1px solid #f0c6c3;background:#fff8f7;border-radius:12px;padding:.85rem;display:grid;gap:.55rem}.conflict-panel h3{font-size:.9rem;color:#982d29;margin:0}.conflict-panel p{font-size:.78rem;color:#81534f;margin:0}.conflict-list{display:grid;gap:.4rem}.conflict-card{display:flex;align-items:center;justify-content:space-between;gap:.75rem;padding:.55rem .65rem;background:white;border:1px solid #efd3d0;border-left:3px solid #c2413b;border-radius:7px;font-size:.82rem}.conflict-card strong{min-width:0;overflow-wrap:anywhere}.conflict-card time{font-size:.78rem;font-weight:500;color:#526878;white-space:nowrap;text-align:right}.conflict-state{font-size:.78rem;color:#647686;margin:0}.conflict-state:empty{display:none}@media(max-width:400px){.conflict-card{flex-wrap:wrap;gap:.3rem}.conflict-card time{white-space:normal;text-align:left}}",
    "</style></head><body><header class=\"top\"><div class=\"brand\"><span class=\"mark\">▦</span><span>Agenda do Auditório<small>Recepção · administração</small></span></div><div class=\"profile\" aria-label=\"Perfil conectado\"><span class=\"profile-dot\" id=\"profileInitial\" aria-hidden=\"true\">●</span><span id=\"account\"></span></div></header><main><h1>Gestão de agendamentos</h1><p id=\"notice\" class=\"notice\" role=\"alert\" hidden=\"hidden\"></p><div class=\"bar\"><label>Data da agenda<input id=\"date\" type=\"date\"></label><div class=\"actions\"><button id=\"today\">Hoje</button><button id=\"refresh\">Atualizar</button><button id=\"print\">Imprimir lista</button><button class=\"primary\" id=\"add\" disabled=\"disabled\">+ Agendamento</button></div></div><div class=\"admin-grid\"><section class=\"panel\"><div class=\"bar\"><h2 id=\"monthLabel\"></h2><div class=\"actions\"><button id=\"prev\" aria-label=\"Mês anterior\">‹</button><button id=\"next\" aria-label=\"Próximo mês\">›</button></div></div><div class=\"week\"><span>Dom</span><span>Seg</span><span>Ter</span><span>Qua</span><span>Qui</span><span>Sex</span><span>Sáb</span></div><div class=\"calendar\" id=\"calendar\"></div><div class=\"occupancy-legend\" aria-label=\"Ocupação do dia\"><span><i style=\"--flag-color:#059669\"></i>Baixa</span><span><i style=\"--flag-color:#d97706\"></i>Média</span><span><i style=\"--flag-color:#dc2626\"></i>Alta</span></div></section><section class=\"panel\"><div class=\"bar\"><h2 id=\"dayLabel\"></h2><label class=\"scale-control\">24 horas · <select id=\"scale\" aria-label=\"Intervalo da grade\"><option value=\"15\">15 min</option><option value=\"30\" selected=\"selected\">30 min</option><option value=\"60\">1 hora</option></select></label></div><div class=\"timeline-wrap\" id=\"wrap\"><div class=\"timeline\" id=\"timeline\"></div></div><p class=\"muted\">Duplo clique em horário livre para cadastrar. Arraste um evento para propor novo horário.</p></section><section class=\"panel\"><h2>Eventos do dia</h2><p id=\"summary\" class=\"muted\"></p><div id=\"list\"></div></section></div><dialog id=\"editor\"><form id=\"form\"><h2 id=\"formTitle\"></h2><label>Tema<input id=\"tema\" maxlength=\"160\" required=\"required\"></label><label>Tipo<select id=\"type\" required></select></label><div class=\"form-grid\"><label>Início<input id=\"start\" type=\"datetime-local\" required=\"required\"></label><label>Término<input id=\"end\" type=\"datetime-local\" required=\"required\"></label></div><label>Público-alvo<input id=\"publico_alvo\" maxlength=\"200\"></label><label>Responsável<input id=\"responsavel\" maxlength=\"120\" required=\"required\"></label><label>Contato<input id=\"contato\" maxlength=\"80\"></label><label>E-mail<input id=\"email\" type=\"email\" maxlength=\"150\"></label><label>Observações<textarea id=\"observacoes\" maxlength=\"1000\" rows=\"2\"></textarea></label><label class=\"checkline\"><input id=\"privado\" type=\"checkbox\"> Evento reservado (ocultar detalhes públicos)</label><p id=\"conflictState\" class=\"conflict-state\" aria-live=\"polite\"></p><section id=\"conflictPanel\" class=\"conflict-panel\" hidden=\"hidden\" aria-live=\"polite\"><h3 id=\"conflictTitle\">Horários em conflito</h3><p id=\"conflictHint\">Ajuste o início ou o término para evitar sobreposição.</p><div id=\"conflictList\" class=\"conflict-list\"></div></section><p id=\"err\" class=\"error-text\" role=\"alert\"></p><div class=\"actions\" style=\"flex-wrap:wrap\"><button type=\"button\" id=\"cancelEvent\" hidden=\"hidden\">Cancelar reserva</button><button type=\"button\" id=\"receipt\" hidden=\"hidden\">Comprovante</button><button type=\"button\" id=\"close\">Voltar</button><button class=\"primary\" id=\"save\" type=\"submit\">Salvar</button></div></form></dialog></main><section id=\"receiptArea\"></section><footer>Agenda do Auditório · v0.2.4 · Horário oficial de Mato Grosso do Sul</footer><script>'use strict';",
    "const $=id=>document.getElementById(id),tz='America/Campo_Grande';",
    "const df=new Intl.DateTimeFormat('en-CA',{timeZone:tz,year:'numeric',month:'2-digit',day:'2-digit'}),tf=new Intl.DateTimeFormat('pt-BR',{timeZone:tz,hour:'2-digit',minute:'2-digit',hourCycle:'h23'});",
    "function key(d){const p=Object.fromEntries(df.formatToParts(d).map(x=>[x.type,x.value]));return p.year+'-'+p.month+'-'+p.day;}",
    "function parse(k,t='00:00'){const off=new Intl.DateTimeFormat('en-US',{timeZone:tz,timeZoneName:'longOffset'}).formatToParts(new Date(k+'T12:00:00Z')).find(x=>x.type==='timeZoneName').value.replace('GMT','')||'+00:00';return +new Date(k+'T'+t+':00'+off);}",
    "function next(k){const d=new Date(k+'T00:00:00Z');d.setUTCDate(d.getUTCDate()+1);return d.toISOString().slice(0,10);}",
    "function local(ms){return key(new Date(ms))+'T'+tf.format(ms);}",
    "function mk(tag,txt,cls){const e=document.createElement(tag);if(txt!==undefined)e.textContent=txt;if(cls)e.className=cls;return e;}",
    "function rpc(name,...args){return new Promise((resolve,reject)=>google.script.run.withSuccessHandler(resolve).withFailureHandler(reject)[name](...args));}",
    "let selected=key(new Date()),month=selected.slice(0,7),events=[],types=[],editing=null,busy=false,ready=false,request=0;",
    "function notice(s,error=false){$('notice').textContent=error?s:'';$('notice').hidden=!error;$('notice').className=error?'notice error-text':'notice';}",
    "function lockUi(b){busy=b;['add','refresh','save','cancelEvent','prev','next','today','date','scale'].forEach(k=>$(k).disabled=b||(['add','save','cancelEvent'].includes(k)&&!ready));}",
    "function label(e){return types.find(t=>t.id===e.tipo_id)?.nome||e.tipo_id;}",
    "function color(e){return types.find(t=>t.id===e.tipo_id)?.cor||'#64748b';}",
    "function dayEvents(k){const a=parse(k),b=parse(next(k));return events.filter(e=>e.start<b&&e.end>a).sort((x,y)=>x.start-y.start);}",
    "function occupation(rows,a,b){let total=0,cursor=a;for(const e of rows.slice().sort((x,y)=>x.start-y.start)){const s=Math.max(a,e.start,cursor),end=Math.min(b,e.end);if(end>s){total+=end-s;cursor=end;}}return total;}",
    "function occupancyColor(f){return f>=2/3?'#dc2626':f>=1/3?'#d97706':'#059669';}",
    "let scale=30;",
    "function rowHeight(){return scale===15?44:scale===60?96:60;}",
    "function pixels(ms){return ms/(scale*60000)*rowHeight();}",
    "function range(e,a,b){return tf.format(Math.max(a,e.start))+' – '+(e.end>=b?'24:00':tf.format(e.end));}",
    "function render(scroll=false){$('date').value=selected;$('monthLabel').textContent=new Intl.DateTimeFormat('pt-BR',{month:'long',year:'numeric',timeZone:'UTC'}).format(new Date(month+'-01T12:00Z'));",
    "const grid=$('calendar');grid.replaceChildren();const [y,m]=month.split('-').map(Number),first=new Date(Date.UTC(y,m-1,1));",
    "for(let i=0;i<first.getUTCDay();i++)grid.append(mk('span','','cell blank'));",
    "for(let i=1;i<=new Date(Date.UTC(y,m,0)).getUTCDate();i++){const k=month+'-'+String(i).padStart(2,'0'),rows=ready?dayEvents(k):[],n=rows.length,a=parse(k),b=parse(next(k)),mins=Math.round(occupation(rows,a,b)/60000),fraction=mins*60000/(b-a),btn=mk('button',String(i),'cell'+(k===selected?' selected':'')+(k===key(new Date())?' current':''));btn.type='button';btn.disabled=busy;btn.setAttribute('aria-pressed',String(k===selected));const desc=k+(ready?' · '+n+' reserva(s) · '+mins+' min ocupados':' · disponibilidade não verificada');btn.title=desc;btn.setAttribute('aria-label',desc);const flag=mk('span',undefined,n?'day-flag':'flag-space');flag.setAttribute('aria-hidden','true');if(n)flag.style.setProperty('--flag-color',occupancyColor(fraction));btn.append(flag);btn.onclick=()=>{selected=k;render(true);};grid.append(btn);}",
    "const a=parse(selected),b=parse(next(selected)),timeline=$('timeline'),list=$('list');timeline.replaceChildren();list.replaceChildren();",
    "timeline.style.setProperty('--slot-height',rowHeight()+'px');timeline.style.setProperty('--timeline-height',pixels(b-a)+'px');for(let mins=0;mins<(b-a)/60000;mins+=scale){const tick=mk('span',tf.format(a+mins*60000),'tick');tick.style.top=pixels(mins*60000)+'px';timeline.append(tick);}",
    "$('dayLabel').textContent=new Intl.DateTimeFormat('pt-BR',{timeZone:tz,dateStyle:'full'}).format(a);",
    "const rows=ready?dayEvents(selected):[];$('summary').textContent=ready?rows.length+' evento(s) · '+Math.round(occupation(rows,a,b)/60000)+' min ocupados':'Disponibilidade não verificada';",
    "for(const e of rows){const card=mk('button',undefined,'event');card.type='button';const height=Math.max(pixels(Math.min(b,e.end)-Math.max(a,e.start))-1,1);card.style.top=pixels(Math.max(a,e.start)-a)+'px';card.style.height=height+'px';if(height<43)card.classList.add('compact');if(height<20)card.classList.add('tiny');card.style.borderLeftColor=color(e);card.append(mk('strong',e.tema),mk('div',range(e,a,b)+' · '+label(e)));card.title=e.tema+' | '+range(e,a,b)+' | '+label(e);card.setAttribute('aria-label',card.title);card.draggable=!busy;card.onclick=()=>openEditor(e);card.ondragstart=ev=>{ev.dataTransfer.setData('text/plain',e.id);ev.dataTransfer.effectAllowed='move';};timeline.append(card);",
    "const button=mk('button',undefined,'list-button');button.type='button';button.append(mk('strong',e.tema),mk('small',range(e,a,b)+' · '+label(e)),mk('small',e.publico_alvo||'Público não informado'));button.onclick=()=>{card.scrollIntoView({block:'center',behavior:'smooth'});card.focus({preventScroll:true});};list.append(button);",
    "const actions=mk('div',undefined,'event-actions'),details=mk('button','Editar / comprovante');details.type='button';details.onclick=()=>openEditor(e);actions.append(details);list.append(actions);}",
    "if(!rows.length)list.append(mk('p',ready?'Nenhuma reserva nesta data.':'Atualize para consultar a agenda.','muted'));if(scroll)$('wrap').scrollTop=pixels(7*3600000);}",
    "async function load(scroll=false){const token=++request;ready=false;events=[];lockUi(true);notice('Consultando a base de dados…');render(scroll);",
    "try{const d=await rpc('listAgenda',month);if(token!==request)return;if(d.month!==month)throw Error('Resposta inválida.');types=d.types;events=d.events.map(e=>({...e,start:Date.parse(e.inicio_iso),end:Date.parse(e.fim_iso)}));ready=true;$('account').textContent=d.email;$('profileInitial').textContent=(d.email||'?').slice(0,1).toUpperCase();notice('');}",
    "catch(e){if(token!==request)return;notice('Não foi possível consultar: '+(e.message||e),true);}finally{if(token===request){lockUi(false);render(scroll);}}}",
    "function go(k){if(!k||!/^\\d{4}-\\d{2}-\\d{2}$/.test(k)||+k.slice(0,4)<2000||+k.slice(0,4)>2100)return;selected=k;if(month!==k.slice(0,7)){month=k.slice(0,7);load(true);}else render(true);}",
    "function nav(n){const [y,m]=month.split('-').map(Number);go(new Date(Date.UTC(y,m-1+n,1)).toISOString().slice(0,10));}",
    "function openEditor(e=null,start=null){if(!ready||busy)return;editing=e;$('formTitle').textContent=e?'Editar agendamento':'Novo agendamento';$('type').replaceChildren();for(const t of types.filter(t=>t.ativo||t.id===e?.tipo_id)){const o=mk('option',t.nome);o.value=t.id;$('type').append(o);}",
    "$('type').value=e?.tipo_id||types.find(t=>t.ativo)?.id||'';const a=e?.start??start??parse(selected,'08:00'),b=e?.end??(a+3600000);$('start').value=local(a);$('end').value=local(b);for(const k of ['tema','publico_alvo','responsavel','email','contato','observacoes'])$(k).value=e?.[k]||'';$('privado').checked=e?e.privado!=='NAO':false;$('err').textContent='';$('cancelEvent').hidden=!e;$('receipt').hidden=!e;$('editor').showModal();scheduleConflictCheck();}",
    "function fields(){const d={id:editing?.id||'',version:editing?.versao||0,tipo_id:$('type').value,inicio:$('start').value,fim:$('end').value,privado:$('privado').checked};for(const k of ['tema','publico_alvo','responsavel','email','contato','observacoes'])d[k]=$(k).value;return d;}",
    "let conflictRequest=0,conflictTimer=null;",
    "function invalidateConflict(){clearTimeout(conflictTimer);conflictRequest++;}",
    "function conflictTimes(row){",
    "  const a=Date.parse(row.inicio),b=Date.parse(row.fim);",
    "  if(!Number.isFinite(a)||!Number.isFinite(b))return 'Horário indisponível';",
    "  const ak=key(new Date(a)),bk=key(new Date(b));",
    "  const short=k=>k.slice(8,10)+'/'+k.slice(5,7)+'/'+k.slice(0,4);",
    "  const requested=$('start').value.slice(0,10);",
    "  if(ak===bk&&ak===requested)return tf.format(a)+' – '+tf.format(b);",
    "  if(ak===bk)return short(ak)+' · '+tf.format(a)+' – '+tf.format(b);",
    "  return short(ak)+' '+tf.format(a)+' – '+short(bk)+' '+tf.format(b);",
    "}",
    "function showConflicts(rows,buffer=0){",
    "  const panel=$('conflictPanel'),list=$('conflictList');list.replaceChildren();",
    "  panel.hidden=!rows.length;",
    "  $('conflictTitle').textContent=rows.length===1?'1 evento em conflito':rows.length+' eventos em conflito';",
    "  $('conflictHint').textContent=buffer?'Ajuste o horário e respeite o intervalo de '+buffer+' min entre eventos.':'Ajuste o início ou o término para evitar sobreposição.';",
    "  for(const row of rows){const card=mk('div',undefined,'conflict-card');card.append(mk('strong',row.tema),mk('time',conflictTimes(row)));list.append(card);}",
    "}",
    "function scheduleConflictCheck(){",
    "  invalidateConflict();const token=conflictRequest;",
    "  $('conflictState').textContent='';showConflicts([]);",
    "  const inicio=$('start').value,fim=$('end').value;",
    "  if(!inicio||!fim||fim<=inicio||busy)return;",
    "  $('conflictState').textContent='Verificando disponibilidade…';",
    "  conflictTimer=setTimeout(async()=>{",
    "    try{const result=await rpc('checkBookingConflict',{id:editing?.id||'',inicio,fim});",
    "      if(token!==conflictRequest||!$('editor').open||busy)return;",
    "      if(!result?.ok||!Array.isArray(result.conflicts))throw Error('Resposta inválida');",
    "      $('conflictState').textContent='';showConflicts(result.conflicts,result.bufferMin);",
    "    }catch(e){if(token===conflictRequest&&$('editor').open&&!busy)$('conflictState').textContent='Não foi possível verificar agora. O horário será validado ao salvar.';}",
    "  },350);",
    "}",
    "$('start').addEventListener('input',scheduleConflictCheck);$('end').addEventListener('input',scheduleConflictCheck);",
    "$('editor').addEventListener('close',()=>{invalidateConflict();showConflicts([]);$('conflictState').textContent='';});",
    "function freezeForm(frozen){for(const el of $('form').querySelectorAll('input,select,textarea'))el.disabled=frozen;}",
    "",
    "async function mutate(name,payload){if(busy)return;invalidateConflict();$('conflictState').textContent='';lockUi(true);freezeForm(true);$('err').textContent='';",
    "try{const result=await rpc(name,payload);",
    "if(result?.code==='CONFLICT'&&Array.isArray(result.conflicts)){showConflicts(result.conflicts,result.bufferMin);lockUi(false);return;}",
    "if(!result?.ok)throw Error('Não foi possível concluir a operação.');",
    "if($('editor').open)$('editor').close();if(name==='saveBooking'){selected=payload.inicio.slice(0,10);month=selected.slice(0,7);}await load();}",
    "catch(e){const msg=String(e.message||e).replace(/^Error:\\s*/,'');if($('editor').open)$('err').textContent=msg;else notice(msg,true);lockUi(false);}",
    "finally{freezeForm(false);}}",
    "$('form').onsubmit=e=>{e.preventDefault();mutate('saveBooking',fields());};$('close').onclick=()=>{if(!busy)$('editor').close();};$('editor').addEventListener('cancel',e=>{if(busy)e.preventDefault();});$('cancelEvent').onclick=()=>{if(editing&&!busy&&confirm('Cancelar esta reserva? O histórico será mantido.'))mutate('cancelBooking',{id:editing.id,version:editing.versao});};",
    "$('add').onclick=()=>openEditor();$('refresh').onclick=()=>load();$('date').onchange=()=>go($('date').value);$('today').onclick=()=>go(key(new Date()));$('prev').onclick=()=>nav(-1);$('next').onclick=()=>nav(1);$('print').onclick=()=>window.print();",
    "$('scale').onchange=()=>{const oldPixels=pixels(60000),mins=$('wrap').scrollTop/oldPixels;scale=Number($('scale').value);if(![15,30,60].includes(scale))scale=30;render();$('wrap').scrollTop=pixels(mins*60000);};",
    "function dropStart(ev){const a=parse(selected),b=parse(next(selected));const i=Math.max(0,Math.min(Math.ceil((b-a)/(scale*60000))-1,Math.floor((ev.clientY-$('timeline').getBoundingClientRect().top)/rowHeight())));return a+i*scale*60000;}",
    "$('timeline').ondblclick=e=>{if(!e.target.closest('.event'))openEditor(null,dropStart(e));};$('timeline').ondragover=e=>{if(ready&&!busy)e.preventDefault();};$('timeline').ondrop=ev=>{ev.preventDefault();if(busy||!ready)return;const e=events.find(x=>x.id===ev.dataTransfer.getData('text/plain'));if(!e)return;const a=dropStart(ev),b=a+e.end-e.start;openEditor(e);$('start').value=local(a);$('end').value=local(b);$('err').textContent='Confira o novo horário e confirme para salvar.';scheduleConflictCheck();};",
    "$('receipt').onclick=()=>{if(!editing)return;const e=editing,area=$('receiptArea');area.replaceChildren(mk('h1','Comprovante de agendamento'),mk('p','Protocolo: '+e.id),mk('h2',e.tema),mk('p',label(e)+' · '+local(e.start).replace('T',' ')+' até '+local(e.end).replace('T',' ')),mk('p','Responsável: '+e.responsavel),mk('p','Público-alvo: '+(e.publico_alvo||'Não informado')),mk('p','Situação: '+e.status),mk('p','Horário oficial de Mato Grosso do Sul.'));document.body.classList.add('receipt-print');window.print();document.body.classList.remove('receipt-print');};",
    "load(true);</script></body></html>"
  ].join('\n');
  return HtmlService.createHtmlOutput(html).setTitle('Recepção | Agenda do Auditório').addMetaTag('viewport','width=device-width, initial-scale=1');
}
