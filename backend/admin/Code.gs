// Projeto administrativo SEPARADO do Apps Script público. v0.2.1
const TZ = 'America/Campo_Grande';
const BOOK = 'AGENDAMENTOS', AUDIT = 'HISTORICO';
const BOOK_HEADERS = ['id','solicitacao_id','tema','tipo_id','inicio_iso','fim_iso','publico_alvo','responsavel','setor','email','contato','observacoes','privado','status','criado_por','criado_em','atualizado_em','versao'];
const AUDIT_HEADERS = ['id','entidade','entidade_id','acao','autor','data_iso','antes_json','depois_json'];
// v0.2.1: diagnóstico por etapa, sem revelar endereços ou dados privados.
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
  console.log('R00 — Identidade e acesso à base confirmados.');
  return {ok:true,version:'0.2.1'};
}
function doGet() {
  try {
    auth_();
    try{return HtmlService.createHtmlOutputFromFile('Index').setTitle('Recepção | Agenda do Auditório').addMetaTag('viewport','width=device-width, initial-scale=1');}
    catch(e){console.error(String(e));throw accessError_('R06','Arquivo HTML Index ausente ou inválido.');}
  }catch(e){
    console.error(String(e));
    const messages={R01:'Configuração administrativa incompleta.',R02:'Não foi possível identificar sua conta Google. Entre com a conta autorizada e conceda as permissões solicitadas.',R03:'A configuração de execução não corresponde à conta que está acessando.',R04:'A conta Google utilizada não está autorizada.',R05:'A conta autorizada não conseguiu abrir a base de dados.',R06:'A interface administrativa não pôde ser carregada.'};
    const code=Object.prototype.hasOwnProperty.call(messages,e.accessCode)?e.accessCode:'R99';
    const msg=messages[code]||'Falha inesperada ao carregar o aplicativo.';
    return HtmlService.createHtmlOutput('<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><style>body{font:16px system-ui;background:#f3f6f8;color:#193449;margin:0}main{max-width:520px;margin:8vh auto;padding:28px;background:white;border:1px solid #dce5ea;border-radius:16px}small{color:#647686}h1{font-size:22px}a{color:#176b8b}</style></head><body><main><small>AGENDA DO AUDITÓRIO · RECEPÇÃO</small><h1>Não foi possível abrir a administração</h1><p>'+msg+'</p><p><strong>Código de diagnóstico: '+code+'</strong></p><p>Informe esse código ao responsável pelo sistema. Não compartilhe senhas ou tokens.</p><a href="https://gestaodecustohrdjsn.github.io/agenda_auditorio/" target="_top">Voltar à consulta pública</a><p><small>Versão 0.2.1</small></p></main></body></html>').setTitle('Recepção | Agenda do Auditório').addMetaTag('viewport','width=device-width, initial-scale=1');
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
