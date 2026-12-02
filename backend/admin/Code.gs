// Projeto administrativo SEPARADO do Apps Script público. v0.2.0
const TZ = 'America/Campo_Grande';
const BOOK = 'AGENDAMENTOS', AUDIT = 'HISTORICO';
const BOOK_HEADERS = ['id','solicitacao_id','tema','tipo_id','inicio_iso','fim_iso','publico_alvo','responsavel','setor','email','contato','observacoes','privado','status','criado_por','criado_em','atualizado_em','versao'];
const AUDIT_HEADERS = ['id','entidade','entidade_id','acao','autor','data_iso','antes_json','depois_json'];
function auth_() {
  const p=PropertiesService.getScriptProperties();
  const email=String(Session.getActiveUser().getEmail()||'').trim().toLowerCase();
  const effective=String(Session.getEffectiveUser().getEmail()||'').trim().toLowerCase();
  const allowed=String(p.getProperty('ADMIN_EMAILS')||'').split(/[,;\n]/).map(s=>s.trim().toLowerCase()).filter(Boolean);
  if(!email||email!==effective||!allowed.includes(email)) throw new Error('Acesso não autorizado. Utilize uma conta Google autorizada.');
  const id=p.getProperty('SPREADSHEET_ID');
  if(!id) throw new Error('Base não configurada.');
  return {email,ss:SpreadsheetApp.openById(id)};
}
function doGet() {
  try {auth_();return HtmlService.createHtmlOutputFromFile('Index').setTitle('Secretaria | Agenda do Auditório').addMetaTag('viewport','width=device-width, initial-scale=1');}
  catch(e){return HtmlService.createHtmlOutput('<h2>Acesso não autorizado ou sistema não configurado.</h2><p>Entre com a conta Google autorizada e contate o administrador.</p>').setTitle('Agenda do Auditório');}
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
