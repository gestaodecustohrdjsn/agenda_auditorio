// Projeto administrativo SEPARADO do Apps Script público. v0.4.0
const TZ = 'America/Campo_Grande';
const BOOK = 'AGENDAMENTOS', AUDIT = 'HISTORICO';
const BOOK_HEADERS = ['id','solicitacao_id','tema','tipo_id','inicio_iso','fim_iso','publico_alvo','responsavel','setor','email','contato','observacoes','privado','status','criado_por','criado_em','atualizado_em','versao'];
const AUDIT_HEADERS = ['id','entidade','entidade_id','acao','autor','data_iso','antes_json','depois_json'];
// v0.4.0: diagnóstico por etapa, sem revelar endereços ou dados privados.
const AUTH_PREFIX='AUD_USER_', AUTH_TTL=14400;
let authContext_=null;
function props_(){return PropertiesService.getScriptProperties();}
function randomToken_(){return [Utilities.getUuid(),Utilities.getUuid(),Utilities.getUuid()].join('').replace(/-/g,'');}
function pepper_(){const p=props_().getProperty('AUD_PEPPER');if(!p||p.length<64)throw Error('Acesso ainda não inicializado.');return p;}
function mac_(s){return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(String(s),pepper_())).replace(/=+$/,'');}
function equal_(a,b){a=String(a||'');b=String(b||'');let n=a.length^b.length;for(let i=0;i<Math.max(a.length,b.length);i++)n|=(a.charCodeAt(i)||0)^(b.charCodeAt(i)||0);return n===0;}
function username_(v){const s=String(v||'').trim().toLowerCase();if(!/^[a-z0-9][a-z0-9._-]{2,39}$/.test(s))throw Error('Usuário deve ter 3 a 40 caracteres: letras, números, ponto, hífen ou sublinhado.');return s;}
function verifier_(v){if(typeof v!=='string'||!/^[a-f0-9]{64}$/.test(v))throw Error('Credencial inválida.');return v;}
function ownerBase_(){const id=props_().getProperty('SPREADSHEET_ID');if(!id)throw Error('Base não configurada.');return SpreadsheetApp.openById(id);}
function account_(u){const v=props_().getProperty(AUTH_PREFIX+u);return v?JSON.parse(v):null;}
function accounts_(){return Object.entries(props_().getProperties()).filter(([k])=>k.startsWith(AUTH_PREFIX)).map(([k,v])=>JSON.parse(v));}
function safeAccount_(r){return {usuario:r.usuario,nome:r.nome,perfil:r.perfil,ativo:r.ativo,versao:r.versao};}
function credential_(u,v){return mac_('credential:'+u+':'+verifier_(v));}
function locked_(fn){const lock=LockService.getScriptLock();lock.waitLock(20000);try{return fn();}finally{lock.releaseLock();}}
function sessionKey_(token){if(typeof token!=='string'||!/^[a-f0-9]{96}$/.test(token))throw Error('Sessão inválida. Entre novamente.');return 'session:'+mac_('session:'+token);}
function session_(token){const raw=CacheService.getScriptCache().get(sessionKey_(token));if(!raw)throw Error('Sessão expirada. Entre novamente.');const s=JSON.parse(raw),r=account_(s.usuario);if(!r||!r.ativo||r.versao!==s.versao||s.expira<Date.now())throw Error('Sessão expirada. Entre novamente.');return {email:r.usuario,usuario:r.usuario,nome:r.nome,perfil:r.perfil,ss:ownerBase_()};}
function auth_(){if(!authContext_)throw Error('Acesso não autorizado.');return authContext_;}
function startSession_(r){const token=randomToken_();CacheService.getScriptCache().put(sessionKey_(token),JSON.stringify({usuario:r.usuario,versao:r.versao,expira:Date.now()+AUTH_TTL*1000}),AUTH_TTL);return {ok:true,token,user:safeAccount_(r)};}
function bumpLimit_(key,max,seconds){const cache=CacheService.getScriptCache(),n=Number(cache.get(key)||0);if(n>=max)throw Error('Muitas tentativas. Tente novamente mais tarde.');cache.put(key,String(n+1),seconds);}
function loginInfo(usuario){const u=username_(usuario);return {salt:mac_('salt:'+u),iterations:600000,setup:accounts_().length===0&&!!props_().getProperty('AUD_SETUP')};}
function loginUser(input){return locked_(()=>{const u=username_(input.usuario),v=verifier_(input.verifier);bumpLimit_('login:global',80,600);bumpLimit_('login:'+mac_(u),8,600);const r=account_(u),expected=r?.credential||mac_('dummy:'+u);if(!equal_(credential_(u,v),expected)||!r?.ativo)throw Error('Usuário ou senha inválidos.');CacheService.getScriptCache().remove('login:'+mac_(u));return startSession_(r);});}
function logoutUser(token){try{CacheService.getScriptCache().remove(sessionKey_(token));}catch(e){}return {ok:true};}
// Execute SOMENTE no editor. Funções com sufixo _ não são RPC públicas.
function prepararPrimeiroAcesso_(){return locked_(()=>{const p=props_();if(accounts_().length)throw Error('Já existe conta cadastrada. Não sobrescreva.');if(!p.getProperty('AUD_PEPPER'))p.setProperty('AUD_PEPPER',randomToken_());const token=randomToken_();p.setProperty('AUD_SETUP',JSON.stringify({hash:mac_('setup:'+token),expira:Date.now()+30*60000}));console.log('Código de primeiro acesso (30 min, privado): '+token);return 'Código gerado. Use apenas no formulário de primeiro acesso.';});}
function createFirstAdmin(input){return locked_(()=>{if(accounts_().length)throw Error('Primeiro acesso já concluído.');bumpLimit_('setup:global',10,600);const raw=props_().getProperty('AUD_SETUP'),s=raw?JSON.parse(raw):null;if(!s||s.expira<Date.now()||!equal_(s.hash,mac_('setup:'+String(input.codigo||''))))throw Error('Código de primeiro acesso inválido ou expirado.');
const u=username_(input.usuario),r={usuario:u,nome:txt_(input.nome,100,true),perfil:'ADMIN',ativo:true,versao:1,credential:credential_(u,input.verifier)};
props_().setProperty(AUTH_PREFIX+u,JSON.stringify(r));props_().deleteProperty('AUD_SETUP');return startSession_(r);});}
function verificarConfiguracao_(){const ss=ownerBase_();table_(ss,BOOK,BOOK_HEADERS);table_(ss,AUDIT,AUDIT_HEADERS);table_(ss,'SOLICITACOES',REQUEST_HEADERS);table_(ss,'EMAILS',EMAIL_HEADERS);if(typeof Sheets==='undefined')throw Error('Serviço Sheets ausente.');if(!renderAdmin_().getContent().includes('Gestão de agendamentos'))throw Error('Interface incompleta.');console.log('R00 — Base e interface confirmadas (v0.4.0).');return 'OK';}
function doGet(e){return e?.parameter?.view==='solicitar'?renderRequest_():renderAdmin_();}
function adminRpc(token,method,args){const ctx=session_(token);const methods={listAgenda:listAgenda_,checkBookingConflict:checkBookingConflict_,saveBooking:saveBooking_,cancelBooking:cancelBooking_,getManagement:getManagement_,saveGeneralSettings:saveGeneralSettings_,saveEventType:saveEventType_,saveEmailTemplate:saveEmailTemplate_,historyPage:historyPage_,saveUser:saveUser_,changePassword:changePassword_,listRequests:listRequests_,decideRequest:decideRequest_};if(!Object.prototype.hasOwnProperty.call(methods,method)||!Array.isArray(args)||args.length>1)throw Error('Operação inválida.');authContext_=ctx;try{return methods[method](...args);}finally{authContext_=null;}}
function saveUser_(input){return managementWrite_((ctx,audit)=>{const u=username_(input.usuario),old=account_(u);if(input.create===true&&old||input.create!==true&&!old)throw Error('Usuário já existe ou não foi localizado.');if(old&&Number(input.version)!==old.versao)throw Error('Usuário alterado. Atualize a tela.');
const perfil=input.perfil;if(!['ADMIN','COMUM'].includes(perfil)||typeof input.ativo!=='boolean')throw Error('Perfil inválido.');if(u===ctx.usuario&&(perfil!=='ADMIN'||!input.ativo))throw Error('Não desative nem remova seu próprio perfil administrador.');if(!old&&!input.verifier)throw Error('Defina a senha inicial.');if(!old&&accounts_().length>=100)throw Error('Limite de 100 contas.');
const r={usuario:u,nome:txt_(input.nome,100,true),perfil,ativo:input.ativo,versao:(old?.versao||0)+1,credential:input.verifier?credential_(u,input.verifier):old.credential};
props_().setProperty(AUTH_PREFIX+u,JSON.stringify(r));try{Sheets.Spreadsheets.batchUpdate({requests:[auditRequest_(ctx,audit,'USUARIO',u,old?'EDITAR':'CRIAR',old?safeAccount_(old):null,safeAccount_(r))]},ctx.ss.getId());}catch(e){if(old)props_().setProperty(AUTH_PREFIX+u,JSON.stringify(old));else props_().deleteProperty(AUTH_PREFIX+u);throw e;}return {ok:true,relogin:u===ctx.usuario};});}
function changePassword_(input){const ctx=auth_();return locked_(()=>{bumpLimit_('pw:'+mac_(ctx.usuario),5,600);const r=account_(ctx.usuario);if(!r||!r.ativo||!equal_(r.credential,credential_(r.usuario,input.current)))throw Error('Senha atual incorreta.');r.credential=credential_(r.usuario,input.next);r.versao++;props_().setProperty(AUTH_PREFIX+r.usuario,JSON.stringify(r));return {ok:true,relogin:true};});}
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
  return {email:ctx.usuario,nome:ctx.nome,perfil:ctx.perfil,canManage:isManager_(ctx),grade:Number(config_(ctx.ss).grade_min||30),month,types:types_(ctx.ss),events,updatedAt:new Date().toISOString()};
}
function listAgenda_ (month){return snapshot_(auth_(),month);}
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
function checkBookingConflict_ (input) {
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
function saveBooking_ (input){return mutate_(input,false);}
function cancelBooking_ (input){return mutate_(input,true);}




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
function isManager_(ctx){return ctx.perfil==='ADMIN';}
function requireManager_(){const ctx=auth_();if(!isManager_(ctx))throw Error('Somente administradores podem alterar configurações.');return ctx;}
function settingsData_(ss){const c=config_(ss),templates={};Object.keys(DEFAULT_TEMPLATES).forEach(k=>{const d=DEFAULT_TEMPLATES[k];let value=d;if(c['email_template_'+k]){try{const parsed=JSON.parse(String(c['email_template_'+k]));if(typeof parsed.assunto==='string'&&typeof parsed.corpo==='string')value=parsed;}catch(e){throw Error('Modelo de e-mail inválido na base: '+k);}}templates[k]={nome:d.nome,assunto:value.assunto,corpo:value.corpo};});
return {general:{intervalo_min:Number(c.intervalo_min||0),grade_min:Number(c.grade_min||30),tema_publico:String(c.tema_publico||'NAO')==='SIM',dominio_institucional:String(c.dominio_institucional||''),solicitacoes_habilitadas:String(c.solicitacoes_habilitadas||'NAO')==='SIM'},templates,types:types_(ss)};}
function getManagement_ (){const ctx=requireManager_(),data=settingsData_(ctx.ss);return {...data,variables:TEMPLATE_VARS,users:accounts_().map(safeAccount_)};}
function auditRequest_(ctx,audit,entity,id,action,before,after){return append_(audit,{id:Utilities.getUuid(),entidade:entity,entidade_id:id,acao:action,autor:ctx.email,data_iso:new Date().toISOString(),antes_json:before==null?'':JSON.stringify(before),depois_json:JSON.stringify(after)});}
function upsert_(table,old,record){return old?{updateCells:{start:{sheetId:table.sh.getSheetId(),rowIndex:old.index,columnIndex:0},rows:[row_(table.headers,record)],fields:'userEnteredValue'}}:append_(table,record);}
function configChange_(table,key,value,desc){const old=table.rows.find(r=>r.data.chave===key);return upsert_(table,old,{chave:key,valor:String(value),descricao:old?String(old.data.descricao||desc):desc});}
function managementWrite_(fn){const ctx=requireManager_(),lock=LockService.getScriptLock();lock.waitLock(20000);try{const audit=table_(ctx.ss,AUDIT,AUDIT_HEADERS);return fn(ctx,audit);}finally{lock.releaseLock();}}
function sameRecord_(a,b){return !!a&&!!b&&Object.keys(b).every(k=>a[k]===b[k])&&Object.keys(a).length===Object.keys(b).length;}
function saveGeneralSettings_ (input){return managementWrite_((ctx,audit)=>{
  if(!input||typeof input!=='object')throw Error('Dados inválidos.');
  const before=settingsData_(ctx.ss).general;
  if(!sameRecord_(input.expected,before))throw Error('Configurações alteradas. Atualize a tela.');
  const interval=Number(input.intervalo_min),grade=Number(input.grade_min),domain=txt_(input.dominio_institucional,253).toLowerCase();
  if(!Number.isInteger(interval)||interval<0||interval>1440||![15,30,60].includes(grade)||typeof input.tema_publico!=='boolean')throw Error('Parâmetros inválidos.');
  if(domain&&!/^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}$/.test(domain))throw Error('Informe apenas o domínio, sem @ ou https.');
  if(typeof input.solicitacoes_habilitadas!=='boolean'||input.solicitacoes_habilitadas&&!domain)throw Error('Configure o domínio institucional antes de habilitar solicitações.');
  const after={intervalo_min:interval,grade_min:grade,tema_publico:input.tema_publico,dominio_institucional:domain,solicitacoes_habilitadas:input.solicitacoes_habilitadas};
  const table=table_(ctx.ss,'CONFIGURACOES',CONFIG_HEADERS);
  const desc={intervalo_min:'Intervalo entre reservas em minutos',grade_min:'Escala inicial da agenda',tema_publico:'Exibir tema dos eventos não reservados',dominio_institucional:'Domínio institucional para solicitações',solicitacoes_habilitadas:'Habilitar solicitações verificadas'};
  const req=Object.keys(after).filter(k=>before[k]!==after[k]).map(k=>configChange_(table,k,typeof after[k]==='boolean'?(after[k]?'SIM':'NAO'):after[k],desc[k]));
  if(req.length){req.push(auditRequest_(ctx,audit,'CONFIGURACAO','geral','EDITAR',before,after));Sheets.Spreadsheets.batchUpdate({requests:req},ctx.ss.getId());}
  return {ok:true};
});}
function saveEventType_ (input){return managementWrite_((ctx,audit)=>{
  const t=table_(ctx.ss,'TIPOS_EVENTOS',TYPE_HEADERS),id=txt_(input.id,100),old=id?t.rows.find(r=>String(r.data.id)===id):null;
  if(id&&!old)throw Error('Categoria não encontrada.');
  const before=old?types_(ctx.ss).find(x=>x.id===id):null;
  if(before&&!sameRecord_(input.expected,before))throw Error('Categoria alterada. Atualize a tela.');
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
function saveEmailTemplate_ (input){return managementWrite_((ctx,audit)=>{
  const key=txt_(input.key,40,true);if(!Object.prototype.hasOwnProperty.call(DEFAULT_TEMPLATES,key))throw Error('Modelo inválido.');
  const before=settingsData_(ctx.ss).templates[key];if(!sameRecord_(input.expected,before))throw Error('Modelo alterado. Atualize a tela.');
  const def=DEFAULT_TEMPLATES[key],assunto=input.reset===true?def.assunto:txt_(input.assunto,180,true),corpo=input.reset===true?def.corpo:txt_(input.corpo,6000,true);validateTemplate_(assunto,corpo);
  const after={nome:def.nome,assunto,corpo},table=table_(ctx.ss,'CONFIGURACOES',CONFIG_HEADERS);
  Sheets.Spreadsheets.batchUpdate({requests:[configChange_(table,'email_template_'+key,JSON.stringify(after),'Modelo de e-mail: '+def.nome),auditRequest_(ctx,audit,'MODELO_EMAIL',key,input.reset?'RESTAURAR':'EDITAR',before,after)]},ctx.ss.getId());return {ok:true};
});}
function auditValue_(r){return Object.fromEntries(Object.entries(r).map(([k,v])=>[k,v instanceof Date?v.toISOString():v]));}
function historyPage_ (input){
  const ctx=auth_();input=input||{};
  const mode=input.mode==='audit'?'audit':'bookings',q=txt_(input.q,150).toLowerCase(),month=txt_(input.month,7),status=txt_(input.status,30);
  if(month&&!/^(20\d{2}|2100)-(0[1-9]|1[0-2])$/.test(month))throw Error('Mês inválido.');
  const offset=Math.max(0,Math.floor(Number(input.offset)||0)),size=40;
  let rows;
  if(mode==='bookings'){rows=table_(ctx.ss,BOOK,BOOK_HEADERS).rows.map(r=>clean_(r.data)).filter(r=>(!month||Utilities.formatDate(new Date(r.inicio_iso),TZ,'yyyy-MM')===month)&&(!status||r.status===status)&&(!q||[r.tema,r.responsavel,r.id,r.tipo_id].some(v=>String(v).toLowerCase().includes(q)))).sort((a,b)=>b.inicio_iso.localeCompare(a.inicio_iso));}
  else{rows=table_(ctx.ss,AUDIT,AUDIT_HEADERS).rows.map(r=>auditValue_(r.data)).filter(r=>(isManager_(ctx)||['AGENDAMENTO','SOLICITACAO'].includes(r.entidade))&&(!month||Utilities.formatDate(new Date(r.data_iso),TZ,'yyyy-MM')===month)&&(!status||r.acao===status)&&(!q||[r.entidade,r.entidade_id,r.acao,r.autor,r.antes_json,r.depois_json].some(v=>String(v).toLowerCase().includes(q)))).sort((a,b)=>String(b.data_iso).localeCompare(String(a.data_iso)));}
  return {mode,total:rows.length,offset,items:rows.slice(offset,offset+size),types:types_(ctx.ss)};
}



const REQUEST_HEADERS=['id','tema','tipo_id','inicio_iso','fim_iso','publico_alvo','nome','setor','email','observacoes','status','email_verificado_em','token_hash','token_expira_em','motivo','criado_em','atualizado_em','versao'];
const EMAIL_HEADERS=['id','entidade_id','destinatario','tipo','status','tentativas','ultimo_erro','criado_em','enviado_em'];
const ALT_HEADERS=['id','solicitacao_id','inicio_iso','fim_iso','status','expira_em','criado_em'];
function requestConfig_(ss){const c=config_(ss),domain=String(c.dominio_institucional||'').trim().toLowerCase();if(String(c.solicitacoes_habilitadas)!=='SIM'||!domain)throw Error('Solicitações on-line ainda não estão disponíveis.');return domain;}
function requestFormInfo(){const ss=ownerBase_(),c=config_(ss);return {enabled:String(c.solicitacoes_habilitadas)==='SIM'&&!!String(c.dominio_institucional||'').trim(),domain:String(c.dominio_institucional||''),types:types_(ss).filter(t=>t.ativo&&t.id!=='bloqueio').map(t=>({id:t.id,nome:t.nome}))};}
function requestFields_(ss,input){const domain=requestConfig_(ss),email=txt_(input.email,150,true).toLowerCase();if(!/^[^\s@,;<>]+@[a-z0-9.-]+\.[a-z]{2,63}$/.test(email)||email.split('@')[1]!==domain)throw Error('Informe um e-mail do domínio institucional autorizado.');
const t=types_(ss).find(t=>t.id===input.tipo_id&&t.ativo&&t.id!=='bloqueio');if(!t)throw Error('Tipo de evento inválido.');const v=bookingInterval_(input);
if(v.a<=Date.now())throw Error('Informe um horário futuro.');
return {tema:txt_(input.tema,160,true),tipo_id:t.id,inicio_iso:v.start,fim_iso:v.end,publico_alvo:txt_(input.publico_alvo,200),nome:txt_(input.nome,120,true),setor:'',email,observacoes:txt_(input.observacoes,1000)};}
function verificationBudget_(email){const p=props_(),day=Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd'),raw=p.getProperty('AUD_VERIFY_BUDGET'),r=raw?JSON.parse(raw):{};const count=r.day===day?Number(r.count)||0:0;if(count>=25||MailApp.getRemainingDailyQuota()<3)throw Error('Limite de envio atingido. Procure a Recepção.');
bumpLimit_('verify:'+mac_(email),3,3600);p.setProperty('AUD_VERIFY_BUDGET',JSON.stringify({day,count:count+1}));}
function startRequestVerification(input){const ss=ownerBase_(),record=requestFields_(ss,input);const ticket=randomToken_(),code=randomToken_().slice(0,12).toUpperCase(),key='verifyticket:'+mac_(ticket);
locked_(()=>{verificationBudget_(record.email);CacheService.getScriptCache().put(key,JSON.stringify({record,hash:mac_('verifycode:'+ticket+':'+code),attempts:0,expires:Date.now()+900000}),900);});
try{MailApp.sendEmail({to:record.email,subject:'Código de verificação — Agenda do Auditório',body:'Seu código de verificação é: '+code+'\n\nVálido por 15 minutos. Se não solicitou, ignore esta mensagem.',name:'Agenda do Auditório'});}catch(e){CacheService.getScriptCache().remove(key);throw Error('Não foi possível enviar o código. Procure a Recepção.');}
return {ok:true,ticket};}
function requestClean_(r){const out=auditValue_(r);out.inicio_iso=iso_(r.inicio_iso);out.fim_iso=iso_(r.fim_iso);out.versao=Number(r.versao);if(!Number.isInteger(out.versao)||out.versao<1)throw Error('Versão de solicitação inválida.');delete out.token_hash;delete out.token_expira_em;return out;}
function emailRecord_(r,type){return {id:Utilities.getUuid(),entidade_id:r.id,destinatario:r.email,tipo:type,status:'PENDENTE',tentativas:0,ultimo_erro:'',criado_em:new Date().toISOString(),enviado_em:''};}
function formatWhen_(v){return Utilities.formatDate(new Date(v),TZ,'dd/MM/yyyy HH:mm');}
function templateMessage_(ss,r,type,alternatives,bookingId){const t=settingsData_(ss).templates[type];if(!t)throw Error('Modelo indisponível.');const vals={nome:r.nome,tema:r.tema,tipo:types_(ss).find(x=>x.id===r.tipo_id)?.nome||r.tipo_id,inicio:formatWhen_(r.inicio_iso),fim:formatWhen_(r.fim_iso),protocolo:bookingId||r.id,motivo:r.motivo||'',alternativas:(alternatives||[]).map(a=>formatWhen_(a.inicio_iso)+' até '+formatWhen_(a.fim_iso)).join('\n'),link:'Entre em contato com a Recepção informando o protocolo.'};const render=s=>s.replace(/\{\{([a-z_]+)\}\}/g,(m,k)=>String(vals[k]??''));return {subject:render(t.assunto).replace(/[\r\n]/g,' ').slice(0,250),body:render(t.corpo)};}
function deliverNotice_(ss,log,message){let success=false,reason='';try{if(MailApp.getRemainingDailyQuota()<1)throw Error('quota');MailApp.sendEmail({to:log.destinatario,subject:message.subject,body:message.body,name:'Agenda do Auditório'});success=true;}catch(e){reason='Não foi possível enviar; confira cota e permissões de e-mail.';}
try{locked_(()=>{const t=table_(ss,'EMAILS',EMAIL_HEADERS),old=t.rows.find(x=>x.data.id===log.id);if(!old)throw Error('Registro ausente.');const record={...old.data,status:success?'ENVIADO':'FALHA',tentativas:1,ultimo_erro:reason,enviado_em:success?new Date().toISOString():''};Sheets.Spreadsheets.batchUpdate({requests:[upsert_(t,old,record)]},ss.getId());});}catch(e){return {sent:success,logged:false};}
return {sent:success,logged:true};}
function confirmRequestVerification(input){const ticket=String(input.ticket||''),code=String(input.code||'').trim().toUpperCase();if(!/^[a-f0-9]{96}$/.test(ticket)||! /^[A-F0-9]{12}$/.test(code))throw Error('Código inválido.');
const result=locked_(()=>{const cache=CacheService.getScriptCache(),key='verifyticket:'+mac_(ticket),raw=cache.get(key);if(!raw)throw Error('Verificação expirada. Solicite outro código.');const v=JSON.parse(raw);if(v.expires<Date.now()||v.attempts>=5){cache.remove(key);throw Error('Verificação expirada. Solicite outro código.');}
if(!equal_(v.hash,mac_('verifycode:'+ticket+':'+code))){v.attempts++;cache.put(key,JSON.stringify(v),Math.max(1,Math.floor((v.expires-Date.now())/1000)));throw Error('Código incorreto.');}
const ss=ownerBase_(),domain=requestConfig_(ss);if(v.record.email.split('@')[1]!==domain||Date.parse(v.record.inicio_iso)<=Date.now()||!types_(ss).some(t=>t.id===v.record.tipo_id&&t.ativo&&t.id!=='bloqueio'))throw Error('Dados não estão mais disponíveis. Refaça a solicitação.');
const now=new Date().toISOString(),r={...v.record,id:'SOL-'+Utilities.getUuid().toUpperCase(),status:'PENDENTE',email_verificado_em:now,token_hash:'',token_expira_em:'',motivo:'',criado_em:now,atualizado_em:now,versao:1};
const requests=table_(ss,'SOLICITACOES',REQUEST_HEADERS),audit=table_(ss,AUDIT,AUDIT_HEADERS),mail=table_(ss,'EMAILS',EMAIL_HEADERS);
const duplicate=requests.rows.find(x=>x.data.email===r.email&&x.data.tema===r.tema&&x.data.inicio_iso===r.inicio_iso&&x.data.fim_iso===r.fim_iso&&['PENDENTE','AGUARDANDO_RETORNO','APROVADA'].includes(x.data.status));if(duplicate){cache.remove(key);return {duplicate:true,id:duplicate.data.id};}
const log=emailRecord_(r,'recebimento'),msg=templateMessage_(ss,r,'recebimento');
Sheets.Spreadsheets.batchUpdate({requests:[append_(requests,r),append_(audit,auditRequestPublic_(audit,r)),append_(mail,log)]},ss.getId());cache.remove(key);return {ss,r,log,msg};});
if(result.duplicate)return {ok:true,id:result.id,duplicate:true};const mail=deliverNotice_(result.ss,result.log,result.msg);return {ok:true,id:result.r.id,emailSent:mail.sent};}
function auditRequestPublic_(audit,r){return {id:Utilities.getUuid(),entidade:'SOLICITACAO',entidade_id:r.id,acao:'CRIAR',autor:'e-mail verificado',data_iso:new Date().toISOString(),antes_json:'',depois_json:JSON.stringify(requestClean_(r))};}
function listRequests_(input){const ctx=auth_(),q=txt_(input?.q,150).toLowerCase(),status=txt_(input?.status,40),offset=Math.max(0,Math.floor(Number(input?.offset)||0)),all=table_(ctx.ss,'SOLICITACOES',REQUEST_HEADERS).rows.map(x=>requestClean_(x.data));
const rows=all.filter(r=>(!status||r.status===status)&&(!q||[r.tema,r.nome,r.id].some(v=>String(v).toLowerCase().includes(q)))).sort((a,b)=>String(b.criado_em).localeCompare(String(a.criado_em)));
const mail=table_(ctx.ss,'EMAILS',EMAIL_HEADERS).rows.map(x=>auditValue_(x.data));const alternatives=table_(ctx.ss,'ALTERNATIVAS',ALT_HEADERS).rows.map(x=>auditValue_(x.data));
return {pending:all.filter(r=>r.status==='PENDENTE').length,total:rows.length,offset,items:rows.slice(offset,offset+30).map(r=>({...r,emails:mail.filter(x=>x.entidade_id===r.id).slice(-5),alternativas:alternatives.filter(x=>x.solicitacao_id===r.id&&x.status==='PROPOSTA').slice(-3)})),types:types_(ctx.ss)};}
function decideRequest_(input){const ctx=auth_(),result=locked_(()=>{
const req=table_(ctx.ss,'SOLICITACOES',REQUEST_HEADERS),old=req.rows.find(x=>String(x.data.id)===String(input.id));if(!old)throw Error('Solicitação não encontrada.');
const before=requestClean_(old.data);if(!['PENDENTE','AGUARDANDO_RETORNO'].includes(before.status)||Number(input.version)!==before.versao||!before.email_verificado_em)throw Error('Solicitação já analisada ou alterada. Atualize a lista.');
const action=input.action;if(!['approve','reject','alternatives'].includes(action))throw Error('Ação inválida.');
const now=new Date().toISOString(),r={...auditValue_(old.data),atualizado_em:now,versao:before.versao+1,motivo:txt_(input.motivo,1000,action==='reject')},book=table_(ctx.ss,BOOK,BOOK_HEADERS),audit=table_(ctx.ss,AUDIT,AUDIT_HEADERS),mail=table_(ctx.ss,'EMAILS',EMAIL_HEADERS),alts=table_(ctx.ss,'ALTERNATIVAS',ALT_HEADERS);
const occupied=book.rows.map(x=>clean_(x.data)),buffer=bufferMs_(ctx.ss),changes=[],alternatives=[];let bookingId='',type='';
if(action==='approve'){if(!types_(ctx.ss).some(t=>t.id===r.tipo_id&&t.ativo&&t.id!=='bloqueio'))throw Error('Categoria não está ativa.');const v=bookingInterval_(input);if(v.a<=Date.now())throw Error('Informe um horário futuro.');if((v.start!==iso_(r.inicio_iso)||v.end!==iso_(r.fim_iso))&&input.confirmedChange!==true)throw Error('Confirme que o solicitante aceitou o horário diferente.');
const conflicts=conflicts_(occupied,v.a,v.b,'',buffer);if(conflicts.length)return {ok:false,code:'CONFLICT',conflicts};if(occupied.some(x=>x.solicitacao_id===r.id&&x.status!=='CANCELADO'))throw Error('Já existe uma reserva vinculada.');
bookingId='AUD-'+Utilities.formatDate(new Date(),TZ,'yyyy')+'-'+Utilities.getUuid().toUpperCase();r.inicio_iso=v.start;r.fim_iso=v.end;r.status='APROVADA';type='aprovacao';
const booking={id:bookingId,solicitacao_id:r.id,tema:r.tema,tipo_id:r.tipo_id,inicio_iso:v.start,fim_iso:v.end,publico_alvo:r.publico_alvo,responsavel:r.nome,setor:'',email:r.email,contato:'',observacoes:r.observacoes,privado:input.privado===false?'NAO':'SIM',status:'CONFIRMADO',criado_por:ctx.usuario,criado_em:now,atualizado_em:now,versao:1};
changes.push(append_(book,booking),auditRequest_(ctx,audit,'AGENDAMENTO',bookingId,'CRIAR',null,booking));}
else if(action==='reject'){r.status='RECUSADA';type='recusa';}
else{if(!Array.isArray(input.alternativas)||!input.alternativas.length||input.alternativas.length>3)throw Error('Informe de uma a três alternativas.');const seen=new Set();for(const item of input.alternativas){const v=bookingInterval_(item);if(v.a<=Date.now()||seen.has(v.start+'|'+v.end))throw Error('Alternativa inválida ou duplicada.');seen.add(v.start+'|'+v.end);const conflicts=conflicts_(occupied,v.a,v.b,'',buffer);if(conflicts.length)return {ok:false,code:'CONFLICT',conflicts};alternatives.push({id:Utilities.getUuid(),solicitacao_id:r.id,inicio_iso:v.start,fim_iso:v.end,status:'PROPOSTA',expira_em:'',criado_em:now});}
r.status='AGUARDANDO_RETORNO';type='alternativas';}
for(const x of alts.rows.filter(x=>x.data.solicitacao_id===r.id&&x.data.status==='PROPOSTA'))changes.push(upsert_(alts,x,{...x.data,status:'ENCERRADA'}));
for(const alt of alternatives)changes.push(append_(alts,alt));
const log=emailRecord_(r,type),msg=templateMessage_(ctx.ss,r,type,alternatives,bookingId);
changes.push(upsert_(req,old,r),auditRequest_(ctx,audit,'SOLICITACAO',r.id,'EDITAR',before,requestClean_(r)),append_(mail,log));Sheets.Spreadsheets.batchUpdate({requests:changes},ctx.ss.getId());return {ok:true,ss:ctx.ss,log,msg,bookingId};});
if(!result.ok)return result;const sent=deliverNotice_(result.ss,result.log,result.msg);return {ok:true,bookingId:result.bookingId,emailSent:sent.sent,emailLogged:sent.logged};}
