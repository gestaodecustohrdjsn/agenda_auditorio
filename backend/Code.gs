/**
 * Agenda do Auditório — v0.1.0
 * Script vinculado à planilha privada. API pública exclusivamente de leitura.
 */
const TZ = 'America/Campo_Grande';
function configurarBase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Abra o Apps Script pela planilha.');
  ['AGENDAMENTOS','TIPOS_EVENTOS','CONFIGURACOES'].forEach(n => {
    if (!ss.getSheetByName(n)) throw new Error('Aba ausente: ' + n);
  });
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone(TZ);
  return 'Base vinculada.';
}
function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function base_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Base não configurada');
  return SpreadsheetApp.openById(id);
}
function rows_(ss, name, required) {
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Aba não encontrada');
  const values = sh.getDataRange().getValues();
  const headers = values.shift().map(String);
  if (required.some(h => !headers.includes(h))) throw new Error('Esquema inválido');
  return values.filter(r => r.some(v => v !== '')).map(r => Object.fromEntries(headers.map((h,i)=>[h,r[i]])));
}
function date_(x) {
  if (x instanceof Date && !isNaN(x.valueOf())) return x;
  if (typeof x !== 'string' || !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,3})?)?(?:Z|[+-]\d{2}:\d{2})$/.test(x)) throw new Error('Data inválida');
  const d = new Date(x);
  if (isNaN(d.valueOf())) throw new Error('Data inválida');
  return d;
}
function monthRange_(month) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) throw new Error('Mês inválido');
  const [y,m] = month.split('-').map(Number);
  if (y < 2000 || y > 2100) throw new Error('Ano inválido');
  const next = new Date(Date.UTC(y,m,1)).toISOString().slice(0,10);
  return [Utilities.parseDate(month+'-01',TZ,'yyyy-MM-dd'),Utilities.parseDate(next,TZ,'yyyy-MM-dd')];
}
function doGet(e) {
  try {
    const action = String(e && e.parameter && e.parameter.action || 'health');
    const ss = base_();
    if (action === 'health') return json_({ok:true,version:'0.1.0',timezone:TZ});
    if (action !== 'agenda') return json_({ok:false,error:'Operação indisponível'});
    const month = String(e.parameter.month || '');
    const [from,to] = monthRange_(month);
    const config = Object.fromEntries(rows_(ss,'CONFIGURACOES',['chave','valor']).map(r=>[r.chave,r.valor]));
    const types = Object.fromEntries(rows_(ss,'TIPOS_EVENTOS',['id','nome','cor','ativo']).map(r=>[r.id,r]));
    const events = [];
    rows_(ss,'AGENDAMENTOS',['id','inicio_iso','fim_iso','status','privado','tema','tipo_id']).forEach(r=>{
      const status = String(r.status).toUpperCase().trim();
      if (status === 'CANCELADO') return;
      if (!['CONFIRMADO','BLOQUEADO'].includes(status)) throw new Error('Status inválido');
      const start = date_(r.inicio_iso), end = date_(r.fim_iso);
      if (end <= start) throw new Error('Intervalo inválido');
      if (start >= to || end <= from) return;
      const t = types[r.tipo_id];
      const privateEvent = String(r.privado).toUpperCase() !== 'NAO';
      const blocked = status === 'BLOQUEADO' || r.tipo_id === 'bloqueio';
      const show = !privateEvent && String(config.tema_publico).toUpperCase() === 'SIM';
      events.push({inicio:start.toISOString(),fim:end.toISOString(),
        tipo:blocked?'Indisponível':privateEvent?'Ocupado':String(t && t.nome || 'Evento'),
        tema:show && !blocked?String(r.tema).slice(0,160):'',
        cor:blocked?'#b91c1c':!privateEvent && t && /^#[0-9a-f]{6}$/i.test(t.cor)?t.cor:'#64748b',
        bloqueado:blocked});
    });
    events.sort((a,b)=>a.inicio.localeCompare(b.inicio));
    return json_({ok:true,month,timezone:TZ,updatedAt:new Date().toISOString(),events});
  } catch(err) {
    console.error(String(err));
    return json_({ok:false,error:'Não foi possível consultar a agenda.'});
  }
}
// Nenhum doPost: a implantação pública não aceita gravações.
