// Minha Saúde v2. Abra pela planilha privada. Execute apenas configurar.
function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('ms2')) return ui.alert('Já configurado. Não crie outra chave.');
  const r = ui.prompt('Cole apenas o código de ativação ms2- do Minha Saúde.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const token = r.getResponseText().trim();
  if (!/^ms2-[a-f0-9]{64}$/.test(token)) return ui.alert('Código inválido.');
  if (ss.getSheetByName('Backups_v2') || ss.getSheetByName('Anexos_v2')) throw Error('Abas existentes. Não apague as cópias.');
  const tabs = ['Backups_v2','Anexos_v2'].map(name => {
    const t = ss.insertSheet(name);
    t.appendRow(['Registro','Data UTC','Partes','Dados criptografados']);
    return t.getSheetId();
  });
  props.setProperty('ms2',JSON.stringify({book:ss.getId(),tabs,token}));
  ui.alert('Configurado. Guarde a chave de recuperação fora da planilha.');
}
function reply_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(){return reply_({service:'minha-saude-v2'});}
function doPost(e){
  const lock=LockService.getScriptLock();
  try{
    const cfg=JSON.parse(PropertiesService.getScriptProperties().getProperty('ms2'));
    const q=JSON.parse(e.postData.contents);
    if(!cfg || !cfg.token || q.token!==cfg.token)return reply_({error:'Acesso negado. Confira a chave e a implantação.'});
    if(!['head','read','write','put','get'].includes(q.action))throw Error();
    lock.waitLock(15000);
    const ss=SpreadsheetApp.openById(cfg.book);
    const files=q.action==='get'||q.action==='put';
    const t=ss.getSheetByName(files?'Anexos_v2':'Backups_v2');
    if(!t||t.getSheetId()!==cfg.tabs[files?1:0])throw Error();
    const last=t.getLastRow();
    if(last<1 || (last>1 && t.getRange(last,1).getValue()!==last))throw Error();
    if(q.action==='head')return reply_({version:2,id:last});
    if(q.action==='read'||q.action==='get'){
      if(!Number.isInteger(q.id)||q.id<2||q.id>last)throw Error();
      const row=t.getRange(q.id,1,1,t.getLastColumn()).getValues()[0];
      if(row[0]!==q.id||!Number.isInteger(row[2])||row[2]<1||row[2]>row.length-3)throw Error();
      return reply_({id:q.id,data:row.slice(3,3+row[2]).map(x=>String(x).slice(1)).join('')});
    }
    if(!files && q.base!==last)return reply_({error:'Conflito entre aparelhos. Envio cancelado.'});
    if(typeof q.data!=='string'||q.data.length<40||q.data.length>3200000||/[^A-Za-z0-9+/=]/.test(q.data))throw Error();
    const parts=q.data.match(/.{1,40000}/g).map(x=>'#'+x);
    const row=[last+1,new Date().toISOString(),parts.length,...parts];
    if(t.getMaxColumns()<row.length)t.insertColumnsAfter(t.getMaxColumns(),row.length-t.getMaxColumns());
    if(last===t.getMaxRows())t.insertRowsAfter(last,100);
    t.getRange(last+1,1,1,row.length).setValues([row]);
    SpreadsheetApp.flush();
    return reply_({id:last+1});
  } catch (erro) { return reply_({error:'Falha no armazenamento. Confira a implantação e as abas v2.'});}
  finally{if(lock.hasLock())lock.releaseLock();}
}
