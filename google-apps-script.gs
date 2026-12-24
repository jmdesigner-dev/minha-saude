// Na planilha privada, execute configurar uma vez antes da implantação.
function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty('token')) return ui.alert('Já configurado.');
  const r = ui.prompt('Cole o código de ativação exibido no app (não a chave).');
  const token = r.getResponseText().trim();
  if (!/^ms1-[a-f0-9]{64}$/.test(token)) return ui.alert('Código inválido.');
  if (ss.getSheetByName('Backups_v1')) throw Error('Aba já existente');
  const sheet = ss.insertSheet('Backups_v1');
  sheet.appendRow(['Versão', 'Data UTC', 'Conteúdo criptografado']);
  p.setProperties({token, book:ss.getId(), tab:String(sheet.getSheetId())});
  ui.alert('Configurado. Guarde a chave do app em local seguro.');
}
function reply_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return reply_({service:'minha-saude-v1'}); }
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const p = PropertiesService.getScriptProperties();
    const req = JSON.parse(e.postData.contents);
    if (!req.token || req.token !== p.getProperty('token')) return reply_({error:'Acesso negado'});
    lock.waitLock(10000);
    const sheet = SpreadsheetApp.openById(p.getProperty('book')).getSheetByName('Backups_v1');
    if (!sheet || String(sheet.getSheetId()) !== p.getProperty('tab')) throw Error();
    const last = sheet.getLastRow();
    if (req.action === 'list') {
      return reply_({versions:last > 1 ? sheet.getRange(Math.max(2,last-49),1,Math.min(50,last-1),2).getValues().reverse() : []});
    }
    if (req.action === 'read' && Number.isInteger(req.id) && req.id >= 2 && req.id <= last) {
      const row = sheet.getRange(req.id,1,1,sheet.getLastColumn()).getValues()[0];
      if (row[0] !== req.id) throw Error();
      return reply_({data:row.slice(2).map(x=>String(x).slice(1)).join('')});
    }
    if (req.action === 'write' && typeof req.data === 'string' && req.data.length <= 4000000 &&
        /^[A-Za-z0-9+/]{16}\.[A-Za-z0-9+/]+=*$/.test(req.data)) {
      const chunks = req.data.match(/.{1,40000}/g).map(x=>'#'+x);
      if (sheet.getMaxColumns() < chunks.length+2) sheet.insertColumnsAfter(sheet.getMaxColumns(),chunks.length+2-sheet.getMaxColumns());
      sheet.appendRow([last+1,new Date().toISOString(),...chunks]);
      SpreadsheetApp.flush();
      return reply_({id:last+1});
    }
    throw Error();
  } catch (_) { return reply_({error:'Falha no armazenamento'}); }
  finally { if (lock.hasLock()) lock.releaseLock(); }
}
