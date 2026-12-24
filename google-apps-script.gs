/**
 * Minha Saúde — Sincronização com Google Planilhas
 *
 * Como instalar:
 * 1. Abra a planilha "Minha Saúde — Banco de Dados"
 * 2. Vá em Extensões → Apps Script
 * 3. Apague o código existente, cole todo este arquivo e salve
 * 4. Clique em Implantar → Nova implantação → Tipo: App da Web
 *    - Executar como: Eu
 *    - Quem pode acessar: Qualquer pessoa
 * 5. Copie a URL gerada e cole no botão "Planilha" dentro do app Minha Saúde
 */

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents || '{}');
    var state = payload.state || payload;
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Remédios
    var sMeds = ss.getSheetByName('Remédios') || ss.insertSheet('Remédios');
    sMeds.clearContents();
    var medRows = [['ID', 'Nome', 'Miligramagem', 'Unidade', 'Estoque', 'Dose por vez', 'Horários', 'Dias p/ alerta', 'Observações']];
    (state.meds || []).forEach(function (m) {
      medRows.push([
        m.id || '',
        m.name || '',
        m.mg || '',
        m.unit || '',
        m.stock != null ? m.stock : 0,
        m.dose != null ? m.dose : 1,
        Array.isArray(m.times) ? m.times.join(', ') : '',
        m.alertDays != null ? m.alertDays : 7,
        m.notes || ''
      ]);
    });
    sMeds.getRange(1, 1, medRows.length, medRows[0].length).setValues(medRows);

    // 2. Reposições
    var sRef = ss.getSheetByName('Reposições') || ss.insertSheet('Reposições');
    sRef.clearContents();
    var refRows = [['Data', 'Remédio', 'Miligramagem', 'Quantidade', 'Unidade', 'Observação']];
    (state.refills || []).forEach(function (r) {
      refRows.push([
        r.date || '',
        r.medName || '',
        r.mg || '',
        r.qty != null ? r.qty : 0,
        r.unit || '',
        r.note || ''
      ]);
    });
    sRef.getRange(1, 1, refRows.length, refRows[0].length).setValues(refRows);

    // 3. Receitas (metadados — imagens/PDFs ficam no Drive/Backup local)
    var sRx = ss.getSheetByName('Receitas') || ss.insertSheet('Receitas');
    sRx.clearContents();
    var rxRows = [['ID', 'Título / Médico', 'Data', 'Validade', 'Remédios vinculados', 'Link no Drive', 'Observações']];
    (state.prescriptions || []).forEach(function (rx) {
      rxRows.push([
        rx.id || '',
        rx.title || '',
        rx.date || '',
        rx.expires || '',
        Array.isArray(rx.medIds) ? rx.medIds.join(', ') : '',
        rx.driveUrl || '',
        rx.notes || ''
      ]);
    });
    sRx.getRange(1, 1, rxRows.length, rxRows[0].length).setValues(rxRows);

    // 4. Cirurgias
    var sSurg = ss.getSheetByName('Cirurgias') || ss.insertSheet('Cirurgias');
    sSurg.clearContents();
    var surgRows = [['ID', 'Cirurgia / Procedimento', 'Data', 'Hospital / Clínica', 'Cirurgião / Médico', 'Observações']];
    (state.surgeries || []).forEach(function (s) {
      surgRows.push([
        s.id || '',
        s.name || '',
        s.date || '',
        s.hospital || '',
        s.doctor || '',
        s.notes || ''
      ]);
    });
    sSurg.getRange(1, 1, surgRows.length, surgRows[0].length).setValues(surgRows);

    // 5. Ficha de Emergência
    var sProf = ss.getSheetByName('Ficha de Emergência') || ss.insertSheet('Ficha de Emergência');
    sProf.clearContents();
    var p = state.profile || {};
    var profRows = [
      ['Campo', 'Valor'],
      ['Tipo sanguíneo', p.blood || ''],
      ['Alergias', p.allergies || ''],
      ['Condições / Diagnósticos', p.conditions || ''],
      ['Plano de saúde / Carteirinha', p.plan || ''],
      ['Contato de emergência (nome)', p.contactName || ''],
      ['Telefone de emergência', p.contactPhone || '']
    ];
    sProf.getRange(1, 1, profRows.length, 2).setValues(profRows);

    return jsonResponse({ ok: true, updatedAt: new Date().toISOString() });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doGet() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // Remédios
    var meds = [];
    var sMeds = ss.getSheetByName('Remédios');
    if (sMeds && sMeds.getLastRow() > 1) {
      sMeds.getRange(2, 1, sMeds.getLastRow() - 1, 9).getValues().forEach(function (r) {
        if (!r[1]) return;
        meds.push({
          id: String(r[0] || ('m_' + Math.random().toString(36).slice(2, 8))),
          name: String(r[1]),
          mg: String(r[2] || ''),
          unit: String(r[3] || 'comp.'),
          stock: Number(r[4]) || 0,
          dose: Number(r[5]) || 1,
          times: String(r[6] || '').split(',').map(function (t) { return t.trim(); }).filter(Boolean),
          alertDays: Number(r[7]) || 7,
          notes: String(r[8] || '')
        });
      });
    }

    // Reposições
    var refills = [];
    var sRef = ss.getSheetByName('Reposições');
    if (sRef && sRef.getLastRow() > 1) {
      sRef.getRange(2, 1, sRef.getLastRow() - 1, 6).getValues().forEach(function (r, idx) {
        if (!r[1]) return;
        refills.push({
          id: 'r_' + idx,
          date: r[0] instanceof Date ? r[0].toISOString() : String(r[0] || ''),
          medName: String(r[1]),
          mg: String(r[2] || ''),
          qty: Number(r[3]) || 0,
          unit: String(r[4] || 'comp.'),
          note: String(r[5] || '')
        });
      });
    }

    // Cirurgias
    var surgeries = [];
    var sSurg = ss.getSheetByName('Cirurgias');
    if (sSurg && sSurg.getLastRow() > 1) {
      sSurg.getRange(2, 1, sSurg.getLastRow() - 1, 6).getValues().forEach(function (r) {
        if (!r[1]) return;
        var dt = r[2] instanceof Date ? Utilities.formatDate(r[2], ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd') : String(r[2] || '');
        surgeries.push({
          id: String(r[0] || ('sg_' + Math.random().toString(36).slice(2, 8))),
          name: String(r[1]),
          date: dt,
          hospital: String(r[3] || ''),
          doctor: String(r[4] || ''),
          notes: String(r[5] || '')
        });
      });
    }

    // Ficha de Emergência
    var profile = { blood: '', allergies: '', conditions: '', plan: '', contactName: '', contactPhone: '' };
    var sProf = ss.getSheetByName('Ficha de Emergência');
    if (sProf && sProf.getLastRow() > 1) {
      var map = {};
      sProf.getRange(2, 1, sProf.getLastRow() - 1, 2).getValues().forEach(function (r) {
        map[String(r[0]).trim()] = String(r[1] || '');
      });
      profile.blood = map['Tipo sanguíneo'] || '';
      profile.allergies = map['Alergias'] || '';
      profile.conditions = map['Condições / Diagnósticos'] || '';
      profile.plan = map['Plano de saúde / Carteirinha'] || '';
      profile.contactName = map['Contato de emergência (nome)'] || map['Contato de emergência (nome e telefone)'] || '';
      profile.contactPhone = map['Telefone de emergência'] || '';
    }

    return jsonResponse({ ok: true, meds: meds, refills: refills, surgeries: surgeries, profile: profile });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
