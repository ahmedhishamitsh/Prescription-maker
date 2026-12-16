// Set SPREADSHEET_ID and ACCESS_TOKEN in Apps Script project properties.
function doPost(e) {
  const props = PropertiesService.getScriptProperties();
  const response = ok => ContentService.createTextOutput(JSON.stringify({ok:ok})).setMimeType(ContentService.MimeType.JSON);
  let lock;
  try {
    const d = JSON.parse(e.postData.contents);
    const token = props.getProperty('ACCESS_TOKEN');
    if (!token || d.token !== token || !d.id || !Array.isArray(d.medications) || !d.medications.length) return response(false);
    lock = LockService.getScriptLock(); lock.waitLock(10000);
    const ss = SpreadsheetApp.openById(props.getProperty('SPREADSHEET_ID'));
    const sh = ss.getSheetByName('Prescriptions') || ss.insertSheet('Prescriptions');
    if (!sh.getLastRow()) sh.appendRow(['ID','Date','Patient','Age','Phone','Diagnosis','Prescriber','Clinic','Medications']);
    if (sh.getRange(1,1,sh.getLastRow(),1).createTextFinder(d.id).matchEntireCell(true).findNext()) return response(true);
    const safe = v => {const s=String(v||'').replace(/\?/g,'');return /^[\s]*[=+@-]/.test(s) ? "'"+s : s;};
    const row=[d.id,d.date,d.patient,d.age,"'"+String(d.phone||''),d.diagnosis,d.doctor,d.clinic,JSON.stringify(d.medications)].map(safe);
    sh.appendRow(row); SpreadsheetApp.flush(); return response(true);
  } catch(err) { return response(false); } finally { if(lock && lock.hasLock()) lock.releaseLock(); }
}
