// Google Apps Script: buat project baru di script.google.com, tempel kode ini.
// Isi TOKEN dengan nilai acak milik Anda. Deploy sebagai Web App, Execute as: Me,
// Who has access: Anyone. Jangan bagikan URL/token secara publik.
const TOKEN = 'GANTI_DENGAN_TOKEN_RAHASIA_ANDA';
const SHEET_NAME = 'BackupJSON';
function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents || '{}');
    if (p.token !== TOKEN) return out({ok:false,error:'Token tidak cocok'});
    const sh = getSheet();
    sh.clearContents();
    sh.getRange(1,1,1,2).setValues([['Waktu backup','Data JSON']]);
    sh.getRange(2,1,1,2).setValues([[new Date(), JSON.stringify(p.db || {})]]);
    return out({ok:true});
  } catch(err) { return out({ok:false,error:String(err)}); }
}
function doGet(e) {
  try {
    if (!e || !e.parameter || e.parameter.token !== TOKEN) return out({ok:false,error:'Token tidak cocok'});
    const sh=getSheet();
    const value=sh.getLastRow()>=2 ? sh.getRange(2,2).getValue() : '';
    return out({ok:true,db:value ? JSON.parse(value) : {tx:[],savings:[],debts:[],inst:[]}});
  } catch(err) { return out({ok:false,error:String(err)}); }
}
function getSheet(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  let sh=ss.getSheetByName(SHEET_NAME);
  if(!sh) sh=ss.insertSheet(SHEET_NAME);
  return sh;
}
function out(obj){return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);}
