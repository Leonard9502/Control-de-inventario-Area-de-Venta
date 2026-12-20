// Pega esto en tu Google Sheet: Extensiones > Apps Script
const CLAVE = 'CAMBIA-ESTA-CLAVE'; // la misma que pondrás en la app (Accesos > Google Sheets)
// Hoja: A Producto | B Existencia inicial | C Existencia sistema al cierre | D Contado | E Diferencia | F Estado

function hoja_(n){ const ss = SpreadsheetApp.getActive(); return n ? ss.getSheetByName(n) : ss.getSheets()[0]; }
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function key_(v){ return String(v).trim().toLowerCase(); }

function doGet(e){
  if (e.parameter.token !== CLAVE) return out_({ok:false, error:'Clave incorrecta'});
  const sh = hoja_(e.parameter.hoja); if (!sh) return out_({ok:false, error:'Hoja no encontrada'});
  const rows = sh.getDataRange().getValues().slice(1).filter(r => String(r[0]).trim()).map(r => [String(r[0]), r[1], r[2]]);
  return out_({ok:true, rows});
}

function doPost(e){
  const d = JSON.parse(e.postData.contents);
  if (d.token !== CLAVE) return out_({ok:false, error:'Clave incorrecta'});
  const sh = hoja_(d.hoja); if (!sh) return out_({ok:false, error:'Hoja no encontrada'});
  const last = sh.getLastRow(), n = Math.max(last - 1, 0);
  const names = n ? sh.getRange(2,1,n,1).getValues().map(r => key_(r[0])) : [];
  const out = n ? sh.getRange(2,4,n,3).getValues() : [];
  const add = [];
  d.rows.forEach(r => {
    const i = names.indexOf(key_(r[0]));
    if (i >= 0) out[i] = [r[1], r[2], r[3]]; else add.push([r[0], '', '', r[1], r[2], r[3]]);
  });
  sh.getRange(1,4,1,3).setValues([['Contado','Diferencia','Estado']]);
  if (n) sh.getRange(2,4,n,3).setValues(out);
  if (add.length) sh.getRange(Math.max(last,1)+1,1,add.length,6).setValues(add);
  return out_({ok:true});
}
