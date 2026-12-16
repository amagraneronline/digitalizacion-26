/**
 * REGISTRO CIBERLIGA - Google Apps Script
 * Crea una pestaña llamada "Registros" y añade una fila por actualización de reto.
 * No guardes nombres completos, correos, contraseñas ni datos sensibles del alumnado.
 */
const SHEET_NAME = 'Registros';
function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) sh = ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Fecha de registro','Código alumno','Fecha reto','Jornada','ID reto','Reto','Completado','Control método','Control evidencia','Control conclusión','Nota /100','Observaciones','Actualizado en']);
      sh.setFrozenRows(1);
    }
    const row = [new Date(), data.student || '', data.date || '', data.day || '', data.challengeId || '', data.title || '', data.completed ? 'Sí' : 'No', data.c1 ?? '', data.c2 ?? '', data.c3 ?? '', data.score ?? '', String(data.notes || '').slice(0,1000), data.updatedAt || ''];
    // Mantiene una única fila por participante y reto: las actualizaciones sustituyen el registro anterior.
    const last = sh.getLastRow();
    let target = 0;
    if (last >= 2) {
      const keys = sh.getRange(2, 2, last - 1, 4).getValues(); // código alumno, fecha, jornada, ID reto
      for (let i = 0; i < keys.length; i++) {
        if (String(keys[i][0]) === String(data.student || '') && String(keys[i][3]) === String(data.challengeId || '')) { target = i + 2; break; }
      }
    }
    if (target) sh.getRange(target, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false,error:String(err)})).setMimeType(ContentService.MimeType.JSON);
  }
}
