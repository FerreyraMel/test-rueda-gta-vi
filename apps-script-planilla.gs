// Recibe las respuestas del test y las guarda en esta planilla.
// Crea dos pestañas: "Resumen" (una fila por participante) y "Detalle" (una fila por tarea).

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    escribir(ss, 'Resumen', data.resumen);
    escribir(ss, 'Detalle', data.detalle);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function escribir(ss, nombre, filas) {
  if (!filas || !filas.length) return;
  const hoja = ss.getSheetByName(nombre) || ss.insertSheet(nombre);
  const columnas = Object.keys(filas[0]);
  if (hoja.getLastRow() === 0) {
    hoja.appendRow(columnas);
    hoja.getRange(1, 1, 1, columnas.length).setFontWeight('bold');
    hoja.setFrozenRows(1);
  }
  filas.forEach(function (f) {
    hoja.appendRow(columnas.map(function (c) { return f[c] === undefined ? '' : f[c]; }));
  });
}
