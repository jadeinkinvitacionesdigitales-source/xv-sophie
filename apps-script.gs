// En Propiedades del script, configura PANEL_CLAVE antes de implementar la aplicación web.
const HOJA_ID = '1QzAdnBMV1buwGoXcZYulwLkZhLmwQiZ5y6HxyfSKO7o';
const COLUMNAS = ['Fecha', 'Nombre', 'Asistirá', 'Personas', 'Mensaje', 'Mesa', 'Puestos'];

function json(datos) {
  return ContentService.createTextOutput(JSON.stringify(datos)).setMimeType(ContentService.MimeType.JSON);
}

function autorizado(clave) {
  const configurada = PropertiesService.getScriptProperties().getProperty('PANEL_CLAVE');
  return Boolean(configurada && configurada === clave);
}

function confirmarHoja() {
  const libro = SpreadsheetApp.openById(HOJA_ID);
  const hoja = libro.getSheetByName('Confirmaciones') || libro.insertSheet('Confirmaciones');
  if (!hoja.getLastRow()) {
    hoja.appendRow(COLUMNAS);
    hoja.setFrozenRows(1);
  }
  return hoja;
}

function texto(valor, limite) {
  return String(valor || '').trim().slice(0, limite);
}

function celda(valor) {
  return /^[=+@-]/.test(valor) ? "'" + valor : valor;
}

function doGet(e) {
  if (!autorizado(e.parameter.clave)) return json({ ok: false });
  const hoja = SpreadsheetApp.openById(HOJA_ID).getSheetByName('Confirmaciones');
  const filas = hoja && hoja.getLastRow() > 1 ? hoja.getRange(2, 1, hoja.getLastRow() - 1, 7).getValues() : [];
  return json({ ok: true, filas: filas.map(([fecha, nombre, asistira, personas, mensaje, mesa, puestos]) =>
    ({ fecha, nombre, asistira, personas, mensaje, mesa, puestos })) });
}

function doPost(e) {
  const datos = e.parameter;
  const nombre = texto(datos.nombre, 150);
  if (!nombre) return json({ ok: false });
  const asignar = datos.accion === 'puestos';
  if (asignar && !autorizado(datos.clave)) return json({ ok: false });
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const hoja = confirmarHoja();
    const cantidad = hoja.getLastRow() - 1;
    const filas = cantidad ? hoja.getRange(2, 2, cantidad, 6).getValues() : [];
    const indice = filas.map(fila => texto(fila[0], 150).toLowerCase()).lastIndexOf(nombre.toLowerCase());
    const anterior = filas[indice];
    if (asignar) {
      if (!anterior || anterior[1] !== 'Sí') return json({ ok: false });
      hoja.getRange(indice + 2, 6, 1, 2).setValues([[
        celda(texto(datos.mesa, 40)), celda(texto(datos.puestos, 40))
      ]]);
    } else {
      const asistira = datos.asistira;
      const personas = asistira === 'Sí' ? Number(datos.personas) : 0;
      if (!['Sí', 'No'].includes(asistira) || !Number.isInteger(personas) ||
          (asistira === 'Sí' && (personas < 1 || personas > 5))) return json({ ok: false });
      hoja.appendRow([new Date(), celda(nombre), asistira, personas, celda(texto(datos.mensaje, 1000)),
        celda(texto(anterior?.[4], 40)), celda(texto(anterior?.[5], 40))]);
    }
    SpreadsheetApp.flush();
    return json({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
