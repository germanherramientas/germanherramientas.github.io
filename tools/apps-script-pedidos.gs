// Guarda cada pedido de la tienda en la pestaña "Pedidos tienda".
// Pegar en Extensiones > Apps Script de "Gestión Germán Herramientas".
const HOJA = 'Pedidos tienda';
const COLS = ['Fecha', 'N° pedido', 'Nombre', 'Productos', 'Total', 'Entrega', 'Dirección', 'Barrio', 'Entre calles', 'Día', 'Franja', 'Pago', 'Comentarios', 'Estado'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(HOJA);
    if (!sh) {
      sh = ss.insertSheet(HOJA);
      sh.appendRow(COLS);
      sh.getRange(1, 1, 1, COLS.length).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    const txt = v => String(v == null ? '' : v).slice(0, 500).replace(/^[=+\-@]/, "'$&");
    sh.appendRow([new Date(), txt(p.id), txt(p.nombre), txt(p.productos), Number(p.total) || 0, txt(p.entrega),
      txt(p.direccion), txt(p.barrio), txt(p.referencia), txt(p.dia), txt(p.franja), txt(p.pago), txt(p.obs), 'Nuevo']);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
