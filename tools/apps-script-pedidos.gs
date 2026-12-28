// Guarda cada pedido de la tienda en la pestaña "Pedidos tienda" y, además,
// una fila por producto en la hoja "Pedidos" (Origen = Tienda).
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
    agregarAPedidos(ss, p, txt);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// Hoja "Pedidos": A Fecha, B Producto, C Cantidad, D A cobrar (fórmula, no se toca), E Nombre,
// F Ubicación, G Observaciones, H Día de envío, I Origen, J Entregado, K Precio guardado.
function agregarAPedidos(ss, p, txt) {
  const sh = ss.getSheetByName('Pedidos');
  if (!sh || !Array.isArray(p.items) || !p.items.length) return;
  // Nombre exacto de Productos!B según el código (los combos no están en Productos: va el nombre de la tienda)
  const prod = ss.getSheetByName('Productos');
  const nom = {};
  if (prod) prod.getRange(2, 1, Math.max(prod.getLastRow() - 1, 1), 2).getValues().forEach(([c, n]) => { if (c !== '') nom[String(c)] = n; });
  const dias = ['Domingo', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'];
  const dm = String(p.dia || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  const dia = dias.find(d => dm.includes(d.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''))) || '';
  const ubic = p.entrega && /retira/i.test(p.entrega) ? 'Retira en Nueva Córdoba' : [p.direccion, p.barrio, p.referencia ? 'entre ' + p.referencia : ''].filter(Boolean).join(', ');
  const obs = ['Tienda N° ' + p.id, p.entrega, 'Pago: ' + p.pago, p.obs].filter(Boolean).join(' · ');
  const filas = p.items.map(it => [new Date(), txt(nom[String(it.id)] || it.nombre), Number(it.n) || 1, null, txt(p.nombre), txt(ubic), txt(obs), dia, 'Tienda', false, Number(it.precio) || '']);
  // primera fila vacía según la columna B (las filas de abajo ya tienen las listas y la casilla)
  const b = sh.getRange('B2:B' + sh.getMaxRows()).getValues();
  let r = b.findIndex(x => x[0] === '') + 2;
  if (r < 2) { r = sh.getMaxRows() + 1; sh.insertRowsAfter(sh.getMaxRows(), filas.length); }
  if (r + filas.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), filas.length);
  sh.getRange(r, 1, filas.length, 3).setValues(filas.map(f => f.slice(0, 3)));
  sh.getRange(r, 5, filas.length, 7).setValues(filas.map(f => f.slice(4)));
  sh.getRange(r, 1, filas.length, 1).setNumberFormat('dd/mm');
}
