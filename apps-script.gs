// =============================================
// EL CARTERO — GOOGLE APPS SCRIPT
// =============================================
// INSTRUCCIONES DE INSTALACIÓN:
//
// 1. Abre Google Sheets → crea una hoja nueva
// 2. Ve a Extensiones → Apps Script
// 3. Borra el código que hay y pega TODO este archivo
// 4. Guarda (Ctrl+S)
// 5. Clic en "Implementar" → "Nueva implementación"
// 6. Tipo: Aplicación web
//    - Ejecutar como: Yo (tu cuenta)
//    - Quién tiene acceso: Cualquier usuario
// 7. Clic en "Implementar" → copia la URL que aparece
// 8. Pega esa URL en pedido.html donde dice:
//    const SHEETS_URL = 'TU_URL_DE_APPS_SCRIPT_AQUI';
//
// COLUMNAS QUE SE CREAN AUTOMÁTICAMENTE:
// Pedido | Fecha | Nombre | Apellido | Email | Teléfono |
// País | Dirección | Ciudad | Provincia | CP | Referencia |
// Envío | Costo Envío | Pago | Productos | Subtotal |
// Descuento | Total | Notas | Estado
// =============================================

const SHEET_NAME = 'Pedidos'; // Nombre de la pestaña

function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);

    // Crear hoja si no existe
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      crearEncabezados(sheet);
    }

    // Si la hoja está vacía, crear encabezados
    if (sheet.getLastRow() === 0) {
      crearEncabezados(sheet);
    }

    // Parsear datos del pedido
    const data = JSON.parse(e.postData.contents);

    // Agregar fila con todos los datos
    sheet.appendRow([
      data.orderNum    || '',
      data.fecha       || new Date().toLocaleString('es-DO'),
      data.nombre      || '',
      data.apellido    || '',
      data.email       || '',
      data.telefono    || '',
      data.pais        || '',
      data.direccion   || '',
      data.ciudad      || '',
      data.provincia   || '',
      data.codigoPostal|| '',
      data.referencia  || '',
      data.envio       || '',
      data.costoEnvio  || '',
      data.pago        || 'Contra entrega',
      data.productos   || '',
      data.subtotal    || '',
      data.descuento   || '',
      data.total       || '',
      data.notas       || '',
      data.estado      || 'Pendiente'
    ]);

    // Aplicar formato a la nueva fila
    const lastRow = sheet.getLastRow();
    aplicarFormato(sheet, lastRow);

    // Enviar email de notificación (opcional — descomenta si quieres recibirlo)
    // enviarNotificacion(data);

    return ContentService
      .createTextOutput(JSON.stringify({ success: true, orderNum: data.orderNum }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Permite pruebas GET desde el navegador
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'OK', message: 'El Cartero - Apps Script activo ✅' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Crear fila de encabezados ──────────────────
function crearEncabezados(sheet) {
  const headers = [
    '# Pedido', 'Fecha', 'Nombre', 'Apellido', 'Email', 'Teléfono',
    'País', 'Dirección', 'Ciudad', 'Provincia', 'Cód. Postal', 'Referencia',
    'Tipo de envío', 'Costo envío', 'Método de pago', 'Productos',
    'Subtotal', 'Descuento', 'TOTAL', 'Notas', 'Estado'
  ];

  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers]);

  // Estilo del encabezado
  headerRange
    .setBackground('#1c1917')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(10)
    .setFontFamily('Arial');

  // Congelar primera fila
  sheet.setFrozenRows(1);

  // Anchos de columna
  sheet.setColumnWidth(1, 120);  // # Pedido
  sheet.setColumnWidth(2, 160);  // Fecha
  sheet.setColumnWidth(3, 100);  // Nombre
  sheet.setColumnWidth(4, 100);  // Apellido
  sheet.setColumnWidth(5, 180);  // Email
  sheet.setColumnWidth(6, 140);  // Teléfono
  sheet.setColumnWidth(7, 100);  // País
  sheet.setColumnWidth(8, 220);  // Dirección
  sheet.setColumnWidth(9, 120);  // Ciudad
  sheet.setColumnWidth(10, 120); // Provincia
  sheet.setColumnWidth(11, 80);  // CP
  sheet.setColumnWidth(12, 160); // Referencia
  sheet.setColumnWidth(13, 140); // Tipo envío
  sheet.setColumnWidth(14, 90);  // Costo envío
  sheet.setColumnWidth(15, 120); // Pago
  sheet.setColumnWidth(16, 280); // Productos
  sheet.setColumnWidth(17, 80);  // Subtotal
  sheet.setColumnWidth(18, 90);  // Descuento
  sheet.setColumnWidth(19, 90);  // Total
  sheet.setColumnWidth(20, 200); // Notas
  sheet.setColumnWidth(21, 100); // Estado
}

// ── Formato condicional por fila ───────────────
function aplicarFormato(sheet, row) {
  const range = sheet.getRange(row, 1, 1, 21);

  // Fila zebra
  if (row % 2 === 0) {
    range.setBackground('#fdf8f0');
  } else {
    range.setBackground('#ffffff');
  }

  range.setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle');
  sheet.setRowHeight(row, 36);

  // Columna TOTAL en negrita
  sheet.getRange(row, 19).setFontWeight('bold').setFontSize(11);

  // Celda Estado con color
  const estadoCell = sheet.getRange(row, 21);
  estadoCell
    .setBackground('#fff3e0')
    .setFontColor('#e65100')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  // Número de pedido en negrita
  sheet.getRange(row, 1).setFontWeight('bold');
}

// ── Email de notificación (opcional) ──────────
function enviarNotificacion(data) {
  const destinatario = Session.getActiveUser().getEmail();
  const asunto = `🛒 Nuevo pedido ${data.orderNum} — El Cartero`;
  const cuerpo = `
Nuevo pedido recibido:

📦 Pedido: ${data.orderNum}
👤 Cliente: ${data.nombre} ${data.apellido}
📱 Teléfono: ${data.telefono}
📧 Email: ${data.email}
📍 Dirección: ${data.direccion}, ${data.ciudad}, ${data.provincia}
🚚 Envío: ${data.envio}
💰 Total: ${data.total}
💵 Pago: ${data.pago}

🛍️ Productos: ${data.productos}
📝 Notas: ${data.notas || 'Sin notas'}

Fecha: ${data.fecha}
  `;

  MailApp.sendEmail(destinatario, asunto, cuerpo);
}
