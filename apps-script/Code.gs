const PRICE_PER_JAR = 80;
const STAMPS_FOR_REWARD = 5;
const REWARD_AMOUNT = 20;

const ORDER_HEADERS = [
  'Folio', 'Fecha', 'Nombre', 'Teléfono', 'Frascos', 'Precio unitario',
  'Subtotal', 'Descuento aprobado', 'Total', 'Entrega preferida', 'Pago preferido',
  'Notas', 'Estado', 'Sellos acreditados', 'Canje solicitado', 'Canje procesado',
  'Aceptó aviso de privacidad'
];
const LOYALTY_HEADERS = ['Teléfono', 'Sellos disponibles', 'Última actualización'];

function setupNamocaSheets() {
  const ss = getSpreadsheet_();
  getOrCreateSheet_(ss, 'Pedidos', ORDER_HEADERS);
  const loyalty = getOrCreateSheet_(ss, 'Lealtad', LOYALTY_HEADERS);
  loyalty.getRange('A:A').setNumberFormat('@');
  ss.toast('Hojas Pedidos y Lealtad listas.', 'NAMOCA', 5);
}

function doPost(e) {
  let lock;
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return json_({ ok: false, message: 'El pedido está vacío o mal formado.' });
    }
    const body = JSON.parse(e.postData.contents);
    const expectedSecret = PropertiesService.getScriptProperties().getProperty('API_SECRET');
    if (!expectedSecret || body.secret !== expectedSecret) {
      return json_({ ok: false, message: 'No autorizado.' });
    }

    const order = validateOrder_(body);
    lock = LockService.getScriptLock();
    lock.waitLock(10000);

    const ss = getSpreadsheet_();
    const orders = getOrCreateSheet_(ss, 'Pedidos', ORDER_HEADERS);
    const loyalty = getOrCreateSheet_(ss, 'Lealtad', LOYALTY_HEADERS);
    const existing = findOrder_(orders, order.folio);
    if (existing) {
      return json_({
        ok: true,
        folio: order.folio,
        total: Number(existing[8]),
        discount: Number(existing[7]),
        duplicate: true
      });
    }

    const subtotal = order.quantity * PRICE_PER_JAR;
    const discount = 0;
    const total = subtotal;
    orders.appendRow([
      order.folio,
      new Date(),
      safeCell_(order.name),
      order.phone,
      order.quantity,
      PRICE_PER_JAR,
      subtotal,
      discount,
      total,
      safeCell_(order.delivery),
      safeCell_(order.payment),
      safeCell_(order.notes),
      'PENDIENTE',
      0,
      order.redeem,
      '',
      true
    ]);
    orders.getRange(2, 4, Math.max(orders.getMaxRows() - 1, 1), 1).setNumberFormat('@');

    return json_({ ok: true, folio: order.folio, total: total, discount: discount });
  } catch (error) {
    console.error(error);
    const message = error && error.message === 'Falta configurar SPREADSHEET_ID.'
      ? 'El registro de pedidos todavía no está configurado.'
      : 'No se pudo guardar el pedido. Revisa los datos e inténtalo de nuevo.';
    return json_({ ok: false, message: message });
  } finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const column = e.range.getColumn();
  if (sheet.getName() !== 'Pedidos' || e.range.getRow() < 2 || (column !== 8 && column !== 13)) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const row = e.range.getRow();
    const values = sheet.getRange(row, 1, 1, ORDER_HEADERS.length).getValues()[0];
    const phone = String(values[3]);
    const quantity = Number(values[4]);
    const subtotal = Number(values[6]);
    const discount = Number(values[7]) || 0;
    const status = String(values[12]).trim().toUpperCase();
    const stampsAwarded = Number(values[13]) || 0;
    const redeemRequested = values[14] === true;
    const redemptionState = String(values[15]).trim().toUpperCase();
    const ss = sheet.getParent();
    const loyalty = getOrCreateSheet_(ss, 'Lealtad', LOYALTY_HEADERS);

    if (column === 8) {
      if (discount === REWARD_AMOUNT && redemptionState === '' && status === 'PENDIENTE') {
        const current = getStamps_(loyalty, phone);
        if (!redeemRequested || current < STAMPS_FOR_REWARD) {
          sheet.getRange(row, 8).setValue(0).setNote('No se aprobó: el cliente no solicitó el canje o no tiene 5 sellos.');
          sheet.getRange(row, 9).setValue(subtotal);
          return;
        }
        setStamps_(loyalty, phone, current - STAMPS_FOR_REWARD);
        sheet.getRange(row, 16).setValue('APLICADO');
        sheet.getRange(row, 9).setValue(subtotal - REWARD_AMOUNT);
        return;
      }

      if (discount === 0 && redemptionState === 'APLICADO' && status === 'PENDIENTE') {
        setStamps_(loyalty, phone, getStamps_(loyalty, phone) + STAMPS_FOR_REWARD);
        sheet.getRange(row, 16).setValue('DEVUELTO');
        sheet.getRange(row, 9).setValue(subtotal);
        return;
      }
    }

    if (status === 'CANCELADO') {
      if (stampsAwarded > 0) {
        setStamps_(loyalty, phone, Math.max(0, getStamps_(loyalty, phone) - stampsAwarded));
        sheet.getRange(row, 14).setValue(0);
      }
      if (discount > 0 && redemptionState === 'APLICADO') {
        setStamps_(loyalty, phone, getStamps_(loyalty, phone) + STAMPS_FOR_REWARD);
        sheet.getRange(row, 8).setValue(0);
        sheet.getRange(row, 9).setValue(subtotal);
        sheet.getRange(row, 16).setValue('DEVUELTO');
      }
      return;
    }

    if (status === 'COMPLETADO' && stampsAwarded === 0) {
      setStamps_(loyalty, phone, getStamps_(loyalty, phone) + quantity);
      sheet.getRange(row, 14).setValue(quantity);
    }
  } finally {
    lock.releaseLock();
  }
}

function validateOrder_(body) {
  const folio = String(body.folio || '').trim();
  const name = String(body.name || '').trim();
  const phone = String(body.phone || '').replace(/\D/g, '');
  const quantity = Number(body.quantity);
  const delivery = String(body.delivery || '').trim();
  const payment = String(body.payment || '').trim();
  const notes = String(body.notes || '').trim();

  if (!/^NM-[A-Z0-9-]{8,50}$/.test(folio)) throw new Error('Folio inválido.');
  if (name.length < 2 || name.length > 100) throw new Error('Nombre inválido.');
  if (!/^\d{10}$/.test(phone)) throw new Error('Teléfono inválido.');
  if (!Number.isInteger(quantity) || quantity < 1 || quantity > 20) throw new Error('Cantidad inválida.');
  if (!delivery || delivery.length > 100 || !payment || payment.length > 100) throw new Error('Faltan datos de entrega o pago.');
  if (notes.length > 300 || body.privacyAccepted !== true) throw new Error('Solicitud inválida.');

  return {
    folio: folio,
    name: name,
    phone: phone,
    quantity: quantity,
    delivery: delivery,
    payment: payment,
    notes: notes,
    redeem: body.redeem === true
  };
}

function getSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Falta configurar SPREADSHEET_ID.');
  return SpreadsheetApp.openById(id);
}

function getOrCreateSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

function findOrder_(sheet, folio) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const found = sheet.getRange(2, 1, lastRow - 1, 1)
    .createTextFinder(folio)
    .matchEntireCell(true)
    .findNext();
  return found ? sheet.getRange(found.getRow(), 1, 1, ORDER_HEADERS.length).getValues()[0] : null;
}

function getStamps_(sheet, phone) {
  const row = findLoyaltyRow_(sheet, phone);
  return row ? Number(sheet.getRange(row, 2).getValue()) || 0 : 0;
}

function setStamps_(sheet, phone, stamps) {
  const row = findLoyaltyRow_(sheet, phone);
  const values = [phone, Math.max(0, stamps), new Date()];
  if (row) {
    sheet.getRange(row, 1, 1, LOYALTY_HEADERS.length).setValues([values]);
  } else {
    sheet.appendRow(values);
  }
}

function findLoyaltyRow_(sheet, phone) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const found = sheet.getRange(2, 1, lastRow - 1, 1)
    .createTextFinder(phone)
    .matchEntireCell(true)
    .findNext();
  return found ? found.getRow() : 0;
}

function safeCell_(value) {
  const text = String(value || '');
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}
