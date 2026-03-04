// ============================================================
// NUESTROS GASTOS v9 — Google Apps Script
//
// CAMBIOS v9:
// - Soporte completo para quien = "Ambos"
// - editTx (editar transacción normal)
// - editDebtTx (editar pago de deuda)
// - editSavTx (editar depósito de ahorro)
// - deleteDebtTx (borrar pago de deuda)
// - deleteSavTx (borrar depósito de ahorro)
// - Campo "who" en préstamos personales
//
// INSTRUCCIONES:
// 1. Abre tu Google Sheet
// 2. Extensiones → Apps Script
// 3. Borra TODO el código anterior y pega este completo
// 4. Implementar → Administrar implementaciones → Editar →
//    Nueva versión → Implementar
// 5. La URL que ya tienes SIGUE IGUAL ✅
// ============================================================

const SS = SpreadsheetApp.getActiveSpreadsheet();

function getSheet(name, headers) {
  let sheet = SS.getSheetByName(name);
  if (!sheet) {
    sheet = SS.insertSheet(name);
    if (headers && headers.length) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#1c1c2e')
        .setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

// ── ESQUEMAS DE COLUMNAS ──────────────────────────
const H = {
  TX:     ['id','type','who','desc','amount','date','cat','note'],
  DEBTS:  ['id','name','entity','original','paid','interest','installment','start','end','color','status','payments_json'],
  SGOALS: ['id','name','emoji','target','color','deposits_json'],
  DEBTTX: ['id','who','debtName','amount','date','note'],
  SAVTX:  ['id','who','goalName','amount','date','note'],
  LOANS:  ['id','person','dir','who','amount','paid','desc','date','color','status','payments_json'],
};

// ── ROUTER GET ────────────────────────────────────
function doGet(e) {
  const a = e && e.parameter && e.parameter.action;
  let r;
  try {
    if      (a === 'get')         r = getTx();
    else if (a === 'getDebts')    r = getDebts();
    else if (a === 'getSavGoals') r = getSavGoals();
    else if (a === 'getDebtTx')   r = getDebtTx();
    else if (a === 'getSavTx')    r = getSavTx();
    else if (a === 'getLoans')    r = getLoans();
    else r = { success: false, error: 'Unknown GET: ' + a };
  } catch(err) {
    r = { success: false, error: err.toString() };
  }
  return out(r);
}

// ── ROUTER POST ───────────────────────────────────
function doPost(e) {
  let body, r;
  try {
    body = JSON.parse(e.postData.contents);
    const a = body.action;
    if      (a === 'add')           r = addTx(body.transaction);
    else if (a === 'delete')        r = deleteTx(body.id);
    else if (a === 'editTx')        r = editTx(body.transaction);
    else if (a === 'saveDebt')      r = saveDebt(body.debt);
    else if (a === 'updateDebt')    r = updateDebt(body.debt);
    else if (a === 'deleteDebt')    r = deleteDebt(body.id);
    else if (a === 'saveSavGoal')   r = saveSavGoal(body.goal);
    else if (a === 'updateSavGoal') r = updateSavGoal(body.goal);
    else if (a === 'deleteSavGoal') r = deleteSavGoal(body.id);
    else if (a === 'addDebtTx')     r = addDebtTx(body.tx);
    else if (a === 'editDebtTx')    r = editDebtTx(body.tx);
    else if (a === 'deleteDebtTx')  r = deleteDebtTx(body.id);
    else if (a === 'addSavTx')      r = addSavTx(body.tx);
    else if (a === 'editSavTx')     r = editSavTx(body.tx);
    else if (a === 'deleteSavTx')   r = deleteSavTx(body.id);
    else if (a === 'saveLoan')      r = saveLoan(body.loan);
    else if (a === 'updateLoan')    r = updateLoan(body.loan);
    else if (a === 'deleteLoan')    r = deleteLoan(body.id);
    else r = { success: false, error: 'Unknown POST: ' + a };
  } catch(err) {
    r = { success: false, error: err.toString() };
  }
  return out(r);
}

function out(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── HELPER: sheet → array de objetos ─────────────
function sheetToObjects(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0].map(String);
  return data.slice(1)
    .filter(row => row[0] !== '' && row[0] !== null && row[0] !== undefined)
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = row[i]);
      return obj;
    });
}

// ── TRANSACTIONS ──────────────────────────────────
function getTx() {
  const rows = sheetToObjects(getSheet('Transacciones', H.TX));
  return {
    success: true,
    data: rows.map(r => ({
      ...r,
      amount: parseFloat(r.amount) || 0,
      date:   fixDateStr(r.date)
    }))
  };
}

function addTx(tx) {
  if (!tx || !tx.id) return { success: false, error: 'No data' };
  getSheet('Transacciones', H.TX).appendRow([
    tx.id,
    tx.type   || 'expense',
    tx.who    || '',
    tx.desc   || '',
    tx.amount || 0,
    "'" + (tx.date || ''),
    tx.cat    || '📦 Otros',
    tx.note   || ''
  ]);
  return { success: true };
}

function editTx(tx) {
  if (!tx || !tx.id) return { success: false, error: 'No data' };
  const s    = getSheet('Transacciones', H.TX);
  const data = s.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(tx.id)) {
      s.getRange(i + 1, 1, 1, H.TX.length).setValues([[
        tx.id,
        tx.type   || 'expense',
        tx.who    || '',
        tx.desc   || '',
        tx.amount || 0,
        "'" + (tx.date || ''),
        tx.cat    || '📦 Otros',
        tx.note   || ''
      ]]);
      return { success: true };
    }
  }
  return addTx(tx); // insertar si no existe
}

function deleteTx(id) {
  const s = getSheet('Transacciones', H.TX);
  const d = s.getDataRange().getValues();
  for (let i = d.length - 1; i >= 1; i--) {
    if (String(d[i][0]) === String(id)) {
      s.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: 'Not found' };
}

// ── DEBTS ─────────────────────────────────────────
function getDebts() {
  const rows = sheetToObjects(getSheet('Deudas', H.DEBTS));
  return {
    success: true,
    data: rows.map(r => ({
      ...r,
      original:    parseFloat(r.original)    || 0,
      paid:        parseFloat(r.paid)        || 0,
      interest:    parseFloat(r.interest)    || 0,
      installment: parseFloat(r.installment) || 0,
      payments:    safeJson(r.payments_json, [])
    }))
  };
}

function saveDebt(d) {
  if (!d || !d.id) return { success: false, error: 'No data' };
  getSheet('Deudas', H.DEBTS).appendRow([
    d.id, d.name || '', d.entity || '',
    d.original || 0, d.paid || 0,
    d.interest || 0, d.installment || 0,
    d.start || '', d.end || '',
    d.color || '', d.status || 'active',
    JSON.stringify(d.payments || [])
  ]);
  return { success: true };
}

function updateDebt(d) {
  if (!d || !d.id) return { success: false, error: 'No data' };
  const s    = getSheet('Deudas', H.DEBTS);
  const data = s.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(d.id)) {
      s.getRange(i + 1, 1, 1, H.DEBTS.length).setValues([[
        d.id, d.name || '', d.entity || '',
        d.original || 0, d.paid || 0,
        d.interest || 0, d.installment || 0,
        d.start || '', d.end || '',
        d.color || '', d.status || 'active',
        JSON.stringify(d.payments || [])
      ]]);
      return { success: true };
    }
  }
  return saveDebt(d);
}

function deleteDebt(id) {
  const s = getSheet('Deudas', H.DEBTS);
  const d = s.getDataRange().getValues();
  for (let i = d.length - 1; i >= 1; i--) {
    if (String(d[i][0]) === String(id)) {
      s.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: 'Not found' };
}

// ── SAVING GOALS ──────────────────────────────────
function getSavGoals() {
  const rows = sheetToObjects(getSheet('MetasAhorro', H.SGOALS));
  return {
    success: true,
    data: rows.map(r => ({
      ...r,
      target:   parseFloat(r.target) || 0,
      deposits: safeJson(r.deposits_json, [])
    }))
  };
}

function saveSavGoal(g) {
  if (!g || !g.id) return { success: false, error: 'No data' };
  getSheet('MetasAhorro', H.SGOALS).appendRow([
    g.id, g.name || '', g.emoji || '🎯',
    g.target || 0, g.color || '',
    JSON.stringify(g.deposits || [])
  ]);
  return { success: true };
}

function updateSavGoal(g) {
  if (!g || !g.id) return { success: false, error: 'No data' };
  const s    = getSheet('MetasAhorro', H.SGOALS);
  const data = s.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(g.id)) {
      s.getRange(i + 1, 1, 1, H.SGOALS.length).setValues([[
        g.id, g.name || '', g.emoji || '🎯',
        g.target || 0, g.color || '',
        JSON.stringify(g.deposits || [])
      ]]);
      return { success: true };
    }
  }
  return saveSavGoal(g);
}

function deleteSavGoal(id) {
  const s = getSheet('MetasAhorro', H.SGOALS);
  const d = s.getDataRange().getValues();
  for (let i = d.length - 1; i >= 1; i--) {
    if (String(d[i][0]) === String(id)) {
      s.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: 'Not found' };
}

// ── PAGOS DE DEUDA ────────────────────────────────
function getDebtTx() {
  const rows = sheetToObjects(getSheet('PagosDeuda', H.DEBTTX));
  return {
    success: true,
    data: rows.map(r => ({
      ...r,
      amount: parseFloat(r.amount) || 0,
      date:   fixDateStr(r.date)
    }))
  };
}

function addDebtTx(tx) {
  if (!tx || !tx.id) return { success: false, error: 'No data' };
  getSheet('PagosDeuda', H.DEBTTX).appendRow([
    tx.id, tx.who || '', tx.debtName || '',
    tx.amount || 0,
    "'" + (tx.date || ''),
    tx.note || ''
  ]);
  return { success: true };
}

function editDebtTx(tx) {
  if (!tx || !tx.id) return { success: false, error: 'No data' };
  const s    = getSheet('PagosDeuda', H.DEBTTX);
  const data = s.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(tx.id)) {
      s.getRange(i + 1, 1, 1, H.DEBTTX.length).setValues([[
        tx.id, tx.who || '', tx.debtName || '',
        tx.amount || 0,
        "'" + (tx.date || ''),
        tx.note || ''
      ]]);
      return { success: true };
    }
  }
  return addDebtTx(tx);
}

function deleteDebtTx(id) {
  const s = getSheet('PagosDeuda', H.DEBTTX);
  const d = s.getDataRange().getValues();
  for (let i = d.length - 1; i >= 1; i--) {
    if (String(d[i][0]) === String(id)) {
      s.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: 'Not found' };
}

// ── DEPÓSITOS DE AHORRO ───────────────────────────
function getSavTx() {
  const rows = sheetToObjects(getSheet('DepositosAhorro', H.SAVTX));
  return {
    success: true,
    data: rows.map(r => ({
      ...r,
      amount: parseFloat(r.amount) || 0,
      date:   fixDateStr(r.date)
    }))
  };
}

function addSavTx(tx) {
  if (!tx || !tx.id) return { success: false, error: 'No data' };
  getSheet('DepositosAhorro', H.SAVTX).appendRow([
    tx.id, tx.who || '', tx.goalName || '',
    tx.amount || 0,
    "'" + (tx.date || ''),
    tx.note || ''
  ]);
  return { success: true };
}

function editSavTx(tx) {
  if (!tx || !tx.id) return { success: false, error: 'No data' };
  const s    = getSheet('DepositosAhorro', H.SAVTX);
  const data = s.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(tx.id)) {
      s.getRange(i + 1, 1, 1, H.SAVTX.length).setValues([[
        tx.id, tx.who || '', tx.goalName || '',
        tx.amount || 0,
        "'" + (tx.date || ''),
        tx.note || ''
      ]]);
      return { success: true };
    }
  }
  return addSavTx(tx);
}

function deleteSavTx(id) {
  const s = getSheet('DepositosAhorro', H.SAVTX);
  const d = s.getDataRange().getValues();
  for (let i = d.length - 1; i >= 1; i--) {
    if (String(d[i][0]) === String(id)) {
      s.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: 'Not found' };
}

// ── PRÉSTAMOS PERSONALES ──────────────────────────
function getLoans() {
  const rows = sheetToObjects(getSheet('Prestamos', H.LOANS));
  return {
    success: true,
    data: rows.map(r => ({
      ...r,
      amount:   parseFloat(r.amount) || 0,
      paid:     parseFloat(r.paid)   || 0,
      payments: safeJson(r.payments_json, [])
    }))
  };
}

function saveLoan(loan) {
  if (!loan || !loan.id) return { success: false, error: 'No data' };
  getSheet('Prestamos', H.LOANS).appendRow([
    loan.id,
    loan.person   || '',
    loan.dir      || 'owe',
    loan.who      || '',
    loan.amount   || 0,
    loan.paid     || 0,
    loan.desc     || '',
    loan.date     || '',
    loan.color    || '',
    loan.status   || 'active',
    JSON.stringify(loan.payments || [])
  ]);
  return { success: true };
}

function updateLoan(loan) {
  if (!loan || !loan.id) return { success: false, error: 'No data' };
  const s    = getSheet('Prestamos', H.LOANS);
  const data = s.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(loan.id)) {
      s.getRange(i + 1, 1, 1, H.LOANS.length).setValues([[
        loan.id,
        loan.person   || '',
        loan.dir      || 'owe',
        loan.who      || '',
        loan.amount   || 0,
        loan.paid     || 0,
        loan.desc     || '',
        loan.date     || '',
        loan.color    || '',
        loan.status   || 'active',
        JSON.stringify(loan.payments || [])
      ]]);
      return { success: true };
    }
  }
  return saveLoan(loan);
}

function deleteLoan(id) {
  const s = getSheet('Prestamos', H.LOANS);
  const d = s.getDataRange().getValues();
  for (let i = d.length - 1; i >= 1; i--) {
    if (String(d[i][0]) === String(id)) {
      s.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: 'Not found' };
}

// ── UTILS ─────────────────────────────────────────
function safeJson(str, fallback) {
  if (!str) return fallback;
  try { return typeof str === 'string' ? JSON.parse(str) : str; }
  catch(e) { return fallback; }
}

/**
 * Convierte cualquier formato de fecha a YYYY-MM-DD string.
 * Sheets puede devolver: Date object, número serial, string "3/1/2025", etc.
 */
function fixDateStr(raw) {
  if (!raw && raw !== 0) return '';
  // Ya es YYYY-MM-DD
  if (typeof raw === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(raw.trim())) return raw.trim();
  // Objeto Date de Apps Script
  if (raw instanceof Date) return Utilities.formatDate(raw, 'GMT-5', 'yyyy-MM-dd');
  // Serial numérico de Sheets (días desde 30/12/1899)
  if (typeof raw === 'number') {
    const d = new Date((raw - 25569) * 86400000);
    return Utilities.formatDate(d, 'GMT-5', 'yyyy-MM-dd');
  }
  // Cualquier otro string → intentar parsear
  try {
    const d = new Date(String(raw));
    if (!isNaN(d)) return Utilities.formatDate(d, 'GMT-5', 'yyyy-MM-dd');
  } catch(e) {}
  return String(raw);
}
