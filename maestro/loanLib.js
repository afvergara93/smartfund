/******************************************************
 * loanLib
 * Funciones de manejo de préstamos y calendario SmartFund
 ******************************************************/

/**
 * Obtiene el saldo pendiente actual de un préstamo activo
 * buscando en Calendario_Cuotas por Solicitud_ID (tolerante a formato).
 */
function getSaldoPendiente(solicitudId) {
  const norm = s => String(s||'').trim().toLowerCase().replace(/\s+/g,'').replace(/_+/g,'_');
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Calendario_Cuotas');
  if (!sh || sh.getLastRow() < 2) return 0;

  const lastCol = sh.getLastColumn();
  const H = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(h=>String(h).toLowerCase().trim());
  const iSol   = H.findIndex(h => /solicitud_id/.test(h));
  const iSaldo = H.findIndex(h => /saldo|balance/.test(h));
  if (iSol < 0 || iSaldo < 0) return 0;

  const V = sh.getRange(2,1, sh.getLastRow()-1, lastCol).getValues();
  const idWanted = norm(solicitudId);

  for (let r = V.length - 1; r >= 0; r--) {
    if (norm(V[r][iSol]) !== idWanted) continue;
    const saldo = Number(V[r][iSaldo]);
    if (isFinite(saldo) && saldo > 0) return saldo;
  }
  return 0;
}

function createLoanLedger(solicitudId, principal, payload) {
  Logger.log('🪪 createLoanLedger ► id=%s  principal=%s', solicitudId, principal);

  // 1) Validación inicial: monto aprobado
  if (!principal || isNaN(principal) || principal <= 0) {
    Logger.log("⏹ Monto aprobado inválido → No se genera calendario ni contrato");
    return { loanId: null, quota: null };
  }

  payload = payload || {};
  const email = payload.email || '';
  const rtag  = String(payload.rtag || '').trim(); // opcional (dedupe por ciclo)

  // 2) Detectar saldo pendiente actual
  const saldoPendiente = getSaldoPendiente(solicitudId);
  const esRetanqueo = saldoPendiente > 0 ? 'SI' : 'NO';
  Logger.log("💰 Saldo pendiente: %s (retanqueo=%s)", saldoPendiente, esRetanqueo);

  // 3) Validar contra cupo máximo (regla 500 total)
  const p = loadParams_();
  const cupoMaximo = (p.CUPO_MAXIMO && !isNaN(p.CUPO_MAXIMO)) ? Number(p.CUPO_MAXIMO) : 500;

  if (saldoPendiente >= cupoMaximo) {
    Logger.log("⛔ Cliente ya está en el cupo máximo → no se crea calendario");
    return { loanId: null, quota: null };
  }

  // 4) Cupo disponible y adicional aprobado
  let cupoDisponible = cupoMaximo - saldoPendiente;
  if (cupoDisponible < 0) cupoDisponible = 0;

  // El 'principal' recibido es el adicional solicitado; aprobamos hasta cupo disponible
  const montoNuevo = Math.min(principal, cupoDisponible);
  if (montoNuevo <= 0) {
    Logger.log("⏹ Adicional aprobado = 0 → No se genera calendario");
    return { loanId: null, quota: null };
  }

  // Principal a financiar
  const montoFinal = (esRetanqueo === 'SI') ? (saldoPendiente + montoNuevo) : montoNuevo;
  Logger.log("✅ Adicional aprobado: %s | Principal nuevo a financiar: %s", montoNuevo, montoFinal);

  // 5) Parámetros por REGLA (solo por MONTO APROBADO)
  const params = (typeof loadParamsForAmount_ === 'function')
    ? loadParamsForAmount_(montoNuevo)
    : (typeof paramsByAmount_ === 'function' ? paramsByAmount_(montoNuevo) : {TASA_BASE:0.07, CUOTAS_NUM:12});
  const rate = Number(params.TASA_BASE);
  const n    = Number(params.CUOTAS_NUM);

  if (!rate || !n) {
    Logger.log("⚠️ Parámetros incompletos para generar calendario");
    return { loanId: null, quota: null };
  }

  // 6) Cuota y calendario base
  const quota = calcQuota(montoFinal, rate, n);
  let schedule = generateSchedule(montoFinal, rate, n, quota);
  if (!schedule.length) {
    Logger.log("⚠️ No se pudo generar calendario de cuotas");
    return { loanId: null, quota: null };
  }

  // 7) Guardar en Loans (con soporte alias de columnas)
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const loansSh = ss.getSheetByName('Loans') || ss.insertSheet('Loans');

  // Crear encabezado si no existe (agrego R_tag al final sin romper nada)
  if (loansSh.getLastRow() === 0) {
    loansSh.appendRow(['loan_id','Solicitud_ID','employee_email','prestamo','tasa','cuotas','quota','fecha_creación','retanqueo','status','R_tag']);
    loansSh.getRange(1,1,1,loansSh.getLastColumn()).setFontWeight('bold');
  }

  let head = loansSh.getRange(1,1,1,loansSh.getLastColumn()).getDisplayValues()[0];
  let H = head.map(h => String(h).toLowerCase().trim());

  // alias tolerantes
  const pick = (...names) => {
    for (const n of names){
      const j = H.indexOf(String(n).toLowerCase().trim());
      if (j > -1) return j;
    }
    return -1;
  };

  let iLoan      = pick('loan_id');
  let iSolId     = pick('solicitud_id','solicitud id');
  let iEmail     = pick('email','employee_email','correo');
  let iPrincipal = pick('principal','prestamo','préstamo');
  let iRate      = pick('rate','tasa');
  let iN         = pick('n','cuotas');
  let iQuota     = pick('quota');
  let iFecha     = pick('fecha','fecha_creación','fecha creacion');
  let iRetanq    = pick('retanqueo','es_retanqueo');
  let iStatus    = pick('status');
  let iRtag      = pick('r_tag','rtag');

  // Si falta R_tag, lo creo al final (no muevo columnas previas)
  if (iRtag < 0) {
    loansSh.insertColumnAfter(loansSh.getLastColumn());
    const newCol = loansSh.getLastColumn();
    loansSh.getRange(1, newCol).setValue('R_tag');
    head = loansSh.getRange(1,1,1,loansSh.getLastColumn()).getDisplayValues()[0];
    H    = head.map(h => String(h).toLowerCase().trim());
    iRtag = pick('r_tag','rtag');
  }

  // 7.1) DEDUPE por ciclo SOLO si viene rtag (nuevo → comportamiento idéntico al actual)
    if (rtag) {
    const last = loansSh.getLastRow();
    if (last > 1) {
      const vals = loansSh.getRange(2,1,last-1,loansSh.getLastColumn()).getDisplayValues();
      const wantId  = _canonId_(solicitudId);
      const wantTag = String(rtag).trim().toUpperCase();

      for (let k = 0; k < vals.length; k++) {
        const rowSol = iSolId>-1 ? _canonId_(vals[k][iSolId]) : '';
        const rowRtg = iRtag >-1 ? String(vals[k][iRtag] || '').trim().toUpperCase() : '';
        if (rowSol === wantId && rowRtg === wantTag) {
          const existingLoanId = iLoan >-1 ? String(vals[k][iLoan] || '').trim() : null;
          const existingQuota  = iQuota>-1 ? Number(vals[k][iQuota] || 0) : null;
          Logger.log('🔁 Ya existe Loan ciclo ► id=%s rtag=%s → reuso loanId=%s', solicitudId, rtag, existingLoanId);
          return {
          loanId: existingLoanId || null,
          quota: existingQuota || null,
          n, rate, montoNuevo, montoFinal, firstDue
          };
        }
      }
    }
  }

  // 7.2) Escribir fila nueva (dinámico por encabezados; no asumo posiciones fijas)
  const loanId = 'LN-' + Utilities.getUuid();
  const today  = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const rowArr = new Array(head.length).fill('');
  if (iLoan      > -1) rowArr[iLoan]      = loanId;
  if (iSolId     > -1) rowArr[iSolId]     = solicitudId;
  if (iEmail     > -1) rowArr[iEmail]     = email;
  if (iPrincipal > -1) rowArr[iPrincipal] = montoFinal;
  if (iRate      > -1) rowArr[iRate]      = rate;
  if (iN         > -1) rowArr[iN]         = n;
  if (iQuota     > -1) rowArr[iQuota]     = quota;
  if (iFecha     > -1) rowArr[iFecha]     = today;
  if (iRetanq    > -1) rowArr[iRetanq]    = esRetanqueo;
  if (iStatus    > -1) rowArr[iStatus]    = 'PENDING_EMAIL';
  if (iRtag      > -1) rowArr[iRtag]      = rtag || '';

  loansSh.appendRow(rowArr);
  Logger.log('📝 Loans ► fila escrita %s', loansSh.getLastRow());

  // 8) Guardar calendario con fechas ancladas
  writeScheduleSheet(ss, loanId, solicitudId, schedule, today);

 // 9) Si es retanqueo, cerrar loans previos como PAID (sin usar REFINANCIADO)
try {
  if (esRetanqueo === 'SI') markPreviousLoansRefin_(solicitudId, loanId);
} catch (e) {
  Logger.log('ℹ️ markPreviousLoansRefin_ opcional: %s', e);
}
}


/* ---------- Helpers internos ---------- */

/**
 * Devuelve {TASA_BASE, CUOTAS_NUM} según el monto aprobado.
 */
function paramsByAmount_(monto) {
  const sheet = SpreadsheetApp.openById(MASTER_ID).getSheetByName('Reglas_monto');
  if (!sheet) return {};

  const rows = sheet.getDataRange().getValues().slice(1);
  for (let [min, max, tasa, cuotas] of rows) {
    if (Number(monto) >= Number(min) && Number(monto) <= Number(max)) {
      return { TASA_BASE: Number(tasa), CUOTAS_NUM: Number(cuotas) };
    }
  }
  return { TASA_BASE: 0.07, CUOTAS_NUM: 12 };
}

/**
 * Mezcla parámetros por monto con los globales.
 */
function loadParamsForAmount_(monto) {
  const global = loadParams_();
  const byAmt  = paramsByAmount_(monto);
  return Object.assign({}, global, byAmt);
}

/** Cálculo de cuota fija. */
function calcQuota(P, r, n) {
  return (P * r) / (1 - Math.pow(1 + r, -n));
}

/** Genera calendario: Pago fijo | Interés ↓ | Capital ↑ | Saldo ↓ */
function generateSchedule(P0, r, n, quota) {
  if (!P0 || !r || !n || !quota) return [];
  const out = [];
  let saldo = P0;

  for (let k = 1; k <= n; k++) {
    const interes  = saldo * r;
    const capital  = quota - interes;
    saldo          = Math.max(0, saldo - capital);
    out.push([
      k,
      quota.toFixed(2),
      interes.toFixed(2),
      capital.toFixed(2),
      saldo.toFixed(2)
    ]);
  }
  return out;
}

/** Calcula la fecha de pago de cada quincena. */
function proxQuincena(baseDate, i) {
  const d0 = new Date(baseDate);
  let next = new Date(d0);
  next.setDate(d0.getDate() <= 15 ? 15 : 30);
  next.setDate(next.getDate() + i * 15);
  const lastDay = new Date(next.getFullYear(), next.getMonth() + 1, 0).getDate();
  if (next.getDate() > lastDay) next.setDate(lastDay);
  return Utilities.formatDate(next, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
/** Escribe Calendario_Cuotas (idempotente por loan_id). */
function writeScheduleSheet(ss, loanId, solicitudId, schedule, fechaCreacion) {
  const sh = ss.getSheetByName('Calendario_Cuotas') || ss.insertSheet('Calendario_Cuotas');

  if (sh.getLastRow() === 0) {
    sh.appendRow(['loan_id','Solicitud_ID','Nº','Pago','Interés','Capital','Saldo']);
    sh.getRange(1,1,1,7).setFontWeight('bold');
  }

  // Dedupe por loan_id (case-insensitive y con espacios tolerantes)
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  const H = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(h => String(h).toLowerCase().trim());
  const iLoan = H.indexOf('loan_id');
  if (iLoan > -1 && lastRow > 1) {
    const V = sh.getRange(2,1,lastRow-1,lastCol).getDisplayValues();
    const want = String(loanId).trim();
    const exists = V.some(r => String(r[iLoan] || '').trim() === want);
    if (exists) {
      Logger.log('♻️ Calendario ya existe para loan_id=%s; no duplico.', loanId);
      return;
    }
  }

  // Construir filas y escribir en bloque (15/30 exacto)
  const tz = Session.getScriptTimeZone() || 'America/Panama';
  const baseDate = (fechaCreacion instanceof Date)
    ? fechaCreacion
    : new Date(String(fechaCreacion).replace(/-/g,'/')); // tolera 'yyyy-MM-dd'

  const firstDue = nextQuincenaDate_(baseDate, [15, 30]);
  const fechas = buildQuincenaDates_(firstDue, schedule.length, [15, 30])
    .map(d => Utilities.formatDate(d, tz, 'yyyy-MM-dd'));

  // schedule: [k, quota, interes, capital, saldo]
  const rows = schedule.map((row, idx) => {
    const numConFecha = `${row[0]} – ${fechas[idx]}`;
    return [loanId, solicitudId, numConFecha, row[1], row[2], row[3], row[4]]; // Pago=quota
  });

  if (rows.length) {
    const startRow = sh.getLastRow() + 1;
    sh.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
  }

  Logger.log('📅 Calendario ► %s filas añadidas', schedule.length);
}
/** ► Actualiza el status en Loans por Solicitud_ID */
function setLoanStatus_(solicitudId, status) {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Loans');
  if (!sh) return 0;

  const data = sh.getDataRange().getValues();
  const hdr  = data[0].map(h=>String(h).toLowerCase().trim());
  const iSol = hdr.indexOf('solicitud_id');
  let  iSta  = hdr.indexOf('status');
  if (iSta === -1) {
    sh.getRange(1, hdr.length+1).setValue('status');
    iSta = hdr.length;
  }

  let n=0;
  for (let r=1; r<data.length; r++){
    if (String(data[r][iSol]).trim() === String(solicitudId).trim()){
      sh.getRange(r+1, iSta+1).setValue(status);
      n++;
    }
  }
  return n;
}
// ==== Helpers nuevos (añadir al final de loanLib.gs) ====
function getIngresoNetoBySolicitud_(solicitudId){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Solicitudes');
  if (!sh) return 0;
  const V = sh.getDataRange().getValues();
  const H = V[0].map(h=>String(h).toLowerCase().trim());
  const iId = H.indexOf('solicitud_id'), iSal = H.indexOf('salario');
  if (iId < 0 || iSal < 0) return 0;
  const r = V.find((row,ix)=>ix>0 && String(row[iId]).trim()===String(solicitudId).trim());
  return r ? Number(r[iSal])||0 : 0;
}

function mesesRestantesBySolicitud_(solicitudId){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Calendario_Cuotas');
  if (!sh) return 0;
  const rows = sh.getDataRange().getValues().slice(1)
    .filter(r => String(r[1]).trim()===String(solicitudId).trim() && Number(r[6])>0);
  return rows.length; // nº de cuotas pendientes
}

function cuotaActualBySolicitud_(solicitudId){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Calendario_Cuotas');
  if (!sh) return 0;
  const rows = sh.getDataRange().getValues().slice(1)
    .filter(r => String(r[1]).trim()===String(solicitudId).trim() && Number(r[6])>0);
  if (!rows.length) return 0;
  return Number(rows[0][3]) || 0; // col "Pago"
}

function pvCapacidad_(deltaCuota, tasaPeriodo, n){
  if (!n || n<=0) return 0;
  if (!tasaPeriodo) return deltaCuota * n;
  return deltaCuota * ( (1 - Math.pow(1+tasaPeriodo, -n)) / tasaPeriodo );
}
// Devuelve la próxima quincena "exacta" (15 o 30) desde 'd'.
// Si el mes no tiene 30 (Feb), se usa el último día de ese mes.
function nextQuincenaDate_(d, anchors = [15, 30]) {
  d = new Date(d);
  const y = d.getFullYear(), m = d.getMonth();
  const day = d.getDate();

  const a1 = anchors[0] || 15;
  const a2raw = anchors[1] || 30;
  const a2 = Math.min(a2raw, lastDayOfMonth_(y, m)); // 30 -> 28/29 en Feb

  if (day < a1) {
    return new Date(y, m, a1);
  }
  if (day < a2) {
    return new Date(y, m, a2);
  }
  // si estamos en/a después de la segunda quincena, saltar a 15 del mes siguiente
  const y2 = (m === 11) ? y + 1 : y;
  const m2 = (m + 1) % 12;
  return new Date(y2, m2, anchors[0] || 15);
}

function lastDayOfMonth_(y, m) {
  return new Date(y, m + 1, 0).getDate(); // 0 -> último día del mes anterior
}

// Construye la serie de fechas quincenales a partir de 'firstDue' para N cuotas.
function buildQuincenaDates_(firstDue, n, anchors = [15, 30]) {
  const dates = [];
  let cur = new Date(firstDue);
  for (let i = 0; i < n; i++) {
    dates.push(new Date(cur));
    cur = nextQuincenaFrom_(cur, anchors);
  }
  return dates;
}

// Dada una fecha que ya cae en 15 o 30/28-29, retorna la siguiente quincena.
function nextQuincenaFrom_(d, anchors = [15, 30]) {
  const y = d.getFullYear(), m = d.getMonth();
  const day = d.getDate();
  const a1 = anchors[0] || 15;
  const a2raw = anchors[1] || 30;
  const a2 = Math.min(a2raw, lastDayOfMonth_(y, m));

  if (day === a1) {
    // 15 -> 30 (o último del mes)
    return new Date(y, m, a2);
  }
  // 30/28/29 -> 15 del mes siguiente
  const y2 = (m === 11) ? y + 1 : y;
  const m2 = (m + 1) % 12;
  return new Date(y2, m2, a1);
}

// Reemplaza la columna de FECHA del 'schedule' con fechas quincenales ancladas.
// idxFecha es el índice de columna de la fecha en cada fila del schedule (por defecto 1).
function alignScheduleToQuincena_(schedule, firstDue, idxFecha = 1, anchors = [15, 30]) {
  const n = schedule.length;
  const dates = buildQuincenaDates_(firstDue, n, anchors);
  for (let i = 0; i < n; i++) {
    // Asegúrate que el schedule guarda Date en esa columna
    schedule[i][idxFecha] = dates[i];
  }
  return schedule;
}
function markPreviousLoansRefin_(solicitudId, newLoanId) {
  const ss  = SpreadsheetApp.openById(MASTER_ID);
  const shL = ss.getSheetByName('Loans');
  if (!shL || shL.getLastRow() < 2) return;

  const lastCol = shL.getLastColumn();
  const head = shL.getRange(1,1,1,lastCol).getDisplayValues()[0];
  const H    = head.map(h => String(h).toLowerCase().trim());

  let iLoan   = H.indexOf('loan_id');
  let iSol    = H.indexOf('solicitud_id');
  let iStatus = H.indexOf('status');

  // Asegura columnas necesarias
  if (iStatus < 0) {
    iStatus = H.length;
    shL.getRange(1, iStatus + 1).setValue('Status');
  }
  let iClosedReason = H.indexOf('closed_reason');
  if (iClosedReason < 0) {
    iClosedReason = shL.getLastColumn() + 1;
    shL.getRange(1, iClosedReason).setValue('closed_reason');
  }

  const lastRow = shL.getLastRow();
  const vals = shL.getRange(2, 1, lastRow - 1, shL.getLastColumn()).getDisplayValues();

  const wantId     = _canonId_(solicitudId);
  const newLoanStr = String(newLoanId || '').trim();

  for (let r = 0; r < vals.length; r++) {
    const rowIdx     = r + 2; // hoja (1-based)
    const rowLoanId  = iLoan > -1 ? String(vals[r][iLoan] || '').trim() : '';
    const rowSolId   = _canonId_(vals[r][iSol]);

    if (rowSolId !== wantId) continue;
    if (newLoanStr && rowLoanId === newLoanStr) continue; // no tocar el recién creado

    // Cerrar como PAID y anotar motivo
    shL.getRange(rowIdx, iStatus + 1).setValue('PAID');
    shL.getRange(rowIdx, iClosedReason).setValue('REFINANCE');
  }

  Logger.log('✅ Loans previos cerrados como PAID (closed_reason=REFINANCE) para %s', solicitudId);
}


