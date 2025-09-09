// ——— MAESTRO ———
// Devuelve meta de retanqueo si aplica, pero NO escribe "retanqueo" en HR_verified.
function ensureRetanqueoBySaldo_(solicitudId){
  const meta = (typeof retanqueoMeta_ === 'function')
    ? (retanqueoMeta_(solicitudId) || {tipo:'nuevo'})
    : {tipo:'nuevo'};
  // 🔒 sin side-effect de escritura en HR_verified
  return meta;
}




/** =============== Ciclos R_tag (estables) =============== **/
function _nextRtagFor_(ss, solicitudId){
  const shL = ss.getSheetByName('Loans');
  if (!shL || shL.getLastRow()<2) return 'R1';
  const V = shL.getDataRange().getDisplayValues();
  const H = V[0].map(h=>String(h).toLowerCase().trim());
  const iSol = H.indexOf('solicitud_id'), iRtag = H.indexOf('r_tag');
  if (iSol < 0 || iRtag < 0) return 'R1';
  let maxN = 0;
  for (let r=1;r<V.length;r++){
    if (String(V[r][iSol]).trim() === String(solicitudId).trim()){
      const m = /^R(\d+)$/.exec(String(V[r][iRtag]||'').trim());
      if (m) maxN = Math.max(maxN, parseInt(m[1],10));
    }
  }
  return 'R' + (maxN + 1);
}
/** Reserva (idempotente) el próximo R_tag y lo escribe en HR_verified solo si está vacío. */
function _getOrReserveRtag_(ss, solicitudId){
  const idKey = _canonId_(solicitudId);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log('⏳ _getOrReserveRtag_: lock ocupado; solo calculo sin escribir');
    return retanqueoNextRtagNoWrite_(ss, idKey);
  }
  try{
    const sh = ss.getSheetByName('HR_verified') || ss.getSheetByName('HR_VERIFIED');
    if (!sh || sh.getLastRow() < 2) return 'R1';

    const Hn = _hdr_(sh).map(_normHeader_);
    const iId   = Math.max(Hn.indexOf('solicitud_id'), Hn.indexOf('solicitud id'));
    let   iRtag = Hn.indexOf('r_tag');
    if (iId < 0) return 'R1';

    const n  = sh.getLastRow() - 1;
    const lc = sh.getLastColumn();
    const V  = sh.getRange(2, 1, n, lc).getDisplayValues();

    for (var r = 0; r < n; r++){
      if (_canonId_(V[r][iId]) === idKey){
        const cur = (iRtag > -1) ? String(V[r][iRtag] || '').trim().toUpperCase() : '';
        if (cur) return cur; // ya existía

        const next = retanqueoNextRtagNoWrite_(ss, idKey);
        if (iRtag < 0) iRtag = _ensureHRcol_(sh, 'R_tag');
        sh.getRange(r + 2, iRtag + 1).setValue(next);
        SpreadsheetApp.flush();
        return next;
      }
    }
    // No encontré fila en HR para ese id → solo calculo sin escribir
    return retanqueoNextRtagNoWrite_(ss, idKey);
  } finally {
    try { lock.releaseLock(); } catch(_){}
  }
}

/** Lee/crea columna Processed_R_tag y verifica si el ciclo ya fue marcado. */
function _isCycleProcessed_(shHR, row1, rtag){
  const iProc = _ensureHRcol_(shHR, 'Processed_R_tag');
  const val   = String(shHR.getRange(row1, iProc+1).getDisplayValue() || '').trim().toUpperCase();
  if (!val) return false;
  const want  = String(rtag || '').trim().toUpperCase();
  return val === 'YES' || (want && val === want);
}

/** Marca el ciclo como procesado. 
 *  Si prefieres guardar el R_tag exacto en vez de 'YES', cambia a: setValue(String(rtag||'YES')).
 */
function _markCycleProcessed_(shHR, row1, rtag){
  const iProc = _ensureHRcol_(shHR, 'Processed_R_tag');
  shHR.getRange(row1, iProc+1).setValue('YES');
}

/** =============== Loans: columna/tag R_tag =============== **/
function _ensureLoansRtagCol_(ss){
  const shL = ss.getSheetByName('Loans'); if (!shL) return;
  const H = shL.getRange(1,1,1,shL.getLastColumn()).getDisplayValues()[0].map(h=>String(h).toLowerCase().trim());
  if (H.indexOf('r_tag')===-1) shL.getRange(1, shL.getLastColumn()+1).setValue('R_tag');
}
function _tagLastLoanForId_(ss, solicitudId, rtag){
  if (!rtag) return;
  const shL = ss.getSheetByName('Loans');
  if (!shL || shL.getLastRow()<2) return;
  const V = shL.getDataRange().getDisplayValues();
  const H = V[0].map(h=>String(h).toLowerCase().trim());
  const iSol = H.indexOf('solicitud_id');
  let   iTag = H.indexOf('r_tag');
  if (iSol < 0) return;
  if (iTag < 0) { iTag = H.length; shL.getRange(1, iTag+1).setValue('R_tag'); }
  for (let r=V.length-1; r>=1; r--){
    if (String(V[r][iSol]).trim()===String(solicitudId).trim()){
      shL.getRange(r+1, iTag+1).setValue(rtag);
      break;
    }
  }
}

/** =============== Retanqueo = monto(saldo pendiente) + req_amt =============== **/
function _parseNum_(x){
  if (x===null || x===undefined) return NaN;
  let s = String(x).trim();
  if (!s) return NaN;
  s = s.replace(/[^\d.,-]/g,'');
  if (s.includes(',') && s.includes('.')){
    s = (s.lastIndexOf(',') > s.lastIndexOf('.')) ? s.replace(/\./g,'').replace(',', '.') : s.replace(/,/g,'');
  } else if (s.includes(',')) s = s.replace(',', '.');
  const n = parseFloat(s);
  return Number.isFinite(n) ? n : NaN;
}

function _getReqAmtFromHR_(shHR, row1based){
  const H = shHR.getRange(1,1,1,shHR.getLastColumn()).getDisplayValues()[0].map(h=>String(h).toLowerCase().trim());
  const iReq = H.indexOf('req_amt');
  if (iReq < 0) return 0;
  const v = _parseNum_(shHR.getRange(row1based, iReq+1).getDisplayValue());
  return Number.isFinite(v) ? v : 0;
}

function _latestActiveLoan_(ss, solicitudId){
  const shL = ss.getSheetByName('Loans'); if (!shL || shL.getLastRow()<2) return null;
  const V = shL.getDataRange().getDisplayValues();
  const H = V[0].map(h=>String(h).toLowerCase().trim());
  const iSol = H.indexOf('solicitud_id'), iLoan = H.indexOf('loan_id'), iSt = H.indexOf('status');
  if (iSol<0 || iLoan<0) return null;
  for (let r=V.length-1; r>=1; r--){
    if (String(V[r][iSol]).trim()===String(solicitudId).trim()){
      const st = String(iSt>-1 ? V[r][iSt] : '').toUpperCase();
      if (/^(PENDING_EMAIL|ACCEPTED|SIGNED|DISBURSED|ACTIVE|PAID)$/.test(st)) {
        return { row:r+1, loanId:String(V[r][iLoan]).trim(), status:st };
      }
    }
  }
  return null;
}

function _outstandingFromCalendario_(ss, loanId){
  const sh = ss.getSheetByName('Calendario_Cuotas');
  if (!sh || sh.getLastRow()<2) return 0;
  const V = sh.getDataRange().getDisplayValues();
  const H = V[0].map(h=>String(h).toLowerCase().trim());
  const iLoan = H.indexOf('loan_id');
  const iSaldo= H.findIndex(h => /(saldo.*pendiente|saldo)$/.test(h)); // flexible
  if (iLoan<0) return 0;

  // Preferir columna de saldo si existe
  if (iSaldo > -1){
    let last = 0;
    for (let r=1;r<V.length;r++){
      if (String(V[r][iLoan]).trim()===String(loanId).trim()){
        const n = _parseNum_(V[r][iSaldo]);
        if (Number.isFinite(n)) last = n; // tomar el más reciente
      }
    }
    return Math.max(0, last);
  }

  // Fallback: suma capital no pagado si no hay "saldo"
  const iPaid = H.findIndex(h => /(pagado|estado|status)/.test(h));
  const iCap  = H.findIndex(h => /(abono.*capital|capital|principal)/.test(h));
  if (iCap < 0) return 0;
  let sum = 0;
  for (let r=1;r<V.length;r++){
    if (String(V[r][iLoan]).trim()!==String(loanId).trim()) continue;
    const paid = iPaid>-1 ? String(V[r][iPaid]).toUpperCase().trim() : '';
    if (!/^(SI|PAGADO|PAID)$/.test(paid)){
      const n = _parseNum_(V[r][iCap]);
      if (Number.isFinite(n)) sum += n;
    }
  }
  return Math.max(0, sum);
}

/** Canary para ver el patch cargado */
function _retanqueoPatchCanary_(){ Logger.log('retanqueo_patch OK'); }

/** ===================== HR VERIFIED: Desactivar flags Processed_* ===================== **/
/** Kill-switch: no crear ni escribir columnas Processed_New / Processed_R_tag */
const HR_FLAGS_OFF = true;

/** Reemplazo seguro de _ensureHRcol_:
 *  - para 'processed_*' NO crea la columna; sólo devuelve índice si ya existe
 *  - para el resto funciona normal (sí puede crear, p.ej. 'R_tag' o 'req_amt_add')
 */
function _ensureHRcol_(sh, wanted) {
  const key = String(wanted).toLowerCase().trim();
  const hdr = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0]
               .map(h => String(h).toLowerCase().trim());
  let idx = hdr.indexOf(key);

  if (HR_FLAGS_OFF && (key === 'processed_new' || key === 'processed_r_tag')) {
    return idx; // si no existe, se queda en -1 y NO la creamos
  }

  if (idx === -1) {                      // comportamiento normal para otras columnas
    idx = hdr.length;
    sh.getRange(1, idx+1).setValue(wanted);
  }
  return idx; // 0-based
}

/** No-op: nunca escribir marcas Processed_* */
function _markCycleProcessed_(shHR, row1based, rtag) { /* intencionalmente vacío */ }
function _markNewProcessed_(shHR, row1based) { /* intencionalmente vacío */ }

/** Lectura "procesado": basada en Loans+R_tag (no flags).
 *  Si ya existe un Loan con ese (Solicitud_ID, R_tag) en estado PENDING_EMAIL o posterior,
 *  consideramos el ciclo procesado para efectos de saltos.
 */
function _isCycleProcessed_(shHR, row1based, rtag) {
  try {
    if (!rtag) return false;
    const ss  = shHR.getParent();
    const hdr = shHR.getRange(1,1,1,shHR.getLastColumn()).getDisplayValues()[0]
                  .map(h => String(h).toLowerCase().trim());
    const iId = hdr.indexOf('solicitud_id');
    if (iId < 0) return false;
    const solicitudId = String(shHR.getRange(row1based, iId+1).getDisplayValue()).trim();
    return _alreadyHasLoanForCycle_(ss, solicitudId, rtag);  // tu helper existente
  } catch (_) {
    return false;
  }
}

