/** === Canon de encabezados para la hoja "Solicitudes" === */
function ensureSolicitudesHeader_(shSolicitudes){
  const CANON = [
    'Solicitud_ID','timestamp','email','Salario','req_amt','empresa',
    'fecha inicio de contrato actual','tiempo en la empresa','Status','tipo_solicitud','R_tag'
  ];
  if (!shSolicitudes) return;

  // 1) Si no hay nada, crea encabezado canónico
  if (shSolicitudes.getLastRow() === 0) {
    shSolicitudes.appendRow(CANON);
    Logger.log('🧩 Solicitudes: encabezado creado');
    return;
  }

  // 2) Borra columnas indebidas (riesgo y desempeño) si están presentes
  const lc = shSolicitudes.getLastColumn();
  const headNow = shSolicitudes.getRange(1,1,1,lc).getDisplayValues()[0];
  const headL   = headNow.map(h => String(h).toLowerCase().trim());

  const toDelete = [];
  headL.forEach((h, idx) => {
    if (/riesgo.*1.*10/.test(h) || /desempe(?:n|ñ)o.*1.*5/.test(h)) toDelete.push(idx+1); // 1-based
  });
  toDelete.sort((a,b)=>b-a).forEach(c => shSolicitudes.deleteColumn(c));
  if (toDelete.length) Logger.log(`🧹 Solicitudes: columnas eliminadas → ${toDelete.length}`);

  // 3) Asegura que existan al menos CANON.length columnas
  const lc2 = shSolicitudes.getLastColumn();
  if (lc2 < CANON.length) {
    shSolicitudes.insertColumnsAfter(lc2, CANON.length - lc2);
  }

  // 4) Escribe encabezado canónico (no reordena columnas, solo renombra las primeras N)
  shSolicitudes.getRange(1,1,1,CANON.length).setValues([CANON]);
  Logger.log('✅ Solicitudes: encabezado asegurado');
}
/** Lee el estado de verificación desde HR_verified.
 *  Firma flexible:
 *   - _readVerifiedStatus_(rec)                  → rec con campos {solicitud_id, ...}
 *   - _readVerifiedStatus_(ss, solicitudId)      → ss: Spreadsheet, id: string
 *  Devuelve el string crudo (p.ej. 'VERIFIED', 'VERIFICADO', 'YES', 'PENDING_HR', etc.) o ''.
 */
function _readVerifiedStatus_(a, b){
  try{
    // ===== Resolver (ss, id) y (rec)  =====
    let ss = null, solicitudId = '';
    if (a && typeof a.getId === 'function') {         // (ss, id)
      ss = a;
      solicitudId = String(b||'').trim();
    } else if (a && typeof a === 'object') {          // (rec)
      const rec = a;
      solicitudId = String(rec.solicitud_id || rec['Solicitud_ID'] || rec['solicitud id'] || '').trim();
      ss = SpreadsheetApp.openById(MASTER_ID);
    } else if (typeof a === 'string') {               // (id)
      ss = SpreadsheetApp.openById(MASTER_ID);
      solicitudId = String(a||'').trim();
    }

    if (!ss || !solicitudId) return '';

    // Canon para comparar IDs
    const canon = (typeof _canonId_==='function') ? _canonId_(solicitudId) : solicitudId.toUpperCase();

    // HR_verified
    const sh = ss.getSheetByName('HR_verified');
    if (!sh || sh.getLastRow() < 2) return '';

    const H = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0]
               .map(h => String(h).toLowerCase().trim());
    const iId  = Math.max(H.indexOf('solicitud_id'), H.indexOf('solicitud id'));
    // admite 'verificado' / 'verified' / 'status'
    let iVer = H.indexOf('verificado');
    if (iVer < 0) iVer = H.indexOf('verified');
    if (iVer < 0) iVer = H.indexOf('status');
    if (iId < 0 || iVer < 0) return '';

    const V = sh.getRange(2,1, sh.getLastRow()-1, sh.getLastColumn()).getDisplayValues();
    for (let r=0; r<V.length; r++){
      const got = (typeof _canonId_==='function') ? _canonId_(V[r][iId]) : String(V[r][iId]).trim().toUpperCase();
      if (got === canon) return String(V[r][iVer]||'').trim();
    }
    return '';
  } catch(e){
    Logger.log('⚠️ _readVerifiedStatus_ error: ' + e);
    return '';
  }
}

/** Normalizador booleano reutilizable */
function _isVerifiedAny_(v){
  const t = String(v||'').trim().toUpperCase();
  return t==='VERIFIED'||t==='VERIFICADO'||t==='YES'||t==='SI'||t==='APPROVED'||t==='1'||t==='OK';
}
