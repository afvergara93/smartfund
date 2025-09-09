/*********************************************************
 * Envío de correo con CTA a ZAPSIGN + Calendario adjunto
 * Versión: correo_firma.gs — v3.11 (2025-08-24)
 *********************************************************/

/** Utilidad pequeña para normalizar strings */
const _norm = s => String(s || '').trim();

/** Lee email y empresa desde Solicitudes */
function _getEmailYEmpresaPorSolicitud_(ss, solicitudId) {
  const sh = ss.getSheetByName('Solicitudes');
  if (!sh || sh.getLastRow() < 2) return { email: '', empresa: '' };

  const vals = sh.getDataRange().getValues();
  const hdr  = vals[0].map(x => String(x).toLowerCase().trim());
  const iId  = hdr.indexOf('solicitud_id');
  let   iEm  = hdr.indexOf('email');
  if (iEm < 0) iEm = hdr.findIndex(h => /correo|e-?mail/.test(h)); // tolerante
  const iEmp = hdr.indexOf('empresa');

  if (iId < 0) return { email: '', empresa: '' };

  const row = vals.find((r, ix) => ix > 0 && _norm(r[iId]) === _norm(solicitudId));
  return {
    email: row && iEm  > -1 ? _norm(row[iEm])  : '',
    empresa: row && iEmp > -1 ? _norm(row[iEmp]) : ''
  };
}

/** Carga parámetros como diccionario desde hoja Parámetros */
function _loadParamsDict_(ss) {
  const sh = ss.getSheetByName('Parámetros');
  if (!sh) throw new Error("No existe hoja 'Parámetros' en Maestro");
  const vals = sh.getDataRange().getValues();
  const dict = {};
  for (let i = 1; i < vals.length; i++) {
    const k = _norm(vals[i][0]);
    if (k) dict[k] = vals[i][1];
  }
  return dict;
}

/** Busca la última fila de Loans por solicitudId y devuelve info + índices */
function _getLoanBySolicitud_(ss, solicitudId) {
  const sh = ss.getSheetByName('Loans');
  if (!sh || sh.getLastRow() < 2) throw new Error("Hoja 'Loans' está vacía");

  const vals = sh.getDataRange().getValues();
  const h = vals[0].map(x => String(x).toLowerCase().trim());
  const iSol  = h.indexOf('solicitud_id');
  const iLoan = h.indexOf('loan_id');
  const iEmpl = h.indexOf('employee_email');
  const iStat = h.indexOf('status');

  if (iSol < 0 || iLoan < 0) {
    throw new Error("Hoja 'Loans' sin columnas obligatorias: solicitud_id / loan_id");
  }

  let idx = -1;
  for (let r = 1; r < vals.length; r++) {
    if (_norm(vals[r][iSol]) === _norm(solicitudId)) idx = r; // se queda con la última
  }
  if (idx === -1) throw new Error('No hay Loans para ' + solicitudId);

  return {
    sh,
    vals,
    header: h,
    rowIdx: idx,
    loanId: _norm(vals[idx][iLoan]),
    employeeEmail: iEmpl > -1 ? _norm(vals[idx][iEmpl]) : '',
    iStatus: iStat
  };
}
/** ===== Calendario en PDF — robusto: fecha desde “Fecha”, o desde “Pago” (si es fecha), o desde “Nº”; fallback 15/30 ===== */
function generarCalendarioPDF_(loanId) {
  if (!loanId) throw new Error('Falta loanId');
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Calendario_Cuotas')
            || ss.getSheetByName('CALENDARIO_CUOTAS')
            || ss.getSheetByName('Calendario');
  if (!sh) throw new Error('No encuentro la hoja "Calendario_Cuotas".');

  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2) throw new Error('Calendario vacío.');

  // Encabezados (display)
  const HDR = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(h => String(h||'').toLowerCase().trim());
  const idx = (nameOrRe) => (nameOrRe instanceof RegExp ? HDR.findIndex(h => nameOrRe.test(h)) : HDR.indexOf(String(nameOrRe).toLowerCase()));
  const iLoan  = idx('loan_id');
  const iNro = HDR.findIndex(h =>
  /^(nro|n[º°]|no|n\.)$/.test(h) || /^n[ou]mero/.test(h)
    );
  const iCap   = HDR.findIndex(h => /capital/.test(h));
  const iInt   = HDR.findIndex(h => /inter[eé]s/.test(h));
  const iSaldo = HDR.findIndex(h => /saldo|balance/.test(h));

  if (iLoan < 0 || iCap < 0 || iInt < 0 || iSaldo < 0) {
    throw new Error('Faltan columnas mínimas (loan_id, capital, interés, saldo).');
  }

  // Candidatas a columna de FECHA por cabecera
  let iFecha = HDR.findIndex(h => /\b(fecha|date|venci|due)\b/.test(h));
  // Si no hay algo que parezca “fecha”, probamos con “pago” SOLO si sus celdas parecen fecha.
  if (iFecha < 0) {
    const iPagoMaybeFecha = HDR.findIndex(h => /^pago\b|^payment\b/.test(h));
    if (iPagoMaybeFecha > -1 && _colLooksLikeDate_(sh, iPagoMaybeFecha, iLoan, loanId, lastRow)) {
      iFecha = iPagoMaybeFecha; // “Pago” en tu hoja son fechas ✔️
    }
  }

  // Matriz cruda + display
  const V  = sh.getRange(1,1,lastRow,lastCol).getValues();
  const VD = sh.getRange(1,1,lastRow,lastCol).getDisplayValues();
  const tz = Session.getScriptTimeZone() || 'America/Panama';

  const items = [];
  for (let r = 1; r < lastRow; r++) {
    if (String(V[r][iLoan]).trim() !== String(loanId).trim()) continue;

    const capital = _num_(V[r][iCap], VD[r][iCap]);
    const interes = _num_(V[r][iInt], VD[r][iInt]);
    const pago    = _round2_(capital + interes);  // 🔒 pago = cap + int

    const saldo   = _round2_(_num_(V[r][iSaldo], VD[r][iSaldo]));

    // Nº
    let nro = (iNro > -1 ? String(VD[r][iNro] || V[r][iNro] || '').trim() : '');
    let nroNum = _parseNo_(nro);
    if (nroNum == null) nroNum = items.length + 1;

    // Fecha (1) desde columna fecha (o “Pago” si contenía fechas)
    let fechaTxt = '';
    if (iFecha > -1) {
      fechaTxt = _dateAsText_(V[r][iFecha], VD[r][iFecha], tz);
    }
    // Fecha (2) desde “Nº” combinado “1 – yyyy-mm-dd”
    if (!fechaTxt && iNro > -1) {
      const parsed = _parseNoFechaFromCombined_(String(VD[r][iNro] || V[r][iNro] || ''));
      if (parsed.fechaStr) fechaTxt = _dateAsText_(null, parsed.fechaStr, tz);
    }

    items.push({ nro: nroNum, fecha: fechaTxt || '', pago, capital, interes, saldo });
  }
  if (!items.length) throw new Error('No hay filas de calendario para loanId=' + loanId);

  // Relleno SOLO donde falte fecha → plan 15/30 partiendo del primer ancla real que encontremos
  const needFill = items.filter(x => !x.fecha).length;
  if (needFill > 0) {
    // ancla: primera fecha válida encontrada, si hay; si no, hoy
    const firstDate = (function(){
      for (const x of items) {
        const d = _parseTextDate_(x.fecha);
        if (d) return d;
      }
      return new Date();
    })();
    const plan = _fechasPlan15y30_(firstDate, items.length);
    items.forEach((x, i) => { if (!x.fecha) x.fecha = Utilities.formatDate(plan[i], tz, 'dd/MM/yyyy'); });
  }

  // HTML → PDF
  const html = _renderCalendarHtml_(items, loanId);
  const blob = Utilities.newBlob(html, 'text/html', 'Cuotas_'+loanId+'.html').getAs('application/pdf');
  blob.setName('Cuotas_'+loanId+'.pdf');
  return blob;

  // ===== Helpers locales (solo lectura, NO tocan la hoja) =====
  function _round2_(n){ return Math.round((Number(n)||0)*100)/100; }
  function _num_(raw, disp){
    if (typeof raw === 'number' && isFinite(raw)) return raw;
    const s0 = String(raw ?? disp ?? '').trim(); if (!s0) return 0;
    let t = s0.replace(/[^\d,.\-]/g,'');
    const lastComma = t.lastIndexOf(','), lastDot = t.lastIndexOf('.');
    if (lastComma > -1 || lastDot > -1) {
      const decPos = Math.max(lastComma, lastDot);
      const intPart = t.slice(0, decPos).replace(/[.,]/g,'');
      const decPart = t.slice(decPos+1).replace(/[^\d]/g,'');
      t = intPart + '.' + decPart;
    }
    const n = parseFloat(t); return isFinite(n) ? n : 0;
  }
  function _dateAsText_(raw, disp, tz){
    // Date nativo
    if (raw instanceof Date && !isNaN(raw)) return Utilities.formatDate(raw, tz, 'dd/MM/yyyy');
    // Serial hoja
    if (typeof raw === 'number' && isFinite(raw) && raw > 0) {
      const epoch = new Date(1899,11,30);
      const d = new Date(epoch.getTime() + Math.round(raw*24*3600*1000));
      return Utilities.formatDate(d, tz, 'dd/MM/yyyy');
    }
    // Parse texto
    const s = String(disp||'').trim(); if (!s) return '';
    const m1 = s.match(/\b(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})\b/);
    if (m1) { const d = new Date(+m1[1], +m1[2]-1, +m1[3]); return isNaN(d)?'':Utilities.formatDate(d, tz, 'dd/MM/yyyy'); }
    const m2 = s.match(/\b(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})\b/);
    if (m2) { const y = (+m2[3] < 100 ? 2000+ +m2[3] : +m2[3]); const d = new Date(y, +m2[2]-1, +m2[1]); return isNaN(d)?'':Utilities.formatDate(d, tz, 'dd/MM/yyyy'); }
    return ''; // si es otro texto, lo consideramos vacío para poder aplicar 15/30
  }
  function _parseTextDate_(s){
    const tz = Session.getScriptTimeZone() || 'America/Panama';
    const m = String(s||'').match(/\b(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})\b/);
    if (m) { const y = (+m[3] < 100 ? 2000+ +m[3] : +m[3]); const d = new Date(y, +m[2]-1, +m[1]); return isNaN(d)?null:d; }
    return null;
  }
  function _parseNo_(s){
    const m = String(s||'').match(/\b(\d{1,3})\b/);
    return m ? Number(m[1]) : null;
  }
  function _parseNoFechaFromCombined_(s){
    const txt = String(s||'');
    const numM = txt.match(/\b(\d{1,3})\b/);
    const fechaM = txt.match(/\b(\d{4}[\/\-.]\d{1,2}[\/\-.]\d{1,2}|\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4})\b/);
    return { nro: numM ? Number(numM[1]) : null, fechaStr: fechaM ? fechaM[1] : '' };
  }
  function _colLooksLikeDate_(sheet, colIdx, iLoan, loanId, lastRow){
    // mira algunas filas del loan y decide si “se ven” fechas
    let seen = 0, looks = 0;
    const vals = sheet.getRange(2, colIdx+1, lastRow-1, 1).getValues();
    const ids  = sheet.getRange(2, iLoan+1, lastRow-1, 1).getDisplayValues();
    for (let k=0; k<vals.length && seen<8; k++){
      if (String(ids[k][0]).trim() !== String(loanId).trim()) continue;
      seen++;
      const v = vals[k][0];
      if (v instanceof Date) { looks++; continue; }
      const s = String(v||'').trim();
      if (/\b(\d{4}[\/\-.]\d{1,2}[\/\-.]\d{1,2}|\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4})\b/.test(s)) looks++;
    }
    return seen>0 && looks>=Math.ceil(seen*0.6); // “parece fecha” en la mayoría
  }
  // Plan 15/30 sin tocar la hoja
  function _fechasPlan15y30_(baseDate, n){
    const out = [];
    let d = _prox15o30_(baseDate);
    for (let i=0;i<n;i++){ out.push(d); d = _nextAnchor_(d); }
    return out;
  }
  function _ultDiaMes_(y,m){ return new Date(y, m+1, 0).getDate(); }
  function _prox15o30_(d0){
    const d  = new Date(d0);
    const y  = d.getFullYear(), m = d.getMonth(), day = d.getDate();
    const ld = _ultDiaMes_(y,m);
    const a30 = Math.min(30, ld);
    if (day <= 14) return new Date(y, m, 15);
    if (day <= a30) return new Date(y, m, a30);
    return new Date(y, m+1, 15);
  }
  function _nextAnchor_(d){
    const y  = d.getFullYear(), m = d.getMonth();
    const ld = _ultDiaMes_(y,m);
    const a30 = Math.min(30, ld);
    return (d.getDate() === 15) ? new Date(y, m, a30) : new Date(y, m+1, 15);
  }
}
/** Lee totales de calendario para un loanId: intereses, pago total, Nº y fecha de la última cuota */
function _getScheduleStats_(loanId){
  if (!loanId) throw new Error('Falta loanId');
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Calendario_Cuotas')
            || ss.getSheetByName('CALENDARIO_CUOTAS')
            || ss.getSheetByName('Calendario');
  if (!sh || sh.getLastRow() < 2) throw new Error('Calendario vacío.');

  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  const V  = sh.getRange(1,1,lastRow,lastCol).getValues();
  const VD = sh.getRange(1,1,lastRow,lastCol).getDisplayValues();
  const H  = VD[0].map(h => String(h||'').toLowerCase().trim());

  const idx = (q) => (q instanceof RegExp ? H.findIndex(h => q.test(h)) : H.indexOf(String(q).toLowerCase()));
  const iLoan  = idx('loan_id');
  const iNo    = H.findIndex(h => /^(nro|n°|no)[\.\s]*$/.test(h) || /^n[º°]\.?$/.test(h) || h.startsWith('no') || /\bn(ú|u)mero\b/.test(h));
  const iPago  = H.findIndex(h => /^pago$|^cuota$|pago\s*total|total\s*pago/.test(h));
  const iCap   = H.findIndex(h => /capital|principal|amort/.test(h));
  const iInt   = H.findIndex(h => /inter[eé]s|interest/.test(h));
  const iFecha = H.findIndex(h => /\b(fecha|date|venci|due)\b/.test(h));

  if (iLoan < 0 || iCap < 0 || iInt < 0) throw new Error('Calendario sin columnas mínimas (loan_id, capital, interés).');

  let totalInteres = 0, totalPago = 0, lastNo = 0, lastDate = '';
  const tz = Session.getScriptTimeZone() || 'America/Panama';

  for (let r=1; r<lastRow; r++){
    if (String(V[r][iLoan]).trim() !== String(loanId).trim()) continue;

    const capital = _numSoft_(V[r][iCap], VD[r][iCap]);
    const interes = _numSoft_(V[r][iInt], VD[r][iInt]);
    const pago    = (iPago > -1) ? _numSoft_(V[r][iPago], VD[r][iPago]) : (capital + interes);

    totalInteres += interes;
    totalPago    += pago;

    // Nº
    let nro = (iNo > -1) ? String(VD[r][iNo] || V[r][iNo] || '').trim() : '';
    const n = _parseNo_(nro);
    lastNo = (n != null) ? n : (lastNo + 1);

    // fecha última
    if (iFecha > -1) {
      const ftxt = _asDateTxt_(V[r][iFecha], VD[r][iFecha], tz);
      if (ftxt) lastDate = ftxt;
    }
  }

  return {
    totalInteres: Math.round(totalInteres*100)/100,
    totalPago:    Math.round(totalPago*100)/100,
    ultimaCuotaNum: lastNo,
    fechaUltimaTxt: lastDate
  };

  function _numSoft_(raw, disp){
    if (typeof raw === 'number' && isFinite(raw)) return raw;
    let s = String(raw ?? disp ?? '').replace(/[^\d,.\-]/g,'').trim();
    if (!s) return 0;
    const c = s.lastIndexOf(','), d = s.lastIndexOf('.');
    if (c>-1 || d>-1){
      const p = Math.max(c,d);
      s = s.slice(0,p).replace(/[.,]/g,'') + '.' + s.slice(p+1).replace(/[^\d]/g,'');
    }
    const n = parseFloat(s);
    return isFinite(n) ? n : 0;
  }
  function _parseNo_(txt){ const m = String(txt||'').match(/\b(\d{1,3})\b/); return m ? Number(m[1]) : null; }
  function _asDateTxt_(raw, disp, tz){
    if (raw instanceof Date && !isNaN(raw)) return Utilities.formatDate(raw, tz, 'yyyy-MM-dd');
    const s = String(disp||'').trim();
    let m = s.match(/\b(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})\b/);
    if (m) { const d=new Date(+m[1],+m[2]-1,+m[3]); return isNaN(d)?'':Utilities.formatDate(d,tz,'yyyy-MM-dd'); }
    m = s.match(/\b(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})\b/);
    if (m) { const y=(+m[3]<100?2000+ +m[3]:+m[3]); const d=new Date(y,+m[2]-1,+m[1]); return isNaN(d)?'':Utilities.formatDate(d,tz,'yyyy-MM-dd'); }
    return '';
  }
}

/** Devuelve el Nº de cuotas desde la tabla “Reglas monto” según el monto aprobado */
function _getCuotasPorRegla_(monto){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Reglas monto') || ss.getSheetByName('Reglas_monto') || ss.getSheetByName('REGLAS MONTO');
  if (!sh || sh.getLastRow()<2) return NaN;
  const V = sh.getDataRange().getValues();
  const H = V[0].map(h => String(h||'').toLowerCase().trim());
  const iMin = H.findIndex(h => /\bmin\b/.test(h));
  const iMax = H.findIndex(h => /\bmax\b/.test(h));
  const iNum = H.findIndex(h => /cuotas?_num/.test(h));
  if (iMin<0 || iMax<0 || iNum<0) return NaN;

  const M = Number(monto);
  for (let r=1; r<V.length; r++){
    const lo = Number(V[r][iMin]); const hi = Number(V[r][iMax]);
    if (M >= lo && M <= hi) return Number(V[r][iNum]);
  }
  return NaN;
}

/** Extrae ID de spreadsheet desde una URL de Google Sheets. */
function _sheetIdFromUrl_(url){
  var m = String(url||'').match(/\/d\/([a-zA-Z0-9-_]+)/);
  return m ? m[1] : '';
}

/** Actualiza portal_trigger en MAESTRO y (si existe) en PORTAL. */
function setPortalTriggerStatusAll_(solicitudId, newStatus){
  newStatus = String(newStatus||'').toUpperCase().trim();
  try {
    // 1) MAESTRO (usa tu función existente, no se toca)
    try { if (typeof setPortalTriggerStatus_ === 'function') setPortalTriggerStatus_(solicitudId, newStatus); } catch(e){ Logger.log('pt maestro: '+e); }

    // 2) PORTAL (si hay parámetro)
    var ssM = SpreadsheetApp.openById(MASTER_ID);
    var P   = (typeof _loadParamsDict_==='function') ? _loadParamsDict_(ssM) : {};
    var portalId = String(P['PORTAL_SPREADSHEET_ID'] || _sheetIdFromUrl_(P['PORTAL_URL'])).trim();
    if (!portalId) return;

    var ssP = SpreadsheetApp.openById(portalId);
    var sh  = ssP.getSheetByName('portal_trigger') || ssP.getSheetByName('PORTAL_TRIGGER');
    if (!sh || sh.getLastRow()<2) return;

    var vals = sh.getDataRange().getValues();
    var H    = vals[0].map(function(h){ return String(h||'').toLowerCase().trim(); });
    var iId  = H.indexOf('solicitud_id');
    var iSt  = H.indexOf('status');
    var iAc  = H.indexOf('action');     // por compatibilidad
    var iUpd = H.indexOf('updated_at');

    if (iSt<0 && iAc<0){ iSt = H.length; sh.getRange(1,iSt+1).setValue('status'); }

    for (var r=1;r<vals.length;r++){
      if (String(vals[r][iId]).trim() === String(solicitudId).trim()){
        if (iSt>-1) sh.getRange(r+1, iSt+1).setValue(newStatus);
        if (iAc>-1) sh.getRange(r+1, iAc+1).setValue(newStatus);
        if (iUpd>-1) sh.getRange(r+1, iUpd+1).setValue(new Date());
        break;
      }
    }
  } catch(e){ Logger.log('portal_trigger both err: ' + e); }
}

/** Soft-update de estado en Loans (con sinónimos). */
function _setLoanStatusSoft_(solicitudId, candidate) {
  var ss  = SpreadsheetApp.openById(MASTER_ID);
  var shL = ss.getSheetByName('Loans');
  if (!shL || shL.getLastRow() < 2) return;

  function norm(s){
    s = String(s||'').toUpperCase().replace(/\s+/g,'_');
    // sinónimos
    s = s.replace('TRANSFERIR','ENVIAR_DINERO');
    return s;
  }
  var order = ['PENDING_EMAIL','EMAIL_SENT','AWAITING_SIGNATURE','VIEWED','SIGNED','ENVIAR_DINERO','READY_TO_DISBURSE','DISBURSED','CANCELED','REFUSED','FIRMA_FALLIDA'];
  function rank(s){ var n=norm(s); var i=order.indexOf(n); return i>=0?i:0; }

  var vals = shL.getDataRange().getValues();
  var hdr  = vals[0].map(function(h){ return String(h).toLowerCase().trim(); });
  var cSol = hdr.indexOf('solicitud_id');
  var cSta = hdr.indexOf('status');
  if (cSol<0) return;
  if (cSta<0) { cSta = hdr.length; shL.getRange(1, cSta+1).setValue('status'); }

  for (var r=1;r<vals.length;r++){
    if (String(vals[r][cSol]||'').trim() === String(solicitudId).trim()) {
      var cur = norm(vals[r][cSta]||'');
      var wanted = norm(candidate);
      if (rank(wanted) > rank(cur)) {
        shL.getRange(r+1, cSta+1).setValue(wanted);
      }
      break;
    }
  }
}
/**
 * Reprograma la columna FECHA del calendario a 15/30 empezando en el
 * siguiente 15 o 30 a partir de verifDate (por defecto, ahora).
 * - Idempotente: puedes llamarla varias veces.
 * - No toca importes: solo FECHA.
 */
function _retimeCalendarDates15_30_(loanId, verifDate) {
  if (!loanId) return;
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Calendario_Cuotas') ||
             ss.getSheetByName('CALENDARIO_CUOTAS') ||
             ss.getSheetByName('Calendario');
  if (!sh || sh.getLastRow() < 2) return;

  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  const Hdisp   = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(h => String(h||'').toLowerCase().trim());
  const Hraw    = sh.getRange(1,1,1,lastCol).getValues()[0];

  const iLoan  = Hdisp.indexOf('loan_id');
  const iFecha = Hdisp.findIndex(h => /(^|\b)fecha\b|(^|\b)date\b/.test(h));
  if (iLoan < 0 || iFecha < 0) return; // nada que hacer

  // Busca las filas del loanId (en orden de aparición)
  const V  = sh.getRange(1,1,lastRow,lastCol).getValues();
  const rowsIdx = [];
  for (let r = 1; r < lastRow; r++) {
    if (String(V[r][iLoan]).trim() === String(loanId).trim()) rowsIdx.push(r);
  }
  if (!rowsIdx.length) return; // no hay calendario para este loan

  // Verif date = ahora (o la que pases). Se alinea al próximo 15 o 30.
  const tz = Session.getScriptTimeZone() || 'America/Panama';
  const base = verifDate ? new Date(verifDate) : new Date();
  // Normaliza a medianoche local para evitar saltos por huso
  const baseLocal = new Date(Utilities.formatDate(base, tz, 'yyyy/MM/dd') + ' 00:00:00');

  function lastDayOfMonth(y, m) { return new Date(y, m+1, 0).getDate(); }
  function day15(y, m)         { return new Date(y, m, 15); }
  function day30orLast(y, m)   { return new Date(y, m, Math.min(30, lastDayOfMonth(y, m))); }

  // Primer vencimiento: si el día <=15 → 15 del mes; si >15 → 30 (o último si no hay 30)
  const by = baseLocal.getFullYear();
  const bm = baseLocal.getMonth();
  const bd = baseLocal.getDate();
  let first = (bd <= 15) ? day15(by, bm) : day30orLast(by, bm);
  const firstIs15 = (first.getDate() === 15);

  // Construye la secuencia mensual alternando 15/30
  const fechas = rowsIdx.map((_, k) => {
    const d = new Date(first); d.setMonth(first.getMonth() + k); // siguiente mes en cada cuota
    const y = d.getFullYear(), m = d.getMonth();
    const is15 = firstIs15 ? (k % 2 === 0) : (k % 2 === 1);
    return is15 ? day15(y, m) : day30orLast(y, m);
  });

  // Escribe SOLO la columna FECHA (en bloque)
  const out = fechas.map(f => [f]);
  const firstRow = rowsIdx[0] + 1; // a 1-based
  if (rowsIdx.length === 1) {
    sh.getRange(rowsIdx[0]+1, iFecha+1).setValue(out[0][0]);
  } else {
    // Podría no ser un bloque contiguo si hay intercaladas filas de otro loan; entonces escribimos por filas
    // Detecta si es bloque contiguo
    let isContiguous = true;
    for (let i = 1; i < rowsIdx.length; i++) if (rowsIdx[i] !== rowsIdx[i-1] + 1) { isContiguous = false; break; }
    if (isContiguous) {
      sh.getRange(rowsIdx[0]+1, iFecha+1, rowsIdx.length, 1).setValues(out);
    } else {
      rowsIdx.forEach((r, i) => sh.getRange(r+1, iFecha+1, 1, 1).setValues([[out[i][0]]]));
    }
  }
}

/** ====== FUNCIÓN CANÓNICA (v3.11) — Signatures-first, ZapSign dinámico, saludo con ID, sin portal ====== */
function enviarContratoYCuo(solicitudId) {
  const __VER__ = 'enviarContratoYCuo v3.11';
  try {
    if (!solicitudId) throw new Error('Falta solicitudId');
    const SID = String(solicitudId || '').trim();
    Logger.log(`✉️ ${__VER__} → ${solicitudId}`);

    // 1) Maestro
    const ss = SpreadsheetApp.openById(MASTER_ID);

    // 2) Parámetros
    const P = _loadParamsDict_(ss);
    const TPL_AUTH = String(P['AUTH_TEMPLATE_ID'] || '').trim(); // 

    // 3) Loan + email (Loans → fallback Solicitudes)
    const loanInfo = _getLoanBySolicitud_(ss, solicitudId);
    const loanId   = loanInfo.loanId;
    if (!loanId) throw new Error(`Loan sin loan_id para ${solicitudId}`);

    let toEmail = loanInfo.employeeEmail;
    const { email: emailSol, empresa } = _getEmailYEmpresaPorSolicitud_(ss, solicitudId);
    if (!toEmail) toEmail = emailSol;
    if (!toEmail || !String(toEmail).includes('@')) {
      throw new Error(`No encuentro email válido del empleado para ${solicitudId}`);
    }

    // 4) Reprogramar fechas a 15/30 según fecha de verificación (ahora) y generar PDF
     try {
     _retimeCalendarDates15_30_(loanId, new Date()); // SOLO ajusta la columna Fecha
     } catch (e) {
     Logger.log('⚠️ _retimeCalendarDates15_30_ noop: ' + e);
     }
     const calendarioPdfBlob = generarCalendarioPDF_(loanId); // lanza si falla
     Logger.log('📎 PDF generado OK (' + calendarioPdfBlob.getBytes().length + ' bytes)');

      // 4-bis) Stats del calendario (para contrato)
      const stats = _getScheduleStats_(loanId);  // { totalInteres, totalPago, ultimaCuotaNum, fechaUltimaTxt }

    // 6) Datos desde Loans
    const shLoans   = loanInfo.sh;
    const lastColL  = shLoans.getLastColumn();
    const headersLoansRaw = shLoans.getRange(1,1,1,lastColL).getDisplayValues()[0];
    const headersLoans = headersLoansRaw.map(h => String(h||'').trim().toLowerCase());
    const rowLoans  = shLoans.getRange(loanInfo.rowIdx + 1, 1, 1, lastColL).getValues()[0];

    const findL = (cands) => {
      for (const c of cands) {
        if (typeof c === 'string') {
          const i = headersLoans.indexOf(c.toLowerCase());
          if (i > -1) return i;
        } else if (c instanceof RegExp) {
          const i = headersLoans.findIndex(h => c.test(h));
          if (i > -1) return i;
        }
      }
      return -1;
    };
    const toNumber = (x, fallback = NaN) => {
      if (x === null || x === undefined) return fallback;
      let s = String(x).trim();
      if (!s) return fallback;
      s = s.replace(/[^\d.,-]/g, '');
      const hasComma = s.includes(','), hasDot = s.includes('.');
      if (hasComma && hasDot) {
        s = (s.lastIndexOf(',') > s.lastIndexOf('.'))
          ? s.replace(/\./g,'').replace(',', '.')
          : s.replace(/,/g,'');
      } else if (hasComma) {
        s = s.replace(',', '.');
      }
      const n = parseFloat(s);
      return Number.isFinite(n) ? n : fallback;
    };

    const iPrestamo = findL(['prestamo','préstamo','principal','monto']);
    const iTasa     = findL(['tasa','interes','interés']);
    const iCuotas   = findL(['cuotas', /cuotas?/, /nro[_\s-]*cuotas?/]);
    const iCuota    = findL(['cuota','quota', /^pago\s*mensual$/, /pago\s*mensual|monthly\s*payment/]);
    const iRetanq   = findL(['retanqueo', /re[-\s_]*tanqueo/]);
    const iRtagL    = findL(['r_tag','rtag']);

    let monto  = iPrestamo > -1 ? toNumber(rowLoans[iPrestamo]) : NaN;
    let tasa   = iTasa     > -1 ? toNumber(rowLoans[iTasa])     : NaN;
    let cuotas = iCuotas   > -1 ? toNumber(rowLoans[iCuotas])   : NaN;
    let cuota  = iCuota    > -1 ? toNumber(rowLoans[iCuota])    : NaN;
    if (Number.isFinite(tasa) && tasa > 1) tasa = tasa / 100;

    // 7) Fallback desde "Solicitudes" SOLO si falta algo
    const shSol = ss.getSheetByName('Solicitudes') || ss.getSheetByName('SOLICITUDES');
    if (!shSol) throw new Error('No se encontró la hoja "Solicitudes".');
    const headersSol   = shSol.getRange(1,1,1,shSol.getLastColumn()).getDisplayValues()[0];
    const headersSolLc = headersSol.map(h => String(h||'').toLowerCase().trim());
    const dataSol      = shSol.getRange(2,1,Math.max(shSol.getLastRow()-1,0), shSol.getLastColumn()).getValues();

    let idColIndex = headersSolLc.indexOf('solicitud_id');
    if (idColIndex === -1) idColIndex = headersSolLc.findIndex(h => h.includes('solicitud') && h.includes('id'));
    if (idColIndex === -1) throw new Error('No encuentro columna "Solicitud_ID" en "Solicitudes".');

    const rowSol = dataSol.find(r => String(r[idColIndex]).trim() === String(solicitudId).trim());
    if (!rowSol) throw new Error(`Solicitud ${solicitudId} no encontrada en "Solicitudes".`);

    const pickSol = (labels) => {
      for (const key of labels) {
        const i = headersSolLc.indexOf(key);
        if (i > -1) {
          const v = rowSol[i];
          if (v !== '' && v !== null && v !== undefined) return v;
        }
      }
      return null;
    };

    const nombreSolicitante = pickSol(['nombre completo','solicitante','nombre','nombre y apellido']) || 'Cliente';
    const empresaNorm       = pickSol(['empresa','compañía','company']) || empresa || '—';
    const emailDestino      = pickSol(['correo','email','correo electrónico','correo_electronico','mail']) || toEmail;
    const tipoSolLc         = String(pickSol(['tipo','tipo_solicitud','tipo final','tipo_final']) || '').toLowerCase().trim();

    if (!Number.isFinite(monto)  || monto  <= 0) {
      const iReqAmt = headersSolLc.indexOf('req_amt');
      if (iReqAmt > -1) monto = toNumber(rowSol[iReqAmt]);
    }
    if (!Number.isFinite(cuotas) || cuotas <= 0) cuotas = 6;
    if (!Number.isFinite(tasa))  tasa = 0.07;

    if (!Number.isFinite(cuota) || cuota <= 0) {
      cuota = Math.ceil((monto * (1 + tasa * cuotas)) / cuotas * 100) / 100;
    }
    // 4-ter) Cuotas por “Reglas monto” (después de resolver `monto`)
    let cuotasRegla = NaN;
    try {
    if (typeof _getCuotasPorRegla_ === 'function' && Number.isFinite(monto) && monto > 0) {
    cuotasRegla = _getCuotasPorRegla_(monto);
    }
    } catch (e) {
      Logger.log('⚠️ _getCuotasPorRegla_ falló: ' + e);
    }

    // 8) Retanqueo — solo si el tipo en Solicitudes realmente es retanqueo/refinanciamiento
    let isRetanqueo = (iRetanq > -1 && String(rowLoans[iRetanq]).toString().toUpperCase() === 'SI');
    let rtagLoan    = iRtagL  > -1 ? String(rowLoans[iRtagL] || '').trim() : '';
    const isRetanqueoBySolicitud = ['retanqueo','refinanciamiento'].includes(tipoSolLc);
    if (!isRetanqueoBySolicitud) { isRetanqueo = false; rtagLoan = ''; }

    let badgeStr = '';
    try {
      if (isRetanqueo) {
        if (typeof _retanqueoBadge_ === 'function') {
          badgeStr = _retanqueoBadge_(solicitudId) || '';
        } else {
          badgeStr = ` · Retanqueo ${rtagLoan || ''}`;
        }
      }
    } catch (_) {}
    // 9) Link de firma (CTA) — crea SIEMPRE desde Template DOCX dinámico
    let signUrl = '';
    try {
    const cedula = (function(){
    const cand = ['cedula','cédula','id','dpi','identificacion','identificación'];
    for (const key of cand) {
      const i = headersSolLc.indexOf(key);
      if (i > -1) return String(rowSol[i] || '').trim();
    }
    return '';
    })();

   const na = (typeof _splitNombreApellidos_ === 'function')
    ? _splitNombreApellidos_(nombreSolicitante)
    : { nombre: String(nombreSolicitante||'').split(/\s+/)[0]||'', apellidos: String(nombreSolicitante||'').split(/\s+/).slice(1).join(' ')||'' };

    const repCed  = String(_norm(P['ACREEDOR_REP_CEDULA'] || ''));
    const folioRP = String(_norm(P['ACREEDOR_FOLIO_RP'] || ''));

    const tz  = Session.getScriptTimeZone() || 'America/Panama';
    const hoy = new Date();
    const fecha_iso     = Utilities.formatDate(hoy, tz, 'yyyy-MM-dd');
    const fecha_literal = (typeof _fmtFechaLiteralEs_ === 'function') ? _fmtFechaLiteralEs_(hoy) : fecha_iso;
    const fecha_inicio  = fecha_iso;
    const fecha_limite  = Utilities.formatDate((typeof _addMonths_==='function'?_addMonths_(hoy, Number(cuotas||0)) : new Date(hoy.getFullYear(), hoy.getMonth()+Number(cuotas||0), hoy.getDate())), tz, 'yyyy-MM-dd');

    const montoLetras = (typeof _montoEnLetrasEs_ === 'function') ? _montoEnLetrasEs_(Number(monto||0)) : (Number(monto||0).toFixed(2)+' (en letras)');

    // Nombre/apellido robustos: si hay columnas separadas en Solicitudes, úsalas
(function ensureNombreApellidos(){
  const iNom = headersSolLc.indexOf('nombre');
  const iApe = headersSolLc.indexOf('apellido');
  if (iNom > -1 && iApe > -1) {
    na.nombre    = String(rowSol[iNom]||'').trim() || na.nombre;
    na.apellidos = String(rowSol[iApe]||'').trim() || na.apellidos;
  }
})();

// Totales para PRIMERA
const totalACobrar = (Number.isFinite(stats.totalPago) && stats.totalPago>0)
  ? stats.totalPago
  : (Number(monto||0) + Number(stats.totalInteres||0));

// Fecha límite corregida desde el calendario (si existe)
const fecha_limite_corr = stats.fechaUltimaTxt || fecha_limite;

const tplData = {
  solicitud_id : SID,
  acreedor_representante_cedula: repCed,
  acreedor_folio_rp: folioRP,

  // firma del deudor 100% dinámica
  nombre : na.nombre,
  apellido: na.apellidos,
  cedula : cedula,

  // montos/condiciones
  req_amt : Number(monto||0).toFixed(2),
  calc_monto_letras: montoLetras,

  // ⟵ NUEVO: lo que quieres para PRIMERA (un solo valor listo para imprimir)
  calc_monto_total_cobrar: fmtMoney_(totalACobrar),

  // ⟵ NUEVO: SEGUNDA usa cuotas por regla
  calc_cuotas_reglas: Number.isFinite(cuotasRegla) ? Number(cuotasRegla) : Number(cuotas||0),

  // por compatibilidad, también reflejamos en calc_termino_meses
  calc_termino_meses: Number.isFinite(cuotasRegla) ? Number(cuotasRegla) : Number(cuotas||0),

  fecha_inicio: fecha_inicio,
  num_cuotas : Number(cuotas||0),
  calc_frecuencia: 'mensuales',
  monto_cuota: Number(cuota||0).toFixed(2),

  // ⟵ TERCERA: fecha límite desde calendario
  calc_fecha_limite: fecha_limite_corr,

  // ⟵ NUEVO: también exponemos el Nº de la última cuota del calendario
  calc_ultima_cuota_num: stats.ultimaCuotaNum || Number(cuotas||0),

  calc_lugar_firma: String(_norm(P['CONTRACT_CITY'] || 'Ciudad de Panamá')),
  calc_fecha_firma_literal: fecha_literal,
  calc_fecha_firma_iso: fecha_iso,

  email: (emailDestino || toEmail || '').trim()
};


    // DOCX dinámico: usa SIEMPRE models/create-doc/
    var TEMPLATE_ID = String(P['CONTRACT_TEMPLATE_ID'] || '').trim();
    var signer = { name: nombreSolicitante, email: (emailDestino || toEmail) }
    var hook = String(P['SIGN_WEBHOOK_URL'] || '').trim();

    var resDocx = _zapCreateDoc_fromDocxTemplate_(TEMPLATE_ID, `Contrato RESUYA — ${SID}`, signer, tplData, hook);
    if (resDocx.code < 200 || resDocx.code >= 300) {
    throw new Error(`ZapSign DOCX ERROR ${resDocx.code}: ${resDocx.body}`);
    }

   // ① intenta url directa, ② arma desde signerToken, ③ consulta el doc por token
   var parsed = _zapExtractSignUrlOrId_(resDocx.body);
    signUrl = parsed.signUrl
         || (parsed.signerToken ? _zapBuildSignerUrl_(parsed.signerToken) : '')
         || _zapGetDocSignUrlById_(parsed.docId);

   if (!signUrl) throw new Error('No encontré sign_url en la respuesta de ZapSign.');
   // ── PATCH: anexar Autorización al mismo envelope (si hay template) ──
    try {
    const TPL_AUTH = String(P['AUTH_TEMPLATE_ID'] || '').trim();
    if (TPL_AUTH) {
    Logger.log('➕ anexando autorización via template ► tpl=%s', TPL_AUTH);

    // evita ReferenceError si tplData no está en este scope
    var tplDataAuth = (typeof tplData !== 'undefined' && tplData) ? tplData : {
      solicitud_id    : SID,
      NOMBRE_COMPLETO : nombreSolicitante,
      EMPRESA         : empresaNorm,
      MONTO           : String(Number(monto||0).toFixed(2)),
      CEDULA          : cedula
    };

    var extra = _zapUploadExtraFromTemplate_(parsed.docId, TPL_AUTH, tplDataAuth);
    var extraToken = extra && (extra.token || extra.id || extra.uuid);
    Logger.log('✅ autorización anexada: token=%s', extraToken || '∅');

    try { if (extraToken) _zapReorderEnvelope_(parsed.docId, [parsed.docId, extraToken]); }
    catch (eOrd) { Logger.log('⚠️ reorder no crítico: ' + eOrd); }

  } else {
    Logger.log('ℹ️ AUTH_TEMPLATE_ID no configurado: no se anexará autorización.');
  }
  } catch (eAttach) {
  throw new Error('ZapSign EXTRA/TPL ERROR: ' + eAttach);
  }

    } catch (e) {
    throw new Error('No fue posible obtener/crear el enlace de firma: ' + e.message);
  }
    
    // 10) Saludo con Solicitud_ID (o "Nombre — Solicitud_ID" si hay nombre válido)
      const saludo = (nombreSolicitante && !/^\s*cliente\s*$/i.test(nombreSolicitante))
      ? `${nombreSolicitante} — ${SID}`
     : `${SID}`;

    // 11) HTML (sin enlace al Portal/Drive)
    const html = `<!doctype html>
<html><head><meta charset="UTF-8"><meta name="color-scheme" content="light only">
<style>
  .wrap{max-width:600px;margin:0 auto;font-family:Inter,Arial,sans-serif;color:#111;line-height:1.45}
  .h1{font-size:20px;margin:12px 0 8px}
  .muted{color:#6b7280;font-size:12px}
  .btn{display:inline-block;padding:12px 18px;border-radius:999px;background:#4A94D7;color:#fff !important;text-decoration:none;font-weight:600}
  .card{border:1px solid #e5e7eb;border-radius:12px;padding:14px;margin:14px 0;background:#fff}
  .preheader{display:none !important;visibility:hidden;opacity:0;color:transparent;height:0;width:0;overflow:hidden}
</style></head>
<body>
  <span class="preheader">Revisa el PDF y firma digitalmente con ZapSign.</span>
  <div class="wrap">
    <div style="text-align:center;margin:16px 0 8px">${svgLogoResuya_()}</div>
    <h1 class="h1">¡Aprobado! Tu préstamo está listo ${_esc(badgeStr)}</h1>

    <p>Hola ${_esc(saludo)},</p>

    <div class="card">
      <div style="display:flex;gap:16px;align-items:center;justify-content:space-between;flex-wrap:wrap">
        <div>
          <div style="font-weight:600">Monto aprobado: ${_esc(fmtMoney_(monto))}</div>
          <div class="muted">Cuotas: ${_esc(cuotas)} &nbsp;•&nbsp; Interés: ${_esc(fmtPct_(tasa))}</div>
          <div class="muted">Cuota: ${_esc(fmtMoney_(cuota))}</div>
        </div>
      </div>
    </div>

    <p>Adjuntamos tu calendario de pagos (PDF). Para activar tu préstamo, firma digitalmente:</p>

    <p style="text-align:center;margin:24px 0">
      <a class="btn" href="${_esc(signUrl)}" target="_blank" rel="noopener">Firmar y aceptar con ZapSign</a>
    </p>

    <p class="muted">Si el botón no funciona, copia y pega este enlace:<br>
      <span style="word-break:break-all">${_esc(signUrl)}</span>
    </p>

    <p class="muted">Préstamo: ${_esc(loanId)} &nbsp;|&nbsp; Solicitud: ${_esc(solicitudId)} &nbsp;|&nbsp; Empresa: ${_esc(empresaNorm)}</p>
  </div>
</body></html>`;

    // 11) Asunto (fallback local si falta makeEmailSubject_)
    function _makeSubjectLocal_({nombre, style='ready'}) {
      const first = (String(nombre||'').trim().split(/\s+/)[0]||'').replace(/[^\p{L}\p{M}A-Za-z]/gu,'');
      switch (String(style||'').toLowerCase()) {
        case 'personal':   return first ? `${first}, firma tu préstamo en 1 clic` : `Firma tu préstamo en 1 clic`;
        case 'activation': return `Solo falta tu firma para activar tu préstamo`;
        case 'approved':   return `Aprobado ✅ firma para desembolso`;
        case 'benefit':    return `Tu calendario llegó. Firma y listo`;
        default:           return `Tu préstamo está listo para firmar`;
      }
    }
    const subjectStyle = String(_norm(P['EMAIL_SUBJECT_STYLE'] || 'ready')).toLowerCase();
    const baseSubject = (typeof makeEmailSubject_ === 'function')
      ? makeEmailSubject_({ nombre: nombreSolicitante, style: subjectStyle })
      : _makeSubjectLocal_({ nombre: nombreSolicitante, style: subjectStyle });
    const subject = isRetanqueo
      ? `${baseSubject} · Retanqueo${rtagLoan ? ' ' + rtagLoan : ''}`
      : baseSubject;

    // CC RRHH best-effort
    let ccHr = '';
    if (typeof getHrEmail_ === 'function' && empresaNorm) {
      try { ccHr = _norm(getHrEmail_(empresaNorm)) || ''; } catch(e) { Logger.log('getHrEmail_ falló (ignorado): ' + e); }
    }

    const clienteEmail = emailDestino || toEmail;
    const mailOpts = {
      name: 'Resuya',
      htmlBody: html,
      attachments: [calendarioPdfBlob] // SOLO el PDF
    };
    if (ccHr && ccHr.includes('@')) mailOpts.cc = ccHr;

    // 12) Envío
    try {
      GmailApp.sendEmail(clienteEmail, subject, ' ', mailOpts);
    } catch (gmErr) {
      Logger.log('⚠️ GmailApp falló, probando MailApp: ' + gmErr);
      MailApp.sendEmail({
        to: clienteEmail,
        subject: subject,
        htmlBody: html,
        attachments: [calendarioPdfBlob],
        name: 'Resuya',
        cc: mailOpts.cc || undefined
      });
    }

    // ⬅️ Status tras enviar: Pendiente de firma
    try { _setLoanStatusSoft_(solicitudId, 'AWAITING_SIGNATURE'); } catch(_) {}
    // === Estados tras envío exitoso ===
try {
  // MAESTRO + PORTAL: de PENDING_EMAIL -> EMAIL_SENT
  setPortalTriggerStatusAll_(solicitudId, 'EMAIL_SENT');
} catch(_) {}

try {
  // Loans: de PENDING_EMAIL -> EMAIL_SENT
  _setLoanStatusSoft_(solicitudId, 'EMAIL_SENT');
} catch(_) {}

    Logger.log(`✅ Enviado a ${clienteEmail} | subject="${subject}"`);

  } catch (err) {
    Logger.log(`❌ ${__VER__} error: ${err && err.message ? err.message : err}`);
    throw err; // NO enviamos si falla el PDF o el signUrl
  }
}

// ---------- Branding y utilidades de formato ----------
function svgLogoResuya_(){
  return String.raw`
  <svg width="132" height="36" viewBox="0 0 132 36" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="Resuya">
    <text x="0" y="24" font-family="Inter, Arial, sans-serif" font-weight="700" font-size="24" fill="#3B434D">Resu</text>
    <text x="76" y="24" font-family="Inter, Arial, sans-serif" font-weight="800" font-size="24" fill="#4A94D7">YA</text>
  </svg>`;
}
function fmtMoney_(n){ try { return '$' + Number(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','); } catch(e){ return '$' + n; } }
function fmtPct_(p){ return (Number(p)*100).toFixed(2).replace(/\.00$/,'') + '%'; }
function _esc(s){ return String(s).replace(/[&<>"']/g, m => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m])); }

// ---------- Fallbacks suaves necesarios ----------
if (typeof _splitNombreApellidos_ !== 'function') {
  function _splitNombreApellidos_(full){
    full = String(full||'').trim();
    const parts = full.split(/\s+/);
    return { nombre: parts.shift() || '', apellidos: parts.join(' ') || '' };
  }
}
if (typeof _addMonths_ !== 'function') {
  function _addMonths_(d, m){
    const dt = new Date(d); const day = dt.getDate();
    dt.setMonth(dt.getMonth() + Number(m||0));
    while (dt.getDate() < day) dt.setDate(dt.getDate()-1);
    return dt;
  }
}
if (typeof _fmtFechaLiteralEs_ !== 'function') {
  function _fmtFechaLiteralEs_(d){
    const meses = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
    const dd = new Date(d); return `${dd.getDate()} de ${meses[dd.getMonth()]} de ${dd.getFullYear()}`;
  }
}
if (typeof _montoEnLetrasEs_ !== 'function') {
  function _montoEnLetrasEs_(n){
    n = Math.round(Number(n||0)*100)/100;
    const entero = Math.floor(n); const cent = Math.round((n - entero)*100);
    const units = ['','uno','dos','tres','cuatro','cinco','seis','siete','ocho','nueve'];
    const tens  = ['','diez','veinte','treinta','cuarenta','cincuenta','sesenta','setenta','ochenta','noventa'];
    const teens = ['diez','once','doce','trece','catorce','quince','dieciséis','diecisiete','dieciocho','diecinueve'];
    const hundreds=['','ciento','doscientos','trescientos','cuatrocientos','quinientos','seiscientos','setecientos','ochocientos','novecientos'];
    function chunk(n){
      if (n===0) return '';
      if (n===100) return 'cien';
      let s=''; const c=Math.floor(n/100), d=Math.floor((n%100)/10), u=n%10;
      if (c) s += hundreds[c] + ' ';
      if (d===1) { s += teens[u]; return s.trim(); }
      if (d>1)  { s += tens[d]; if (u) s += (d===2?'i':' y ') + (d===2 && u>0? (u===1?'ún':''+units[u]) : units[u]); return s.trim(); }
      if (u) s += units[u];
      return s.trim();
    }
    function toWords(n){
      if (n===0) return 'cero';
      const millones = Math.floor(n/1e6);
      const miles    = Math.floor((n%1e6)/1000);
      const resto    = n%1000;
      let out='';
      if (millones) out += (millones===1?'un millón': chunk(millones)+' millones');
      if (miles)    out += (out?' ':'') + (miles===1?'mil': chunk(miles)+' mil');
      if (resto)    out += (out?' ':'') + chunk(resto);
      return out || 'cero';
    }
    const ent = toWords(entero).toUpperCase().replace(/\bUNO\b/g,'UN');
    const cc  = String(cent).padStart(2,'0');
    return `${ent} CON ${cc}/100`;
  }
}
/** Registra/actualiza una fila en la hoja Signatures (auditoría). */
function zs__logSignature_(ss, rec) {
  var sh = ss.getSheetByName('Signatures') || ss.insertSheet('Signatures');
  // Encabezados estándar (no borra, sólo completa si faltan)
  var HEAD = ['solicitud_id','loan_id','email','sign_url','provider','status','created_at','last_update','ext_id','timestamp'];
  var haveCols = Math.max(sh.getLastColumn(), HEAD.length);
  var cur = haveCols ? sh.getRange(1,1,1,haveCols).getValues()[0] : [];
  for (var i=0;i<HEAD.length;i++) if (!cur[i]) sh.getRange(1,i+1).setValue(HEAD[i]);
  sh.getRange(1,1,1,HEAD.length).setFontWeight('bold');

  var vals = sh.getDataRange().getValues();
  var H = (vals[0]||[]).map(h=>String(h||'').toLowerCase().trim());
  var c = {
    solicitud_id: H.indexOf('solicitud_id'),
    loan_id     : H.indexOf('loan_id'),
    email       : H.indexOf('email'),
    sign_url    : H.indexOf('sign_url'),
    provider    : H.indexOf('provider'),
    status      : H.indexOf('status'),
    created_at  : H.indexOf('created_at'),
    last_update : H.indexOf('last_update'),
    ext_id      : H.indexOf('ext_id'),
    timestamp   : H.indexOf('timestamp'),
  };

  var wantedId = String(rec.solicitudId||'').trim();
  var wantedLn = String(rec.loanId||'').trim();
  var rIdx = -1;
  for (var r=vals.length-1;r>=1;r--) {
    var okId = (c.solicitud_id>-1) && String(vals[r][c.solicitud_id]).trim()===wantedId && wantedId;
    var okLn = (c.loan_id     >-1) && String(vals[r][c.loan_id     ]).trim()===wantedLn && wantedLn;
    if (okId || okLn) { rIdx = r; break; }
  }

  var row = (rIdx>-1 ? vals[rIdx].slice() : new Array(HEAD.length).fill(''));
  if (c.solicitud_id>-1) row[c.solicitud_id] = wantedId;
  if (c.loan_id     >-1) row[c.loan_id     ] = wantedLn;
  if (c.email       >-1) row[c.email       ] = String(rec.email||'').trim();
  if (c.sign_url    >-1) row[c.sign_url    ] = String(rec.signUrl||'').trim();
  if (c.provider    >-1) row[c.provider    ] = 'ZAPSIGN';
  if (c.status      >-1) row[c.status      ] = 'AWAITING_SIGNATURE';

  var now = new Date();
  if (c.created_at>-1 && (!row[c.created_at]||rIdx<0)) row[c.created_at] = now;
  if (c.last_update>-1) row[c.last_update] = now;
  if (c.timestamp  >-1) row[c.timestamp  ] = now;

  if (rIdx>-1) sh.getRange(rIdx+1,1,1,HEAD.length).setValues([row]);
  else         sh.appendRow(row);
}
/** ===== Fallback global: renderizador HTML para el PDF (si no existe) ===== */
if (typeof _renderCalendarHtml_ !== 'function') {
  function _renderCalendarHtml_(rows, loanId){
    function _round2(n){ return Math.round((Number(n)||0)*100)/100; }
    function _usd(n){ return '$' + _round2(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }

    var body = [
      '<style>',
      '  body{font-family:Arial, sans-serif;}',
      '  table{width:100%;border-collapse:collapse;font-size:12px}',
      '  th,td{border:1px solid #e5e7eb;padding:6px;text-align:right}',
      '  th:nth-child(1),td:nth-child(1),th:nth-child(2),td:nth-child(2){text-align:left}',
      '  h1{font-size:14px;margin:0 0 10px}',
      '</style>',
      '<h1>Calendario de pagos — ' + String(loanId||'') + '</h1>',
      '<table><thead><tr>',
      '  <th>No.</th><th>Fecha</th><th>Pago</th><th>Capital</th><th>Interés</th><th>Saldo</th>',
      '</tr></thead><tbody>'
    ].join('\n');

    rows.forEach(function(r){
      body += '<tr>'
           +  '<td>' + (r.nro||'') + '</td>'
           +  '<td>' + (r.fecha||'') + '</td>'
           +  '<td>' + _usd(r.pago) + '</td>'
           +  '<td>' + _usd(r.capital) + '</td>'
           +  '<td>' + _usd(r.interes) + '</td>'
           +  '<td>' + _usd(r.saldo) + '</td>'
           +  '</tr>';
    });

    body += '</tbody></table>';
    return '<!doctype html><html><head><meta charset="UTF-8"></head><body>' + body + '</body></html>';
  }
}



