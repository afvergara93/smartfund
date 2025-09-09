/** ---------- LOCKS Y UTILIDADES ---------- **/
function __lockEval_(solicitudId, ttlSec=30) {
  const p = PropertiesService.getScriptProperties();
  const k = 'LOCK_EVAL_' + String(solicitudId).trim();
  const now = Date.now(), prev = Number(p.getProperty(k) || 0);
  if (now - prev < (ttlSec*1000)) return false;
  p.setProperty(k, String(now));
  return true;
}
function __unlockEval_(solicitudId){ try {
  PropertiesService.getScriptProperties().deleteProperty('LOCK_EVAL_' + String(solicitudId).trim());
} catch(_){} }


function _find_(hdr, re){ return hdr.findIndex(h=> re.test ? re.test(h) : h===String(re)); }

function _hrGetTipoRtag_(ss, solicitudId){
  const sh = ss.getSheetByName('HR_verified');
  if (!sh || sh.getLastRow()<2) return { tipo:'', rtag:'' };
  const vals = sh.getDataRange().getValues();
  const hdr  = _hdr_(vals[0]);
  const iId  = _find_(hdr, 'solicitud_id');
  let iTipo  = _find_(hdr, /tipo(_solicitud)?/);
  let iRtag  = _find_(hdr, 'r_tag');
  if (iId<0) return { tipo:'', rtag:'' };

  for (let r=vals.length-1;r>=1;r--){
    if (String(vals[r][iId]).trim()===String(solicitudId).trim()){
      const tipo = iTipo>-1 ? String(vals[r][iTipo]||'').toLowerCase().trim() : '';
      const rtag = iRtag>-1 ? String(vals[r][iRtag]||'').trim().toUpperCase() : '';
      return { tipo, rtag };
    }
  }
  return { tipo:'', rtag:'' };
}

function _decisionExists_(ss, solicitudId){
  const sh = ss.getSheetByName('Decisiones');
  if (!sh || sh.getLastRow()<2) return false;
  const vals = sh.getDataRange().getValues();
  const hdr  = _hdr_(vals[0]);
  const iId  = _find_(hdr, /solicitud_id|ya_a/); // tolerante a encabezado raro
  if (iId<0) return false;
  for (let r=vals.length-1;r>=1;r--){
    if (String(vals[r][iId]).trim()===String(solicitudId).trim()) return true;
  }
  return false;
}

function _loanExists_(ss, solicitudId){
  const sh = ss.getSheetByName('Loans');
  if (!sh || sh.getLastRow()<2) return false;
  const vals = sh.getDataRange().getValues();
  const hdr  = _hdr_(vals[0]);
  const iId  = _find_(hdr, 'solicitud_id');
  if (iId<0) return false;
  for (let r=vals.length-1;r>=1;r--){
    if (String(vals[r][iId]).trim()===String(solicitudId).trim()) return true;
  }
  return false;
}

/** Congela tipo/rtag en HR durante la evaluación (no deja que el motor lo cambie) */
function _freezeTipoDuringEval_(ss, solicitudId, doEvalFn){
  const sh = ss.getSheetByName('HR_verified');
  if (!sh || sh.getLastRow()<2) { doEvalFn(); return; }
  const vals = sh.getDataRange().getValues();
  const hdr  = _hdr_(vals[0]);
  const iId  = _find_(hdr, 'solicitud_id');
  let iTipo  = _find_(hdr, /tipo(_solicitud)?/);
  let iRtg   = _find_(hdr, 'r_tag');
  if (iId<0) { doEvalFn(); return; }

  let row = -1;
  for (let r=vals.length-1;r>=1;r--){
    if (String(vals[r][iId]).trim()===String(solicitudId).trim()) { row=r; break; }
  }
  if (row<0) { doEvalFn(); return; }

  const tipoOrig = (iTipo>-1 ? String(vals[row][iTipo]||'') : '');
  const rtagOrig = (iRtg>-1  ? String(vals[row][iRtg ]||'') : '');

  // Ejecuta evaluación
  doEvalFn();

  // Reafirma valores originales (idempotente)
  if (iTipo>-1) sh.getRange(row+1, iTipo+1).setValue(tipoOrig);
  if (iRtg >-1) sh.getRange(row+1, iRtg +1).setValue(rtagOrig);
}

/** Garantiza UNA sola evaluación/calendario por solicitud */
function _ensureDecisionOnce_(ss, solicitudId){
  if (_decisionExists_(ss, solicitudId) || _loanExists_(ss, solicitudId)) {
    Logger.log('⛔️ Ciclo ya procesado para %s — no reevalúo.', solicitudId);
    return 'EXISTS';
  }
  if (!__lockEval_(solicitudId, 60)) {
    Logger.log('⏳ Lock activo para %s — salto.', solicitudId);
    return 'LOCKED';
  }
  try {
    const {tipo, rtag} = _hrGetTipoRtag_(ss, solicitudId);
    const runEval = () => {
      if (typeof evaluarSolicitudEnMaestro === 'function') {
        evaluarSolicitudEnMaestro(solicitudId, tipo || 'nuevo', rtag || '');
      } else if (typeof writeDecision_ === 'function') {
        writeDecision_(solicitudId);
      } else {
        throw new Error('No existe evaluarSolicitudEnMaestro ni writeDecision_.');
      }
    };
    // No permitir que el motor cambie tipo/rtag en HR
    _freezeTipoDuringEval_(ss, solicitudId, runEval);
    return 'CREATED';
  } finally {
    __unlockEval_(solicitudId);
  }
}

/** Parche: compatibilidad setWrapStrategy */
function _wrap_(range, strategy){
  try {
    if (range && typeof range.setWrapStrategy === 'function' && SpreadsheetApp.WrapStrategy) {
      range.setWrapStrategy(strategy || SpreadsheetApp.WrapStrategy.CLIP);
    } else if (range && typeof range.setWrap === 'function') {
      range.setWrap(false); // aproximación a CLIP
    }
  } catch(e){ Logger.log('wrap noop: '+e); }
}

/** Envío de email con manejo de error de wrap */
function _sendEmailSafe_(solicitudId){
  try {
    // Si tu enviarContratoYCuo usa setWrapStrategy(...) en algún lado,
    // cámbialo ahí por _wrap_(rango, SpreadsheetApp.WrapStrategy.CLIP).
    enviarContratoYCuo(solicitudId);
  } catch (e){
    if (String(e).indexOf('setWrapStrategy')>-1){
      throw new Error('EMAIL fail: setWrapStrategy no soportado en este entorno. Reemplaza llamadas por _wrap_(rango).');
    }
    throw e;
  }
}
/** ¿Ya existen Loans + Calendario para esta solicitud? */
function _isEmailPrereqReady_(ss, solicitudId){
  // Loans
  const shL = ss.getSheetByName('Loans');
  if (!shL || shL.getLastRow() < 2) return { ok:false, reason:'awaiting_loans_sheet' };
  const VL = shL.getDataRange().getValues();
  const HL = VL[0].map(h=>String(h||'').toLowerCase().trim());
  const cSol = HL.indexOf('solicitud_id');
  const cLid = HL.indexOf('loan_id');
  if (cSol < 0 || cLid < 0) return { ok:false, reason:'loans_missing_cols' };

  let loanId = '';
  for (let r = VL.length - 1; r >= 1; r--){
    if (String(VL[r][cSol]).trim() === String(solicitudId).trim()){
      loanId = String(VL[r][cLid] || '').trim();
      if (loanId) break;
    }
  }
  if (!loanId) return { ok:false, reason:'no_loan_for_solicitud' };

  // Calendario
  const shC = SpreadsheetApp.openById(MASTER_ID).getSheetByName('Calendario_Cuotas')
            || SpreadsheetApp.openById(MASTER_ID).getSheetByName('CALENDARIO_CUOTAS')
            || SpreadsheetApp.openById(MASTER_ID).getSheetByName('Calendario');
  if (!shC || shC.getLastRow() < 2) return { ok:false, reason:'awaiting_calendar_sheet' };

  const VC = shC.getDataRange().getValues();
  const HC = VC[0].map(h=>String(h||'').toLowerCase().trim());
  const cLoan = HC.indexOf('loan_id');
  if (cLoan < 0) return { ok:false, reason:'calendar_missing_loan_id' };

  let count = 0;
  for (let r=1; r<VC.length; r++){
    if (String(VC[r][cLoan]).trim() === loanId) { count++; if (count>0) break; }
  }
  if (count === 0) return { ok:false, reason:'calendar_not_built' };

  return { ok:true, loanId };
}
/**
 * MAESTRO — checkPortalTrigger v2.2
 * - Respeta tus headers: ts, solicitud_id, action, tipo, r_tag, processed, message, tries, updated_at, Status, ...
 * - Termina fila si Status==='EMAIL_SENT' (auto marca processed='YES' si faltaba)
 * - MAX_WORK_PER_TICK para no comerse todo el tiempo
 * - Retries con tries; si excede MAX_RETRIES → PORTAL_DLQ y processed='DEAD'
 * - Premotor reintroducido con cool-down: autoSyncPortalRH() o fallback que dispara evaluarSolicitudEnMaestro(id)
 */
function checkPortalTrigger() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log('⏳ checkPortalTrigger: lock ocupado, salto');
    return { ok:true, processed:0, skipped:true };
  }
  try {
    var ss = SpreadsheetApp.openById(MASTER_ID);
    var sh = ss.getSheetByName('PORTAL_TRIGGER');
    var SP = PropertiesService.getScriptProperties();
    var now = new Date();

    // ── Premotor con cool-down (5 min)
    try {
      var lastPre = Number(SP.getProperty('PRE_MOTOR_LAST_RUN_MS') || 0);
      if ((now.getTime() - lastPre) > 1*55*1000) {
        var fired = 0;
        if (typeof autoSyncPortalRH === 'function') {
          Logger.log('🚀 pre-motor: autoSyncPortalRH()');
          autoSyncPortalRH(); // se espera que encole PENDING_EMAIL si corresponde
          fired = -1; // -1: no sabemos cuántos, pero se ejecutó
        } else {
          // Fallback quirúrgico: barrer HR_verified y disparar evaluarSolicitudEnMaestro(id)
          var shHR = ss.getSheetByName('HR_verified');
          if (shHR && shHR.getLastRow() > 1) {
            var H = shHR.getRange(1,1,1,shHR.getLastColumn()).getDisplayValues()[0].map(function(s){return String(s).toLowerCase().trim();});
            function idxH(){ for (var a=0;a<arguments.length;a++){ var j=H.indexOf(String(arguments[a]).toLowerCase()); if (j>-1) return j; } return -1; }
            var iId   = Math.max(idxH('solicitud_id'), idxH('solicitud id'));
            var iVer  = Math.max(idxH('verificado'), idxH('status'), idxH('estado'));
            var iRisk = (function(){ for (var i=0;i<H.length;i++){ if (/riesgo.*1.*10/.test(H[i])) return i; } return -1; })();
            var iPerf = (function(){ for (var i=0;i<H.length;i++){ if (/(desempeno|desempeño).*1.*5/.test(H[i])) return i; } return -1; })();
            if (iId>-1 && iVer>-1) {
              var V = shHR.getRange(2,1,shHR.getLastRow()-1,shHR.getLastColumn()).getDisplayValues();
              for (var r=0;r<V.length;r++){
                var id  = String(V[r][iId]||'').trim();
                if (!id) continue;
                var ver = String(V[r][iVer]||'').trim().toUpperCase();
                var risk= (iRisk>-1) ? Number(V[r][iRisk]) : 5;
                var perf= (iPerf>-1) ? Number(V[r][iPerf]) : 3;
                var okV = /^(VERIFIED|VERIFICADO|YES|SI|APPROVED|1)$/.test(ver);
                var okR = Number.isFinite(risk) && risk>=1 && risk<=10;
                var okP = Number.isFinite(perf) && perf>=1 && perf<=5;
                if (okV && okR && okP) {
                  try {
                    if (typeof evaluarSolicitudEnMaestro === 'function') { evaluarSolicitudEnMaestro(id); fired++; }
                  } catch(_){}
                }
              }
            }
          }
        }
        SP.setProperty('PRE_MOTOR_LAST_RUN_MS', String(now.getTime()));
        Logger.log('🧯 pre-motor run: %s', fired);
      } else {
        Logger.log('⏭️ pre-motor: en cool-down');
      }
    } catch(ePre) {
      Logger.log('⚠️ pre-motor fail: ' + ePre);
    }

    if (!sh || sh.getLastRow() < 2) {
      Logger.log('ℹ️ MAESTRO.PORTAL_TRIGGER vacío');
      return { ok:true, processed:0 };
    }

    // ── Parámetros
    var MAX_WORK_PER_TICK = 10;
    var MAX_RETRIES = 3;

    // ── Headers
    var H  = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
    var Hn = H.map(function(h){ return String(h).toLowerCase().trim().replace(/\s+/g,'_'); });
    function idx(){ for (var a=0;a<arguments.length;a++){ var j=Hn.indexOf(String(arguments[a]).toLowerCase()); if (j>-1) return j; } return -1; }

    var iTs    = idx('ts','timestamp','fecha','created_at');
    var iId    = idx('solicitud_id','solicitudid','solicitud');
    var iAct   = idx('action','status_accion');      // action
    var iTipo  = idx('tipo','tipo_solicitud');       // tipo
    var iRtag  = idx('r_tag','rtag');                // r_tag / rtag
    var iProc  = idx('processed','procesado','done');// processed (F)
    var iMsg   = idx('message','mensaje','info');    // message
    var iTry   = idx('tries','attempts','reintentos');// tries
    var iUpd   = idx('updated_at','update_at','updatedat'); // updated_at
    var iStat  = idx('status');                      // Status (J) autoridad

    if (iId<0 || iAct<0) {
      Logger.log('❌ PORTAL_TRIGGER sin columnas clave (solicitud_id / action)');
      return { ok:false, reason:'headers' };
    }

    // ── Leer data
    var n = sh.getLastRow()-1;
    var V = sh.getRange(2,1,n,sh.getLastColumn()).getValues();

    // ── Auto-fix: si Status=EMAIL_SENT, marca processed=YES y salta
    var pend = [];
    var autoFixed = 0;

    for (var r=0; r<n; r++) {
      var row = r+2;
      var id      = String(V[r][iId] || '').trim();
      var action  = String(V[r][iAct] || '').trim().toUpperCase();
      var procVal = (iProc>-1) ? String(V[r][iProc] || '').trim().toUpperCase() : '';
      var statVal = (iStat>-1) ? String(V[r][iStat] || '').trim().toUpperCase() : '';
      if (!id) continue;

      if (statVal === 'EMAIL_SENT') {
        if (iProc>-1 && procVal !== 'YES') {
          sh.getRange(row, iProc+1).setValue('YES');
          if (iMsg>-1) sh.getRange(row, iMsg+1).setValue('AUTO-FIX: EMAIL_SENT');
          if (iUpd>-1) sh.getRange(row, iUpd+1).setValue(new Date());
          autoFixed++;
        }
        continue;
      }

      if (action !== 'PENDING_EMAIL') continue;
      if (procVal === 'YES' || procVal === 'DEAD') continue;

      var date = new Date();
      var vUpd = (iUpd>-1) ? V[r][iUpd] : null;
      var vTs  = (iTs >-1) ? V[r][iTs ] : null;
      if (vUpd instanceof Date) date = vUpd;
      else if (vTs instanceof Date) date = vTs;

      pend.push({
        row: row,
        id: id,
        tipo: (iTipo>-1) ? String(V[r][iTipo]||'').trim() : '',
        rtag: (iRtag>-1) ? String(V[r][iRtag]||'').trim() : '',
        tries: (iTry>-1 && Number(V[r][iTry])===Number(V[r][iTry])) ? Number(V[r][iTry]) : 0,
        date: date
      });
    }

    if (!pend.length) {
      Logger.log('ℹ️ checkPortalTrigger: sin pendientes (auto-fixed=%s)', autoFixed);
      return { ok:true, processed:0, autoFixed:autoFixed };
    }

    // ── Prioriza lo más nuevo
    pend.sort(function(a,b){ return (b.date - a.date) || (a.row - b.row); });

    // ── DLQ
    function ensureDLQ_(){
      var s = ss.getSheetByName('PORTAL_DLQ');
      if (!s) s = ss.insertSheet('PORTAL_DLQ');
      if (s.getLastRow()===0) s.appendRow(['ts','solicitud_id','action','tipo','r_tag','processed','message','tries','updated_at','status','moved_at']);
      return s;
    }

    function sendEmailFor_(ss, id, tipo, rtag){
      if (typeof enviarContratoYCuo === 'function') {
        Logger.log('✉️ enviarContratoYCuo -> %s', id);
        var ok = enviarContratoYCuo(id, tipo, rtag);
        return (ok===false) ? false : true;
      }
      if (typeof PRT_sendPendingEmail_ === 'function') {
        Logger.log('✉️ PRT_sendPendingEmail_ -> %s', id);
        return !!PRT_sendPendingEmail_(ss, id, tipo, rtag);
      }
      // Fallback mínimo
      var shHR = ss.getSheetByName('HR_verified');
      var email = '';
      if (shHR && shHR.getLastRow()>1){
        var HH = shHR.getRange(1,1,1,shHR.getLastColumn()).getDisplayValues()[0].map(function(s){return String(s).toLowerCase().trim();});
        var VV = shHR.getRange(2,1,shHR.getLastRow()-1,shHR.getLastColumn()).getDisplayValues();
        var iSid = Math.max(HH.indexOf('solicitud_id'), HH.indexOf('solicitud id'));
        var iEml = HH.indexOf('email');
        if (iSid>-1 && iEml>-1){
          for (var i=0;i<VV.length;i++){
            if (String(VV[i][iSid]).trim()===id) { email = String(VV[i][iEml]||'').trim(); break; }
          }
        }
      }
      if (!email) throw new Error('MAIL_ERR: no email en HR_verified');
      var subj = 'Aprobación de préstamo – acción requerida';
      var body = 'Hola,\n\nTu préstamo ha sido aprobado. Pronto recibirás el enlace de firma.\n\nAtte.,\nSmartfund';
      GmailApp.sendEmail(email, subj, body, { name:'Smartfund', htmlBody: body.replace(/\n/g,'<br>') });
      return true;
    }

    var MAX_WORK_PER_TICK = 10;
    var MAX_RETRIES = 3;
    var done = 0, dlqCount = 0;

    for (var i=0; i<pend.length && done<MAX_WORK_PER_TICK; i++) {
      var p = pend[i];
      try {
        var ok = sendEmailFor_(ss, p.id, p.tipo, p.rtag);
        if (!ok) throw new Error('MAIL_ERR: retorno falso');

        // Éxito → Status/processed
        if (iStat>-1) sh.getRange(p.row, iStat+1).setValue('EMAIL_SENT');
        if (iProc>-1) sh.getRange(p.row, iProc+1).setValue('YES');
        if (iMsg >-1) sh.getRange(p.row, iMsg +1).setValue('EMAIL_SENT');
        if (iUpd >-1) sh.getRange(p.row, iUpd +1).setValue(new Date());
        if (iTry >-1) sh.getRange(p.row, iTry +1).setValue(p.tries);
        done++;
        Logger.log('✅ processed + mailed %s', p.id);

      } catch (err) {
        var msg = String(err && err.message ? err.message : err);
        var nextTries = p.tries + 1;

        if (iMsg>-1) sh.getRange(p.row, iMsg+1).setValue(msg);
        if (iUpd>-1) sh.getRange(p.row, iUpd+1).setValue(new Date());
        if (iTry>-1) sh.getRange(p.row, iTry+1).setValue(nextTries);

        if (nextTries >= MAX_RETRIES) {
          var dlq = ensureDLQ_();
          var rowVals = sh.getRange(p.row,1,1,sh.getLastColumn()).getValues()[0];
          var tsVal = (iTs>-1) ? rowVals[iTs] : new Date();
          var statVal = (iStat>-1) ? rowVals[iStat] : '';
          dlq.appendRow([tsVal, p.id, 'PENDING_EMAIL', p.tipo, p.rtag, 'DEAD', msg, nextTries, new Date(), statVal, new Date()]);
          if (iProc>-1) sh.getRange(p.row, iProc+1).setValue('DEAD');
          if (iStat>-1) sh.getRange(p.row, iStat+1).setValue('DEAD');
          dlqCount++;
          Logger.log('🪦 %s → DLQ (%s)', p.id, msg);
        } else {
          if (iProc>-1) sh.getRange(p.row, iProc+1).setValue('NO');
          Logger.log('⚠️ %s → %s (retry %s)', p.id, msg, nextTries);
        }
      }
    }

    Logger.log('🏁 checkPortalTrigger: processed=%s | auto-fixed=%s | dlq=%s', done, autoFixed, dlqCount);
    return { ok:true, processed:done, autoFixed:autoFixed, dlq:dlqCount };

  } finally {
    try { lock.releaseLock(); } catch(_){}
  }
}




