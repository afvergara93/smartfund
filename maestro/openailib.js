/** Normaliza sinónimos de tipo de solicitud */
function _normTipo_(s){
  s = String(s||'').toLowerCase().trim();
  if (/ret(anq|anqueo)|refinanc/.test(s)) return 'retanqueo';
  return s || 'nuevo';
}

/** Heurística: ¿parece un Solicitud_ID? */
function _looksSolicitudId_(v){
  const s = String(v||'').trim();
  return /^[A-Z0-9_]{6,}$/.test(s);
}




const HR_DISABLE_PROCESSED_FLAGS = true;

/*******************************
 *   openailib.gs  (Maestro)   *
 *******************************/

/** ===== Helpers de PORTAL_ID ===== */
function getPortalId_() {
  if (typeof PORTAL_SSID !== 'undefined' && PORTAL_SSID) return PORTAL_SSID;
  var cache = CacheService.getScriptCache();
  var cached = cache.get('PORTAL_ID');
  if (cached) return cached;
  var props = PropertiesService.getScriptProperties();
  var id = (props.getProperty('PORTAL_ID') || '').trim();
  if (id) {
    cache.put('PORTAL_ID', id, 6 * 60 * 60);
    return id;
  }
  throw new Error('Falta PORTAL_ID. Define PORTAL_SSID o agrega PORTAL_ID en Script Properties.');
}

/** Set rápido (ejecuta manualmente 1 sola vez) */
function setPortalId_(id) {
  id = String(id || '').trim();
  if (!/^[A-Za-z0-9-_]{20,}$/.test(id)) throw new Error('PORTAL_ID inválido (no parece un ID de Spreadsheet).');
  PropertiesService.getScriptProperties().setProperty('PORTAL_ID', id);
  CacheService.getScriptCache().put('PORTAL_ID', id, 6 * 60 * 60);
  Logger.log('✅ PORTAL_ID guardado.');
}

// Mantén este guard para evitar redeclarar:
if (typeof triggerPortalEnvio_ !== 'function') {
  function triggerPortalEnvio_(solicitudId, empresa, tipo) {
    const portalId = getPortalId_();
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) { Logger.log('⏳ Otro triggerPortalEnvio_ en curso'); return solicitudId; }

    try {
      // Lee R_tag real desde HR_verified
      let rtag = '';
      try {
        const ssM  = SpreadsheetApp.openById(MASTER_ID);
        const shHR = ssM.getSheetByName('HR_verified');
        if (shHR && shHR.getLastRow() > 1) {
          const V = shHR.getDataRange().getDisplayValues();
          const H = V[0].map(h => String(h).toLowerCase().trim());
          const iId  = H.indexOf('solicitud_id');
          const iTag = (H.indexOf('r_tag') > -1 ? H.indexOf('r_tag') : H.indexOf('rtag'));
          for (let i = V.length - 1; i >= 1; i--) {
            if (String(V[i][iId]).trim() === String(solicitudId).trim()) {
              rtag = iTag > -1 ? String(V[i][iTag] || '').trim().toUpperCase() : '';
              break;
            }
          }
        }
      } catch (ignore) {}

      // Abrir PORTAL_TRIGGER y asegurar headers
      const ssPortal = SpreadsheetApp.openById(portalId);
      const sh = ssPortal.getSheetByName('PORTAL_TRIGGER') || ssPortal.insertSheet('PORTAL_TRIGGER');

      const need = ['Solicitud_ID','status','empresa','fecha','tipo','R_tag','processed','tries','updated_at'];
      const H0 = sh.getLastColumn() ? sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0] : [];
      const H  = H0.slice();
      const idx = (name) => H.findIndex(h => String(h).trim().toLowerCase() === name.toLowerCase());
      need.forEach(n => { if (idx(n) < 0) { sh.getRange(1, H.length + 1).setValue(n); H.push(n); } });

      // Idempotencia: evita duplicar PENDING_EMAIL
      const nrows = Math.max(0, sh.getLastRow() - 1);
      if (nrows) {
        const Vt = sh.getRange(2,1,nrows,sh.getLastColumn()).getDisplayValues();
        const iId   = idx('Solicitud_ID');
        const iStat = idx('status');
        const iPro  = idx('processed');
        const iAct  = idx('action'); // compat
        const dup = Vt.some(r => {
          const sameId = String(r[iId]).trim() === String(solicitudId).trim();
          const byStatus = (iStat>-1) && String(r[iStat]||'').trim().toUpperCase()==='PENDING_EMAIL';
          const byAction = (iAct>-1) && String(r[iAct]||'').trim().toUpperCase()==='PENDING_EMAIL';
          const notDone  = (iPro>-1) ? String(r[iPro]||'').trim().toUpperCase()!=='YES' : true;
          return sameId && (byStatus || byAction) && notDone;
        });
        if (dup) { Logger.log('⛔️ Ya existe PENDING_EMAIL en PORTAL_TRIGGER para %s', solicitudId); return solicitudId; }
      }

      // Armar fila
      const row = new Array(H.length).fill('');
      row[idx('Solicitud_ID')] = String(solicitudId);
      row[idx('status')]       = 'PENDING_EMAIL';
      if (idx('empresa')   > -1) row[idx('empresa')]   = String(empresa || '');
      if (idx('fecha')     > -1) row[idx('fecha')]     = new Date();
      if (idx('tipo')      > -1) row[idx('tipo')]      = String(tipo || (rtag ? 'retanqueo' : ''));
      if (idx('R_tag')     > -1) row[idx('R_tag')]     = String(rtag || '');
      if (idx('processed') > -1) row[idx('processed')] = 'PENDING';
      if (idx('tries')     > -1) row[idx('tries')]     = 0;
      if (idx('updated_at')> -1) row[idx('updated_at')] = new Date();

      sh.appendRow(row);
      Logger.log('🧾 Encolado PENDING_EMAIL en PORTAL_TRIGGER: %s (%s, %s, %s)', solicitudId, empresa || '', tipo || '', rtag || '∅');
      return solicitudId;
    } finally {
      lock.releaseLock();
    }
  }
}

// =============== MAESTRO: Encolado idempotente de PENDING_EMAIL ===============
function PRT_enqueuePendingEmailOnce_(ss, solicitudId, tipo, rtag) {
  const ACTION = 'PENDING_EMAIL';
  if (!ss) ss = SpreadsheetApp.getActive();
  const idRaw = String(solicitudId || '').trim();
  if (!idRaw) throw new Error('PRT_enqueuePendingEmailOnce_: falta solicitudId');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log('⏳ PRT_enqueuePendingEmailOnce_: otro encolado en curso');
    return solicitudId;
  }
  try {
    const key = ['PT_ENQ', idRaw.toUpperCase(), String(tipo||'').toLowerCase(), String(rtag||'').toUpperCase()].join('|');
    const cache = CacheService.getScriptCache();
    if (cache.get(key)) { Logger.log('♻️ cache-hit PRT_enqueue: %s', key); return solicitudId; }
    cache.put(key, '1', 30);

    const sh = ss.getSheetByName('PORTAL_TRIGGER') || ss.insertSheet('PORTAL_TRIGGER');
    const H0 = sh.getLastColumn() ? sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0] : [];
    const H  = H0.slice();
    const norm = s => String(s||'').toLowerCase().trim().replace(/\s+/g,'_');
    const idxMany = (...names) => { const Hn = H.map(norm); for (const n of names){ const j=Hn.indexOf(norm(n)); if (j>-1) return j; } return -1; };
    const ensureCol = (preferred, ...alts) => {
      let i = idxMany(preferred, ...alts);
      if (i < 0) { H.push(preferred); sh.getRange(1, H.length).setValue(preferred); i = H.length - 1; }
      return i;
    };

    const iId    = ensureCol('solicitud_id','Solicitud_ID','solicitud id','solicitud');
    const iAct   = ensureCol('action','status');
    const iProc  = ensureCol('processed');
    const iTipo  = (idxMany('tipo','tipo_solicitud')>-1) ? idxMany('tipo','tipo_solicitud') : ensureCol('tipo');
    const iTag   = (idxMany('r_tag','rtag')>-1)          ? idxMany('r_tag','rtag')          : ensureCol('R_tag');
    const iTs    = (idxMany('timestamp','ts','created_at')>-1) ? idxMany('timestamp','ts','created_at') : ensureCol('timestamp');
    const iTries = (idxMany('tries','retries')>-1) ? idxMany('tries','retries') : ensureCol('tries');
    const iUpd   = (idxMany('updated_at','update_at','updatedat','fecha')>-1) ? idxMany('updated_at','update_at','updatedat','fecha') : ensureCol('updated_at');
    const iMsg   = (idxMany('message','mensaje','info','observaciones')>-1) ? idxMany('message','mensaje','info','observaciones') : ensureCol('message');

    const nrows = Math.max(0, sh.getLastRow() - 1);
    const V = nrows ? sh.getRange(2,1,nrows, sh.getLastColumn()).getValues() : [];
    const n = s => String(s||'').trim();
    const eqId = (a,b) => n(a).toUpperCase() === n(b).toUpperCase();

    let pos = -1;
    for (let r = V.length - 1; r >= 0; r--) {
      const sameId  = eqId(V[r][iId], idRaw);
      const sameAct = String(V[r][iAct]||'').trim().toUpperCase() === ACTION;
      const notYes  = String(V[r][iProc]||'').trim().toUpperCase() !== 'YES';
      if (sameId && sameAct && notYes) { pos = r + 2; break; }
    }

    if (pos === -1) {
      const row = new Array(H.length).fill('');
      row[iId]   = idRaw;
      row[iAct]  = ACTION;
      row[iProc] = 'PENDING';
      if (iTipo>-1) row[iTipo] = String(tipo||'');
      if (iTag >-1) row[iTag]  = String(rtag||'');
      if (iTs  >-1) row[iTs]   = new Date();
      if (iTries>-1)row[iTries]= 0;
      if (iUpd >-1) row[iUpd]  = new Date();
      if (iMsg >-1) row[iMsg]  = '';
      sh.appendRow(row);
      Logger.log('🧾 PT enqueue ok: %s (%s, %s)', idRaw, tipo||'', rtag||'');
    } else {
      if (iProc > -1) sh.getRange(pos, iProc + 1).setValue('PENDING');
      if (iUpd  > -1) sh.getRange(pos, iUpd  + 1).setValue(new Date());
      if (iTipo > -1) sh.getRange(pos, iTipo + 1).setValue(String(tipo||''));
      if (iTag  > -1) sh.getRange(pos, iTag  + 1).setValue(String(rtag||''));
      if (iTries> -1) {
        const cur = Number(sh.getRange(pos, iTries + 1).getValue() || 0);
        sh.getRange(pos, iTries + 1).setValue(isNaN(cur) ? 1 : cur + 1);
      }
      Logger.log('♻️ PT enqueue dedupe: %s', idRaw);
    }

    return solicitudId;
  } finally {
    try { lock.releaseLock(); } catch (__) {}
  }
}

function PRT_enqueuePendingEmailOnce_safe(ss, solicitudId, tipo, rtag){
  try {
    const id = PRT_enqueuePendingEmailOnce_(ss, solicitudId, tipo, rtag);
    return { ok:true, data:{ solicitudId: id, tipo, rtag } };
  } catch(err){
    Logger.log('❌ PRT_enqueuePendingEmailOnce_safe error: %s', err);
    return { ok:false, reason:String(err) };
  }
}

/* =======================================================
 *  Puente: correo simple al cliente (opcional)
 * ======================================================= */
if (typeof sendCalendarEmail_ !== 'function') {
  function sendCalendarEmail_(email, monto, cuota, link) {
    try {
      if (!email) return;
      const asunto = '✅ Tu préstamo ha sido aprobado';
      const html = `
        <div style="font-family:Arial,sans-serif;max-width:600px;margin:auto;">
          <h2 style="color:#28a745;">¡Felicidades!</h2>
          <p>Tu préstamo por <strong>$${Number(monto).toFixed(2)}</strong> ha sido aprobado.</p>
          <p>La cuota quincenal aproximada será de <strong>$${Number(cuota).toFixed(2)}</strong>.</p>
          <p style="text-align:center;margin:30px 0;">
            <a href="${link}" style="background:#28a745;color:#fff;padding:12px 24px;border-radius:6px;text-decoration:none;font-weight:bold;">Ver calendario de pagos</a>
          </p>
          <hr><small>Mensaje generado automáticamente por Resuya.</small>
        </div>`;
      GmailApp.sendEmail(email, asunto, 'Tu cliente necesita visor HTML', {
        htmlBody: html,
        name: 'Resuya'
      });
      Logger.log('✉️  sendCalendarEmail_ ► enviado a %s', email);
    } catch (err) {
      Logger.log('⚠️  sendCalendarEmail_ falló: ' + err);
    }
  }
}

/* ---------- helper: normaliza claves ---------- */
function _normKey_(t){
  return String(t).trim().toLowerCase()
           .replace(/[\s\-_]+/g,'_')
           .normalize('NFD').replace(/[\u0300-\u036f]/g,'');
}

/* ---------- header + fila ⇒ objeto ---------- */
function toObject_(hdr,row){
  const o={};
  hdr.forEach((h,i)=> o[_normKey_(h)] = row[i]);
  return o;
}

/* ---------- lee hoja “Parámetros” (enmascara secretos en logs) ---------- */
function loadParams_(){
  const sh = SpreadsheetApp.openById(MASTER_ID).getSheetByName(SHEET_PARAMS);
  if (!sh){
    Logger.log('⚠ Sin hoja Parámetros, usando objeto vacío');
    return {};
  }
  const out = {};
  sh.getDataRange().getValues().forEach(([k,v])=>{
    if (k!=='' && k!=null) out[String(k).trim()] = v;
  });

  // Enmascarar valores sensibles en logs
  const secretLike = /key|token|secret|password|pass|bearer|auth|api[_-]?key/i;
  const masked = {};
  Object.keys(out).forEach(k => masked[k] = secretLike.test(k) ? '****' : out[k]);
  Logger.log('🔧 Params (masked): ' + JSON.stringify(masked));

  return out;
}


/* ---------- utilidades ---------- */
function num_(v){ return Number(String(v).replace(/[^\d.-]/g,''))||0; }
function parseFechaEs_(t){
  if (t instanceof Date) return t;
  const p=String(t).split(/[\/\-]/);
  if (p.length===3){
    const [d,m,y]=p.map(Number);
    return new Date(y<100?2000+y:y,m-1,d);
  }
  return new Date(t);
}
function monthsBetween_(a,b){
  return (b.getFullYear()-a.getFullYear())*12+b.getMonth()-a.getMonth()+(b.getDate()>=a.getDate()?0:-1);
}
function liquidationFixed_(s,m,d){ return s*Math.min(m,d)/d; }

/* ---------- motor de score ---------- */
function calcScore_(d,p){
  const sal   = num_(d.salario);
  const meses = monthsBetween_(parseFechaEs_(d.fecha_inicio_de_contrato_actual), new Date());
  const liqu  = liquidationFixed_(sal,meses,Number(p.DURACION_CONTRATO||12));

  const monto = num_(d.req_amt);
  const risk  = num_(d['riesgo_salida_(1-10)']);
  const perf  = num_(d['desempeno_(1-5)']);
  const cov   = monto ? liqu/monto : 0;

  const score = cov*250 + (10-risk)*20 + perf*10;

  Logger.log(`calcScore ► sal=${sal}|monto=${monto}|risk=${risk}|perf=${perf}|cov=${cov.toFixed(2)}|SCORE=${score.toFixed(2)}`);
  return score;
}
function decide_(s,d,p){
  if (s>=Number(p.UMBRAL_SCORE_VERDE||300)) return 'APROBADO';
  if (s>=Number(p.UMBRAL_SCORE_AMBAR||220)) return 'MANUAL REVIEW';
  return 'RECHAZADO';
}

/**
 * Calcula el monto aprobable (cupo máx + retanqueo).
 */
function montoAprobable_(rec, p) {
  try {
    const solicitudId = rec.solicitud_id || rec['Solicitud_ID'];
    const montoSolicitado = Number(rec.req_amt || rec['req_amt'] || 0);
    const salario = Number(rec.salario || rec['salario'] || 0);

    Logger.log("🔍 montoAprobable_: solicitud=%s | solicitado=%s | salario=%s",
               solicitudId, montoSolicitado, salario);

    if (!montoSolicitado || isNaN(montoSolicitado) || montoSolicitado <= 0) {
      Logger.log("⚠️ Monto solicitado inválido → 0");
      return 0;
    }

    let cupoMaximo = 500;
    if (p.CUPO_MAXIMO && !isNaN(p.CUPO_MAXIMO)) cupoMaximo = Number(p.CUPO_MAXIMO);

    let saldoPendiente = 0;
    if (typeof getSaldoPendiente === "function") {
      saldoPendiente = getSaldoPendiente(solicitudId) || 0;
    }

    Logger.log("💰 Saldo pendiente actual: %s | Cupo máximo: %s", saldoPendiente, cupoMaximo);

    if (saldoPendiente >= cupoMaximo) {
      Logger.log("⛔ Cliente ya está en cupo máximo → 0");
      return 0;
    }

    let cupoDisponible = Math.max(0, cupoMaximo - saldoPendiente);
    let montoNuevo = Math.min(montoSolicitado, cupoDisponible);

    let montoAprobado = saldoPendiente > 0 ? saldoPendiente + montoNuevo : montoNuevo;
    if (!montoAprobado || isNaN(montoAprobado) || montoAprobado <= 0) return 0;

    Logger.log("✅ montoAprobable_ → %s", montoAprobado);
    return Number(montoAprobado);

  } catch (err) {
    Logger.log("❌ Error en montoAprobable_: %s", err);
    return 0;
  }
}
function evaluarSolicitud(e){
  const ss = e.source || SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName(SHEET_INPUT);
  const r  = e.range.getRow();

  const hdr = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const rec = toObject_(hdr, sh.getRange(r,1,1,hdr.length).getDisplayValues()[0]); // display para evitar tipos raros

  // --- normaliza fecha_inicio_de_contrato_actual (como ya tenías)
  const finicio = rec.fecha_inicio_de_contrato_actual || rec.fecha_inicio || rec['fecha_inicio'];
  if (finicio && !rec.fecha_inicio_de_contrato_actual) rec.fecha_inicio_de_contrato_actual = finicio;

  // --- lee estado verificación
  const st = _readVerifiedStatus_(rec);

  if (st !== 'VERIFIED') {
    // 1) asegurar fila en HR_verified
    try {
      const canonId = _canonId_(rec.solicitud_id || rec['Solicitud_ID'] || rec.id || '');
      const rtag    = e.rtag || '';
      if (typeof _ensureHRVerifiedRow_ === 'function') {
        _ensureHRVerifiedRow_(ss, Object.assign({}, rec, { solicitud_id: canonId }), rtag);
      }
    } catch(err){
      Logger.log('⚠️ _ensureHRVerifiedRow_ falló: ' + err);
    }

    // 2) marcar Status = PENDING_HR en Solicitudes
    try {
      const H = hdr.map(h => String(h).trim().toLowerCase());
      let iSt = H.indexOf('status');
      if (iSt === -1) { iSt = H.length; sh.getRange(1, iSt+1).setValue('Status'); }
      sh.getRange(r, iSt+1).setValue('PENDING_HR');
      SpreadsheetApp.flush();
      Logger.log('✅ Status en Solicitudes actualizado a PENDING_HR para %s', rec.solicitud_id || '(sin id)');
    } catch(err){
      Logger.log('⚠️ No pude actualizar Status=PENDING_HR: ' + err);
    }

    return; // salimos hasta que RRHH verifique
  }

  // --- flujo VERIFIED (score/decision)
  const p        = loadParams_();
  const score    = calcScore_(rec, p);
  const decision = decide_(score, rec, p);
  const tipoSol  = _normTipo_(e.tipoSolicitud || rec['tipo_solicitud'] || 'nuevo');

  writeDecision_(rec, score, decision, p, tipoSol, e.rtag || '');
}
function reevaluarCartera(){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName(SHEET_OUTPUT);
  const p  = loadParams_();

  const data = sh.getDataRange().getValues();
  const hdr  = data.shift();
  const ix   = hdr.reduce((o,c,i)=>(o[c]=i,o),{});
  data.forEach((r,i)=>{
    if (r[ix.Status]!=='APROBADO') return;
    const rec = toObject_(hdr,r);
    const s   = calcScore_(rec,p);
    const d   = decide_(s,rec,p);
    if (d!==r[ix.Status]){
      sh.getRange(i+2,ix.Status+1).setValue(d);
      sh.getRange(i+2,ix.Score +1 ).setValue(s);
    }
  });
}

/** Genera un ID base_Rn (legacy para portal externo) */
function generarIdRetanqueo(baseId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fuentes = ['Solicitudes', 'HR_verified'];
  const existentes = new Set();
  fuentes.forEach(nombre => {
    const sh = ss.getSheetByName(nombre);
    if (!sh) return;
    const vals = sh.getRange(2, 1, Math.max(sh.getLastRow()-1,0), 1).getValues();
    vals.forEach(([id]) => { if (id) existentes.add(String(id).toUpperCase().trim()); });
  });
  const baseUp = String(baseId).toUpperCase().trim();
  let maxN = 0;
  existentes.forEach(id => {
    if (id.startsWith(baseUp + '_R')) {
      const m = id.match(/_R(\d+)$/i);
      if (m) maxN = Math.max(maxN, parseInt(m[1],10) || 0);
    }
  });
  return baseId + '_R' + (maxN + 1);
}

function enqueuePortal_(ss, solicitudId, tipo) {
  const sh = ss.getSheetByName('PORTAL_TRIGGER') || ss.insertSheet('PORTAL_TRIGGER');
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Solicitud_ID','tipo_solicitud','estado','timestamp']);
  }
  const baseId = String(solicitudId).replace(/_R\d+$/i,'');
  const tipoLc = String(tipo||'nuevo').toLowerCase();
  const idQueViaja = (tipoLc === 'retanqueo') ? generarIdRetanqueo(baseId) : solicitudId;
  sh.appendRow([idQueViaja, tipoLc, 'TO_PORTAL', new Date()]);
  Logger.log(`🧩 enqueuePortal_: ${solicitudId} → ${idQueViaja} (${tipoLc})`);
  return idQueViaja;
}
/* ---------- graba decisión (rtag opcional; idempotencia real bajo lock; sin duplicar portal) ---------- */
function writeDecision_(rec, score, dec, p, tipoSolicitud /*= 'nuevo'*/, rtag /*= ''*/) {
  var solicitudId;
  var loanId = null, quota = null;
  var ss, out;

  // Lock de script para evitar carreras (decisiones/loans duplicados)
  const lock = LockService.getScriptLock();

  try {
    ss  = SpreadsheetApp.openById(MASTER_ID);
    out = ss.getSheetByName(SHEET_OUTPUT) || ss.insertSheet(SHEET_OUTPUT);

    solicitudId = rec.solicitud_id || rec['Solicitud_ID'];

    // ——— headers en Decisiones ———
    (function _ensureDecisionsHeader_(){
      if (out.getLastRow() === 0 && out.getLastColumn() === 0) {
        out.appendRow([
          'solicitud_id', 'decision', 'monto', 'score', 'comentario',
          'rec_json', 'timestamp', 'tipo_solicitud', 'R_tag'
        ]);
      } else {
        var H = out.getRange(1,1,1,Math.max(1,out.getLastColumn())).getDisplayValues()[0]
                 .map(function(h){return String(h).trim();});
        if (H.map(function(x){return x.toLowerCase();}).indexOf('r_tag') === -1) {
          out.getRange(1, out.getLastColumn()+1).setValue('R_tag');
        }
      }
    })();

    // ——— datos clave (fallback desde Solicitudes) ———
    var montoSolicitado = Number(rec.req_amt || rec['req_amt'] || 0);
    var salario         = Number(rec.salario || rec['salario'] || 0);
    var empresa         = rec.empresa || '';
    tipoSolicitud       = _normTipo_(tipoSolicitud || 'nuevo');

    if (!montoSolicitado || !salario || !empresa || !tipoSolicitud) {
      try {
        var shSolicitudes = ss.getSheetByName('Solicitudes');
        if (shSolicitudes && shSolicitudes.getLastRow() > 1) {
          var dataSol = shSolicitudes.getDataRange().getValues();
          var headSol = dataSol[0].map(function(h){ return String(h).toLowerCase().trim(); });
          var idxSolId   = headSol.indexOf('solicitud_id');
          var idxReqAmt  = headSol.indexOf('req_amt');
          var idxSalario = headSol.indexOf('salario');
          var idxTipoSol = headSol.indexOf('tipo_solicitud');
          var idxEmp     = headSol.indexOf('empresa');

          var filaSol = dataSol.findIndex(function(r){
            return String(r[idxSolId]).trim() === String(solicitudId).trim();
          });

          if (filaSol !== -1) {
            if (!montoSolicitado && idxReqAmt  !== -1) montoSolicitado = Number(dataSol[filaSol][idxReqAmt]  || 0);
            if (!salario         && idxSalario !== -1) salario         = Number(dataSol[filaSol][idxSalario] || 0);
            if (!tipoSolicitud   && idxTipoSol !== -1) tipoSolicitud   = _normTipo_(String(dataSol[filaSol][idxTipoSol] || 'nuevo'));
            if (!empresa         && idxEmp     !== -1) empresa         = String(dataSol[filaSol][idxEmp]     || '');
          }
        }
      } catch (e) {
        Logger.log('⚠️ Fallback desde Solicitudes falló: ' + e);
      }
    }

    // ——— decisión y normalizaciones ———
    var decStr = (typeof dec === 'string') ? dec : (dec && dec.status ? String(dec.status) : '');
    var decUP  = String(decStr || '').toUpperCase().trim();

    rtag = rtag ? String(rtag).trim().toUpperCase() : '';
    var isRetanqueo = !!rtag;

    Logger.log("📌 Datos para %s → req_amt: %s | salario: %s | tipo: %s | rtag: %s | decision: %s",
               solicitudId, montoSolicitado, salario, tipoSolicitud, (rtag||'∅'), decUP);

    // ——— chequeo rápido (best effort) sin lock ———
    var existsQuick = isRetanqueo
      ? _alreadyHasDecisionForCycle_(ss, solicitudId, rtag)
      : _alreadyHasDecisionForId_(ss, solicitudId);
    if (existsQuick) {
      Logger.log("⛔️ Ya hay DECISION (pre-lock) para %s %s. No duplico.",
                 solicitudId, isRetanqueo ? ('('+rtag+')') : '(nuevo)');
      return { ok:true, skipped:true, reason:'DECISION_EXISTS' };
    }

    // ——— CRITICAL SECTION: re-chequeo + (loan si aprobado) + appendRow ———
    try { lock.waitLock(5000); } catch(e) { Logger.log('⏳ writeDecision_: no pude obtener lock inmediato: ' + e); }

    // Re-chequeo idempotente BAJO LOCK (la verdad final)
    var existsFinal = isRetanqueo
      ? _alreadyHasDecisionForCycle_(ss, solicitudId, rtag)
      : _alreadyHasDecisionForId_(ss, solicitudId);
    if (existsFinal) {
      Logger.log("⛔️ (lock) Ya hay DECISION para %s %s. No duplico.",
                 solicitudId, isRetanqueo ? ('('+rtag+')') : '(nuevo)');
      return { ok:true, skipped:true, reason:'DECISION_EXISTS' };
    }

    // Crear loan SOLO si APROBADO (chequeo y creación bajo lock para evitar dobles)
    if (decUP === 'APROBADO') {
      var alreadyLoan = isRetanqueo
        ? _alreadyHasLoanForCycle_(ss, solicitudId, rtag)
        : _alreadyHasLoanForId_(ss, solicitudId);

      if (alreadyLoan) {
        Logger.log("⛔️ Ya hay LOAN para %s %s. No duplico.",
                   solicitudId, isRetanqueo ? ('('+rtag+')') : '(nuevo)');
      } else {
        var resLedger = createLoanLedger(
          solicitudId,
          montoSolicitado,
          { email: rec.email || rec.Email || '', rtag : rtag || '' }
        ) || {};
        loanId = resLedger.loanId || null;
        quota  = resLedger.quota  || null;

        if (!loanId) { Logger.log("⏹ No se creó préstamo para %s → monto final 0 o inválido", solicitudId); }
      }
    }

    // Append de la decisión (bajo lock)
    var row = [
      solicitudId, decUP, Number(montoSolicitado || 0), score,
      'Monto/score bajo política', JSON.stringify(rec).slice(0, 4000),
      new Date(), tipoSolicitud
    ];
    out.appendRow(row);
    var newRow = out.getLastRow();
    try {
      var headOut = out.getRange(1,1,1,out.getLastColumn()).getDisplayValues()[0]
                      .map(function(h){ return String(h).toLowerCase().trim(); });
      var idxRtag = headOut.indexOf('r_tag');
      if (idxRtag > -1) out.getRange(newRow, idxRtag+1).setValue(rtag || '');
    } catch (e) { Logger.log('⚠️ No pude fijar R_tag en Decisiones: ' + e); }
    Logger.log("📌 Decisión registrada en hoja Decisiones para %s (rtag=%s)", solicitudId, rtag||'∅');

    // Encolado y status portal solo si APROBADO (fuera del lock principal, pero aún en try)
    if (decUP === 'APROBADO') {
      var tipoStable = (rtag && String(rtag).trim()) ? 'retanqueo' : (tipoSolicitud || 'nuevo');
      try { PRT_enqueuePendingEmailOnce_(ss, solicitudId, tipoStable, rtag || ''); }
      catch(e){ Logger.log('⚠️ PRT_enqueuePendingEmailOnce_ error: ' + e); }

      try {
        if (typeof setLoanStatus_ === 'function') {
          try { setLoanStatus_(ss, solicitudId, (rtag||''), 'PENDING_EMAIL'); }
          catch(e1){ try { setLoanStatus_(solicitudId, 'PENDING_EMAIL'); } catch(e2){} }
        }
      } catch(_){}

      Logger.log('📨 Encolado MAESTRO.PORTAL_TRIGGER → PENDING_EMAIL base=%s | tipo=%s | rtag=%s',
                solicitudId, tipoStable, (rtag||'∅'));
    } else {
      Logger.log('⛔ No encolo correo: decisión=%s', decUP);
    }

    // Correo simple opcional
    try {
      var mail = rec.email || rec.Email;
      var modo = String(p && p.MODO_ENVIO || 'PORTAL').toUpperCase();
      var habilitarSimple = String(p && p.ENVIAR_CORREO_SIMPLE || 'FALSE').toUpperCase() === 'TRUE';
      if (decUP === 'APROBADO' && mail && habilitarSimple && modo === 'SIMPLE') {
        var link = (p.PORTAL_URL || '') + '?loanId=' + encodeURIComponent(loanId||'');
        sendCalendarEmail_(mail, montoSolicitado, quota, link);
      }
    } catch (err7) {
      Logger.log("⚠️ Correo simple (opcional) omitido: " + err7);
    }

    return { ok:true, data:{ solicitudId: solicitudId, decision: decUP, rtag: (rtag||'') } };

  } catch (err) {
    Logger.log("❌ Error en writeDecision_: " + err);
    return { ok:false, reason:String(err), solicitudId: solicitudId || '' };

  } finally {
    // Liberar lock si lo tenemos
    try { lock.releaseLock(); } catch(_){}

    // Marcar VERIFIED en Solicitudes (best effort, fuera del lock)
    try {
      var shSolicitudes2 = ss && ss.getSheetByName('Solicitudes');
      if (shSolicitudes2 && shSolicitudes2.getLastRow() > 1) {
        var dataSol2 = shSolicitudes2.getDataRange().getValues();
        var headSol2 = dataSol2[0].map(function(h){ return String(h).toLowerCase().trim(); });
        var idxSolId2  = headSol2.indexOf('solicitud_id');
        var idxStatus2 = headSol2.indexOf('status');
        var filaSol2 = dataSol2.findIndex(function(r){
          return String(r[idxSolId2]).trim() === String(solicitudId).trim();
        });
        if (filaSol2 !== -1 && idxStatus2 !== -1) {
          shSolicitudes2.getRange(filaSol2 + 1, idxStatus2 + 1).setValue('VERIFIED');
          Logger.log("✅ Status en Solicitudes actualizado a VERIFIED para %s", solicitudId);
        }
      }
    } catch (err5) {
      Logger.log("❌ Error actualizando Status en Solicitudes: " + err5);
    }
  }
}

/**
 * Calcula el monto “nuevo” para retanqueo leyendo HR_verified.
 */
function _computeRetanqueoMonto_(ss, solicitudId, rowOrAdic) {
  const shHR = ss.getSheetByName('HR_verified');
  if (!shHR) throw new Error('HR_verified no encontrado');

  const P = (typeof _loadParamsDict_==='function') ? _loadParamsDict_(ss)
        : (typeof loadParams_==='function' ? loadParams_() : {});
  const CUPOMAX = Number(P.CUPO_MAXIMO) || 500;
  const MAX_ADD = Number(P.MAX_ADICIONAL || P.TOPE_ADICIONAL || 500) || 500;

  const saldoPendiente = (typeof getSaldoPendiente==='function')
    ? Number(getSaldoPendiente(solicitudId) || 0) : 0;

  let adicional = 0;
  if (typeof rowOrAdic === 'number' && rowOrAdic >= 2) {
    const lastCol = shHR.getLastColumn();
    const H = shHR.getRange(1,1,1,lastCol).getDisplayValues()[0]
                .map(h => String(h).toLowerCase().trim());
    const row = shHR.getRange(rowOrAdic,1,1,lastCol).getValues()[0];

    let iAdd = H.indexOf('req_amt_add');
    if (iAdd < 0) iAdd = H.findIndex(h => /adicional|monto.*adicional|req[_\s]?add/.test(h));
    const iReq = H.indexOf('req_amt');

    if (iAdd > -1) adicional = Number(row[iAdd] || 0);
    if ((!adicional || !isFinite(adicional)) && iReq > -1) adicional = Number(row[iReq] || 0);
  } else if (rowOrAdic != null) {
    adicional = Number(rowOrAdic) || 0;
  }

  if (!isFinite(adicional) || adicional <= 0) adicional = 0;
  adicional = Math.min(adicional, MAX_ADD);

  const cupoDisponible = Math.max(0, CUPOMAX - saldoPendiente);
  const montoNuevo     = Math.min(adicional, cupoDisponible);

  return { saldoPendiente, adicional, montoNuevo };
}

/** ===== Retanqueo: siguiente R_tag SIN escribir en HR (case-insensitive) ===== */
function retanqueoNextRtagNoWrite_(ss, solicitudId){
  try{
    ss = ss || SpreadsheetApp.openById(MASTER_ID);
    const idKey = String(solicitudId||'').trim().toUpperCase();
    if (!idKey) return 'R1';

    var maxR = 0;

    function collectMaxR_(sheetName, idCols, tagCols){
      const sh = ss.getSheetByName(sheetName);
      if (!sh || sh.getLastRow()<2) return;
      const H  = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(function(h){ return String(h).toLowerCase().trim(); });
      const iId = (function(){
        for (var n=0; n<idCols.length; n++){
          var j = H.indexOf(idCols[n]);
          if (j>-1) return j;
        }
        return -1;
      })();
      const iTag = (function(){
        for (var n=0; n<tagCols.length; n++){
          var j = H.indexOf(tagCols[n]);
          if (j>-1) return j;
        }
        return -1;
      })();
      if (iId<0 || iTag<0) return;
      const n = sh.getLastRow()-1;
      const V = sh.getRange(2,1,n,sh.getLastColumn()).getDisplayValues();
      for (var r=0; r<n; r++){
        var id  = String(V[r][iId]||'').trim().toUpperCase();
        if (id !== idKey) continue;
        var tag = String(V[r][iTag]||'').trim().toUpperCase();
        var m = tag.match(/^R(\d+)$/i);
        if (m){
          var num = parseInt(m[1],10) || 0;
          if (num > maxR) maxR = num;
        }
      }
    }

    collectMaxR_('Loans',       ['solicitud_id','solicitud id'], ['r_tag','rtag']);
    collectMaxR_('HR_verified', ['solicitud_id','solicitud id'], ['r_tag','rtag']);
    var outName = (typeof SHEET_OUTPUT!=='undefined' && SHEET_OUTPUT) ? SHEET_OUTPUT : 'Decisiones';
    collectMaxR_(outName,       ['solicitud_id','solicitud id'], ['r_tag','rtag']);

    return 'R' + String((maxR||0)+1);
  }catch(e){
    Logger.log('⚠️ retanqueoNextRtagNoWrite_ error: ' + e);
    return 'R1';
  }
}
/** Expuesto: ejecutar evaluación por Solicitud_ID (idempotencia por ciclo, con cooldown y canonId) */
function evaluarSolicitudEnMaestro(solicitudId){
  if (!solicitudId) throw new Error('Falta solicitudId');

  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName(SHEET_INPUT);
  if (!sh || sh.getLastRow() < 2) throw new Error('Hoja "'+SHEET_INPUT+'" vacía o no encontrada');

  // ⬇️ Headers robustos
  const H = _hdr_(sh).map(_normHeader_);
  const iId      = H.indexOf('solicitud_id');
  let   iStat    = H.indexOf('status');
  const iTipo    = H.indexOf('tipo_solicitud');
  const iRtagCol = H.indexOf('r_tag');
  if (iId === -1) throw new Error('Falta "solicitud_id" en '+SHEET_INPUT);
  if (iStat === -1) { iStat = H.length; sh.getRange(1, iStat+1).setValue('Status'); }

  // ⬇️ Carga filas y busca por canonId
  const V   = sh.getRange(2,1, sh.getLastRow()-1, sh.getLastColumn()).getDisplayValues();
  const canonId = _canonId_(solicitudId);
  const pos0 = V.findIndex(r => _canonId_(r[iId]) === canonId);
  if (pos0 === -1) throw new Error('No se encontró '+solicitudId);
  const row1 = pos0 + 2;

  // ⬇️ Feature flag de retanqueo
  const P = (typeof loadParams_==='function') ? loadParams_() : {};
  const retanqueoEnabled = String(P.AUT_RETANQUEO_ENABLED || 'TRUE').toUpperCase() !== 'FALSE';

  // ⬇️ Determinar tipo
  let tipoHoja   = iTipo>-1 ? String(V[pos0][iTipo]||'') : '';
  tipoHoja       = _normTipo_(tipoHoja);
  let rtag       = (iRtagCol>-1 ? String(V[pos0][iRtagCol]||'') : '').trim().toUpperCase();
  rtag           = /^R\d+$/.test(rtag) ? rtag : '';

  let tipoFinal  = rtag ? 'retanqueo' : (tipoHoja || 'nuevo');
  if (!retanqueoEnabled && tipoFinal === 'retanqueo') {
    Logger.log('🚫 Retanqueo deshabilitado por AUT_RETANQUEO_ENABLED → forzando NUEVO');
    tipoFinal = 'nuevo';
    rtag = '';
  }

  // ⬇️ Reglas de retanqueo
  if (tipoFinal === 'retanqueo') {
    // Fallback sin escribir si vino vacío
    if (!rtag && typeof retanqueoNextRtagNoWrite_ === 'function') {
      rtag = retanqueoNextRtagNoWrite_(ss, canonId);
    }

    // Asegura columna y, si sigue vacío, reserva en Maestro (idempotente)
    const iR = _ensureHRcol_(sh, 'R_tag');
    if (!rtag) {
      const curCell = String(sh.getRange(row1, iR+1).getDisplayValue()||'').trim().toUpperCase();
      rtag = /^R\d+$/.test(curCell) ? curCell : '';
    }
    if (!rtag) {
      rtag = (typeof _getOrReserveRtag_ === 'function') ? _getOrReserveRtag_(ss, canonId) : 'R1';
      sh.getRange(row1, iR+1).setValue(rtag);
      SpreadsheetApp.flush();
    }

    // Guardias de idempotencia por ciclo (usa canonId)
    if (typeof _alreadyHasLoanForCycle_ === 'function' && _alreadyHasLoanForCycle_(ss, canonId, rtag)) {
      Logger.log(`⛔️ Ya existe Loan para ${canonId} ${rtag}. Marco procesado y salgo.`);
      try { if (typeof _markCycleProcessed_ === 'function') _markCycleProcessed_(sh, row1, rtag); } catch(_){}
      return;
    }
    if (typeof _isCycleProcessed_ === 'function' && _isCycleProcessed_(sh, row1, rtag)) {
      Logger.log(`⛔️ Ciclo ya procesado: ${canonId} ${rtag}. No repito.`);
      return;
    }

    // Monto retanqueo → req_amt (si tienes esta regla)
    try {
      const calc = _computeRetanqueoMonto_(ss, solicitudId, row1);
      const iReq = H.indexOf('req_amt');
      if (iReq > -1 && Number.isFinite(calc.montoNuevo) && calc.montoNuevo > 0) {
        sh.getRange(row1, iReq+1).setValue(calc.montoNuevo);
        Logger.log(`🔧 Retanqueo ► saldo=${calc.saldoPendiente} + adicional=${calc.adicional} → nuevo=${calc.montoNuevo}`);
      }
    } catch(e){ Logger.log('⚠️ computeRetanqueoMonto falló: '+e); }
  } else {
    rtag = ''; // nuevo
  }
  // ⬇️ Disparo del motor (pasamos rtag)
  const fake = { range: sh.getRange(row1, iStat+1), source: ss, tipoSolicitud: tipoFinal, rtag: rtag || '' };
  Logger.log(`⚙️ evaluarSolicitudEnMaestro ► id=${solicitudId} | tipoHoja=${tipoHoja||'(vacío)'} | tipoFinal=${tipoFinal} | rtag=${rtag||'∅'}`);
  evaluarSolicitud(fake);

  // ⬇️ Post: taggear último Loan/Decision y marcar procesado (usa canonId)
  if (tipoFinal === 'retanqueo' && rtag) {
    try { if (typeof _ensureLoansRtagCol_ === 'function') _ensureLoansRtagCol_(ss); } catch(_){}
    try { if (typeof _tagLastLoanForId_   === 'function') _tagLastLoanForId_(ss, canonId, rtag); } catch(_){}
    try { if (typeof _ensureDecisionsRtagCol_ === 'function') _ensureDecisionsRtagCol_(ss); } catch(_){}
    try { if (typeof _tagLastDecisionForId_   === 'function') _tagLastDecisionForId_(ss, canonId, rtag); } catch(_){}
    try { if (typeof _markCycleProcessed_     === 'function') _markCycleProcessed_(sh, row1, rtag); } catch(_){}
  }
}
/**
 * ► Llamado desde el PORTAL cuando DocuSign confirma firma.
 * Propaga el estado a Loans / PORTAL_TRIGGER / HR_verified.
 */
function propagateStatusFromPortal(solicitudId, status) {
  try {
    const maestro = SpreadsheetApp.openById(MASTER_ID);
    const hojasObjetivo = ['HR_verified', 'Edicion', 'Loans'];
    const want = _canonId_(solicitudId);

    hojasObjetivo.forEach(nombreHoja => {
      const hoja = maestro.getSheetByName(nombreHoja);
      if (!hoja) { Logger.log(`⚠️ Hoja no encontrada: ${nombreHoja}`); return; }

      const H = _hdr_(hoja).map(_normHeader_);
      const iId = _idxSmart_(hoja, 'solicitud_id', 'solicitud id', 'id');
      // preferimos 'status' en Loans, 'verificado' en HR/Edición
      const iStatus = (nombreHoja === 'Loans')
        ? H.indexOf('status')
        : Math.max(H.indexOf('verificado'), H.indexOf('status'));

      if (iId < 0 || iStatus < 0) {
        Logger.log(`⚠️ Columnas no encontradas en hoja: ${nombreHoja}`);
        return;
      }

      // Si el target es 'verificado', mapea a YES/'' para no romper gating
      const targetColName = H[iStatus];
      const isYes = _isVerified_(status) || /^(SIGNED|ACCEPTED|DISBURSED|ACTIVE|PAID)$/i.test(String(status));
      const writeVal = (targetColName === 'verificado') ? (isYes ? 'YES' : '') : status;

      const V = hoja.getDataRange().getDisplayValues();
      let cambios = 0;
      for (let i = 1; i < V.length; i++) {
        if (_canonId_(V[i][iId]) === want) {
          hoja.getRange(i + 1, iStatus + 1).setValue(writeVal);
          cambios++;
        }
      }
      Logger.log(`📄 Hoja: ${nombreHoja} | Solicitud: ${solicitudId} | Status aplicado: ${writeVal} | Filas actualizadas: ${cambios}`);
    });

    Logger.log(`✅ Cambio propagado desde portal para solicitud ${solicitudId} con estado "${status}"`);
  } catch (err) {
    Logger.log(`❌ Error en propagateStatusFromPortal: ${err}`);
  }
}
/** ====== MAESTRO: autosync desde HR_verified y disparo de motor (idempotente por ciclo) ====== */
function autoSyncPortalRH(){
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(120000)) { Logger.log('⏳ Otro autoSync en curso; salgo.'); return; }

  // ==== Helpers locales, sin depender de _hdr_/_idxSmart_ ===================
  function _hdr1D_(sh){
    if (!sh || sh.getLastRow() < 1) return [];
    const row = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getDisplayValues()[0];
    return Array.isArray(row) ? row : [];
  }
  function _normHeader_(s){
    return String(s||'')
      .normalize('NFD').replace(/[\u0300-\u036f]/g,'')
      .toLowerCase().trim().replace(/\s+/g,'_');
  }
  function _idxMany_(H, ...names){
    const Hn = H.map(_normHeader_);
    for (const n of names){
      const j = Hn.indexOf(_normHeader_(n));
      if (j > -1) return j;
    }
    return -1;
  }
  function _ensureCol_(sh, name){
    const H = _hdr1D_(sh);
    const Hn = H.map(_normHeader_);
    let idx = Hn.indexOf(_normHeader_(name));
    if (idx > -1) return idx;
    const newCol = H.length + 1;
    sh.getRange(1, newCol).setValue(name);
    return newCol - 1;
  }
  function _okNum(v,min,max){ const n=Number(v); return Number.isFinite(n) && n>=min && n<=max; }
  function _isVerifiedLocal_(v){
    const s = String(v||'').trim().toUpperCase();
    return s==='VERIFIED'||s==='VERIFICADO'||s==='YES'||s==='SI'||s==='APPROVED'||s==='OK'||s==='1';
  }
  function _normTipo_(s){
    s = String(s||'').toLowerCase().trim();
    return (s==='retanqueo' || s==='refinanciamiento' || /^refi/.test(s)) ? 'retanqueo' : 'nuevo';
  }
  // ==========================================================================

  try {
    const ss = SpreadsheetApp.openById(MASTER_ID);
    const sh = ss.getSheetByName('HR_verified');
    if (!sh || sh.getLastRow() < 2){ Logger.log('ℹ️ HR_verified vacío'); return; }

    // Header y cuerpo
    const HROW = _hdr1D_(sh);
    const HLOW = HROW.map(s => String(s).toLowerCase().trim());
    const nRows = sh.getLastRow() - 1;
    const V     = nRows > 0 ? sh.getRange(2,1,nRows, sh.getLastColumn()).getDisplayValues() : [];

    // Índices (sin _idxSmart_)
    const iId   = _idxMany_(HROW, 'solicitud_id','solicitud id','id');
    const iVer  = _idxMany_(HROW, 'verificado','verified','status');
    const iRtgC = _idxMany_(HROW, 'r_tag','rtag');
    let   iTipo = _idxMany_(HROW, 'tipo_solicitud','tipo');

    // Riesgo/Desempeño por regex sobre HLOW
    const iRisk = HLOW.findIndex(h=>/riesgo.*1.*10/.test(h));
    const iPerf = HLOW.findIndex(h=>/(desempeno|desempeño).*1.*5/.test(h));

    // Guards
    if (iId < 0 || iVer < 0) { Logger.log('❌ HR_verified sin columnas detectables de solicitud_id o verificado'); return; }
    if (iRisk < 0) Logger.log('⚠️ No se detectó columna de riesgo (1–10)');
    if (iPerf < 0) Logger.log('⚠️ No se detectó columna de desempeño (1–5)');
    if (iTipo < 0) Logger.log('ℹ️ No se detectó tipo_solicitud/tipo (se asumirá por lógica más adelante)');

    // Flags procesados
    const DISABLE  = (typeof HR_DISABLE_PROCESSED_FLAGS !== 'undefined') && HR_DISABLE_PROCESSED_FLAGS;
    const iRtag    = _ensureCol_(sh, 'R_tag'); // siempre garantizado
    const iProcTag = DISABLE ? -1 : _ensureCol_(sh, 'Processed_R_tag');
    const iProcNew = DISABLE ? -1 : _ensureCol_(sh, 'Processed_New');

    const seen = new Set(); // id|ciclo ó id|NEW
    let motores = 0;

    for (let rx = V.length - 1; rx >= 0; rx--){
      const row1 = rx + 2;

      const idRaw = String(V[rx][iId]||'').trim();
      if (!idRaw) continue;

      const canon = (typeof _canonId_==='function') ? _canonId_(idRaw) : idRaw.toUpperCase();

      const ver   = String(V[rx][iVer]||'').trim();
      const risk  = (iRisk>-1) ? V[rx][iRisk] : '';
      const perf  = (iPerf>-1) ? V[rx][iPerf] : '';
      const tipH  = (iTipo>-1) ? String(V[rx][iTipo]||'').toLowerCase().trim() : '';

      // R_tag limpio
      let rtagCell = '';
      if (iRtgC > -1) {
        rtagCell = String(V[rx][iRtgC]||'').trim().toUpperCase();
        if (!/^R\d+$/.test(rtagCell)) rtagCell = '';
      } else {
        // si la columna no existía, iRtag apunta a la creada arriba
        rtagCell = String(sh.getRange(row1, iRtag+1).getDisplayValue()||'').trim().toUpperCase();
        if (!/^R\d+$/.test(rtagCell)) rtagCell = '';
      }

      const tipoF  = rtagCell ? 'retanqueo' : (_normTipo_(tipH) || 'nuevo');

      // Gating fuerte
      const isVerified = _isVerifiedLocal_(ver);
      const riesgoOk   = _okNum(risk, 1, 10);
      const perfOk     = _okNum(perf, 1, 5);
      if (!(isVerified && riesgoOk && perfOk)) continue;

      // Dedupe por (canonId + ciclo) o (canonId + NEW)
      const key = canon + '|' + (tipoF === 'retanqueo' ? (rtagCell||'∅') : 'NEW');
      if (seen.has(key)) continue;
      seen.add(key);

      if (tipoF === 'retanqueo'){
        // Asegurar ciclo en HR si no existe
        if (!rtagCell){
          rtagCell = (typeof _getOrReserveRtag_ === 'function') ? _getOrReserveRtag_(ss, canon) : 'R1';
          sh.getRange(row1, iRtag+1).setValue(rtagCell);
          SpreadsheetApp.flush();
        }

        // Idempotencia por ciclo
        const cycleDone =
          (typeof _isCycleProcessed_ === 'function' && _isCycleProcessed_(sh, row1, rtagCell)) ||
          (typeof _alreadyHasLoanForCycle_ === 'function' && _alreadyHasLoanForCycle_(ss, canon, rtagCell));

        if (cycleDone){
          if (iProcTag>-1) sh.getRange(row1, iProcTag+1).setValue('YES');
          continue;
        }

        Logger.log(`🚀 Motor (retanqueo) → ${canon} ciclo ${rtagCell}`);
        evaluarSolicitudEnMaestro(canon);                 // rtag se resuelve dentro
        if (typeof _markCycleProcessed_ === 'function') _markCycleProcessed_(sh, row1, rtagCell);
        if (iProcTag>-1) sh.getRange(row1, iProcTag+1).setValue('YES');
        motores++;

      } else {
        // Idempotencia por nuevo
        const proc = (iProcNew>-1) ? String(sh.getRange(row1, iProcNew+1).getDisplayValue()||'').trim().toUpperCase() : '';
        const hasLoan = (typeof _alreadyHasLoanForId_ === 'function') ? _alreadyHasLoanForId_(ss, canon) : false;
        if (proc === 'YES' || hasLoan){
          if (iProcNew>-1 && proc!=='YES') sh.getRange(row1, iProcNew+1).setValue('YES');
          continue;
        }

        Logger.log(`🚀 Motor (nuevo) → ${canon}`);
        evaluarSolicitudEnMaestro(canon);
        if (iProcNew>-1) sh.getRange(row1, iProcNew+1).setValue('YES');
        motores++;
      }
    }

    Logger.log(`✅ autoSyncPortalRH terminó. Motores: ${motores}`);
  } finally {
    try{ lock.releaseLock(); }catch(_){}
  }
}

/** Trata varias formas de “verificado” que hemos visto en datos reales */
function _isVerified_(v){
  const t = String(v||'').trim().toUpperCase();
  return t === 'VERIFIED' || t === 'VERIFICADO' || t === 'YES' || t === 'SI' || t === 'APPROVED' || t === '1';
}

/** Helper numérico para HR_verified: rango válido y número finito */
function _okNumHr_(v,min,max){ 
  const n = Number(v); 
  return Number.isFinite(n) && n>=min && n<=max; 
}

function _alreadyHasLoanForCycle_(ss, solicitudId, rtag) {
  if (!rtag) return false;
  const shL = ss.getSheetByName('Loans');
  if (!shL || shL.getLastRow() < 2) return false;

  const V = shL.getDataRange().getDisplayValues();
  const H = V[0].map(h => String(h).toLowerCase().trim());
  const iSol = H.indexOf('solicitud_id');
  const iRtg = H.indexOf('r_tag');
  const iSt  = H.indexOf('status');
  if (iSol < 0 || iRtg < 0) return false;

  const wantId  = _canonId_(solicitudId);
  const wantTag = String(rtag).trim().toUpperCase();

  const BLOCK_STATES = new Set(['PENDING_EMAIL','ACCEPTED','SIGNED','DISBURSED','ACTIVE','PAID']);

  for (let r = 1; r < V.length; r++) {
    if (_canonId_(V[r][iSol]) !== wantId) continue;
    if (String(V[r][iRtg] || '').trim().toUpperCase() !== wantTag) continue;
    const st = String(iSt > -1 ? V[r][iSt] : '').trim().toUpperCase();
    if (BLOCK_STATES.has(st)) return true;
  }
  return false;
}


/** ¿Ya existe DECISION para (ID, R_tag)? */
function _alreadyHasDecisionForCycle_(ss, solicitudId, rtag){
  var sheetName = (typeof SHEET_OUTPUT!=='undefined' && SHEET_OUTPUT) ? SHEET_OUTPUT : 'Decisiones';
  var sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return false;
  var V = sh.getDataRange().getDisplayValues();
  var H = V[0].map(function(h){ return String(h).toLowerCase().trim(); });
  var iId  = H.indexOf('solicitud_id');
  var iTag = H.indexOf('r_tag');
  if (iId < 0 || iTag < 0) return false;

  var wantId  = _canonId_(solicitudId);
  var wantTag = String(rtag||'').toUpperCase().trim();
  for (var i=1;i<V.length;i++){
    var gotId  = _canonId_(V[i][iId]);
    var gotTag = String(V[i][iTag]||'').toUpperCase().trim();
    if (gotId===wantId && gotTag===wantTag) return true;
  }
  return false;
}

/** ¿Ya existe DECISION para (ID “nuevo”)? */
function _alreadyHasDecisionForId_(ss, solicitudId){
  var sheetName = (typeof SHEET_OUTPUT!=='undefined' && SHEET_OUTPUT) ? SHEET_OUTPUT : 'Decisiones';
  var sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return false;
  var V = sh.getDataRange().getDisplayValues();
  var H = V[0].map(function(h){ return String(h).toLowerCase().trim(); });
  var iId  = H.indexOf('solicitud_id');
  var iTag = H.indexOf('r_tag'); // puede no existir
  if (iId < 0) return false;

  var want = _canonId_(solicitudId);
  for (var r=1; r<V.length; r++){
    var got = _canonId_(V[r][iId]);
    var tag = (iTag>-1) ? String(V[r][iTag]||'').trim() : '';
    if (got === want && !tag) return true;
  }
  return false;
}

/** ¿Ya existe LOAN para (ID “nuevo”)? */
function _alreadyHasLoanForId_(ss, solicitudId){
  var shL = ss.getSheetByName('Loans');
  if (!shL || shL.getLastRow()<2) return false;
  var V = shL.getDataRange().getDisplayValues();
  var H = V[0].map(function(h){ return String(h).toLowerCase().trim(); });
  var iSol = H.indexOf('solicitud_id');
  var iSt  = H.indexOf('status');
  if (iSol < 0) return false;

  var want = _canonId_(solicitudId);
  for (var r=1; r<V.length; r++){
    var got = _canonId_(V[r][iSol]);
    if (got === want){
      var st = iSt>-1 ? String(V[r][iSt]||'').toUpperCase() : '';
      if (!st || /^(PENDING_EMAIL|EMAIL_SENT|ACCEPTED|SIGNED|DISBURSED|ACTIVE|PAID)$/.test(st)) return true;
    }
  }
  return false;
}

// Crea/actualiza la fila en el PORTAL (pestaña "Edicion") para visual
if (typeof _upsertPortalEdicion_ !== 'function') {
  function _upsertPortalEdicion_(solicitudId, defaults){
    try{
      if (typeof PORTAL_ID === 'undefined' || !PORTAL_ID) { Logger.log('⚠️ _upsertPortalEdicion_: PORTAL_ID no definido'); return; }
      const ps  = SpreadsheetApp.openById(PORTAL_ID);
      const sh  = ps.getSheetByName('Edicion') || ps.insertSheet('Edicion');

      const must = ['Solicitud_ID','verificado','req_amt','salario','tiempo en la empresa','Riesgo salida (1-10)','Desempeño (1-5)','Fecha inicio','tipo','R_tag'];
      const H0   = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getDisplayValues()[0];
      const H    = H0.slice();
      must.forEach(col => {
        const i = H.findIndex(h => String(h).trim().toLowerCase() === col.toLowerCase());
        if (i < 0) { sh.getRange(1, H.length+1).setValue(col); H.push(col); }
      });

      const iId   = H.findIndex(h => String(h).trim().toLowerCase() === 'solicitud_id');
      const iRtag = H.findIndex(h => String(h).trim().toLowerCase() === 'r_tag');
      if (iId < 0) { Logger.log('❌ _upsertPortalEdicion_: no pude crear columna Solicitud_ID'); return; }

      const nrows = Math.max(0, sh.getLastRow()-1);
      const vals  = nrows ? sh.getRange(2,1,nrows,sh.getLastColumn()).getDisplayValues() : [];
      let pos     = vals.findIndex(r => String(r[iId]||'').trim() === String(solicitudId).trim());

      if (pos === -1){
        const row = new Array(H.length).fill('');
        row[iId] = solicitudId;
        if (defaults && typeof defaults === 'object'){
          const set = (name, val) => {
            const j = H.findIndex(h => String(h).trim().toLowerCase() === name.toLowerCase());
            if (j > -1 && val != null) row[j] = val;
          };
          set('req_amt', defaults.req_amt);
          set('salario', defaults.salario);
          set('tiempo en la empresa', defaults.tenure);
          set('Fecha inicio', defaults.fecha_inicio);
          set('tipo', (defaults.tipo || 'nuevo').toLowerCase());
        }
        sh.appendRow(row);
        Logger.log('↗️ Portal.Edicion: fila añadida %s', solicitudId);
      } else {
        if (defaults && typeof defaults === 'object'){
          const setCell = (name, val) => {
            const j = H.findIndex(h => String(h).trim().toLowerCase() === name.toLowerCase());
            if (j > -1 && val != null) sh.getRange(pos+2, j+1).setValue(val);
          };
          setCell('req_amt', defaults.req_amt);
          setCell('salario', defaults.salario);
          setCell('tiempo en la empresa', defaults.tenure);
          setCell('Fecha inicio', defaults.fecha_inicio);
          setCell('tipo', (defaults.tipo || 'nuevo').toLowerCase());
        }
        Logger.log('↔️ Portal.Edicion: fila actualizada %s', solicitudId);
      }

      // anti-duplicado (misma solicitud sin R_tag)
      if (iRtag > -1){
        const all = sh.getRange(2,1,Math.max(0, sh.getLastRow()-1), sh.getLastColumn()).getDisplayValues();
        const same = all
          .map((r,idx)=>({idx, id:String(r[iId]||'').trim(), rtag:String(r[iRtag]||'').trim()}))
          .filter(x => x.id === String(solicitudId).trim());
        if (same.length > 1){
          const withTag = same.find(x => x.rtag);
          const without = same.find(x => !x.rtag);
          if (withTag && without){
            sh.deleteRow(without.idx + 2);
            Logger.log('🧹 Portal.Edicion: eliminado duplicado sin R_tag para %s', solicitudId);
          }
        }
      }
    } catch(err){
      Logger.log('⚠️ _upsertPortalEdicion_ falló: ' + err);
    }
  }
}

/** Asegura columna R_tag en Decisiones y devuelve índice 0-based */
function _ensureDecisionsRtagCol_(ss){
  const sheetName = (typeof SHEET_OUTPUT!=='undefined' && SHEET_OUTPUT) ? SHEET_OUTPUT : 'Decisiones';
  const sh = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  const H = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getDisplayValues()[0]
              .map(h => String(h).toLowerCase().trim());
  let iTag = H.indexOf('r_tag');
  if (iTag < 0) { iTag = H.length; sh.getRange(1, iTag+1).setValue('R_tag'); }
  return iTag;
}

/** Etiqueta con R_tag la ÚLTIMA decisión del ID (match por canon) */
function _tagLastDecisionForId_(ss, solicitudId, rtag){
  if (!solicitudId || !rtag) return;
  var sheetName = (typeof SHEET_OUTPUT!=='undefined' && SHEET_OUTPUT) ? SHEET_OUTPUT : 'Decisiones';
  var sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow()<2) return;

  var vals = sh.getDataRange().getDisplayValues();
  var H    = vals[0].map(function(h){ return String(h).toLowerCase().trim(); });
  var iId  = H.indexOf('solicitud_id');
  var iTag = H.indexOf('r_tag');
  if (iId < 0) return;
  if (iTag < 0) { iTag = H.length; sh.getRange(1, iTag+1).setValue('R_tag'); }

  var want = _canonId_(solicitudId);
  for (var r = vals.length-1; r>=1; r--){
    var got = _canonId_(vals[r][iId]);
    if (got === want){
      var cur = String(sh.getRange(r+1, iTag+1).getDisplayValue()||'').trim().toUpperCase();
      var w   = String(rtag).toUpperCase();
      if (w && cur !== w) sh.getRange(r+1, iTag+1).setValue(w);
      break; // última coincidencia
    }
  }
}

if (typeof _ensureLoansRtagCol_ !== 'function'){
  function _ensureLoansRtagCol_(ss){
    const sh = ss.getSheetByName('Loans');
    if (!sh) return -1;
    const H = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getDisplayValues()[0]
                .map(h => String(h).toLowerCase().trim());
    let iTag = H.indexOf('r_tag');
    if (iTag < 0) { iTag = H.length; sh.getRange(1, iTag+1).setValue('R_tag'); }
    return iTag;
  }
}
/** Etiqueta con R_tag el ÚLTIMO loan del ID (match por canon) */
function _tagLastLoanForId_(ss, solicitudId, rtag){
  if (!solicitudId || !rtag) return;
  var sh = ss.getSheetByName('Loans');
  if (!sh || sh.getLastRow()<2) return;

  var vals = sh.getDataRange().getDisplayValues();
  var H    = vals[0].map(function(h){ return String(h).toLowerCase().trim(); });
  var iId  = H.indexOf('solicitud_id');
  var iTag = H.indexOf('r_tag');
  if (iId < 0) return;
  if (iTag < 0) { iTag = H.length; sh.getRange(1, iTag+1).setValue('R_tag'); }

  var want = _canonId_(solicitudId);
  for (var r = vals.length-1; r>=1; r--){
    var got = _canonId_(vals[r][iId]);
    if (got === want){
      var cur = String(sh.getRange(r+1, iTag+1).getDisplayValue()||'').trim().toUpperCase();
      var w   = String(rtag).toUpperCase();
      if (w && cur !== w) sh.getRange(r+1, iTag+1).setValue(w);
      break;
    }
  }
}
/** Copia defaults desde HR_verified a Portal.Edicion si están vacíos (visual) */
function PT_syncEdicionFromHRV_(ss, solicitudId){
  if (typeof PORTAL_ID === 'undefined' || !PORTAL_ID) return;
  const shHR = ss.getSheetByName('HR_verified');
  if (!shHR || shHR.getLastRow()<2) return;

  const HH = shHR.getRange(1,1,1,shHR.getLastColumn()).getDisplayValues()[0].map(s=>String(s).toLowerCase().trim());
  const VV = shHR.getRange(2,1,shHR.getLastRow()-1,shHR.getLastColumn()).getDisplayValues();
  const iId = HH.indexOf('solicitud_id');
  const iReq= HH.indexOf('req_amt');
  const iSal= HH.indexOf('salario');
  const iTen= HH.findIndex(x=>/tiempo.*empresa|tenure/.test(x));
  const iFec= HH.findIndex(x=>/fecha.*inicio/.test(x));
  const iTipo= Math.max(HH.indexOf('tipo_solicitud'), HH.indexOf('tipo'));
  const iRisk= HH.findIndex(x=>/riesgo.*1.*10/.test(x));
  const iPerf= HH.findIndex(x=>/(desempeno|desempeño).*1.*5/.test(x));

  const want = _canonId_(solicitudId);
  const pos = VV.findIndex(r=> _canonId_(r[iId]) === want);
  if (pos<0) return;

  const defaults = {
    req_amt: VV[pos][iReq]||'',
    salario: VV[pos][iSal]||'',
    tenure : iTen>-1 ? VV[pos][iTen] : '',
    fecha_inicio: iFec>-1 ? VV[pos][iFec] : '',
    tipo: iTipo>-1 ? String(VV[pos][iTipo]||'').toLowerCase() : 'nuevo'
  };

  try { _upsertPortalEdicion_(solicitudId, defaults); } catch(_){}

  try {
    const ps = SpreadsheetApp.openById(PORTAL_ID);
    const shE= ps.getSheetByName('Edicion') || ps.insertSheet('Edicion');
    const HE = shE.getRange(1,1,1,Math.max(1, shE.getLastColumn())).getDisplayValues()[0];
    const HEn= HE.map(h=>String(h).toLowerCase().trim());
    const jId   = HEn.indexOf('solicitud_id');
    const jRisk = HEn.findIndex(x=>/riesgo salida \(1-10\)/.test(x) || /riesgo.*1.*10/.test(x));
    const jPerf = HEn.findIndex(x=>/desempeño \(1-5\)/.test(x) || /(desempeno|desempeño).*1.*5/.test(x));
    if (jId<0) return;

    const rows = Math.max(0, shE.getLastRow()-1);
    if (!rows) return;
    const EV = shE.getRange(2,1,rows,shE.getLastColumn()).getDisplayValues();
    const posE = EV.findIndex(r=> _canonId_(r[jId]) === want);
    if (posE>-1){
      if (jRisk>-1 && !EV[posE][jRisk] && iRisk>-1) shE.getRange(posE+2, jRisk+1).setValue(VV[pos][iRisk]);
      if (jPerf>-1 && !EV[posE][jPerf] && iPerf>-1) shE.getRange(posE+2, jPerf+1).setValue(VV[pos][iPerf]);
    }
  } catch(_){}
}

// ——— MAESTRO ———
// Borra duplicados de action=PENDING_EMAIL y processed != 'YES',
// conservando la fila más antigua por Solicitud_ID (case-insensitive).
function PT_dedupeKeepOldest_(){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('PORTAL_TRIGGER');
  if (!sh) return;
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return;

  const H  = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const norm = function(s){ return String(s||'').toLowerCase().trim().replace(/\s+/g,'_'); };
  const Hn = H.map(norm);
  const idxMany = function(){
    for (var a=0; a<arguments.length; a++){
      var n = arguments[a];
      var j = Hn.indexOf(norm(n));
      if (j > -1) return j;
    }
    return -1;
  };

  const iId   = idxMany('solicitud_id','solicitud id','solicitud');
  const iAct  = idxMany('action','status');
  const iPro  = idxMany('processed');
  const iTsc  = idxMany('timestamp','ts','created_at');
  const iTsu  = idxMany('updated_at','update_at','updatedat','fecha');

  if (iId < 0 || iAct < 0) return;

  const n = lastRow - 1;
  const V = sh.getRange(2,1,n,sh.getLastColumn()).getValues();

  const keyId = function(v){ return String(v||'').trim().toUpperCase(); };
  const ACT = 'PENDING_EMAIL';

  var byId = {};
  for (var r=0; r<n; r++){
    var id   = keyId(V[r][iId]);
    var act  = String(V[r][iAct]||'').toUpperCase().trim();
    if (!id || act !== ACT) continue;

    var pro  = String(iPro>-1 ? V[r][iPro] : '').toUpperCase().trim();
    if (pro === 'YES') continue;

    var t1 = (iTsc>-1 && V[r][iTsc] instanceof Date) ? V[r][iTsc] : null;
    var t2 = (iTsu>-1 && V[r][iTsu] instanceof Date) ? V[r][iTsu] : null;
    var ts = t1 || t2 || new Date(0);

    if (!byId[id]) byId[id] = [];
    byId[id].push({ row: r+2, ts: ts, r: r });
  }

  var kill = [];
  Object.keys(byId).forEach(function(id){
    var arr = byId[id];
    if (arr.length <= 1) return;
    arr.sort(function(a,b){ return (a.ts - b.ts) || (a.r - b.r); });
    for (var i=1; i<arr.length; i++) kill.push(arr[i].row);
  });

  kill.sort(function(a,b){ return b-a; }).forEach(function(row){ sh.deleteRow(row); });
  if (kill.length) Logger.log('🧹 PT_dedupeKeepOldest_: eliminados=%s', kill.length);
}
// ==== SHIMS DE COMPATIBILIDAD (solo si faltan) ===================

if (typeof _idxSmart_ !== 'function') {
  function _idxSmart_(sh, ...names){
    const H = _hdr_(sh).map(_normHeader_);
    for (const raw of names){
      const n = _normHeader_(raw);
      const j = H.indexOf(n);
      if (j > -1) return j;
    }
    return -1;
  }
}
if (typeof _canonId_ !== 'function'){
  function _canonId_(s){ return String(s||'').trim().toUpperCase(); }
}
if (typeof _isCycleProcessed_ !== 'function'){
  function _isCycleProcessed_(){ return false; } // no-op si no manejas “procesado por ciclo”
}
if (typeof _markCycleProcessed_ !== 'function'){
  function _markCycleProcessed_(){ /* no-op */ }
}
if (typeof _getOrReserveRtag_ !== 'function'){
  function _getOrReserveRtag_(ss, solicitudId){
    // usa el cálculo estable de “siguiente R” sin escribir en HR
    return retanqueoNextRtagNoWrite_(ss, solicitudId);
  }
}
// ================================================================
function QA_scanDupes_(){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const outName = (typeof SHEET_OUTPUT!=='undefined' && SHEET_OUTPUT) ? SHEET_OUTPUT : 'Decisiones';
  const shD = ss.getSheetByName(outName);
  const shL = ss.getSheetByName('Loans');
  const reps = [];

  function scan(sh, idCols, tagCols, title){
    if (!sh || sh.getLastRow()<2) return;
    const H = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(h=>String(h).toLowerCase().trim());
    const findAny = cols => cols.map(x=>H.indexOf(x)).find(i=>i>-1);
    const iId = findAny(idCols);
    const iTag = findAny(tagCols);
    if (iId==null || iId<0) return;

    const V = sh.getRange(2,1,sh.getLastRow()-1, sh.getLastColumn()).getDisplayValues();
    const m = new Map();
    V.forEach((r, idx)=>{
      const id = _canonId_(r[iId]);
      const tagRaw = iTag>-1 ? String(r[iTag]||'').trim().toUpperCase() : '';
      const tag = /^R\d+$/.test(tagRaw) ? tagRaw : '';
      const key = id + '|' + tag;               // (id, ciclo) o (id, '')
      const arr = m.get(key) || [];
      arr.push(idx+2);                           // fila 1-based
      m.set(key, arr);
    });
    for (const [key, rows] of m) if (rows.length>1) reps.push({title, key, rows});
  }

  scan(shD, ['solicitud_id'], ['r_tag'], 'Decisiones');
  scan(shL, ['solicitud_id'], ['r_tag'], 'Loans');
  Logger.log('QA duplicados: %s', JSON.stringify(reps));
  return {ok:true, duplicates:reps};
}


