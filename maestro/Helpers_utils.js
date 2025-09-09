/** Header robusto: acepta Sheet, Range, 2D, 1D o escalar y retorna SIEMPRE 1D */
function _hdr_(arg) {
  try {
    function _toRows_(vals){
      if (vals == null) return [];
      if (!Array.isArray(vals)) return [[vals]];
      if (!Array.isArray(vals[0])) return [vals];
      return vals;
    }

    let row;

    if (!arg) return [];

    // Sheet
    if (typeof arg.getRange === 'function' && typeof arg.getLastColumn === 'function') {
      const lastCol = Math.max(1, arg.getLastColumn()); // evita 0 columnas
      const V = _toRows_(arg.getRange(1, 1, 1, lastCol).getDisplayValues());
      row = (V[0] || []);
    }
    // Range
    else if (typeof arg.getDisplayValues === 'function' && typeof arg.getNumRows === 'function') {
      const VR = _toRows_(arg.getDisplayValues());
      row = (VR[0] || []);
    }
    // Matriz / vector / escalar
    else {
      const VA = _toRows_(arg);
      row = (VA[0] || []);
    }

    if (!Array.isArray(row)) row = [row];
    return row.map(v => (v == null ? '' : v));
  } catch (e) {
    Logger.log('⚠️ _hdr_ error: ' + e);
    return [];
  }
}

/** Normaliza encabezados: minúsculas, sin tildes, espacios→'_' */
function _normHeader_(s){
  return String(s || '')
    .normalize('NFD').replace(/[\u0300-\u036f]/g,'')
    .toLowerCase().trim()
    .replace(/\s+/g,'_');
}
/** Asegura columna por nombre y devuelve índice 0-based (robusto) */
function _ensureHRcol_(sh, name){
  const H  = _hdr_(sh);
  const Hn = H.map(_normHeader_);
  const want = _normHeader_(name);
  let idx = Hn.indexOf(want);
  if (idx > -1) return idx;

  const newCol = Math.max(1, sh.getLastColumn()) + 1; // evita col=0
  sh.getRange(1, newCol).setValue(name);
  return newCol - 1;
}
/** Busca índice por varios alias sobre el header de una Sheet o Range */
function _idxSmart_(shOrRange /*, ...names */){
  try {
    var names = Array.prototype.slice.call(arguments, 1);
    var H = _hdr_(shOrRange);
    if (!H.length) return -1;

    var Hn = H.map(_normHeader_);
    // match exacto por normalización
    for (var i=0;i<names.length;i++){
      var j = Hn.indexOf(_normHeader_(names[i]));
      if (j > -1) return j;
    }
    return -1;
  } catch (e){
    Logger.log('⚠️ _idxSmart_ error: ' + e);
    return -1;
  }
}
/** Asegura una columna por nombre en una Sheet y devuelve su índice 0-based */
function debug_hdrs() {
  var ss = SpreadsheetApp.openById(MASTER_ID);
  ['HR_verified', (typeof SHEET_INPUT!=='undefined'?SHEET_INPUT:'Solicitudes'), 'Loans', (typeof SHEET_OUTPUT!=='undefined'?SHEET_OUTPUT:'Decisiones'), 'PORTAL_TRIGGER']
    .forEach(function(name){
      var sh = ss.getSheetByName(name);
      if (!sh) { Logger.log('— %s: (no existe)', name); return; }
      Logger.log('— %s header: %s', name, JSON.stringify(_hdr_(sh)));
    });
}
function _clearEvalCooldown_(solicitudId, tipo){
  try{
    const cache = CacheService.getScriptCache();
    const canon = (typeof _canonId_==='function') ? _canonId_(solicitudId) : String(solicitudId).trim().toUpperCase();
    const key   = ['EVAL', canon, String(tipo||'NEW').toUpperCase()].join('|');
    cache.remove(key);
    Logger.log('🧼 cooldown eliminado: %s', key);
    return key;
  }catch(e){
    Logger.log('⚠️ _clearEvalCooldown_ error: ' + e);
    return null;
  }
}
function debug_force_eval(id, tipo){
  _clearEvalCooldown_(id, tipo || 'NEW');
  evaluarSolicitudEnMaestro(id);
}
function _ensureSheetHdr_(sh, hdrWanted){
  const lastCol = Math.max(1, sh.getLastColumn());
  const hdr = sh.getRange(1,1,1,lastCol).getDisplayValues()[0];
  const map = {};
  for (let i=0;i<hdr.length;i++) map[String(hdr[i]).trim()] = i;
  // añade columnas que falten al final
  const toAdd = hdrWanted.filter(h => !(h in map));
  if (toAdd.length){
    sh.getRange(1, lastCol+1, 1, toAdd.length).setValues([toAdd]);
  }
  const H = sh.getRange(1,1,1,Math.max(lastCol, hdr.length)+toAdd.length).getDisplayValues()[0];
  return H.map(h => String(h).trim());
}



/** Actualiza status en “Solicitudes” (idempotente) */
function _setSolicitudesStatus_(sh, row1, status){
  const H = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(h=>String(h).trim().toLowerCase());
  let iStat = H.indexOf('status');
  if (iStat < 0) {
    iStat = H.length;
    sh.getRange(1, iStat+1).setValue('Status');
  }
  sh.getRange(row1, iStat+1).setValue(status);
}
/** Idempotente. Asegura fila en HR_verified con status=PENDING_HR; agrega 'verificado' para compatibilidad. */
function _ensureHRVerifiedRow_(ss, recOrId, rtagOpt){
  const sh = ss.getSheetByName('HR_verified') || ss.insertSheet('HR_verified');

  // Encabezados requeridos (compatibles con tu lógica + autoSync)
  const need = ['solicitud_id','status','verificado','empresa','email','R_tag','ts'];

  // Usa tu helper si existe; si no, asegura columnas manualmente
  let H;
  if (typeof _ensureSheetHdr_ === 'function') {
    H = _ensureSheetHdr_(sh, need);
  } else {
    const H0 = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getDisplayValues()[0];
    H = H0.slice();
    const lower = s => String(s||'').toLowerCase().trim();
    need.forEach(col => {
      const i = H.findIndex(h => lower(h) === lower(col));
      if (i < 0) { sh.getRange(1, H.length+1).setValue(col); H.push(col); }
    });
  }

  const Hn   = H.map(h => String(h).toLowerCase().trim());
  const iId  = Hn.indexOf('solicitud_id');
  const iSt  = Hn.indexOf('status');        // tu columna de control
  const iVer = Hn.indexOf('verificado');    // gating usado por otros módulos
  const iEmp = Hn.indexOf('empresa');
  const iMail= Hn.indexOf('email');
  const iR   = Hn.indexOf('r_tag');
  const iTs  = Hn.indexOf('ts');

  // Normaliza entrada
  const rec   = (typeof recOrId === 'object') ? recOrId : { solicitud_id: recOrId };
  const idRaw = rec.solicitud_id || rec['Solicitud_ID'] || rec['solicitud id'] || '';
  const canon = (typeof _canonId_==='function') ? _canonId_(idRaw) : String(idRaw).trim().toUpperCase();
  if (!canon) return { row:null, created:false, reason:'no-id' };

  // Buscar existente por canonId
  const n = Math.max(0, sh.getLastRow()-1);
  const V = n ? sh.getRange(2,1,n, Math.max(H.length, sh.getLastColumn())).getDisplayValues() : [];
  for (let r=0; r<V.length; r++){
    const got = (typeof _canonId_==='function') ? _canonId_(V[r][iId]) : String(V[r][iId]||'').trim().toUpperCase();
    if (got === canon){
      const row1 = r+2;

      // status → PENDING_HR (si no está verificado)
      if (iSt > -1) sh.getRange(row1, iSt+1).setValue('PENDING_HR');

      // verificado: no pisar si ya está verificado
      if (iVer > -1) {
        const curVer = String(sh.getRange(row1, iVer+1).getDisplayValue()||'').trim().toUpperCase();
        const isVerified = /^(VERIFIED|VERIFICADO|YES|SI|OK|APPROVED|1)$/.test(curVer);
        if (!isVerified && !curVer) {
          // dejar en blanco o 'PENDING_HR' (ambos no pasan gating). Prefiero dejar en blanco.
          sh.getRange(row1, iVer+1).setValue('');
        }
      }

      // R_tag: sólo si viene vacío y recibimos uno
      if (iR > -1 && rtagOpt){
        const curTag = String(sh.getRange(row1, iR+1).getDisplayValue()||'').trim();
        if (!curTag) sh.getRange(row1, iR+1).setValue(String(rtagOpt).toUpperCase().trim());
      }

      return { row: row1, created:false };
    }
  }

  // Crear nueva fila
  const vals = new Array(H.length).fill('');
  if (iId  > -1) vals[iId]  = idRaw;
  if (iSt  > -1) vals[iSt]  = 'PENDING_HR';
  if (iVer > -1) vals[iVer] = ''; // explícitamente no-verificado
  if (iEmp > -1) vals[iEmp] = rec.empresa || rec.company || rec.empleador || '';
  if (iMail> -1) vals[iMail]= rec.email || rec.correo || rec.mail || '';
  if (iR   > -1) vals[iR]   = rtagOpt ? String(rtagOpt).toUpperCase().trim() : '';
  if (iTs  > -1) vals[iTs]  = new Date();

  const row1new = sh.getLastRow() + 1;
  sh.getRange(row1new, 1, 1, H.length).setValues([vals]);
  return { row: row1new, created:true };
}
function debug_run_eval() {
  evaluarSolicitudEnMaestro('ANDRES_FELIPE_MANZUR__12030393'); // o el ID que quedó en PENDING_HR
}
// === config: nombre de la pestaña HR Verified (tolerante y sin TDZ)
var SHEET_HR_VERIFIED =
  (typeof globalThis !== 'undefined' &&
   typeof globalThis.SHEET_HR_VERIFIED === 'string' &&
   globalThis.SHEET_HR_VERIFIED)
    ? globalThis.SHEET_HR_VERIFIED
    : 'HR_verified';  // <-- usa el nombre real de tu pestaña

// Normaliza encabezados a snake_case
function _normHeader_(s){ return String(s||'').trim().toLowerCase().replace(/\s+/g,'_'); }

// Asegura que existan columnas; devuelve índices por nombre
function _ensureCols_(sh, colNames){
  const lastCol = sh.getLastColumn() || 1;
  const hdr = sh.getRange(1,1,1,lastCol).getValues()[0].map(_normHeader_);
  const map = {};
  colNames.forEach(name=>{
    let idx = hdr.indexOf(name);
    if (idx === -1) {
      idx = hdr.push(name) - 1;
      sh.getRange(1, idx+1).setValue(name.replace(/_/g,' ').replace(/\b\w/g,m=>m.toUpperCase()));
    }
    map[name] = idx;
  });
  return map; // {nombre: idxBase0}
}

// Upsert por clave (solicitud_id)
function _upsertHRVerified_(rec){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName(SHEET_HR_VERIFIED) || ss.insertSheet(SHEET_HR_VERIFIED);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const needed = [
      'solicitud_id','status','tipo_solicitud','r_tag',
      'empresa','correo_rrhh','created_at'
    ];
    const col = _ensureCols_(sh, needed);

    // índice de filas actuales
    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();
    const rows = lastRow>1 ? sh.getRange(2,1,lastRow-1,lastCol).getDisplayValues() : [];
    const iId = col['solicitud_id'];

    const canon = s => String(s||'').trim().toUpperCase();
    const id = canon(rec.solicitud_id || rec['Solicitud_ID'] || rec['solicitud id'] || '');
    if (!id) throw new Error('No hay solicitud_id en rec para HR Verified');

    let pos = rows.findIndex(r => canon(r[iId]) === id);
    let row1;
    if (pos === -1) {
      // append
      row1 = lastRow + 1;
      // asegura rango
      if (row1 === 2 && lastRow < 1) sh.getRange(1,1).setValue('Solicitud_Id');
    } else {
      row1 = pos + 2;
    }

    // Construye payload mínimo (lo demás puede ir vacío)
    const tipo = String(rec.tipo_solicitud || rec['tipo'] || '').toLowerCase().includes('ret')
      ? 'retanqueo' : (String(rec.tipo_solicitud||'nuevo').toLowerCase() || 'nuevo');

    const values = {};
    values[col['solicitud_id']] = id;
    values[col['status']]       = 'PENDING_HR';
    values[col['tipo_solicitud']]= tipo;
    values[col['r_tag']]        = rec.r_tag || rec['R_tag'] || '';
    values[col['empresa']]      = rec.empresa || rec.company || rec.empleador || '';
    values[col['correo_rrhh']]  = rec.email_rrhh || rec.correo_rrhh || rec.hr_email || '';
    values[col['created_at']]   = new Date();

    // Escribe sólo las columnas que tenemos
    Object.keys(values).forEach(name=>{
      sh.getRange(row1, col[name]+1).setValue(values[col[name]]);
    });

    SpreadsheetApp.flush();
    Logger.log('🧾 HR Verified upsertado ► %s (fila %s)', id, row1);
    return {row: row1, id};
  } finally {
    lock.releaseLock();
  }
}
function forceEnqueueToHR_(solicitudId) {
  if (!solicitudId) throw new Error('Falta solicitudId');
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Solicitudes');
  if (!sh || sh.getLastRow() < 2) throw new Error('Hoja "Solicitudes" vacía o no encontrada');

  const H = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(h => String(h).toLowerCase().trim());
  const idx = name => H.indexOf(name);

  const iId = idx('solicitud_id');
  if (iId === -1) throw new Error('Falta columna solicitud_id en Solicitudes');

  const V = sh.getRange(2,1, sh.getLastRow()-1, sh.getLastColumn()).getDisplayValues();
  const canon = s => String(s||'').trim().toUpperCase();
  const pos = V.findIndex(r => canon(r[iId]) === canon(solicitudId));
  if (pos === -1) throw new Error('No se encontró '+solicitudId+' en Solicitudes');

  const row = V[pos];
  const get = (name) => { const i = idx(name); return i > -1 ? row[i] : ''; };

  const recHR = {
    solicitud_id   : get('solicitud_id'),
    tipo_solicitud : (typeof _normTipo_==='function' ? _normTipo_(get('tipo_solicitud')) : get('tipo_solicitud')) || 'nuevo',
    empresa        : get('empresa') || '',
    email_rrhh     : '',
    r_tag          : '',
    // compat/legado
    id                    : get('solicitud_id'),
    email                 : get('email') || '',
    salario               : get('salario') || '',
    req                   : get('req_amt') || '',
    req_amt               : get('req_amt') || '',
    fecha_inicio_de_contrato_actual : get('fecha_inicio') || '',
    tiempoMeses           : get('tiempo_meses') || ''
  };

  registrarPendienteRRHH(recHR);
  Logger.log('📥 Encolado en HR Verified (force): %s', recHR.solicitud_id);
}
/** <<< CONFIG >>> **************************************************/
// Evita TDZ leyendo la variable del objeto global
var HR_SHEET_NAME = (typeof globalThis !== 'undefined' && globalThis.SHEET_HR_VERIFIED)
  ? globalThis.SHEET_HR_VERIFIED
  : 'HR_verified';
/********************************************************************/

/** 0) Wrapper para correr desde Run ▶️ */
function debug_forceEnqueue() {
  const id = 'ANDRES_FELIPE_SANCHEZ_1234'; // ← cambia aquí si quieres
  try {
    forceEnqueueToHR_(id, { fallbackDirect: true });
    Logger.log('✅ debug_forceEnqueue terminado para %s', id);
  } catch (e) {
    Logger.log('❌ debug_forceEnqueue error: %s', e.stack || e);
  }
}

/**
 * 1) Empuja una solicitud existente en "Solicitudes" hacia HR_verified.
 *    - Primero intenta usar registrarPendienteRRHH(rec).
 *    - Si falla o no existe, hace fallback a escritura directa en HR_verified.
 */
function forceEnqueueToHR_(solicitudId, opts) {
  const fallbackDirect = opts && opts.fallbackDirect !== false;
  if (!solicitudId) throw new Error('Falta solicitudId');

  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Solicitudes');
  if (!sh || sh.getLastRow() < 2) throw new Error('Hoja "Solicitudes" vacía o no encontrada');

  // Headers (normalizados) de Solicitudes
  const H = sh.getRange(1,1,1,sh.getLastColumn())
              .getDisplayValues()[0]
              .map(h => String(h).toLowerCase().trim());
  const idx = name => H.indexOf(name);

  const iId = idx('solicitud_id');
  if (iId === -1) throw new Error('Falta columna solicitud_id en Solicitudes');

  // Busca la fila por solicitud_id (canonizado)
  const V = sh.getRange(2,1, sh.getLastRow()-1, sh.getLastColumn()).getDisplayValues();
  const canon = s => String(s||'').trim().toUpperCase();
  const pos = V.findIndex(r => canon(r[iId]) === canon(solicitudId));
  if (pos === -1) throw new Error('No se encontró '+solicitudId+' en Solicitudes');

  // Helper para leer por nombre de columna
  const row = V[pos];
  const get = (name, alts=[]) => {
    const names = [name].concat(alts).map(s => String(s).toLowerCase().trim());
    for (const n of names) {
      const i = H.indexOf(n);
      if (i > -1) return row[i];
    }
    return '';
  };

  // Arma el registro para RRHH (acepta tu registrarPendienteRRHH o escritura directa)
  const tipoHoja = get('tipo_solicitud');
  const tipoNorm = (typeof _normTipo_==='function' ? _normTipo_(tipoHoja) : String(tipoHoja||'')).toLowerCase() || 'nuevo';

  const recHR = {
    // campos "nuevos"
    solicitud_id   : get('solicitud_id'),
    tipo_solicitud : tipoNorm,
    empresa        : get('empresa', ['empleador']),
    email_rrhh     : get('email_rrhh'), // si no existe, quedará ''
    r_tag          : '',                // nace vacío

    // compat/legado (tu registrarPendienteRRHH los usa)
    id                    : get('solicitud_id'),
    email                 : get('email','correo'),
    salario               : get('salario'),
    req                   : get('req_amt', ['monto', 'monto_solicitado']),
    req_amt               : get('req_amt', ['monto', 'monto_solicitado']),
    fecha_inicio_de_contrato_actual : get('fecha_inicio', ['fecha_inicio_de_contrato_actual','fecha de inicio']),
    tiempoMeses           : get('tiempo_meses', ['meses'])
  };

  Logger.log('🧾 forceEnqueueToHR_ rec: %s', JSON.stringify(recHR));

  // 1) Intento por registrarPendienteRRHH si existe
  let ok = false;
  if (typeof registrarPendienteRRHH === 'function') {
    try {
      const out = registrarPendienteRRHH(recHR);
      Logger.log('📥 registrarPendienteRRHH OK: %s', JSON.stringify(out||{}));
      ok = true;
    } catch (e) {
      Logger.log('⚠️ registrarPendienteRRHH falló: %s', e.stack || e);
    }
  } else {
    Logger.log('ℹ️ registrarPendienteRRHH no existe; usaré fallback directo.');
  }

  // 2) Fallback directo a la hoja HR_verified
  if (!ok && fallbackDirect) {
    appendToHRVerifiedDirect_(ss, recHR);
    Logger.log('✅ Fila escrita directo en %s para %s', HR_SHEET_NAME, recHR.solicitud_id);
  } else if (!ok) {
    throw new Error('No se pudo encolar en RRHH y fallbackDirect=false');
  }
}

/**
 * 2) Escritura directa en HR_verified (crea hoja/encabezado si falta).
 *    - Si ya existe la solicitud_id en HR_verified, no duplica (solo loguea).
 *    - Escribe R_tag vacío y status "PENDING_HR".
 */
function appendToHRVerifiedDirect_(ss, rec) {
  // Hoja
  let sh = ss.getSheetByName(HR_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(HR_SHEET_NAME);

  // Encabezado mínimo
  const needed = ['solicitud_id','empresa','email_rrhh','tipo_solicitud','r_tag','status','created_at'];
  const hdrRng = sh.getRange(1,1,1, Math.max(sh.getLastColumn(), needed.length));
  let hdr = hdrRng.getDisplayValues()[0];

  // Si hoja nueva o encabezado vacío, lo creo
  const isEmpty = hdr.every(c => !c);
  if (isEmpty) {
    sh.getRange(1,1,1,needed.length).setValues([needed]);
    hdr = needed.slice();
  } else {
    // Asegura que existan todas las columnas (agrega al final las que falten)
    const have = hdr.map(h => String(h).toLowerCase().trim());
    const missing = needed.filter(n => !have.includes(n));
    if (missing.length) {
      sh.getRange(1, have.length+1, 1, missing.length).setValues([missing]);
      hdr = sh.getRange(1,1,1,have.length + missing.length).getDisplayValues()[0];
    }
  }

  const H = hdr.map(h => String(h).toLowerCase().trim());
  const col = name => H.indexOf(name) + 1;

  // No duplicar solicitud_id
  const lastRow = sh.getLastRow();
  if (lastRow >= 2) {
    const iId = col('solicitud_id');
    const vals = sh.getRange(2, iId, lastRow-1, 1).getDisplayValues().map(r => String(r[0]).trim().toUpperCase());
    const already = vals.indexOf(String(rec.solicitud_id||'').trim().toUpperCase());
    if (already > -1) {
      Logger.log('ℹ️ Ya existe en %s la solicitud %s (fila %s). No duplico.', HR_SHEET_NAME, rec.solicitud_id, already+2);
      return;
    }
  }

  // Arma la fila
  const now = new Date();
  const row = new Array(H.length).fill('');
  row[col('solicitud_id')-1]   = rec.solicitud_id || rec.id || '';
  row[col('empresa')-1]        = rec.empresa || '';
  row[col('email_rrhh')-1]     = rec.email_rrhh || '';
  row[col('tipo_solicitud')-1] = rec.tipo_solicitud || rec.tipo || 'nuevo';
  row[col('r_tag')-1]          = '';             // nace vacío
  row[col('status')-1]         = 'PENDING_HR';   // status inicial
  row[col('created_at')-1]     = now;

  sh.appendRow(row);
  SpreadsheetApp.flush();
}
/** =================== HR VERIFIED – robusto =================== **/
/** Nombre de la pestaña HR (tolerante y sin TDZ) */
var HR_SHEET_NAME = (typeof HR_SHEET_NAME === 'string' && HR_SHEET_NAME) ? HR_SHEET_NAME : 'HR_verified';

/** Normalizador local (no depende de helpers previos) */
function _norm_(s){ return String(s == null ? '' : s).toLowerCase().trim().replace(/\s+/g,'_'); }

/** Sinónimos por columna canónica */
var _HR_SYNONYMS_ = {
  solicitud_id: ['solicitud_id','id','solicitudid','solicitud'],
  status:       ['status','estado'],
  verificado:   ['verificado','verified'],
  empresa:      ['empresa','company','empleador'],
  email:        ['email_rrhh','email','correo','correo_rrhh','mail'],
  r_tag:        ['r_tag','r_tg','rtag','r-tag','ciclo','ciclo_r'],
  ts:           ['ts','created_at','timestamp','fecha','created','updated_at']
};

/** Local: asegura/obtiene índice (1-based) de una columna por sinónimos; crea si falta */
function _hrCol_(sh, Hnorm, canon){
  // busca cualquiera de los sinónimos que ya exista
  var syns = _HR_SYNONYMS_[canon] || [canon];
  for (var i=0;i<syns.length;i++){
    var j = Hnorm.indexOf(syns[i]);
    if (j > -1) return j+1; // 1-based
  }
  // si no existe: crea la canónica al final
  var next = (Hnorm.length + 1);
  sh.getRange(1, next).setValue(canon);
  Hnorm.push(canon);
  return next;
}
/** Crea/actualiza fila en HR_verified sin romper por encabezados */
function _upsertHRVerifiedSafe_(ss, rec){
  var sh = ss.getSheetByName(HR_SHEET_NAME) || ss.insertSheet(HR_SHEET_NAME);

  // encabezado actual (si vacío, inicializamos mínimo)
  var hdr = sh.getRange(1,1,1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0];
  var isEmpty = hdr.every(function(c){ return !c; });
  if (isEmpty){
    var base = ['solicitud_id','status','verificado','empresa','email','r_tag','ts'];
    sh.getRange(1,1,1,base.length).setValues([base]);
    hdr = base.slice();
  }
  var Hnorm = hdr.map(_norm_);

  // columnas 1-based (las crea si faltan)
  var cId  = _hrCol_(sh, Hnorm, 'solicitud_id');
  var cSt  = _hrCol_(sh, Hnorm, 'status');
  var cVer = _hrCol_(sh, Hnorm, 'verificado');
  var cEmp = _hrCol_(sh, Hnorm, 'empresa');
  var cEm  = _hrCol_(sh, Hnorm, 'email');
  var cRt  = _hrCol_(sh, Hnorm, 'r_tag');
  var cTs  = _hrCol_(sh, Hnorm, 'ts');

  // id canon
  var rawId = rec && (rec.solicitud_id || rec.id) || '';
  var canon = String(rawId).trim().toUpperCase();
  if (!canon) throw new Error('registrarPendienteRRHH: falta solicitud_id');

  // busca fila existente
  var last = sh.getLastRow();
  var row1 = 0;
  if (last >= 2){
    var ids = sh.getRange(2, cId, last-1, 1).getDisplayValues().map(function(r){ return String(r[0]).trim().toUpperCase(); });
    var pos = ids.indexOf(canon);
    if (pos > -1) row1 = pos + 2;
  }

  if (row1){ // actualizar sin pisar verificado si ya está
    sh.getRange(row1, cSt).setValue('PENDING_HR');

    var curVer = String(sh.getRange(row1, cVer).getDisplayValue() || '').trim().toUpperCase();
    var alreadyVerified = /^(VERIFIED|VERIFICADO|YES|SI|OK|1)$/.test(curVer);
    if (!alreadyVerified && !curVer) sh.getRange(row1, cVer).setValue('');

    // si trae r_tag y está vacío, lo seteo (si no, lo dejo)
    if (rec.r_tag){
      var curTag = String(sh.getRange(row1, cRt).getDisplayValue() || '').trim();
      if (!curTag) sh.getRange(row1, cRt).setValue(String(rec.r_tag).toUpperCase());
    }
  } else { // crear
    row1 = last + 1;
    sh.getRange(row1, cId).setValue(rawId);
    sh.getRange(row1, cSt).setValue('PENDING_HR');
    sh.getRange(row1, cVer).setValue('');
    sh.getRange(row1, cEmp).setValue(rec.empresa || rec.company || rec.empleador || '');
    sh.getRange(row1, cEm).setValue(rec.email_rrhh || rec.email || rec.correo || '');
    sh.getRange(row1, cRt).setValue(''); // nace vacío
    sh.getRange(row1, cTs).setValue(new Date());
  }

  SpreadsheetApp.flush();
  return { id: canon, row: row1, sheet: HR_SHEET_NAME };
}

/** =================== HR VERIFIED – respeta tus encabezados =================== **/
var HR_SHEET_NAME = (typeof HR_SHEET_NAME === 'string' && HR_SHEET_NAME) ? HR_SHEET_NAME : 'HR_verified';
function _norm_(s){ return String(s == null ? '' : s).toLowerCase().trim().replace(/\s+/g,'_'); }

/** Busca la PRIMERA columna existente que coincida con cualquiera de los nombres dados (normalizados).
 *  Si no encuentra y createIfMissing=true, crea una columna con el nombre canónico (primer nombre de la lista). */
function _findCol_(sh, Hnorm, names, createIfMissing){
  var targets = names.map(_norm_);
  for (var t=0; t<targets.length; t++){
    var j = Hnorm.indexOf(targets[t]);
    if (j > -1) return j+1; // 1-based
  }
  if (createIfMissing){
    var newName = names[0]; // canónico
    var next = Hnorm.length + 1;
    sh.getRange(1, next).setValue(newName);
    Hnorm.push(_norm_(newName));
    return next;
  }
  return 0; // no existe y no creamos
}
/** ───────────────── registrarPendienteRRHH (v3: clave compuesta para retanqueo) ─────────────────
 * Layout esperado (insensible a may/min y acentos):
 *   Solicitud_ID | verificado | empresa | req_amt | Salario | tiempo en la empresa |
 *   riesgo salida (1-10) | desempeño (1-5) | Fecha inicio | tipo_solicitud | R_tag (o R_tg) |
 *   req_amt_add | updated_at
 *
 * Reglas de unicidad:
 *   - tipo = 'nuevo'      → 1 fila por Solicitud_ID (update idempotente si existe).
 *   - tipo = 'retanqueo'  → 1 fila por (Solicitud_ID + R_tag). Si NO hay R_tag aún ⇒ SIEMPRE INSERT.
 *
 * No crea columnas “status/email/ts/created_at”, etc. Solo asegura las del layout mínimo.
 */
function registrarPendienteRRHH(recIn, ssOpt) {
  if (!recIn) throw new Error('registrarPendienteRRHH: payload vacío');

  // Helpers de normalización
  const strip = s => String(s==null?'':s).normalize('NFD').replace(/[\u0300-\u036f]/g,'');
  const norm  = s => strip(s).toLowerCase().trim();
  const canonId = s => strip(String(s||'').trim()).toUpperCase();
  const normTipo = s => {
    const t = norm(s||'');
    if (/retanqu/.test(t)) return 'retanqueo';
    if (/nuevo/.test(t))   return 'nuevo';
    return t || 'nuevo';
  };

  // Datos de entrada canónicos
  const inId   = canonId(recIn.solicitud_id || recIn.id);
  if (!inId) throw new Error('registrarPendienteRRHH: falta solicitud_id');
  const inTipo = normTipo(recIn.tipo_solicitud || recIn.tipo);
  const inRtag = strip(String(recIn.r_tag || recIn.R_tag || '')).toUpperCase().trim();

  // Libro/Hoja
  const ss = ssOpt || SpreadsheetApp.openById(MASTER_ID);
  let sh = ss.getSheetByName('HR_verified') || ss.getSheetByName('HR Verified');
  if (!sh) sh = ss.insertSheet('HR_verified');
  Logger.log('🗂️ registrarPendienteRRHH -> libro=%s, hoja=%s', ss.getId(), sh.getName());

  // Encabezados actuales
  const hdr = sh.getRange(1,1,1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0];
  const Hn = hdr.map(norm);

  // Indices tolerantes
  const idxOf = (cands) => {
    for (const c of cands) {
      const i = Hn.indexOf(norm(c));
      if (i > -1) return i;
    }
    return -1;
  };

  // Columnas canon
  let iId    = idxOf(['Solicitud_ID','Solicitud Id','Solicitudid']);
  let iVer   = idxOf(['verificado']);
  let iEmp   = idxOf(['empresa']);
  let iReq   = idxOf(['req_amt','req amt']);
  let iSal   = idxOf(['Salario']);
  let iTiem  = idxOf(['tiempo en la empresa','tiempo en empresa']);
  let iRisk  = idxOf(['riesgo salida (1-10)','riesgo salida']);
  let iPerf  = idxOf(['desempeño (1-5)','desempeno (1-5)','desempeño','desempeno']);
  let iFec   = idxOf(['Fecha inicio','fecha de inicio']);
  let iTipo  = idxOf(['tipo_solicitud','tipo solicitud','tipo']);
  let iRtag  = idxOf(['R_tag','R tg','R_tg']);
  let iReqAdd= idxOf(['req_amt_add','req amt add']);
  let iUpdAt = idxOf(['updated_at','updated at']);

  // Asegura solo columnas del layout mínimo (no crea extras de sistema)
  let addAt = hdr.length;
  const ensure = (idxRef, name) => {
    if (idxRef.val === -1) {
      sh.getRange(1, addAt+1).setValue(name);
      Hn.push(norm(name));
      idxRef.val = addAt;
      addAt++;
    }
  };
  const wrap = v => ({ val:v });

  const wId=wrap(iId), wVer=wrap(iVer), wEmp=wrap(iEmp), wReq=wrap(iReq), wSal=wrap(iSal),
        wTiem=wrap(iTiem), wRisk=wrap(iRisk), wPerf=wrap(iPerf), wFec=wrap(iFec),
        wTipo=wrap(iTipo), wRtag=wrap(iRtag), wReqAdd=wrap(iReqAdd), wUpdAt=wrap(iUpdAt);

  ensure(wId,    'Solicitud_ID');
  ensure(wVer,   'verificado');
  ensure(wEmp,   'empresa');
  ensure(wReq,   'req_amt');
  ensure(wSal,   'Salario');
  ensure(wTiem,  'tiempo en la empresa');
  ensure(wRisk,  'riesgo salida (1-10)');
  ensure(wPerf,  'desempeño (1-5)');
  ensure(wFec,   'Fecha inicio');
  ensure(wTipo,  'tipo_solicitud');
  if (wRtag.val === -1) { sh.getRange(1, addAt+1).setValue('R_tag'); wRtag.val = addAt; addAt++; }
  ensure(wUpdAt, 'updated_at');

  // Relee ancho real
  const lastCol = sh.getLastColumn();
  const col1 = i => i >= 0 ? i+1 : -1;

  // Buscar fila objetivo según reglas de unicidad
  const n = sh.getLastRow() - 1;
  let row1 = -1;

  if (n > 0) {
    const ids = sh.getRange(2, col1(wId.val), n, 1).getDisplayValues().map(r => canonId(r[0]));
    // Búsqueda por ID
    for (let k=0; k<n; k++){
      if (ids[k] !== inId) continue;

      const tipoRow = norm(sh.getRange(k+2, col1(wTipo.val)).getDisplayValue());
      const rtagRow = strip(sh.getRange(k+2, col1(wRtag.val)).getDisplayValue()||'').toUpperCase().trim();

      if (inTipo === 'nuevo') {
        // Para "nuevo": actualizar esa fila (si ya era "nuevo" o estaba vacío)
        if (!tipoRow || tipoRow === 'nuevo') { row1 = k+2; break; }
        // si era retanqueo, no es la fila "nuevo"; seguimos buscando por si existe otra con tipo nuevo
      } else { // retanqueo
        if (tipoRow !== 'retanqueo') continue;
        if (inRtag) {
          // con R_tag definido: coincide por R_tag exacto
          if (rtagRow === inRtag) { row1 = k+2; break; }
        } else {
          // sin R_tag: NUNCA actualizar (siempre insertaremos). No asignamos row1.
        }
      }
    }
  }

  const now = new Date();
  const val = x => (x==null? '': x);

  if (row1 > -1) {
    // UPDATE idempotente: solo rellenar vacíos útiles y updated_at
    if (!sh.getRange(row1, col1(wEmp.val)).getDisplayValue()   && recIn.empresa) sh.getRange(row1, col1(wEmp.val)).setValue(val(recIn.empresa));
    if (!sh.getRange(row1, col1(wReq.val)).getDisplayValue()   && (recIn.req_amt!=null || recIn.req!=null)) sh.getRange(row1, col1(wReq.val)).setValue(val(recIn.req_amt||recIn.req));
    if (!sh.getRange(row1, col1(wSal.val)).getDisplayValue()   && recIn.salario!=null) sh.getRange(row1, col1(wSal.val)).setValue(val(recIn.salario));
    if (!sh.getRange(row1, col1(wFec.val)).getDisplayValue()   && (recIn.fecha_inicio_de_contrato_actual || recIn.fecha_inicio)) sh.getRange(row1, col1(wFec.val)).setValue(val(recIn.fecha_inicio_de_contrato_actual || recIn.fecha_inicio));
    if (!sh.getRange(row1, col1(wTiem.val)).getDisplayValue()  && recIn.tiempoMeses!=null) sh.getRange(row1, col1(wTiem.val)).setValue(val(recIn.tiempoMeses));
    if (!sh.getRange(row1, col1(wTipo.val)).getDisplayValue()) sh.getRange(row1, col1(wTipo.val)).setValue(inTipo);
    if (inTipo==='retanqueo' && inRtag && !sh.getRange(row1, col1(wRtag.val)).getDisplayValue()) sh.getRange(row1, col1(wRtag.val)).setValue(inRtag);
    sh.getRange(row1, col1(wUpdAt.val)).setValue(now);
    Logger.log('✳️ registrarPendienteRRHH UPDATE fila=%s', row1);
    return { id: inId, row: row1, sheet: sh.getName(), updated: true };
  }

  // INSERT: construye una nueva fila con el layout actual
  const row = new Array(lastCol).fill('');
  row[wId.val]   = inId;
  row[wVer.val]  = ''; // nace sin verificación
  row[wEmp.val]  = val(recIn.empresa);
  row[wReq.val]  = val(recIn.req_amt || recIn.req);
  row[wSal.val]  = val(recIn.salario);
  row[wTiem.val] = val(recIn.tiempoMeses);
  if (wRisk.val > -1) row[wRisk.val] = '';
  if (wPerf.val > -1) row[wPerf.val] = '';
  row[wFec.val]  = val(recIn.fecha_inicio_de_contrato_actual || recIn.fecha_inicio);
  row[wTipo.val] = inTipo;
  row[wRtag.val] = inTipo==='retanqueo' ? val(inRtag) : ''; // retanqueo con o sin R_tag
  if (wReqAdd.val > -1) row[wReqAdd.val] = '';
  row[wUpdAt.val] = now;

  sh.appendRow(row);
  const newRow1 = sh.getLastRow();
  Logger.log('🆕 registrarPendienteRRHH INSERT fila=%s (tipo=%s, rtag=%s)', newRow1, inTipo, inRtag||'∅');
  return { id: inId, row: newRow1, sheet: sh.getName(), created: true };
}

/** Inserta/actualiza en HR_verified respetando los encabezados existentes (sin “ensuciar” la hoja). */
function _upsertHRVerifiedRespecting_(ss, rec){
  var sh = ss.getSheetByName(HR_SHEET_NAME) || ss.insertSheet(HR_SHEET_NAME);

  // Encabezado actual
  var hdr = sh.getRange(1,1,1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0];
  var isEmpty = hdr.every(function(c){ return !c; });
  if (isEmpty){
    // Inicial mínimo si la hoja está vacía del todo
    hdr = ['Solicitud_ID','status','verificado','empresa','email','R_tg','ts'];
    sh.getRange(1,1,1,hdr.length).setValues([hdr]);
  }
  var Hnorm = hdr.map(_norm_);

  // Columnas mínimas (si faltan, se crean)
  var cId  = _findCol_(sh, Hnorm, ['solicitud_id','solicitudid','solicitud'], true);
  var cSt  = _findCol_(sh, Hnorm, ['status','estado'], true);
  var cVer = _findCol_(sh, Hnorm, ['verificado','verified'], true);
  var cTs  = _findCol_(sh, Hnorm, ['ts','created_at','timestamp'], true);

  // Preferencias para tus columnas reales
  var cEmp = _findCol_(sh, Hnorm, ['empresa','company','empleador'], false);
  // email: preferir 'email', luego 'correo_rhh', luego 'email_rrhh'
  var cEmail = _findCol_(sh, Hnorm, ['email','correo_rhh','email_rrhh'], false);
  // r_tag: preferir tu 'R_tg'; si no, 'R_tag'; si ninguna existe, crear 'r_tag'
  var cRt  = _findCol_(sh, Hnorm, ['r_tg','r_tag','rtag','r-tag','r_tag'], false);
  if (!cRt) cRt = _findCol_(sh, Hnorm, ['r_tag'], true);

  // Campos extra si ya existen en tu hoja
  var cTipo = _findCol_(sh, Hnorm, ['tipo_solicitud','tipo'], false);
  var cReq  = _findCol_(sh, Hnorm, ['req_amt','monto','monto_solicitado'], false);
  var cSal  = _findCol_(sh, Hnorm, ['salario','salario_basico_mensual','salario_mensual'], false);
  var cFec  = _findCol_(sh, Hnorm, ['fecha_inicio','fecha_inicio_de_contrato_actual','fecha_de_inicio'], false);
  var cMes  = _findCol_(sh, Hnorm, ['tiempo_en_la_empresa','tiempo_meses','meses'], false);

  // ID canónico
  var rawId = rec && (rec.solicitud_id || rec.id) || '';
  var canon = String(rawId).trim().toUpperCase();
  if (!canon) throw new Error('registrarPendienteRRHH: falta solicitud_id');

  // Buscar existente
  var last = sh.getLastRow();
  var row1 = 0;
  if (last >= 2){
    var ids = sh.getRange(2, cId, last-1, 1).getDisplayValues().map(function(r){ return String(r[0]).trim().toUpperCase(); });
    var pos = ids.indexOf(canon);
    if (pos > -1) row1 = pos + 2;
  }

  // Helper: setea si col>0
  function set(row, col, val){ if (col > 0) sh.getRange(row, col).setValue(val); }
  function get(row, col){ return (col > 0) ? sh.getRange(row, col).getDisplayValue() : ''; }

  if (row1){ // actualizar
    // status → PENDING_HR
    set(row1, cSt, 'PENDING_HR');

    // verificado: no pisar si ya VERIFIED
    var curVer = String(get(row1, cVer)).trim().toUpperCase();
    var alreadyVerified = /^(VERIFIED|VERIFICADO|YES|SI|OK|1)$/.test(curVer);
    if (!alreadyVerified && !curVer) set(row1, cVer, '');

    // r_tag: NO tocar si ya hay algo
    if (cRt > 0 && rec.r_tag){
      var curRt = String(get(row1, cRt)).trim();
      if (!curRt) set(row1, cRt, String(rec.r_tag).toUpperCase());
    }

    // Completar vacíos “amables” si existen las columnas
    if (cEmp > 0 && !get(row1, cEmp) && (rec.empresa || rec.company || rec.empleador)) set(row1, cEmp, (rec.empresa || rec.company || rec.empleador));
    if (cEmail > 0 && !get(row1, cEmail) && (rec.email || rec.email_rrhh || rec.correo)) set(row1, cEmail, (rec.email || rec.email_rrhh || rec.correo));
    if (cTipo > 0 && (rec.tipo_solicitud || rec.tipo)) set(row1, cTipo, (rec.tipo_solicitud || rec.tipo));
    if (cReq  > 0 && (rec.req_amt || rec.req)) set(row1, cReq, (rec.req_amt || rec.req));
    if (cSal  > 0 && rec.salario) set(row1, cSal, rec.salario);
    if (cFec  > 0 && (rec.fecha_inicio_de_contrato_actual || rec.fecha_inicio)) set(row1, cFec, (rec.fecha_inicio_de_contrato_actual || rec.fecha_inicio));
    if (cMes  > 0 && (rec.tiempoMeses || rec.meses)) set(row1, cMes, (rec.tiempoMeses || rec.meses));

    // timestamp amable
    set(row1, cTs, new Date());
  } else { // crear
    row1 = last + 1;
    set(row1, cId, rawId);
    set(row1, cSt, 'PENDING_HR');
    set(row1, cVer, '');
    set(row1, cRt, ''); // nace vacío
    set(row1, cTs, new Date());

    if (cEmp   > 0) set(row1, cEmp,   (rec.empresa || rec.company || rec.empleador || ''));
    if (cEmail > 0) set(row1, cEmail, (rec.email || rec.email_rrhh || rec.correo || ''));
    if (cTipo  > 0) set(row1, cTipo,  (rec.tipo_solicitud || rec.tipo || ''));
    if (cReq   > 0) set(row1, cReq,   (rec.req_amt || rec.req || ''));
    if (cSal   > 0) set(row1, cSal,   (rec.salario || ''));
    if (cFec   > 0) set(row1, cFec,   (rec.fecha_inicio_de_contrato_actual || rec.fecha_inicio || ''));
    if (cMes   > 0) set(row1, cMes,   (rec.tiempoMeses || rec.meses || ''));
  }

  SpreadsheetApp.flush();
  return { id: canon, row: row1, sheet: HR_SHEET_NAME };
}

/** (Opcional, una sola vez) – renombra el encabezado “R_tg” → “R_tag” para dejarlo prolijo */
function fixHeader_Rtg_to_Rtag_(){
  var ss = SpreadsheetApp.openById(MASTER_ID);
  var sh = ss.getSheetByName(HR_SHEET_NAME);
  if (!sh) return;
  var hdr = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getDisplayValues()[0];
  for (var c=0;c<hdr.length;c++){
    if (_norm_(hdr[c]) === 'r_tg'){
      sh.getRange(1, c+1).setValue('R_tag');
      SpreadsheetApp.flush();
      Logger.log('✔ Renombrado encabezado R_tg → R_tag (col %s)', c+1);
      return;
    }
  }
  Logger.log('ℹ No encontré R_tg; nada por hacer.');
}






