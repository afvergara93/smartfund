/** ======= Param helpers (safe) ======= */
const _SECRET_KEYS_ = [
  'ZAPSIGN_API_KEY','OPENAI_API_KEY','BEARER','PASSWORD','SECRET','API_KEY','TOKEN'
];

function getParam(key, def) {
  try {
    const v = PropertiesService.getScriptProperties().getProperty(key);
    return (v !== null && v !== undefined && v !== '') ? v : def;
  } catch (e) {
    return def;
  }
}

function maskVal(key, val) {
  if (val == null) return val;
  const s = String(val);
  if (_SECRET_KEYS_.some(k => key.toUpperCase().includes(k))) {
    if (s.length <= 8) return '****';
    return s.slice(0,2) + '****' + s.slice(-2);
  }
  return s;
}

function logParams(obj, title = '🔧 Params (masked)') {
  try {
    const safe = Object.fromEntries(
      Object.entries(obj || {}).map(([k,v]) => [k, maskVal(k, v)])
    );
    Logger.log('%s: %s', title, JSON.stringify(safe));
  } catch (e) {
    Logger.log('logParams error: %s', e);
  }
}

/**
 * Disparador instalable: Detecta cambios en la hoja HR_verified
 * (usa tipo de evento: Al cambiar)
 */
function onChangeHR(e) {
  try {
    // Si se ejecuta manual o sin evento -> procesa todas las filas
    if (!e || !e.changeType) {
      processAllHRRows_(SpreadsheetApp.getActiveSpreadsheet());
      return;
    }

    // Solo continúa si el cambio es de tipo EDIT
    if (e.changeType !== 'EDIT') return;

    processAllHRRows_(e.source);
  } catch (err) {
    console.error('Error en onChangeHR:', err);
    throw err;
  }
}

function processAllHRRows_(ss) {
  const hrSheet = ss.getSheetByName('HR_verified');
  if (!hrSheet) return;

  const data   = hrSheet.getDataRange().getValues();
  const header = data.shift();
  const ixVer  = header.indexOf('Verificado');
  const ixId   = header.indexOf('Solicitud_ID');

  data.forEach((row, i) => {
    const status = String(row[ixVer]).trim().toLowerCase();
    const id     = row[ixId];
    if (id && (status === 'verificado' || status === 'verified')) {
      // 🔥 Ejecuta el motor siempre que esté VERIFIED
      evaluarSolicitudEnMaestro(id);
    }
  });
}


/**
 * Detecta cambios en HR_verified y sincroniza inmediatamente el portal RH
 */
function handleEditHRMaster(e) {
  try {
    const hoja = e.range.getSheet();
    if (hoja.getName().toLowerCase() !== 'hr_verified') return;

    Logger.log("🔄 Cambio detectado en HR_verified → Ejecutando syncFromMaster() en portal RH...");
    syncFromMaster(); // ✅ Llamada directa
    Logger.log("✅ Sincronización completada");

  } catch (err) {
    Logger.log("❌ Error en handleEditHRMaster: %s", err);
  }
}
/** Forza el estado en Maestro.Solicitudes (idempotente) */
function ensureSolicitudStatus_(solicitudId, status) {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Solicitudes');
  if (!sh) return;
  const data = sh.getDataRange().getValues();
  const head = data[0].map(h => String(h).toLowerCase().trim());
  const iId = head.indexOf('solicitud_id');
  const iSt = head.indexOf('status');
  if (iId < 0 || iSt < 0) return;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][iId]).trim() === String(solicitudId).trim()) {
      sh.getRange(r+1, iSt+1).setValue(status);
      break;
    }
  }
}
function _getPortalConfig_(ss, empresaOrKey) {
  // Normalizador simple
  const norm = s => String(s||'').trim().toLowerCase();

  // 1) Intento por hoja PORTALES
  const sh = ss.getSheetByName('PORTALES') || ss.getSheetByName('Portales');
  if (sh) {
    const lastCol = sh.getLastColumn();
    const lastRow = sh.getLastRow();
    if (lastRow >= 2) {
      const headers = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(h => norm(h));
      const V = sh.getRange(2,1,lastRow-1,lastCol).getDisplayValues();

      const iEmpresa   = headers.indexOf('empresa');
      const iPortalUrl = headers.indexOf('portal_url');
      const iSignUrl   = headers.indexOf('sign_redirect_url');
      const iPortalId  = headers.indexOf('portal_id');
      const iActivo    = headers.indexOf('activo');

      const key = norm(empresaOrKey||'');
      let row = null;

      if (iEmpresa > -1) {
        row = V.find(r => {
          const okActivo = (iActivo === -1) || norm(r[iActivo]) !== 'no';
          return okActivo && (norm(r[iEmpresa]) === key);
        });
      }

      if (row) {
        const portalUrl = iPortalUrl>-1 ? String(row[iPortalUrl]||'').trim() : '';
        const sredir    = iSignUrl  >-1 ? String(row[iSignUrl]  ||'').trim() : '';
        const pid       = iPortalId >-1 ? String(row[iPortalId] ||'').trim() : '';
        return {
          portalUrl: portalUrl || (pid ? ('https://docs.google.com/spreadsheets/d/'+pid+'/edit#gid=0') : ''),
          signRedirectUrl: sredir
        };
      }
    }
  }

  // 2) Defaults por Parámetros (modo legacy)
  const P = (typeof _loadParamsDict_==='function') ? _loadParamsDict_(ss) : (loadParams_?loadParams_():{});
  let portalUrl = String(P.PORTAL_URL || P.portal_url || '').trim();
  if (!portalUrl && typeof PORTAL_ID !== 'undefined' && PORTAL_ID) {
    portalUrl = 'https://docs.google.com/spreadsheets/d/' + PORTAL_ID + '/edit#gid=0';
  }
  const signRedirectUrl = String(P.SIGN_REDIRECT_URL || P.sign_redirect_url || '').trim();

  return { portalUrl, signRedirectUrl }; // puede venir vacío y no bloqueamos
}

// Mantén este alias para compatibilidad con tu parche previo:
function _getPortalUrl_(ss, empresaOrKey) {
  return _getPortalConfig_(ss, empresaOrKey).portalUrl;
}
/** ===================== Signatures: AUTOCREACIÓN (ZapSign) ===================== **/

/** Devuelve el sign_url de Signatures (match por solicitud_id o loan_id, tomando el más reciente). */
function _sig_findInSheet_(ss, solicitudId, loanId) {
  const sh = ss.getSheetByName('Signatures');
  if (!sh || sh.getLastRow() < 2) return '';
  const clean = s => String(s || '').trim();
  const isHttp  = u => /^https?:\/\//i.test(String(u||''));
  const isDrive = u => /(?:docs|drive)\.google\.com/i.test(String(u||''));

  const vals = sh.getDataRange().getValues();
  const H = vals[0].map(h => String(h).toLowerCase().trim());
  const iId  = H.indexOf('solicitud_id');
  const iLn  = H.indexOf('loan_id');
  const iUrl = H.indexOf('sign_url') > -1 ? H.indexOf('sign_url') : H.findIndex(h => /sign(_)?url|firma.*url|zapsign.*url/.test(h));

  if (iUrl < 0) return '';

  for (let r = vals.length - 1; r >= 1; r--) {
    const hitSol  = (iId > -1) && solicitudId && clean(vals[r][iId])  === clean(solicitudId);
    const hitLoan = (iLn > -1) && loanId      && clean(vals[r][iLn])  === clean(loanId);
    if (hitSol || hitLoan) {
      const u = clean(vals[r][iUrl]);
      if (isHttp(u) && !isDrive(u)) return u;
    }
  }
  return '';
}

/** Asegura headers mínimos en Signatures y escribe una fila (append). */
function _sig_appendRow_(ss, rowObj) {
  const sh = ss.getSheetByName('Signatures') || ss.insertSheet('Signatures');
  const headers = ['solicitud_id','loan_id','provider','ext_id','sign_url','status','timestamp'];
  if (sh.getLastRow() === 0) sh.appendRow(headers);
  // asegurar encabezados si faltan
  const H = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(h => String(h).toLowerCase().trim());
  headers.forEach((h, idx) => {
    if (!H.includes(h)) {
      sh.getRange(1, H.length + 1).setValue(h);
      H.push(h);
    }
  });
  // construir fila en el orden de H
  const row = new Array(H.length).fill('');
  const map = {
    'solicitud_id': rowObj.solicitud_id || '',
    'loan_id'     : rowObj.loan_id || '',
    'provider'    : rowObj.provider || 'ZAPSIGN',
    'ext_id'      : rowObj.ext_id || '',
    'sign_url'    : rowObj.sign_url || '',
    'status'      : rowObj.status || 'AWAITING_SIGNATURE',
    'timestamp'   : rowObj.timestamp || new Date()
  };
  H.forEach((h, i) => { if (h in map) row[i] = map[h]; });
  sh.appendRow(row);
}
/** Crea doc desde TEMPLATE DOCX en ZapSign y devuelve { signUrl, docId } */
function _zapsign_createFromTemplate_(apiKey, templateId, payload, opts) {
  const baseUrl = (opts && opts.baseUrl) || 'https://api.zapsign.com.br';
  const url = baseUrl.replace(/\/+$/,'') + '/api/v1/models/create-doc/'; // endpoint correcto para templates
  const sandbox = !!(opts && opts.sandbox);

  // Convierte {clave:valor} → [{de:"<<clave>>", para:"valor"}]
  const objToAngleData = (obj) => {
    const o = obj || {};
    const out = [];
    Object.keys(o).forEach(k => {
      out.push({ de: `<<${k}>>`, para: o[k] == null ? '' : String(o[k]) });
    });
    if (!out.length) out.push({ de: '<<solicitud_id>>', para: String(payload.external_id || 'N/A') });
    return out;
  };

  const body = {
    template_id : templateId,
    signer_name : payload.signer_name || 'Cliente',
    signer_email: payload.signer_email || '',
    data        : objToAngleData(payload.data), // arreglo de reemplazos
    external_id : payload.external_id || '',
    sandbox     : sandbox
  };

  const resp = UrlFetchApp.fetch(url, {
    method: 'post',
    headers: { 'Content-Type':'application/json', 'Authorization':'Bearer ' + apiKey },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });

  const code = resp.getResponseCode();
  const txt  = resp.getContentText() || '{}';
  if (code < 200 || code >= 300) throw new Error('ZapSign ' + code + ': ' + txt);

  let obj = {};
  try { obj = JSON.parse(txt); } catch(_) {}

  // sign_url viene en el primer signer
  const firstSigner = obj && obj.signers && obj.signers[0];
  const signUrl = firstSigner && String(firstSigner.sign_url || '').trim();
  const docId   = String(obj.token || obj.id || '').trim();

  if (!/^https?:\/\//i.test(signUrl || '')) throw new Error('ZapSign no devolvió sign_url.');
  return { signUrl, docId };
}

/** Busca sign_url en hoja Signatures por (solicitud_id, loan_id). Devuelve '' si no encuentra. */
function buscarSignUrlEnHoja_(ss, solicitudId, loanId) {
  const sh = ss.getSheetByName('Signatures') || ss.getSheetByName('SIGNATURES');
  if (!sh || sh.getLastRow() < 2) return '';
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1,1,1,lastCol).getDisplayValues()[0].map(h => String(h||'').toLowerCase().trim());
  const data = sh.getRange(2,1,sh.getLastRow()-1,lastCol).getValues();

  const idx = (name, alt=[]) => {
    const all = [name, ...alt].map(s => String(s).toLowerCase());
    for (const k of all) {
      const i = headers.indexOf(k);
      if (i > -1) return i;
    }
    return -1;
  };

  const iSol = idx('solicitud_id', ['solicitud id','solicitud']);
  const iLoan = idx('loan_id', ['prestamo_id','préstamo_id','loan','id_loan']);
  const iUrl = idx('sign_url', ['firma_url','url_firma','link','firma']);

  if (iUrl === -1 || iSol === -1) return '';

  // 1) match por ambos (solicitud + loan)
  let row = data.find(r => String(r[iSol]).trim() === String(solicitudId).trim() &&
                           (iLoan === -1 || String(r[iLoan]).trim() === String(loanId).trim()));
  // 2) si no, match solo por solicitud
  if (!row) row = data.find(r => String(r[iSol]).trim() === String(solicitudId).trim());
  if (!row) return '';
  const url = String(row[iUrl] || '').trim();
  return url || '';
}
function _splitNombreApellidos_(full){
  const s = String(full||'').trim().replace(/\s+/g,' ');
  if (!s) return { nombre:'Cliente', apellidos:'' };
  const parts = s.split(' ');
  if (parts.length === 1) return { nombre: parts[0], apellidos:'' };
  return { nombre: parts.shift(), apellidos: parts.join(' ') };
}

function _addMonths_(d, m){
  const dt = new Date(d.getTime());
  dt.setMonth(dt.getMonth() + (m||0));
  return dt;
}

function _fmtFechaLiteralEs_(d){
  const meses = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
  return `${d.getDate()} de ${meses[d.getMonth()]} de ${d.getFullYear()}`;
}

/** Convierte 123.45 → "CIENTO VEINTITRÉS CON 45/100" (simple, hasta millones) */
function _montoEnLetrasEs_(num){
  num = Math.round((Number(num)||0) * 100); // centavos
  const entero = Math.floor(num/100), cent = num % 100;
  const unidades = ['','uno','dos','tres','cuatro','cinco','seis','siete','ocho','nueve'];
  const decenas = ['','diez','veinte','treinta','cuarenta','cincuenta','sesenta','setenta','ochenta','noventa'];
  const especiales = {11:'once',12:'doce',13:'trece',14:'catorce',15:'quince'};
  const centenas = ['','cien','doscientos','trescientos','cuatrocientos','quinientos','seiscientos','setecientos','ochocientos','novecientos'];

  function tres(n){
    if (n===0) return '';
    const c = Math.floor(n/100), d = Math.floor((n%100)/10), u = n%100%10, du = n%100;
    let s = '';
    if (c) s += (c===1 && du>0) ? 'ciento' : centenas[c];
    if (du >= 11 && du <= 15) s += (s?' ':'') + especiales[du];
    else {
      if (d) s += (s?' ':'') + decenas[d] + (d>2 && u? ' y '+unidades[u] : '');
      if (!d || d===1) { if (du===10) s += (s?' ':'') + 'diez'; else if (du<10) s += (s?' ':'') + unidades[u]; }
    }
    return s.trim();
  }
  function miles(n){
    if (n===0) return 'cero';
    const millones = Math.floor(n/1e6);
    const miles    = Math.floor((n%1e6)/1e3);
    const resto    = n%1e3;
    let s = '';
    if (millones) s += (millones===1? 'un millón' : `${tres(millones)} millones`);
    if (miles) s += (s?' ':'') + (miles===1? 'mil' : `${tres(miles)} mil`);
    if (resto) s += (s?' ':'') + tres(resto);
    return s.trim();
  }
  const entL = miles(entero).toUpperCase();
  const centStr = String(cent).padStart(2,'0');
  return `${entL} CON ${centStr}/100`;
}
// Empuja UNA SOLA VEZ a PORTAL_TRIGGER por (Solicitud_ID, Accion). Idempotente y silencioso si ya existe.
function pushPortalTriggerOnce_(solicitudId, accion, payloadObj) {
  if (!solicitudId || !accion) throw new Error('pushPortalTriggerOnce_: faltan argumentos');

  var lock = LockService.getScriptLock();
  lock.waitLock(30 * 1000);
  try {
    // Fuse en ScriptProperties
    var key = 'PT_SENT__' + String(solicitudId).trim() + '__' + String(accion).trim();
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty(key)) {
      // Silencioso: no spammeamos logs
      return false;
    }

    // Hoja destino
    var ssM = SpreadsheetApp.openById(MASTER_ID);
    var pt  = ssM.getSheetByName('PORTAL_TRIGGER') || ssM.insertSheet('PORTAL_TRIGGER');

    // Encabezados canónicos
    var needed = ['ts','solicitud_id','action','tipo','r_tag','processed','message','tries','updated_at'];
    var hdr = pt.getRange(1,1,1,Math.max(pt.getLastColumn(), needed.length))
                .getDisplayValues()[0].map(function(h){ return String(h||'').toLowerCase().trim(); });
    for (var i=0;i<needed.length;i++){
      if ((hdr[i]||'') !== needed[i]) { pt.getRange(1,i+1).setValue(needed[i]); hdr[i]=needed[i]; }
    }
    var col = {
      solicitud_id: hdr.indexOf('solicitud_id'),
      action     : hdr.indexOf('action'),
      processed  : hdr.indexOf('processed')
    };

    // Dedupe por (id, action) distinto de CANCELED
    var lastRow = pt.getLastRow();
    if (lastRow > 1) {
      var rng = pt.getRange(2,1,lastRow-1,pt.getLastColumn()).getValues();
      for (var r=0; r<rng.length; r++) {
        var id = String(rng[r][col.solicitud_id]||'').trim();
        var ac = String(rng[r][col.action]||'').trim();
        var st = String(rng[r][col.processed]||'').trim().toUpperCase();
        if (id === String(solicitudId).trim() && ac === String(accion).trim() && st !== 'CANCELED') {
          props.setProperty(key, '1'); // setea fuse para futuras corridas
          return false;
        }
      }
    }

    // Append nuevo
    var payload = payloadObj ? JSON.stringify(payloadObj) : '';
    pt.appendRow([
      new Date(),                       // ts
      String(solicitudId).trim(),       // solicitud_id
      String(accion).trim().toUpperCase(), // action
      (payloadObj && payloadObj.tipo) || '', // tipo
      (payloadObj && payloadObj.r_tag) || '', // r_tag
      'PENDING',                        // processed
      '',                               // message
      0,                                // tries
      new Date()                        // updated_at
    ]);

    // Fuse
    props.setProperty(key, '1');
    Logger.log('✅ Encolado PORTAL_TRIGGER: %s | %s', solicitudId, accion);
    return true;

  } finally {
    lock.releaseLock();
  }
}
// Escanea HR_verified y encola UNA SOLA VEZ cada fila ya VERIFICADA,
// solo si existe decisión/estado aceptado en Loans.
// Marca PORTAL_ENQUEUED_AT para no repetir.
function enqueueFromHRVerified_(){
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) { Logger.log('⏳ enqueueFromHRVerified_ en curso'); return; }

  try {
    const ssM = SpreadsheetApp.openById(MASTER_ID);
    const hr  = ssM.getSheetByName('HR_verified');
    if (!hr || hr.getLastRow() < 2) return;

    // Índices HR_verified
    const headers = hr.getRange(1,1,1,Math.max(1, hr.getLastColumn())).getDisplayValues()[0].map(String);
    const Hlower  = headers.map(h => String(h).toLowerCase().trim());
    const iId   = Hlower.indexOf('solicitud_id');
    const iVer  = Hlower.indexOf('verificado');
    const iTipo = (Hlower.indexOf('tipo_solicitud')>-1 ? Hlower.indexOf('tipo_solicitud') : Hlower.indexOf('tipo'));
    const iTag  = Hlower.indexOf('r_tag');

    if (iId < 0 || iVer < 0) {
      Logger.log('⚠️ enqueueFromHRVerified_: faltan columnas clave (solicitud_id o verificado)');
      return;
    }

    // Marca de encolado
    let iMark = headers.indexOf('PORTAL_ENQUEUED_AT');
    if (iMark === -1) { iMark = headers.length; hr.getRange(1, iMark+1).setValue('PORTAL_ENQUEUED_AT'); }

    const n = hr.getLastRow()-1;
    const R = hr.getRange(2,1,n,hr.getLastColumn()).getDisplayValues();

    // Pre-cargar Loans para saber si la decisión está en estado aceptado
    const shL = ssM.getSheetByName('Loans');
    const acceptedIds = new Set();
    if (shL && shL.getLastRow() > 1) {
      const VL = shL.getDataRange().getDisplayValues();
      const HL = VL[0].map(h => String(h).toLowerCase().trim());
      const iSol = HL.indexOf('solicitud_id');
      const iSt  = HL.indexOf('status');
      if (iSol > -1) {
        for (let i=1; i<VL.length; i++) {
          const idL = String(VL[i][iSol]||'').trim();
          const st  = String((iSt>-1 ? VL[i][iSt] : '')||'').toUpperCase().trim();
          if (/^(ACCEPTED_PENDING_SIGN|ACCEPTED|SIGNED|DISBURSED|ACTIVE|PAID)$/.test(st)) {
            acceptedIds.add(idL);
          }
        }
      }
    }

    // Recorre HR_verified
    for (let r=0; r<n; r++){
      const id   = String(R[r][iId] || '').trim();
      const ver  = String(R[r][iVer] || '').trim().toUpperCase();
      const mark = R[r][iMark] || '';

      if (!id || mark) continue;                  // ya marcado o sin ID
      if (ver !== 'VERIFIED') continue;           // solo filas verificadas
      if (!acceptedIds.has(id)) {                 // aseguramos decisión creada
        Logger.log('⏭️ skip enqueue (sin Loans aceptado) %s', id);
        continue;
      }

      const tipoRaw = (iTipo>=0 ? String(R[r][iTipo]||'').trim().toLowerCase() : '');
      const rtag    = (iTag >=0 ? String(R[r][iTag] || '').trim().toUpperCase() : '');
      const esRet   = (rtag && /^R\d+$/.test(rtag)) || (tipoRaw === 'retanqueo' || tipoRaw === 'refinanciamiento');
      const tipo    = esRet ? 'retanqueo' : 'nuevo';

      const ok = pushPortalTriggerOnce_(id, 'PENDING_EMAIL', { source:'HR_verified', tipo, r_tag: rtag });
      if (ok) {
        hr.getRange(r+2, iMark+1).setValue(new Date()); // marca visible
        Logger.log('📬 Enqueued from HR_verified ► %s (%s %s)', id, tipo, rtag || '');
      }
    }
  } catch (err) {
    Logger.log('❌ enqueueFromHRVerified_ error: ' + err);
    throw err;
  } finally {
    lock.releaseLock();
  }
}
function DECISIONS_dedupeByCanonIdRtag_(){
  var ss = SpreadsheetApp.openById(MASTER_ID);
  var name = (typeof SHEET_OUTPUT!=='undefined' && SHEET_OUTPUT) ? SHEET_OUTPUT : 'Decisiones';
  var sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow()<2) return;

  var V = sh.getDataRange().getValues();
  var H = V[0].map(function(h){ return String(h).toLowerCase().trim(); });
  var iId  = H.indexOf('solicitud_id');
  var iTag = H.indexOf('r_tag');
  var iTs  = Math.max(H.indexOf('timestamp'), H.indexOf('fecha'), -1);
  if (iId<0) return;

  var rows = V.slice(1);
  var keyMap = {}; // key -> [{row, ts}]
  for (var r=0; r<rows.length; r++){
    var rawId = rows[r][iId];
    var kid   = _canonId_(rawId);
    var tag   = (iTag>-1 ? String(rows[r][iTag]||'').toUpperCase().trim() : '');
    var key   = kid + '|' + (tag||'NEW');
    var ts    = (iTs>-1 && rows[r][iTs] instanceof Date) ? rows[r][iTs] : new Date(0);
    (keyMap[key] = keyMap[key] || []).push({row: r+2, ts: ts, rix: r});
  }

  var toDelete = [];
  Object.keys(keyMap).forEach(function(k){
    var arr = keyMap[k];
    if (arr.length <= 1) return;
    // conserva la +reciente (ts desc, luego row desc)
    arr.sort(function(a,b){ return (b.ts - a.ts) || (b.row - a.row); });
    for (var i=1; i<arr.length; i++) toDelete.push(arr[i].row);
  });

  toDelete.sort(function(a,b){ return b-a; }).forEach(function(row){ sh.deleteRow(row); });
  Logger.log('🧹 DECISIONS_dedupeByCanonIdRtag_: eliminados=%s', toDelete.length);
}
// ===== Helpers seguros =====
function _as1D_(arr) {            // 2D -> primera fila ; 1D -> igual ; otro -> []
  if (!Array.isArray(arr)) return [];
  return Array.isArray(arr[0]) ? arr[0] : arr;
}
function _safeMap_(arr, fn) {     // map seguro para headers
  return _as1D_(arr).map(fn);
}
// Normalizador de ID (¡usar SIEMPRE!)
function _canonId_(s){
  s = String(s||'').trim();
  s = s.normalize('NFD').replace(/[\u0300-\u036f]/g, ''); // sin tildes
  s = s.replace(/\s+/g, '_');                             // espacios -> _
  s = s.replace(/_+/g, '_');                              // colapsar __
  return s.toUpperCase();
}
// Buscar índice de columna con tolerancia
function _findCol_(headersLower, candidates){
  for (let i=0;i<headersLower.length;i++){
    const h = headersLower[i];
    for (const c of candidates){
      if (c instanceof RegExp) { if (c.test(h)) return i; }
      else { if (h === String(c).toLowerCase().trim()) return i; }
    }
  }
  return -1;
}


