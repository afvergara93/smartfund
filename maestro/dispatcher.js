/** =================== Selector de hoja de respuestas (v2) =================== **
 * Reglas:
 * 1) Si hay RESP_SHEET_NAME en Script Properties → usar ese nombre exacto.
 * 2) Si no, escoger la hoja con timestamp más reciente.
 * 3) Si no hay timestamp, escoger la que tenga más filas.
 * 4) Último recurso: la que termine en "1".
 * Incluye utilidades para fijar/quitar el “anclaje” y listar candidatos.
 */

/** Devuelve la mejor hoja tipo "Respuestas de formulario X / Form Responses X" */
function findResponseSheet_(ss){
  const re = /^(respuestas? de formulario|form responses)\s*\d*$/i;
  const all = ss.getSheets().filter(s => re.test(String(s.getName()).trim()));
  if (!all.length) return null;

  // 1) ¿Anclada por Script Properties?
  const sp = PropertiesService.getScriptProperties();
  const pinned = sp.getProperty('RESP_SHEET_NAME');
  if (pinned) {
    const byName = all.find(s => String(s.getName()).trim().toLowerCase() === String(pinned).trim().toLowerCase());
    if (byName) return byName;
  }

  // 2) Puntuar por recencia usando timestamp si existe
  function scoreSheet(sh){
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return { sh, score: -Infinity, lastTime: null, lastRow };
    const header = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(h=>String(h).toLowerCase().trim());
    const iTs = header.findIndex(h => /marca.*temporal|timestamp|fecha\s*y\s*hora/.test(h));
    let lastTime = null;
    if (iTs > -1) {
      const v = sh.getRange(lastRow, iTs+1).getValue();
      const t = (v instanceof Date) ? v.getTime() : (Date.parse(String(v)) || NaN);
      if (!Number.isNaN(t)) lastTime = t;
    }
    const score = (lastTime != null ? lastTime : 0) * 1e6 + lastRow;
    return { sh, score, lastTime, lastRow };
  }
  const ranked = all.map(scoreSheet).sort((a,b)=> b.score - a.score);
  if (ranked.length && ranked[0].score > -Infinity) return ranked[0].sh;

  // 3) Si no hubo timestamps válidos, usa la de más filas
  const byRows = all.slice().sort((a,b)=> b.getLastRow() - a.getLastRow());
  if (byRows.length) return byRows[0];

  // 4) Último recurso: la que termina en "1"
  const one = all.find(s => /\b1\s*$/.test(String(s.getName())));
  return one || all[0];
}

/** Fija por nombre exacto la hoja de respuestas a usar (ancla) */
function setResponseSheetName(name){
  PropertiesService.getScriptProperties().setProperty('RESP_SHEET_NAME', String(name||'').trim());
  Logger.log('✅ RESP_SHEET_NAME = ' + String(name||'').trim());
}

/** Quita el anclaje (volver a modo auto) */
function clearResponseSheetName(){
  PropertiesService.getScriptProperties().deleteProperty('RESP_SHEET_NAME');
  Logger.log('🧽 RESP_SHEET_NAME eliminado (modo auto activado)');
}

/** Lista candidatos y muestra cuál elegiría ahora mismo */
function showResponseSheetCandidates(){
  const ss = SpreadsheetApp.getActive();
  const re = /^(respuestas? de formulario|form responses)\s*\d*$/i;
  const all = ss.getSheets().filter(s => re.test(String(s.getName()).trim()));
  if (!all.length) { Logger.log('⛔ No hay hojas tipo "Respuestas de formulario X"'); return; }

  Logger.log('— Candidatos —');
  all.forEach(s => Logger.log(`  ${s.getName()} (gid=${s.getSheetId()}, rows=${s.getLastRow()})`));

  const chosen = findResponseSheet_(ss);
  Logger.log('→ Elegida: ' + (chosen ? `${chosen.getName()} (gid=${chosen.getSheetId()})` : '(ninguna)'));

  const pinned = PropertiesService.getScriptProperties().getProperty('RESP_SHEET_NAME');
  Logger.log('RESP_SHEET_NAME (propiedad): ' + (pinned || '(no definido)'));
}

/** Simula un submit usando la última fila de la hoja de respuestas elegida */
function simulateLastFormSubmit() {
  const ss = SpreadsheetApp.getActive();            // siempre el archivo actual
  const sh = findResponseSheet_(ss);                 // usa selección v2 (o anclaje)
  if (!sh) { Logger.log('⛔ No encontré hoja de respuestas.'); return; }
  if (sh.getLastRow() < 2) { Logger.log(`⛔ "${sh.getName()}" no tiene respuestas`); return; }

  const headers = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const values  = sh.getRange(sh.getLastRow(),1,1,sh.getLastColumn()).getValues()[0];
  const namedValues = {};
  headers.forEach((h, i) => { namedValues[h] = values[i]; });

  const fakeEvent = { source: ss, range: sh.getRange(sh.getLastRow(), 1), namedValues };
  Logger.log(`🧪 Simulando onFormSubmit con "${sh.getName()}" (gid=${sh.getSheetId()})…`);
  onFormSubmit(fakeEvent);
  Logger.log('✅ Simulación terminada (revisa logs y "Solicitudes").');
}

/** Convierte "3 años", "24 meses", "1 año 6 meses" → número de meses */
function _toMonths_(txt){
  const s = String(txt||'').toLowerCase().trim();
  const num = t => parseFloat(String(t).replace(',','.')) || 0;
  let m = 0;
  const y  = s.match(/(\d+(?:[.,]\d+)?)\s*a(?:ñ|n)os?/);
  const mo = s.match(/(\d+)\s*mes(?:e|)s?/);
  if (y)  m += Math.round(num(y[1]) * 12);
  if (mo) m += Math.round(num(mo[1]));
  if (!m && Number.isFinite(num(s))) m = Math.round(num(s));
  return m || '';
}

/** Helpers de normalización y util para ruteo HR **/
function _strip_(s){ return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g,''); }
function _norm_(s){ return _strip_(s).toLowerCase().trim(); }
function _parseEmails_(cell){
  return String(cell||'')
    .split(/[;,]/g)
    .map(s => String(s).trim())
    .filter(s => s.includes('@'));
}

/** Lee un parámetro en hoja "Parámetros"/"Parametros" (A=llave, B=valor) */
function getParametro_(key, defVal){
  try{
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName('Parámetros') || ss.getSheetByName('Parametros');
    if(!sh || sh.getLastRow() < 2) return defVal;
    const vals = sh.getRange(1,1,sh.getLastRow(),Math.min(2, sh.getLastColumn())).getValues();
    const K = _norm_(key);
    for (let i=1;i<vals.length;i++){
      if (_norm_(vals[i][0]) === K) return vals[i][1];
    }
  }catch(e){ Logger.log('getParametro_ err: '+e); }
  return defVal;
}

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

function getHrRecipientsByEmpresa_(empresa){
  const out = new Set();
  try{
    const ss = SpreadsheetApp.getActive(); // si HR_contactos viviera en Maestro, cambia a openById(MASTER_ID)
    const sh = ss.getSheetByName('HR_contactos');
    if(!sh || sh.getLastRow() < 2) return [];

    const Hraw = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
    const H    = Hraw.map(_norm_);
    const data = sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues();

    const findCol = (names) => {
      for (const n of names){ const i = H.indexOf(_norm_(n)); if (i > -1) return i; }
      return -1;
    };

    const iEmp  = findCol(['empresa','company']);
    const iMail = (function(){
      const cand = ['email_rrhh','email rhh','email_rrh','email rh','email',
                    'correo','mail','e-mail','correo_electronico'];
      for (const c of cand){ const i = H.indexOf(_norm_(c)); if (i > -1) return i; }
      return -1;
    })();
    const iAct  = findCol(['activo','status','habilitado','enable']);
    const iCC   = findCol(['cc','cc_rrhh','cc_rrh','email_cc']);

    if (iEmp === -1 || iMail === -1) return [];

    const target = _norm_(empresa);
    if (!target) return [];

    const exact = [], loose = [];
    for (const r of data){
      const emp = _norm_(r[iEmp]);
      const act = iAct > -1 ? _norm_(r[iAct]) : 'si';
      if (act === 'no' || act === 'false' || act === '0' || act === 'inactivo' || act === 'inactive') continue;

      if (emp === target) exact.push(r);
      else if (emp && emp.includes(target)) loose.push(r);
    }

    const rows = exact.length ? exact : loose;
    rows.forEach(r => {
      _parseEmails_(r[iMail]).forEach(m => out.add(m));
      if (iCC > -1) _parseEmails_(r[iCC]).forEach(m => out.add(m));
    });
  }catch(e){ Logger.log('getHrRecipientsByEmpresa_ err: '+e); }

  return Array.from(out);
}

/** Resuelve destinatarios (empresa → HR_contactos → Parámetros.RH_INBOX → email del form) */
function _resolveHrTo_(empresa, fallbackEmail){
  let to = [];
  if (empresa) to = getHrRecipientsByEmpresa_(empresa);
  if (!to.length) {
    const inbox = getParametro_('RH_INBOX', '');
    if (inbox) to = _parseEmails_(inbox);
  }
  if (!to.length && fallbackEmail) to = _parseEmails_(fallbackEmail);
  return to;
}
/** ───────────── onFormSubmit (asegura encabezado y encola en HR Verified) ───────────── **/
function onFormSubmit(e){
  const strip = s => String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g,'');
  const norm  = s => strip(s).toLowerCase().trim();

  // 1) Orígenes
  const src = e && e.range ? e.range.getSheet() : null;
  if (!src) { Logger.log('⛔ onFormSubmit sin e.range.sheet'); return; }
  const ss  = src.getParent();
  const dst = ss.getSheetByName('Solicitudes');
  if (!dst) { Logger.log('⛔ No existe hoja "Solicitudes"'); return; }

  // Asegura encabezado válido en "Solicitudes"
  ensureSolicitudesHeader_(dst);

  // 2) Headers + namedValues (de la hoja de respuestas)
  const head  = src.getRange(1,1,1,src.getLastColumn()).getValues()[0];
  const headN = head.map(norm);
  const NV = e && e.namedValues ? Object.fromEntries(
    Object.entries(e.namedValues).map(([k,v]) => [norm(k), Array.isArray(v) ? v[0] : v])
  ) : {};

  // 3) Helpers de búsqueda
  const findIndex = (cands=[], regs=[]) => {
    for (const c of cands){ const i = headN.indexOf(norm(c)); if (i !== -1) return i; }
    for (const r of regs){ const i = headN.findIndex(h => r.test(h)); if (i !== -1) return i; }
    return -1;
  };
  const getBy = (cands=[], regs=[]) => {
    const i = findIndex(cands, regs);
    if (i !== -1) {
      const r = src.getLastRow();
      return src.getRange(r, i+1).getValue();
    }
    for (const c of cands){ const v = NV[norm(c)]; if (v != null && v !== '') return v; }
    for (const k of Object.keys(NV)){
      if (regs.some(re => re.test(k))) return NV[k];
    }
    return '';
  };

  // 4) Extrae campos (con sinónimos y tolerancia)
  const nombre   = getBy(['nombre','nombres','primer nombre'], []);
  const apellido = getBy(['apellido','apellidos'], []);
  const cedula   = getBy(
    ['número de cédula','numero de cédula','cedula','cédula','cedula de identidad','cédula de identidad'],
    [/cedul/i]
  );
  if (!nombre || !apellido || !cedula) {
    Logger.log(`⛔ Falta dato clave (nombre/apellido/cédula). nombre="${nombre}" apellido="${apellido}" ced="${cedula}"`);
    return;
  }

  // adicionales
  const timestamp   = getBy(['marca temporal','timestamp','fecha y hora'], [/marca.*temporal|timestamp/i]) || new Date();
  const email       = getBy(['dirección de correo electrónico','correo electrónico','email','e-mail','correo'], [/mail|correo/i]);
  const salario     = getBy(['salario básico mensual','salario','salario mensual'], [/salari/i]);
  const reqAmt      = getBy(['monto solicitado (usd)'], [/^monto\s+solicitado/i]);
  const empresa     = getBy(['empresa','datos solicitante','compañia','compania','empleador'], [/empres|empleador/i]);
  const fechaInicio = getBy(['fecha inicio de contrato actual','fecha inicio','fecha de inicio'], [/fecha.*inicio.*contrato|^fecha.*inicio/i]);
  const antigTxt    = getBy(['tiempo en la empresa','antigüedad','antiguedad','tiempo laborando','meses en la empresa'], [/tiempo.*empresa|antig/i]);
  const tipoRaw     = String(getBy(['tipo_solicitud','tipo solicitud','tipo'], [/^tipo/i]) || '').toLowerCase().trim();
  const tipo_solicitud = _normTipo_ ? _normTipo_( /retanq|retanqu|retanqueo/.test(tipoRaw) ? 'retanqueo' : 'nuevo' )
                                    : ( /retanq|retanqu|retanqueo/.test(tipoRaw) ? 'retanqueo' : 'nuevo' );

  // 5) Solicitud_ID canónico
  const solicitudId = `${strip(nombre)}_${strip(apellido)}_${strip(cedula)}`.toUpperCase().replace(/\s+/g,'_');

  // 6) Meses de antigüedad
  const meses = (typeof _toMonths_ === 'function') ? _toMonths_(antigTxt) : '';

  // 7) Insertar fila en "Solicitudes" (R_tag vacío; se reserva/llega luego)
  const dRow = [solicitudId, timestamp, email, salario, reqAmt, empresa, fechaInicio, meses, 'PENDING_HR', tipo_solicitud, ''];
  dst.appendRow(dRow);
  Logger.log('📤 Solicitudes+: ' + dRow.join(' | '));
  SpreadsheetApp.flush();

  // 8) Encolar en HR Verified (UPERT idempotente). **PASAMOS ss**
  try {
    const recHR = {
      solicitud_id   : solicitudId,
      tipo_solicitud : tipo_solicitud,
      empresa        : empresa || '',
      email          : email || '',
      req_amt        : reqAmt || '',
      salario        : salario || '',
      fecha_inicio_de_contrato_actual : fechaInicio || '',
      tiempoMeses    : meses || ''
    };

    const res = registrarPendienteRRHH(recHR, ss); // 👈 clave: escribir en el mismo libro
    Logger.log('📥 Encolado en HR Verified: %s (sheet=%s, row=%s)', solicitudId, res && res.sheet, res && res.row);
  } catch (err) {
    Logger.log('❌ registrarPendienteRRHH error: %s', err && (err.stack || err));
  }

  // 9) Notificar RRHH (no bloquea el upsert)
  try {
    sendHrIntakeEmail_({
      id: solicitudId, email, salario, reqAmt, empresa, fechaInicio, meses, tipo: tipo_solicitud
    });
  } catch(err){ Logger.log('⚠️ Email RRHH falló: %s', err && (err.stack || err)); }
}

/** HTML + envío del correo de “nueva solicitud pendiente de verificación”
 *  → Destinatarios por empresa (HR_contactos), fallback Parámetros.RH_INBOX → email del form
 */
function sendHrIntakeEmail_(o){
  const portalUrl = (typeof PORTAL_ID !== 'undefined' && PORTAL_ID)
    ? `https://docs.google.com/spreadsheets/d/${PORTAL_ID}/edit#gid=0`
    : '#';

  const to = _resolveHrTo_(o.empresa, o.email);
  if (!to.length) { Logger.log('⚠️ Sin destinatarios RRHH (empresa/Parámetros/form). No envío correo.'); return; }

  const html = `
  <div style="font-family:system-ui,Segoe UI,Roboto,Arial,sans-serif">
    <h2 style="margin:0 0 8px">Nueva solicitud pendiente de verificación</h2>
    <p style="margin:0 0 12px">Tienes una solicitud que requiere validación en el Portal RH.</p>
    <table cellpadding="6" cellspacing="0" style="border:1px solid #eee;border-collapse:collapse">
      <tr><td><b>Solicitud_ID</b></td><td>${o.id||''}</td></tr>
      <tr><td><b>Empresa</b></td><td>${o.empresa||''}</td></tr>
      <tr><td><b>Tipo</b></td><td>${o.tipo||''}</td></tr>
      <tr><td><b>Salario</b></td><td>${o.salario||''}</td></tr>
      <tr><td><b>Monto solicitado</b></td><td>${o.reqAmt||o.req||''}</td></tr>
      <tr><td><b>Antigüedad</b></td><td>${o.meses||o.tiempoMeses||''} meses</td></tr>
      <tr><td><b>Inicio contrato</b></td><td>${o.fechaInicio||''}</td></tr>
    </table>
    <p style="margin:12px 0">👉 <a href="${portalUrl}" target="_blank">Abrir Portal RH – pestaña Edicion</a></p>
    <p style="color:#666;font-size:12px;margin-top:16px">Marca “VERIFIED” y completa Riesgo/Desempeño para activar el motor.</p>
  </div>`;

  MailApp.sendEmail({
    to: to.join(','),
    subject: `Pendiente de verificación: ${o.id || ''}`,
    htmlBody: html
  });
  Logger.log(`✉️ Aviso RRHH enviado ► empresa="${o.empresa||''}" → ${to.join(', ')}`);
}
/** === Siembra/asegura R_tag en HR_verified para un retanqueo del ID dado (idempotente) === */
function ensureRtagForRetanqueoInHR_(ssOpt, solicitudId){
  try{
    if (!solicitudId) return;
    var ss = (ssOpt && typeof ssOpt.getSheetByName === 'function') ? ssOpt : SpreadsheetApp.openById(MASTER_ID);
    var sh = ss.getSheetByName('HR_verified'); if (!sh || sh.getLastRow()<2) return;

    var H = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(function(h){ return String(h).toLowerCase().trim(); });
    var iId   = H.indexOf('solicitud_id');
    var iTipo = (H.indexOf('tipo_solicitud')>-1 ? H.indexOf('tipo_solicitud') : H.indexOf('tipo'));
    var iRtag = H.indexOf('r_tag');
    if (iRtag === -1){ iRtag = H.length; sh.getRange(1,iRtag+1).setValue('R_tag'); }

    var n = sh.getLastRow()-1;
    var V = sh.getRange(2,1,n,sh.getLastColumn()).getDisplayValues();

    // Última fila con ese ID (la más reciente)
    var pos = -1;
    for (var r=V.length-1; r>=0; r--){
      if (String(V[r][iId]).trim() === String(solicitudId).trim()) { pos = r; break; }
    }
    if (pos < 0) return;

    var tipo = String(V[pos][iTipo]||'').toLowerCase().trim();
    var tag  = String(V[pos][iRtag]||'').trim();
    if (!(tipo==='retanqueo' || tipo==='refinanciamiento')) return; // no aplica
    if (tag) return; // ya tiene tag

    var rtag = '';
    if (typeof _getOrReserveRtag_ === 'function'){
      rtag = _getOrReserveRtag_(ss, solicitudId);
    } else {
      // calcula siguiente Rn según lo usado por ese ID
      var usedNums = [];
      for (var k=0;k<V.length;k++){
        if (String(V[k][iId]).trim() === String(solicitudId).trim()){
          var t = String(V[k][iRtag]||'').trim().toUpperCase();
          if (/^R\d+$/.test(t)) usedNums.push(+t.slice(1));
        }
      }
      var next = (usedNums.length ? Math.max.apply(null, usedNums) : 0) + 1;
      rtag = 'R' + next;
    }
    sh.getRange(pos+2, iRtag+1).setValue(rtag);
    Logger.log('🏷️ Sembrado R_tag %s para %s en HR_verified', rtag, solicitudId);
  } catch(err){
    Logger.log('ensureRtagForRetanqueoInHR_ error: '+err);
  }
}
/** Normaliza un payload heterogéneo a las claves esperadas por el core */
function _normalizePayload_(p){
  return {
    id          : String(p.id || '').trim(),
    email       : p.email || '',
    salario     : p.salario || '',
    req         : (p.req != null ? p.req : (p.reqAmt != null ? p.reqAmt : '')),
    empresa     : p.empresa || '',
    fechaInicio : p.fechaInicio || '',
    tiempoMeses : (p.tiempoMeses != null ? p.tiempoMeses : (typeof _toMonths_==='function' ? _toMonths_(p.tiempo) : '')),
    tipo        : String(p.tipo || 'nuevo').toLowerCase().trim()
  };
}
/** Core único: escribe SIEMPRE nueva fila en Maestro.HR_verified (seguro) */
function _registrarPendiente_core_(P){
  if (!P || !P.id) { Logger.log('⛔ _registrarPendiente_core_: id vacío'); return; }

  // 🔒 Bloque corto para evitar carreras entre asegurar encabezados y append
  var lock = LockService.getScriptLock();
  lock.waitLock(30 * 1000);
  try {
    var ssM = SpreadsheetApp.openById(MASTER_ID);
    var hr  = ssM.getSheetByName('HR_verified') || ssM.insertSheet('HR_verified');

    // --- Helpers de encabezados ---
    function _as1D_(arr) {
    // 2D -> primera fila, 1D -> tal cual, otro -> []
    if (!Array.isArray(arr)) return [];
   return Array.isArray(arr[0]) ? arr[0] : arr;
   }
    function _safeMap_(arr, fn) {
    return _as1D_(arr).map(fn);
   }
    function _isIdHeader_(label){
      var n = _normHeader_(label);
      return n === 'solicitud id' || n === 'solicitud_id' || n === 'solicitudid' || /solicitud.*id/.test(n);
    }
    function _ensureFactory_(sheet){
      var lastCol = Math.max(1, sheet.getLastColumn());
      var raw = sheet.getRange(1,1,1,lastCol).getDisplayValues()[0];
      var norm = raw.map(_normHeader_);
      return function _ensure(keyNorm, labelOut){
        var want = _normHeader_(keyNorm);
        var idx  = norm.indexOf(want);
        if (idx === -1){
          idx = norm.length;
          sheet.getRange(1, idx+1).setValue(labelOut || keyNorm);
          norm.push(want);
        }
        return idx;
      };
    }

    // --- 1) Garantiza que la columna A sea "Solicitud_ID" (no crea nuevas variantes) ---
    var firstHeader = hr.getRange(1,1).getDisplayValue();
    if (!_isIdHeader_(firstHeader)) {
      hr.insertColumnBefore(1);
    }
    hr.getRange(1,1).setValue('Solicitud_ID'); // título visible correcto

    // --- 2) Asegura el resto de headers con nombres ESTABLES ---
    var _ensure = _ensureFactory_(hr);
    var c = {
      id   : 0, // Columna A fija para Solicitud_ID
      ver  : _ensure('verificado', 'Verificado'),
      emp  : _ensure('empresa', 'Empresa'),
      req  : _ensure('req_amt', 'req_amt'),
      sal  : _ensure('salario', 'Salario'),
      tie  : _ensure('tiempo en la empresa', 'Tiempo en la empresa'),
      ris  : _ensure('riesgo salida (1-10)', 'Riesgo salida (1-10)'),
      des  : _ensure('desempeño (1-5)', 'Desempeño (1-5)'),
      fec  : _ensure('fecha inicio', 'Fecha inicio'),
      tipo : _ensure('tipo_solicitud', 'tipo_solicitud'),
      tag  : _ensure('r_tag', 'R_tag'),
      add  : _ensure('req_amt_add', 'req_amt_add')
    };

    // --- 3) Si es retanqueo, reservar R_tag de forma segura ---
    var rtag = '';
    try {
      if (String(P.tipo).toLowerCase().trim() === 'retanqueo' && typeof _nextRtagFor_ === 'function') {
        rtag = _nextRtagFor_(hr, P.id);
      }
    } catch(e) {
      Logger.log('⚠️ _nextRtagFor_ falló: %s → sigo sin rtag', e && e.message || e);
      rtag = '';
    }

    // --- 4) Append de la nueva fila (alineado a headers) ---
    var totalCols = Math.max(1, hr.getLastColumn());
    var nueva = new Array(totalCols).fill('');

    function pick(o, arr, def){ for (var i=0;i<arr.length;i++){ var k=arr[i]; if (o && o[k]!=null && o[k]!=='') return o[k]; } return def; }

    nueva[c.id]   = String(P.id).trim();
    nueva[c.ver]  = 'PENDING';
    nueva[c.emp]  = pick(P, ['empresa','Empresa','company'], '');
    nueva[c.req]  = pick(P, ['req','req_amt','Monto_solicitado','monto_solicitado'], '');
    nueva[c.sal]  = pick(P, ['salario','Ingreso_neto','ingreso_neto'], '');
    nueva[c.tie]  = pick(P, ['tiempoMeses','tiempo_meses','tiempoEmpresa','tiempo_empresa'], '');
    nueva[c.ris]  = pick(P, ['riesgo','riesgo_salida'], '');
    nueva[c.des]  = pick(P, ['desempeño','desempeno','desempeño_1_5','desempeno_1_5'], '');
    nueva[c.fec]  = pick(P, ['fechaInicio','fecha_inicio'], '');
    nueva[c.tipo] = String(pick(P, ['tipo','Tipo'], 'nuevo')).toLowerCase().trim();
    if (rtag) nueva[c.tag] = rtag;
    var addVal = pick(P, ['req_amt_add','req_add','monto_adicional','adicional'], '');
    if (addVal !== '') nueva[c.add] = addVal;

    hr.appendRow(nueva);
    Logger.log('📥 HR_verified append ► %s (%s%s)', nueva[c.id], nueva[c.tipo], rtag ? (', '+rtag) : '');

  } finally {
    lock.releaseLock();
  }
}

/** Siguiente R_tag libre para un ID (R1, R2, …) */
function _nextRtagFor_(hrSheet, id){
  const data = hrSheet.getDataRange().getValues();
  const hdr  = data[0].map(h=>String(h).toLowerCase().trim());
  const iId  = hdr.indexOf('solicitud_id');
  let   iTag = hdr.indexOf('r_tag');
  if (iTag === -1) { iTag = hdr.length; hrSheet.getRange(1, iTag+1).setValue('R_tag'); }
  let max = 0;
  for (let r=1;r<data.length;r++){
    if (String(data[r][iId]).trim() === String(id).trim()){
      const m = String(data[r][iTag]||'').trim().match(/^R(\d+)$/i);
      if (m) max = Math.max(max, parseInt(m[1],10) || 0);
    }
  }
  return 'R' + (max + 1);
}

/* — HTML de aviso simple (opcional) — */
function _emailRRHHNuevaSolicitud_(p){
  const portal = (typeof PORTAL_ID !== 'undefined')
    ? `https://docs.google.com/spreadsheets/d/${PORTAL_ID}/edit#gid=0`
    : '#';

  const to = _resolveHrTo_(p.empresa, p.email);
  if (!to.length) { Logger.log('⚠️ Sin destinatarios RRHH (empresa/Parámetros/form). No envío correo.'); return; }

  const subject = `Nueva solicitud PENDIENTE de verificación: ${p.id}`;
  const html = `
  <div style="font-family:Arial,Helvetica,sans-serif;font-size:14px">
    <p>Hola RRHH,</p>
    <p>Tienen una solicitud pendiente de verificación:</p>
    <table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse">
      <tr><th align="left">Solicitud_ID</th><td>${p.id}</td></tr>
      <tr><th align="left">Empresa</th><td>${p.empresa||''}</td></tr>
      <tr><th align="left">Email</th><td>${p.email||''}</td></tr>
      <tr><th align="left">Salario</th><td>${p.salario||''}</td></tr>
      <tr><th align="left">Monto solicitado</th><td>${p.req||''}</td></tr>
      <tr><th align="left">Fecha inicio</th><td>${p.fechaInicio||''}</td></tr>
      <tr><th align="left">Tiempo (meses)</th><td>${p.tiempoMeses||''}</td></tr>
      <tr><th align="left">Tipo</th><td>${p.tipo}</td></tr>
    </table>
    <p>👉 <a href="${portal}">Abrir Portal RH (Edicion)</a></p>
  </div>`;
  MailApp.sendEmail({ to: to.join(','), subject, htmlBody: html });
  Logger.log(`✉️ Aviso RRHH enviado ► empresa="${p.empresa||''}" → ${to.join(', ')}`);
}

/* — Autoriza el alcance de correo una sola vez si hace falta — */
function authorizeMail_(){ MailApp.getRemainingDailyQuota(); }

/** ==== Utilidades de mantenimiento ==== */
function limpiarFlagsObsoletosHR() {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('HR_verified');
  if (!sh) { Logger.log('No existe HR_verified en Maestro'); return; }

  const headers = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const toDelete = [];
  headers.forEach((h, i) => {
    const k = String(h).toLowerCase().trim();
    if (k === 'processed_new' || k === 'processed_r_tag') toDelete.push(i+1);
  });

  toDelete.sort((a,b)=>b-a).forEach(col => sh.deleteColumn(col));
  Logger.log(`🧹 HR_verified: columnas eliminadas → ${toDelete.length}`);
}

function run_limpiarFlagsObsoletosHR() { limpiarFlagsObsoletosHR(); }

function purgeLegacyTriggers(){
  const trigs = ScriptApp.getProjectTriggers();
  trigs.filter(t => t.getHandlerFunction() === 'registrarPendienteRRHH')
       .forEach(t => { ScriptApp.deleteTrigger(t); Logger.log('🗑️ borrado trigger registrarPendienteRRHH'); });

  const submits = trigs.filter(t => t.getHandlerFunction() === 'onFormSubmit');
  for (let i = 1; i < submits.length; i++) {
    ScriptApp.deleteTrigger(submits[i]);
    Logger.log('🗑️ borrado onFormSubmit duplicado');
  }
  Logger.log('✅ Triggers saneados');
}

/** ==== 1) Enforce: Form vinculado + 1 trigger On form submit correcto ==== */
function fixFormWiring() {
  const ss = SpreadsheetApp.getActive();
  const formUrl = ss.getFormUrl();

  let form = null;
  if (formUrl) {
    form = FormApp.openByUrl(formUrl);
  } else if (typeof FORM_ID !== 'undefined' && FORM_ID) {
    form = FormApp.openById(FORM_ID);
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    Logger.log('🔗 Form vinculado al spreadsheet actual vía FORM_ID.');
  } else {
    Logger.log('⛔ No hay Form vinculado ni FORM_ID definido. Vincula primero el Form a este archivo.');
    return;
  }

  try {
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    Logger.log('✅ Confirmado destino del Form → este spreadsheet.');
  } catch (e) {
    Logger.log('⚠️ No pude setear destino (puede ya estar correcto): ' + e);
  }

  removeOnFormSubmitTriggers_();
  ScriptApp.newTrigger('onFormSubmit')
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();
  Logger.log('✨ Trigger instalable creado: onFormSubmit (From spreadsheet → On form submit)');

  listTriggers_();
}

function removeOnFormSubmitTriggers_(){
  const trigs = ScriptApp.getProjectTriggers();
  trigs
    .filter(t => t.getHandlerFunction() === 'onFormSubmit')
    .forEach(t => { ScriptApp.deleteTrigger(t); Logger.log('🗑️ Trigger onFormSubmit eliminado (limpieza)'); });
}

function listTriggers_(){
  const trigs = ScriptApp.getProjectTriggers();
  if (!trigs.length) { Logger.log('ℹ️ No hay triggers activos.'); return; }
  trigs.forEach(t => {
    Logger.log(`🔔 Trigger: fn=${t.getHandlerFunction()} | type=${t.getEventType()} | src=${t.getTriggerSource()}`);
  });
}

/** ==== Tester y utilidades varias ==== */
function _testHRouting(){
  const to = getHrRecipientsByEmpresa_('Century Security');
  Logger.log('Century Security → ' + (to.length ? to.join(', ') : '(sin match)'));
}

function _checkLastInHrVerified(id){
  const ssM = SpreadsheetApp.openById(MASTER_ID);
  const sh = ssM.getSheetByName('HR_verified');
  const V = sh.getDataRange().getValues();
  const H = V[0].map(s=>String(s).toLowerCase().trim());
  const iId = H.indexOf('solicitud_id'), iTipo=H.indexOf('tipo_solicitud'), iTag=H.indexOf('r_tag');
  const rows = V.slice(1).filter(r => String(r[iId]).trim() === String(id).trim());
  if(!rows.length){ Logger.log('∅ No hay filas para '+id); return; }
  const last = rows[rows.length-1];
  Logger.log(`HR_verified último ► tipo=${last[iTipo]} | R_tag=${iTag>-1?last[iTag]:''}`);
}

function fixSolicitudesHeadersOnce(){
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Solicitudes');
  if (!sh) { Logger.log('⛔ No existe hoja "Solicitudes"'); return; }
  ensureSolicitudesHeader_(sh);
}

// (Opcional) Anclar la hoja de respuestas. Ejecuta UNA VEZ si quieres fijar "Respuestas de formulario 1":
// setResponseSheetName('Respuestas de formulario 1');



