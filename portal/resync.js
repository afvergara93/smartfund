/*******************************
 * PORTAL RH — RESYNC CANÓNICO
 * IMPORT (6 cols) y EDICIÓN (8 cols)
 *******************************/

// --- util: backup antes de cualquier cambio
function _backupSheet_(name){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name);
  if (!sh) return;
  const copy = sh.copyTo(ss);
  const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmmss");
  copy.setName(name + "_BAK_" + ts);
}

// --- alias helper para localizar columnas por nombre (tolerante)
function _colIdx_(headersLc, aliases){
  for (const a of aliases){
    const i = headersLc.indexOf(String(a).toLowerCase().trim());
    if (i > -1) return i;
  }
  return -1;
}

// --- normaliza texto de tipo_solicitud
function _normTipo_(s){
  const v = String(s||'').toLowerCase().trim();
  if (/retanqueo|re[-\s]?tanqueo|refi|refinanciaci[óo]n/.test(v)) return 'retanqueo';
  if (/nuevo/.test(v)) return 'nuevo';
  return v || 'nuevo';
}
/**
 * Restaura la hoja IMPORT en el PORTAL a partir de HR_verified del MAESTRO.
 * - Mantiene req_amt, salario, tiempo, fecha y tipo (normalizado).
 * - Calcula R_tag usando Maestro.retanqueoMetaPublic(id) o, si no, por Loans (R1, R2, ...).
 * - Si tipo=retanqueo y no se detectan ciclos previos, fuerza R1.
 * - (Con LockService) evita ejecuciones concurrentes.
 */
function restoreIMPORTfromHR_(doBackup) {
  // Lock al inicio
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log('⏳ Otro restoreIMPORTfromHR_ en curso');
    return;
  }

  try {
    const ssP = SpreadsheetApp.getActiveSpreadsheet();
    const ssM = SpreadsheetApp.openById(MASTER_ID);
    const shHR = ssM.getSheetByName('HR_verified');
    if (!shHR || shHR.getLastRow() < 2) throw new Error('HR_verified vacío en Maestro');

    const vals = shHR.getDataRange().getDisplayValues();
    const H    = vals[0].map(h => String(h||'').trim());
    const HLC  = H.map(h => h.toLowerCase());

    // Índices robustos
    const cId     = _colIdx_(HLC, ['solicitud_id']);
    const cReq    = _colIdx_(HLC, ['req_amt','monto solicitado','monto']);
    const cSal    = _colIdx_(HLC, ['salario','salary']);
    const cTiempo = _colIdx_(HLC, ['tiempo en la empresa','tiempo_en_la_empresa','antigüedad','antiguedad']);
    const cFecha  = _colIdx_(HLC, ['fecha inicio','fecha_inicio','fecha de inicio']);
    const cTipo   = _colIdx_(HLC, ['tipo_solicitud','tipo']);
    const cRTagHR = _colIdx_(HLC, ['r_tag']); // si ya viene desde HR_verified

    if (cId === -1)  throw new Error('Falta columna "solicitud_id" en HR_verified');
    if (cReq === -1) throw new Error('Falta columna "req_amt" en HR_verified');
    if (cSal === -1) throw new Error('Falta columna "salario" en HR_verified');

    // Headers exactos de IMPORT
    const hdrImport = ['Solicitud_ID','req_amt','salario','tiempo en la empresa','fecha inicio','tipo','R_tag'];

    let shImp = ssP.getSheetByName('IMPORT');
    if (!shImp) shImp = ssP.insertSheet('IMPORT');

    if (doBackup) _backupSheet_('IMPORT'); // opcional
    shImp.clearContents(); // no usar clear() para no perder formato/validaciones
    shImp.getRange(1,1,1,hdrImport.length).setValues([hdrImport]);

    const out = [];
    for (let r = 1; r < vals.length; r++) {
      const row = vals[r];
      const get = i => i > -1 ? String(row[i]||'').trim() : '';
      const id  = get(cId);
      if (!id) continue;

      // 1) tipo normalizado
      const tipoRaw  = get(cTipo);
      let   tipoNorm = _normTipo_(tipoRaw); // 'nuevo'|'retanqueo'|''

      // 2) R_tag: meta pública > Loans > fallback R1 si retanqueo sin previos
      let rTag = '';
      try {
        if (typeof Maestro !== 'undefined' && typeof Maestro.retanqueoMetaPublic === 'function') {
          const meta = Maestro.retanqueoMetaPublic(id);
          rTag = (meta && meta.tag) ? String(meta.tag).trim() : '';
        }
      } catch (ignore) {}
      if (!rTag) rTag = _calcRtagFromLoans_(ssM, id); // '' o 'R#'
      if (!rTag && tipoNorm === 'retanqueo') rTag = 'R1';

      // 3) Si tipo no vino pero sí hay rTag, asume retanqueo; si no, nuevo
      if (!tipoNorm) tipoNorm = rTag ? 'retanqueo' : 'nuevo';

      out.push([
        id,
        get(cReq),
        get(cSal),
        get(cTiempo),
        get(cFecha),
        tipoNorm,
        rTag || get(cRTagHR) // conserva R_tag de HR si lo hubiera
      ]);
    }

    if (out.length) {
      shImp.getRange(2,1,out.length,hdrImport.length).setValues(out);
    }
    Logger.log(`📥 IMPORT restaurado: ${out.length} filas con datos y R_tag coherente.`);
  } catch (e) {
    Logger.log('❌ restoreIMPORTfromHR_ error: ' + e);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Fallback: cuenta ciclos previos en Loans y genera R1, R2...
 * (Se mantiene igual que el original)
 */
function _calcRtagFromLoans_(ssM, solicitudId){
  const shL = ssM.getSheetByName('Loans');
  if (!shL || shL.getLastRow() < 2) return '';
  const V = shL.getDataRange().getDisplayValues();
  const H = V[0].map(h => String(h).toLowerCase().trim());
  const iSol = H.indexOf('solicitud_id');
  const iSt  = H.indexOf('status');
  if (iSol < 0) return '';

  let prevCycles = 0;
  for (let r=1; r<V.length; r++){
    if (String(V[r][iSol]).trim() === String(solicitudId).trim()){
      const st = String(V[r][iSt]||'').toUpperCase().trim();
      if (/^(ACCEPTED_PENDING_SIGN|ACCEPTED|SIGNED|DISBURSED|ACTIVE|PAID)$/.test(st)) {
        prevCycles++;
      }
    }
  }
  return prevCycles >= 1 ? ('R' + prevCycles) : '';
}

/** 2) IMPORT (6 cols) + HR_verified → EDICIÓN (9 cols con “tiempo en la empresa”) */
function rebuildEDICIONfromIMPORT_(){
  const ssP = SpreadsheetApp.getActiveSpreadsheet();
  const shImp = ssP.getSheetByName('IMPORT');
  if (!shImp || shImp.getLastRow() < 2) throw new Error('IMPORT vacío');

  const ssM = SpreadsheetApp.openById(MASTER_ID);
  const shHR = ssM.getSheetByName('HR_verified');
  if (!shHR || shHR.getLastRow() < 2) throw new Error('HR_verified vacío en Maestro');

  // index rápido HR_verified
  const vHR   = shHR.getDataRange().getDisplayValues();
  const HHR   = vHR[0].map(h => String(h||'').trim());
  const HHRLC = HHR.map(h => h.toLowerCase());
  const iId   = _colIdx_(HHRLC, ['solicitud_id']);
  const iVer  = _colIdx_(HHRLC, ['verificado']);
  const iRisk = _colIdx_(HHRLC, ['riesgo salida (1-10)','riesgo','riesgo_salida_(1-10)']);
  const iPerf = _colIdx_(HHRLC, ['desempeño (1-5)','desempeño','desempeno (1-5)']);
  const iFecha= _colIdx_(HHRLC, ['fecha inicio','fecha_inicio','fecha de inicio']);

  const mapHR = new Map();
  for (let r=1; r<vHR.length; r++){
    const id = String(vHR[r][iId]||'').trim();
    if (!id) continue;
    mapHR.set(id, {
      ver:   iVer  > -1 ? String(vHR[r][iVer]  || '').trim() : '',
      risk:  iRisk > -1 ? String(vHR[r][iRisk] || '').trim() : '',
      perf:  iPerf > -1 ? String(vHR[r][iPerf] || '').trim() : '',
      fecha: iFecha> -1 ? String(vHR[r][iFecha]|| '').trim() : ''
    });
  }

  // Lee IMPORT (ahora con 7 columnas)
  const vImp = shImp.getRange(2,1,shImp.getLastRow()-1,7).getDisplayValues();

  // Encabezado EDICION + R_tag
  const hdrEd = [
    'Solicitud_ID',
    'Verificado',
    'req_amt',
    'Salario',
    'tiempo en la empresa',
    'riesgo salida (1-10)',
    'desempeño (1-5)',
    'Fecha inicio',
    'Tipo',
    'R_tag'               // ← nuevo
  ];

  let shEd = ssP.getSheetByName('Edicion');
  if (!shEd) shEd = ssP.insertSheet('Edicion');

  _backupSheet_('Edicion');           // esto sí, porque es reconstrucción manual
  shEd.clearContents();
  shEd.getRange(1,1,1,hdrEd.length).setValues([hdrEd]);

  const out = [];
  for (const r of vImp){
    const id    = String(r[0]||'').trim();
    if (!id) continue;
    const req   = r[1];
    const sal   = r[2];
    const tEmp  = r[3];
    const fecha = r[4];
    const tipo  = _normTipo_(r[5]);
    const rtag  = String(r[6]||'').trim();

    const fromHR = mapHR.get(id) || {};
    out.push([
      id,
      fromHR.ver || 'PENDING',
      req,
      sal,
      tEmp,
      fromHR.risk || '',
      fromHR.perf || '',
      fromHR.fecha || fecha || '',
      tipo,
      rtag
    ]);
  }
  if (out.length) shEd.getRange(2,1,out.length,hdrEd.length).setValues(out);
  Logger.log(`🧱 Edición reconstruida: ${out.length} filas con R_tag.`);
}

/** 3) Full Resync de un clic */
function menuFullResync(){
  Logger.log('🔁 FullResync ► iniciando…');
  restoreIMPORTfromHR_();
  rebuildEDICIONfromIMPORT_();
  Logger.log('✅ FullResync ► listo.');
}

/** 4) Debug puntual: seguir una Solicitud_ID a través de las hojas */
function debugSolicitud_(id){
  const target = String(id||'').trim();
  const ssP = SpreadsheetApp.getActiveSpreadsheet();
  const ssM = SpreadsheetApp.openById(MASTER_ID);

  function locate(sh, key){
    if (!sh || sh.getLastRow()<2) return 'NO';
    const vals = sh.getDataRange().getDisplayValues();
    const H = vals[0].map(h=>String(h).toLowerCase().trim());
    const c = H.indexOf(String(key).toLowerCase());
    if (c===-1) return 'NO';
    for (let r=1;r<vals.length;r++){
      if (String(vals[r][c]||'').trim() === target) return 'OK@row '+(r+1);
    }
    return 'NO';
  }

  const hr = locate(ssM.getSheetByName('HR_verified'),'solicitud_id');
  const im = locate(ssP.getSheetByName('IMPORT'),'solicitud_id');
  const ed = locate(ssP.getSheetByName('Edicion'),'solicitud_id');
  Logger.log(`🔎 ${target} → HR_verified=${hr} | IMPORT=${im} | Edicion=${ed}`);
}

/** 5) Menú */
function onOpen(){
  SpreadsheetApp.getUi()
    .createMenu('Portal RH')
    .addItem('Full Resync (Maestro→Portal)', 'menuFullResync')
    .addSeparator()
    .addItem('Solo: Restaurar IMPORT', 'restoreIMPORTfromHR_')
    .addItem('Solo: Reconstruir EDICIÓN', 'rebuildEDICIONfromIMPORT_')
    .addSeparator()
    .addItem('Debug Solicitud_ID', 'debugSolicitud_')
    .addItem('Forzar push (fila activa) → HR_verified', 'menuForcePushEdicionToHR')
    .addToUi();
}
function autoPullFromMaster(){
  Logger.log('⏰ autoPullFromMaster ► Maestro → IMPORT → Edicion (sin backups)');
  try {
    restoreIMPORTfromHR_(false); // ← snapshot sin crear BAK
    syncFromMaster();            // ← añade a Edicion solo lo nuevo
    Logger.log('✅ autoPullFromMaster ► ok');
  } catch (e) {
    Logger.log('❌ autoPullFromMaster error: ' + e);
  }
}
// ==== UTIL ► Borrar pestañas de respaldo (úsala 1 sola vez) ====
function purgeBackups_(){
  const ss = SpreadsheetApp.getActive();
  const victims = ss.getSheets().filter(sh => /^(IMPORT|Edicion)_BAK_/.test(sh.getName()));
  victims.forEach(sh => ss.deleteSheet(sh));
  Logger.log('🗑️ borradas: ' + (victims.map(s=>s.getName()).join(', ') || 'ninguna'));
}
// Export explícito por si el compilador se pone quisquilloso
globalThis.purgeBackups_ = purgeBackups_;

function _helloCanary_(){ Logger.log('canary'); }

// === Menú adicional: PURGAR respaldos ===
function onOpen(){
  SpreadsheetApp.getUi()
    .createMenu('Portal RH')
    .addItem('Full Resync (Maestro→Portal)', 'menuFullResync')
    .addSeparator()
    .addItem('Solo: Restaurar IMPORT', 'restoreIMPORTfromHR_')
    .addItem('Solo: Reconstruir EDICIÓN', 'rebuildEDICIONfromIMPORT_')
    .addSeparator()
    .addItem('Forzar push (fila activa) → HR_verified', 'menuForcePushEdicionToHR') // ⬅️ NUEVO
    .addItem('Debug Solicitud_ID', 'debugSolicitud_')
    .addSeparator()
    .addItem('Purgar respaldos *_BAK_* (BORRA)', 'purgeBackups_')
    .addToUi();
}

// Wrapper “visible” para el menú y para Ejecutar ►
function PURGE_BACKUPS(){ purgeBackups_(); }
