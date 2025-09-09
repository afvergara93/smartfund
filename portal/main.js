/* =========  PORTAL RH – Century Security  ========= */
/** ID del libro Maestro (el que ya tienes en prod) */
const MASTER_ID = '15lleVjnJeXo-NeW_Y0jRZdBcg45s2oH2iyLwWriQ5_8';
const EMPRESA   = 'Century Security'; // sólo informativo
const WEBAPP_URL = 'https://script.google.com/macros/s/AKfycbw3QrNgOlXXCuXRO92s3B7ApB4SKLshaGmbD2NQPW_WPFKJ-qH6k3v2yNr8HwWOnFHT8w/exec';


/* ---------- Utils ---------- */
function _normHeader_(t) {
  return String(t || '')
    .trim()
    .toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g,'') // quita tildes
    .replace(/[\s\-]+/g,'_');                         // espacios/guiones → _
}
function _findColIdx_(headers, regex) {
  return headers.findIndex(h => regex.test(h));
}
function normVerificado_(v){
  const t = String(v||'').trim().toUpperCase();
  if (['VERIFICADO','APROBADO','SI','YES','APPROVED'].includes(t)) return 'VERIFIED';
  if (['RECHAZADO','NO APROBADO','NO','REJECTED'].includes(t))     return 'REJECTED';
  if (['PENDIENTE','PENDING'].includes(t))                          return 'PENDING';
  return t || 'PENDING';
}

/* ========= ① SYNC IMPORT → Edicion ========= */
function syncFromMaster() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log('⏳ Otro sync en curso');
    return;
  }
  try {
    const ss     = SpreadsheetApp.getActive();
    const shImp  = ss.getSheetByName('IMPORT');
    const shEd   = ss.getSheetByName('Edicion') || ss.insertSheet('Edicion');
    if (!shImp || shImp.getLastRow() < 2) {
      Logger.log('IMPORT vacío');
      return;
    }

    const impVals = shImp.getDataRange().getDisplayValues();
    const impHead = impVals[0].map(h => String(h).toLowerCase().trim());
    const iImpId   = impHead.indexOf('solicitud_id');
    const iImpTag  = impHead.indexOf('r_tag');
    const iImpReq  = impHead.indexOf('req_amt');
    const iImpSal  = impHead.indexOf('salario');
    const iImpTiempo = impHead.indexOf('tiempo en la empresa');
    const iImpFecha  = impHead.findIndex(h => /fecha.*inicio/.test(h));
    const iImpTipo   = impHead.indexOf('tipo') > -1 ?
                       impHead.indexOf('tipo') :
                       impHead.indexOf('tipo_solicitud');

    // Asegura columnas en Edicion como hacías antes…
    const edHead0 = shEd.getRange(1,1,1,Math.max(1, shEd.getLastColumn()))
                        .getDisplayValues()[0];
    const edHead  = edHead0.slice();
    const norm    = s => String(s).toLowerCase().trim();
    const idxEd   = name => edHead.findIndex(h => norm(h) === name);
    const need    = ['Solicitud_ID','verificado','req_amt','salario',
                     'Tiempo en la empresa','Riesgo salida (1-10)',
                     'Desempeño (1-5)','Fecha inicio','tipo','R_tag'];
    need.forEach(c => {
      if (idxEd(c.toLowerCase()) < 0) {
        shEd.getRange(1, edHead.length + 1).setValue(c);
        edHead.push(c);
      }
    });

    const iEdId     = idxEd('solicitud_id');
    const iEdVerif  = idxEd('verificado');
    const iEdReq    = idxEd('req_amt');
    const iEdSal    = idxEd('salario');
    const iEdTiempo = idxEd('tiempo en la empresa');
    const iEdRisk   = edHead.findIndex(h => /riesgo.*1.*10/i.test(h));
    const iEdPerf   = edHead.findIndex(h => /desempe[nñ]o.*1.*5/i.test(h));
    const iEdFecha  = edHead.findIndex(h => /fecha.*inicio/i.test(h));
    const iEdTipo   = idxEd('tipo') > -1 ? idxEd('tipo') : idxEd('tipo_solicitud');
    const iEdTag    = idxEd('r_tag');

    // === Construye un Set con las claves existentes: (id|tag|tipo) ===
    const edVals = shEd.getDataRange().getDisplayValues();
    const existentes = new Set(
      edVals.slice(1).map(r => {
        const id   = String(r[iEdId] || '').trim();
        const tag  = iEdTag > -1 ? String(r[iEdTag] || '').trim() : '';
        let tipoVal = '';
        if (iEdTipo > -1) tipoVal = String(r[iEdTipo] || '').trim().toLowerCase();
        return id ? id + '|' + tag + '|' + tipoVal : '';
      }).filter(Boolean)
    );

    const yaVistos  = new Set();
    const nuevosRows = [];

    // === Inserta nuevas filas con clave (id|tag|tipo) ===
    for (let r = 1; r < impVals.length; r++) {
      const row = impVals[r];
      const id  = String(row[iImpId] || '').trim();
      if (!id) continue;

      const tag  = iImpTag  > -1 ? String(row[iImpTag]  || '').trim() : '';
      let tipoImp = '';
      if (iImpTipo > -1) tipoImp = String(row[iImpTipo] || '').trim().toLowerCase();

      const key = id + '|' + tag + '|' + tipoImp;
      if (yaVistos.has(key)) continue;
      yaVistos.add(key);
      if (existentes.has(key)) continue;

      const nuevo = new Array(edHead.length).fill('');
      nuevo[iEdId]     = id;
      nuevo[iEdVerif]  = 'PENDING';
      nuevo[iEdReq]    = iImpReq  > -1 ? row[iImpReq]  : '';
      nuevo[iEdSal]    = iImpSal  > -1 ? row[iImpSal]  : '';
      nuevo[iEdTiempo] = iImpTiempo > -1 ? row[iImpTiempo] : '';
      nuevo[iEdFecha]  = iImpFecha > -1 ? row[iImpFecha] : '';
      if (iEdTipo  > -1) nuevo[iEdTipo] = iImpTipo > -1 ? row[iImpTipo] : '';
      if (iEdTag   > -1) nuevo[iEdTag]  = tag;

      nuevosRows.push(nuevo);
      existentes.add(key);
    }

    if (nuevosRows.length) {
      shEd.getRange(shEd.getLastRow() + 1, 1,
                    nuevosRows.length, edHead.length)
          .setValues(nuevosRows);
    } else {
      Logger.log('✅ syncFromMaster ► nada nuevo.');
      return;
    }

    // === Anti‑duplicado por id y tipo: elimina la fila sin R_tag ===
    const nrows = Math.max(0, shEd.getLastRow() - 1);
    if (nrows > 1) {
      const V2 = shEd.getRange(2, 1, nrows, shEd.getLastColumn())
                     .getDisplayValues();
      const map = {};
      for (let i = 0; i < V2.length; i++) {
        const id    = String(V2[i][iEdId] || '').trim();
        const tag   = String(V2[i][iEdTag] || '').trim();
        let tipoVal = '';
        if (iEdTipo > -1) tipoVal = String(V2[i][iEdTipo] || '').trim().toLowerCase();
        if (!id) continue;
        const k = id + '|' + tipoVal; // agrupa por id y tipo
        if (!map[k]) map[k] = [];
        map[k].push({ r: i, tag });
      }
      const toDelete = [];
      Object.keys(map).forEach(k => {
        const arr = map[k];
        if (arr.length < 2) return;
        const withTag  = arr.find(x => !!x.tag);
        const without  = arr.find(x => !x.tag);
        if (withTag && without) toDelete.push(without.r + 2);
      });
      toDelete.sort((a,b) => b - a).forEach(rn => shEd.deleteRow(rn));
    }

    Logger.log(`✅ syncFromMaster ► filas nuevas en Edicion: ${nuevosRows.length}`);
  } catch (e) {
    Logger.log('❌ syncFromMaster error: ' + e);
    throw e;
  } finally {
    lock.releaseLock();
  }
}


function menuManualSync() {
  Logger.log('🔄 menuManualSync ► Maestro → IMPORT → Edicion…');
  try {
    restoreIMPORTfromHR_();      // ← función ya incluida en tu resync.gs
    syncFromMaster();            // ← tu función actual IMPORT → Edicion
    Logger.log('✅ menuManualSync ► listo.');
  } catch (e) {
    Logger.log('❌ menuManualSync error: ' + e);
    throw e;
  }
}

function handleEditFromPortal(e) {
  // delega en la librería del maestro
  Maestro.updateMasterFromPortal(e);
}

/* ========= ② Cola única hacia el MAESTRO (PENDING_EMAIL) ========= */
/** === Helper: Cola única PENDING_EMAIL en Maestro.PORTAL_TRIGGER === */
function PRT_enqueuePendingEmailOnce_(ss, solicitudId, tipo, rtag) {
  let sh = ss.getSheetByName('PORTAL_TRIGGER');
  if (!sh) sh = ss.insertSheet('PORTAL_TRIGGER');

  const needed = ['ts','solicitud_id','action','tipo','r_tag','processed','message','tries','updated_at'];
  const hdr = sh.getRange(1,1,1,Math.max(sh.getLastColumn(), needed.length))
                .getDisplayValues()[0].map(h => String(h || '').toLowerCase().trim());
  for (let i=0; i<needed.length; i++) {
    if ((hdr[i] || '') !== needed[i]) { sh.getRange(1, i+1).setValue(needed[i]); hdr[i]=needed[i]; }
  }
  const iSol = hdr.indexOf('solicitud_id');
  const iAct = hdr.indexOf('action');
  const iPro = hdr.indexOf('processed');

  // si ya existe un PENDING_EMAIL no-YES, no dupliques
  if (sh.getLastRow() >= 2) {
    const vals = sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues();
    const dup = vals.some(r =>
      String(r[iSol]).trim()===String(solicitudId).trim() &&
      String(r[iAct]).trim().toUpperCase()==='PENDING_EMAIL' &&
      String(r[iPro]).trim().toUpperCase()!=='YES'
    );
    if (dup) return;
  }

  sh.appendRow([new Date(), String(solicitudId), 'PENDING_EMAIL', String(tipo||''), String(rtag||''), 'NO', '', 0, new Date()]);
}

/** Inserta una prueba en la cola del MAESTRO para enviar email */
function _queueEmailTest_(solicitudId) {
  const ssM = SpreadsheetApp.openById(MASTER_ID); // MAESTRO
  PRT_enqueuePendingEmailOnce_(ssM, String(solicitudId).trim(), '', '');
  Logger.log(`📌 (TEST) Encolado PENDING_EMAIL en MAESTRO para ${solicitudId}`);
}

/* ========= ④ Utilidades de mantenimiento ========= */
function cleanupEdicionDuplicados() {
  const shEd = SpreadsheetApp.getActive().getSheetByName('Edicion');
  const vals = shEd.getDataRange().getValues();
  if (vals.length < 2) return;

  const head = vals[0].map(_normHeader_);
  const iId  = _findColIdx_(head, /^solicitud_id$/);
  const iTs  = _findColIdx_(head, /(timestamp|fecha.*(ingreso|creac|inicio))/);
  const keepIndex = new Map(); // id -> rowIdx a conservar (0-based sobre vals)

  for (let r = 1; r < vals.length; r++) {
    const id = String(vals[r][iId] || '').trim();
    if (!id) continue;
    if (!keepIndex.has(id)) {
      keepIndex.set(id, r);
    } else if (iTs >= 0) {
      const a = new Date(vals[keepIndex.get(id)][iTs] || 0).getTime();
      const b = new Date(vals[r][iTs] || 0).getTime();
      if (b > a) keepIndex.set(id, r);
    }
  }

  const chosen = new Set([...keepIndex.values()]);
  const toDelete = [];
  for (let r = 1; r < vals.length; r++) {
    if (!chosen.has(r)) toDelete.push(r+1); // a 1-based
  }
  toDelete.sort((a,b)=>b-a).forEach(row => shEd.deleteRow(row));
  Logger.log(`🧹 Duplicados removidos: ${toDelete.length}`);
}

/* ========= ⑤ Pequeños tests locales ========= */
function testCorreoConCTA(solicitudId, montoSiHaceFalta) {
  // Encola en el MAESTRO; el trigger del MAESTRO se encarga del envío
  _queueEmailTest_(solicitudId);
  try { checkPortalTrigger(); } catch(_) {}  // por compatibilidad si existiera en este proyecto
  Logger.log('✅ Prueba encolada: el MAESTRO enviará el correo con calendario + CTA.');
}

function debugWhyNotInEdicionV2_(id){
  id = String(id || '').trim();
  if (!id){ Logger.log('❌ Debes pasar un Solicitud_ID'); return; }

  const pSS = SpreadsheetApp.getActive();
  const shImport = pSS.getSheetByName('IMPORT');
  const shEd     = pSS.getSheetByName('Edicion');
  if (!shImport || !shEd) { Logger.log('❌ Faltan hojas IMPORT o Edicion'); return; }

  const norm = t => String(t||'').trim().toLowerCase()
                    .normalize('NFD').replace(/[\u0300-\u036f]/g,'')
                    .replace(/[\s\-]+/g,'_');

  const impVals = shImport.getDataRange().getValues();
  const edVals  = shEd.getDataRange().getValues();
  if (impVals.length < 2) { Logger.log('❌ IMPORT vacío'); return; }

  const Himp = impVals[0].map(norm);
  const Hed  = edVals[0].map(norm);

  const iImp = {
    id:     Himp.indexOf('solicitud_id'),
    req:    Himp.indexOf('req_amt'),
    sal:    Himp.indexOf('salario'),
    tiempo: Himp.indexOf('tiempo_en_la_empresa'),
    fecha:  Himp.findIndex(h => /fecha.*inicio/.test(h)),
    tag:    Himp.indexOf('r_tag')
  };
  const iEd = {
    id:     Hed.indexOf('solicitud_id'),
    ver:    Hed.indexOf('verificado'),
    req:    Hed.indexOf('req_amt'),
    sal:    Hed.indexOf('salario'),
    tiempo: Hed.indexOf('tiempo_en_la_empresa'),
    riesgo: Hed.findIndex(h => /riesgo.*1.*10/.test(h)),
    perf:   Hed.findIndex(h => /desempe(n|ñ)o.*1.*5/.test(h)),
    fecha:  Hed.findIndex(h => /fecha.*inicio/.test(h)),
    tag:    Hed.indexOf('r_tag')
  };

  Logger.log('Hed (Edicion): ' + Hed.join(' | '));
  Logger.log('Himp (IMPORT): ' + Himp.join(' | '));

  // 1) fila en IMPORT (ID base)
  const rowImp = impVals.find((r,ix)=>ix>0 && String(r[iImp.id]).trim() === id);
  if (!rowImp) { Logger.log('❌ No encuentro el ID en IMPORT'); return; }

  const tagImp = iImp.tag > -1 ? String(rowImp[iImp.tag]||'').trim() : '';
  Logger.log('🔖 R_tag en IMPORT: ' + (tagImp || '(vacío)'));

  // 2) todas las filas en Edicion con ese ID (para ver qué tags hay)
  const matchesEd = edVals
    .map((r,ix)=>({r,ix}))
    .filter(o => o.ix>0 && String(o.r[iEd.id]).trim() === id);

  const tagsEd = matchesEd.map(o => iEd.tag>-1 ? String(o.r[iEd.tag]||'').trim() : '');
  Logger.log('🔎 Tags existentes en Edicion para ese ID: ' + JSON.stringify(tagsEd));

  // 3) existe el par (ID, mismo tag)?
  const existsSamePair = matchesEd.some(o => {
    const t = iEd.tag>-1 ? String(o.r[iEd.tag]||'').trim() : '';
    return t === tagImp;
  });

  if (existsSamePair){
    Logger.log('🟡 Ya existe en Edicion el par (ID, R_tag) → ('+id+', '+(tagImp||'∅')+')');
    return;
  }

  // 4) validación de columnas
  if ([iImp.id,iImp.req,iImp.sal,iImp.tiempo,iImp.fecha].some(i=>i<0)) {
    Logger.log('❌ IMPORT sin columnas obligatorias');
    return;
  }
  if ([iEd.id,iEd.ver,iEd.req,iEd.sal,iEd.tiempo,iEd.riesgo,iEd.perf,iEd.fecha].some(i=>i<0)) {
    Logger.log('❌ Edicion sin columnas obligatorias');
    return;
  }

  // 5) qué copiaría syncFromMaster (incluye tag)
  const draft = {
    Solicitud_ID: rowImp[iImp.id],
    Verificado: 'PENDING',
    req_amt: rowImp[iImp.req],
    Salario: rowImp[iImp.sal],
    'tiempo en la empresa': rowImp[iImp.tiempo],
    'Fecha inicio': rowImp[iImp.fecha],
    R_tag: tagImp
  };
  Logger.log('✅ Candidato a copiar (si ejecutas syncFromMaster/menuManualSync): ' + JSON.stringify(draft));
  Logger.log('👉 Ejecuta menuManualSync() o syncFromMaster() para insertar.');
}

// Runner sin argumentos para que aparezca en el selector
function run_debugWhyNotInEdicionV2(){
  debugWhyNotInEdicionV2_('ANDRES_FELIPE_DIAZ_0987');
}

// Export explícito (por si acaso)
globalThis.debugWhyNotInEdicionV2_ = debugWhyNotInEdicionV2_;
globalThis.run_debugWhyNotInEdicionV2 = run_debugWhyNotInEdicionV2;

/** Menú: empuja manualmente la fila activa de Edicion a Maestro.HR_verified */
function menuForcePushEdicionToHR() {
  const ui = SpreadsheetApp.getUi();
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getActiveSheet();
    if (!sh || sh.getName().toLowerCase() !== 'edicion') {
      throw new Error('Ubícate en la hoja "Edicion" y selecciona una celda de la fila a enviar.');
    }
    const row = sh.getActiveRange().getRow();
    if (row < 2) throw new Error('Selecciona una fila de datos (>=2).');

    // -- índices en Edicion (aprovecha tus helpers)
    const headersP = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(_normHeader_);
    const cSolicitud  = headersP.indexOf('solicitud_id');
    const cVerificado = headersP.indexOf('verificado');
    const cRiesgo     = _findColIdx_(headersP, /riesgo.*1.*10/);
    const cDesemp     = _findColIdx_(headersP, /desempe[nñ]o.*1.*5/);
    const cTipo       = headersP.indexOf('tipo');   // opcional
    const cRtag       = headersP.indexOf('r_tag');  // opcional
    if ([cSolicitud,cVerificado,cRiesgo,cDesemp].some(i => i < 0)) {
      throw new Error('Faltan columnas obligatorias en "Edicion".');
    }

    // -- valores de la fila
    const solicitudId   = String(sh.getRange(row, cSolicitud+1).getValue()).trim();
    const verificadoRaw = String(sh.getRange(row, cVerificado+1).getValue() || '').trim();
    const verificado    = normVerificado_(verificadoRaw);
    if (verificado !== verificadoRaw) sh.getRange(row, cVerificado+1).setValue(verificado);
    const riesgo        = sh.getRange(row, cRiesgo+1).getValue();
    const desempeno     = sh.getRange(row, cDesemp+1).getValue();
    const tipoPortal    = cTipo>-1 ? String(sh.getRange(row, cTipo+1).getValue()||'').toLowerCase().trim() : '';
    const rtag          = cRtag>-1 ? String(sh.getRange(row, cRtag+1).getValue()||'').trim() : '';
    const esRetanqueo   = !!rtag || /retanqueo/.test(tipoPortal);

    if (!solicitudId) throw new Error('La fila no tiene Solicitud_ID.');

    const res = _forcePushRowToMaster_(solicitudId, verificado, riesgo, desempeno, esRetanqueo);

    // dispara motor si está completo (best-effort)
    const completos = (verificado === 'VERIFIED') && riesgo !== '' && riesgo != null && desempeno !== '' && desempeno != null;
    if (completos) {
      try { evaluarSolicitudEnMaestro(solicitudId); } catch (_) {}
    }

    ui.alert(
      'Forzado OK',
      `Se actualizó HR_verified (fila ${res.row}) para ${solicitudId}.\n` +
      `Verificado=${verificado} | Riesgo=${riesgo} | Desempeño=${desempeno}` +
      (esRetanqueo ? ' | Tipo=retanqueo' : ''),
      ui.ButtonSet.OK
    );
  } catch (err) {
    SpreadsheetApp.getUi().alert('Error', String(err && err.message || err), SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/** Helper: escribe en Maestro.HR_verified la última coincidencia del ID (y marca retanqueo si aplica) */
function _forcePushRowToMaster_(solicitudId, verificado, riesgo, desempeno, esRetanqueo) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Otro proceso está en curso, intenta de nuevo.');
  try {
    const ssM  = SpreadsheetApp.openById(MASTER_ID);
    const shHR = ssM.getSheetByName('HR_verified');
    if (!shHR) throw new Error('No existe HR_verified en el Maestro.');

    const headHR   = shHR.getRange(1,1,1,shHR.getLastColumn()).getValues()[0].map(h => String(h).toLowerCase().trim());
    const rSolicitud = headHR.indexOf('solicitud_id');
    const rVerif     = headHR.indexOf('verificado');
    const rRiesgo    = headHR.map(x=>x.replace(/\s+/g,'_')).findIndex(h => /riesgo.*1.*10/.test(h));
    const rDesemp    = headHR.map(x=>x.replace(/\s+/g,'_')).findIndex(h => /desempe.0?o.*1.*5/.test(h));
    let   rTipo      = headHR.indexOf('tipo_solicitud'); if (rTipo < 0) rTipo = headHR.indexOf('tipo');

    const dataHR = shHR.getDataRange().getValues();
    let posHR = -1;
    for (let i = dataHR.length - 1; i >= 1; i--) {
      if (String(dataHR[i][rSolicitud]).trim() === solicitudId) { posHR = i; break; }
    }
    if (posHR < 0) throw new Error(`No se encontró ${solicitudId} en HR_verified.`);

    if (rVerif  >= 0) shHR.getRange(posHR+1, rVerif+1).setValue(verificado);
    if (rRiesgo >= 0) shHR.getRange(posHR+1, rRiesgo+1).setValue(riesgo);
    if (rDesemp >= 0) shHR.getRange(posHR+1, rDesemp+1).setValue(desempeno);
    if (rTipo   >= 0 && esRetanqueo) shHR.getRange(posHR+1, rTipo+1).setValue('retanqueo');

    // sincroniza Solicitudes.status si quedó VERIFICADO (best-effort)
    try {
      const shSol = ssM.getSheetByName('Solicitudes');
      if (shSol && verificado === 'VERIFIED') {
        const headS = shSol.getRange(1,1,1,shSol.getLastColumn()).getValues()[0].map(h => String(h).toLowerCase().trim());
        const sId   = headS.indexOf('solicitud_id');
        const sStat = headS.indexOf('status');
        if (sId > -1 && sStat > -1) {
          const dS = shSol.getDataRange().getValues();
          const rS = dS.findIndex(r => String(r[sId]).trim() === solicitudId);
          if (rS >= 0) shSol.getRange(rS+1, sStat+1).setValue('VERIFIED');
        }
      }
    } catch(_) {}

    Logger.log(`✅ ForcePush ► HR_verified@${posHR+1} actualizado para ${solicitudId}`);
    return { row: posHR+1 };
  } finally {
    lock.releaseLock();
  }
}
/** ─────────── Helpers PORTAL ─────────── **/

/** Convierte "2 años 5 meses", "24", "18 meses" → meses (Number) */
function parseTenureToMonths_(raw) {
  const s = String(raw || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'');
  const y = /(\d+)\s*a(?:n|ñ)os?/.exec(s);
  const m = /(\d+)\s*mes(es)?/.exec(s);
  const onlyNum = /^\s*(\d+)\s*$/.exec(s);
  let years = y ? parseInt(y[1],10) : 0;
  let months = m ? parseInt(m[1],10) : 0;
  if (!y && !m && onlyNum) months = parseInt(onlyNum[1],10);
  return years*12 + months;
}

/** Forza el estado en Maestro.Solicitudes si existe la fila (idempotente) */
function ensureSolicitudStatus_(solicitudId, status) {
  const ss = SpreadsheetApp.openById(MASTER_ID);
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
function __forceScopes() {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  ss.getSheets()[0].getName(); // fuerza https://www.googleapis.com/auth/spreadsheets
}


