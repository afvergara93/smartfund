/**
 *  procesarVerificacion(solicitudId)
 *  Sincroniza “Edicion” → HR_verified / Solicitudes y dispara el motor.
 *  Tolera tildes, mayúsculas y formatos (“Riesgo salida 1-10”, “riesgo 1-10”…).
 *
 *  Requiere:
 *    • pestaña “Edicion” en el portal   (portal ID fijo abajo)
 *    • pestañas “HR_verified” y “Solicitudes” en el Maestro
 * ------------------------------------------------------------------- */
 function _normVerif_(v){
  const t = String(v||'').trim().toUpperCase();
  if (['VERIFIED','VERIFICADO','YES','SI','APPROVED','1','TRUE'].includes(t)) return 'VERIFIED';
  if (['REJECTED','RECHAZADO','NO','0','FALSE'].includes(t)) return 'REJECTED';
  if (['PENDING','PENDIENTE',''].includes(t)) return 'PENDING';
  return t || 'PENDING';
}
function _okNum_(v, min, max){
  const n = Number(v);
  return Number.isFinite(n) && n >= min && n <= max;
}


function procesarVerificacion(solicitudId) {

  /* ============ utilidades internas ============ */
  const log  = m => Logger.log('🔹 ' + m);
  const norm = t => String(t)
      .trim()
      .toLowerCase()
      .replace(/[\s\-_]+/g,'_')                 // espacios / guiones → _
      .normalize('NFD').replace(/[\u0300-\u036f]/g,''); // quita tildes

  // normaliza “verificado”
  const _normVerif_ = v => {
    const t = String(v||'').trim().toUpperCase();
    if (['VERIFIED','VERIFICADO','YES','SI','APPROVED','1','TRUE'].includes(t)) return 'VERIFIED';
    if (['REJECTED','RECHAZADO','NO','0','FALSE'].includes(t)) return 'REJECTED';
    if (['PENDING','PENDIENTE',''].includes(t)) return 'PENDING';
    return t || 'PENDING';
  };
  // validador numérico con rango
  const _okNum_ = (v, min, max) => {
    const n = Number(v);
    return Number.isFinite(n) && n >= min && n <= max;
  };

  /* ==== 0. Alias OFICIALES que usaremos en el Maestro ==== */
  const NOMBRE_RIESGO = 'Riesgo salida (1-10)';
  const NOMBRE_DESEMP = 'Desempeño (1-5)';
  const nRiesgo       = norm(NOMBRE_RIESGO);   // “riesgo_salida_(1_10)”
  const nDesemp       = norm(NOMBRE_DESEMP);   // “desempeno_(1_5)”

  /* ---------- 1) LEE la fila en el PORTAL ---------- */
  const pSh  = SpreadsheetApp.openById(PORTAL_ID).getSheetByName('Edicion');
  if (!pSh)  throw new Error('No existe la pestaña “Edicion” en el portal');

  const pHdr  = pSh.getRange(1,1,1,pSh.getLastColumn()).getValues()[0].map(norm);
  const idxP  = h => pHdr.indexOf(h);
  const last = pSh.getLastRow();
  const nrows = Math.max(0, last - 1);
  const pRows = nrows ? pSh.getRange(2,1,nrows,pSh.getLastColumn()).getValues() : [];
  if (!pRows.length) throw new Error('Portal “Edicion” no tiene filas para procesar; sincroniza/crea la fila primero.');
  const pRow  = pRows.find(r => String(r[idxP('solicitud_id')]).trim() === solicitudId);
  if (!pRow) throw new Error('No hallé ' + solicitudId + ' en Edicion');

  Logger.log('📋 Encabezados normalizados del portal (pHdr):\n' + pHdr.join(' | '));
  Logger.log(`🔎 Buscando columnas con claves normalizadas: nRiesgo=${nRiesgo}, nDesemp=${nDesemp}`);

  // usa los nombres oficiales normalizados para obtener columnas seguras
  const riesgo    = idxP(nRiesgo) > -1  ? pRow[idxP(nRiesgo)]  : '';
  const desempeno = idxP(nDesemp) > -1  ? pRow[idxP(nDesemp)]  : '';
  const verifRaw  = idxP('verificado') > -1 ? pRow[idxP('verificado')] : '';
  const verif     = _normVerif_(verifRaw);

  Logger.log(`📥 Portal ► Verificado=${verif} | Riesgo=${riesgo} | Desempeño=${desempeno}`);

  // ✅ GATING: solo seguimos si los 3 están OK
  const riesgoOk    = _okNum_( (riesgo === '' ? NaN : riesgo), 1, 10 );
  const desempenoOk = _okNum_( (desempeno === '' ? NaN : desempeno), 1, 5 );
  const verifOk     = (verif === 'VERIFIED');

  if (!(verifOk && riesgoOk && desempenoOk)) {
    Logger.log(`⏹ Edicion incompleta → verificado=${verifOk?'OK':'NO'} | riesgo=${riesgoOk?'OK':'NO'} | desempeño=${desempenoOk?'OK':'NO'} — no marco VERIFIED ni disparo motor.`);
    return;
  }

  /* ---------- 2) HR_verified en el MAESTRO ---------- */
  const mSS  = SpreadsheetApp.openById(MASTER_ID);
  const hrSh = mSS.getSheetByName('HR_verified') || mSS.insertSheet('HR_verified');

  // crea header mínimo si la hoja está vacía
  if (hrSh.getLastRow() === 0) {
    hrSh.appendRow([
      'Solicitud_ID','Verificado','empresa','req_amt','Salario',
      'tiempo en la empresa', NOMBRE_RIESGO, NOMBRE_DESEMP,
      'Fecha inicio'
    ]);
    hrSh.getRange(1,1,1,hrSh.getLastColumn()).setFontWeight('bold');
  }

  // normalizados actuales
  let hrHdr = hrSh.getRange(1,1,1,hrSh.getLastColumn()).getValues()[0].map(norm);
  const idx = h => hrHdr.indexOf(h);

  // helper: asegura columna por nombre “bonito” y clave normalizada
  const ensureHRCol = (tituloBonito, claveNorm) => {
    let i = idx(claveNorm);
    if (i === -1) {
      i = hrHdr.length;
      hrSh.getRange(1, i+1).setValue(tituloBonito);
      hrHdr.push(claveNorm);
    }
    return i;
  };

  // asegura columnas necesarias
  const iId   = ensureHRCol('Solicitud_ID', 'solicitud_id');
  const iVer  = ensureHRCol('Verificado', 'verificado');
  const iRsk  = ensureHRCol(NOMBRE_RIESGO, nRiesgo);
  const iPerf = ensureHRCol(NOMBRE_DESEMP, nDesemp);

  // localiza la fila por Solicitud_ID
  const all = hrSh.getDataRange().getValues();
  const posHR = all.findIndex((r,ix)=> ix>0 && String(r[iId]).trim() === String(solicitudId).trim());
  if (posHR === -1) throw new Error('No hallé ' + solicitudId + ' en HR_verified');

  // escribe solo las celdas necesarias
  hrSh.getRange(posHR+1, iRsk+1).setValue(Number(riesgo));
  hrSh.getRange(posHR+1, iPerf+1).setValue(Number(desempeno));
  hrSh.getRange(posHR+1, iVer +1).setValue('VERIFIED');
  log('🔹 HR_verified actualizado (riesgo/desempeño/verified)');

  /* ---------- 3) Solicitudes (MAESTRO) ---------- */
  const solSh  = mSS.getSheetByName('Solicitudes');
  if (!solSh) throw new Error('No existe hoja "Solicitudes"');
  let solHdr = solSh.getRange(1,1,1,solSh.getLastColumn()).getValues()[0].map(norm);
  const is = h => solHdr.indexOf(h);

  // helper: asegura columna en Solicitudes
  const ensureSolCol = (tituloBonito, claveNorm) => {
    let i = is(claveNorm);
    if (i === -1) {
      i = solHdr.length;
      solSh.getRange(1, i+1).setValue(tituloBonito);
      solHdr.push(claveNorm);
    }
    return i;
  };

  const sId   = ensureSolCol('Solicitud_ID', 'solicitud_id');
  const sVer  = ensureSolCol('Status', 'status');
  const sRsk  = ensureSolCol(NOMBRE_RIESGO, nRiesgo);
  const sPerf = ensureSolCol(NOMBRE_DESEMP, nDesemp);

  const sVals = solSh.getDataRange().getValues();
  const posSol = sVals.findIndex((r,ix)=> ix>0 && String(r[sId]).trim() === String(solicitudId).trim());
  if (posSol === -1) throw new Error('No hallé ' + solicitudId + ' en Solicitudes');

  solSh.getRange(posSol+1, sRsk+1).setValue(Number(riesgo));
  solSh.getRange(posSol+1, sPerf+1).setValue(Number(desempeno));
  solSh.getRange(posSol+1, sVer +1).setValue('VERIFIED');
  Logger.log('🟡 Solicitudes actualizado (riesgo/desempeño/Status=VERIFIED)');

  /* ---------- 4) Dispara el motor ---------- */
  if (typeof evaluarSolicitudEnMaestro !== 'function')
    throw new Error('❌ Falta evaluarSolicitudEnMaestro en openailib.gs');

  log('⚙️  Lanzando motor…');
  evaluarSolicitudEnMaestro(solicitudId);
}

