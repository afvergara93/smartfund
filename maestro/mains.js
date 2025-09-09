/* =========  PORTAL RH – Century Security  ========= */

/* ---------- Utils ---------- */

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

/* ========= IMPORT → Edicion ========= */
function syncFromMaster() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) { Logger.log('⏳ Otro sync en curso'); return; }

  try {
    const pSS      = SpreadsheetApp.getActive();
    const shImport = pSS.getSheetByName('IMPORT');
    const shEd     = pSS.getSheetByName('Edicion');
    if (!shImport || !shEd) throw new Error('Faltan hojas IMPORT o Edicion');

    const impVals  = shImport.getDataRange().getValues();
    if (impVals.length < 2) { Logger.log('IMPORT vacío; nada que sincronizar.'); return; }

    const impHead   = impVals[0].map(_normHeader_);
    const iImpId    = _findColIdx_(impHead, /^solicitud_id$/);
    const iImpReq   = _findColIdx_(impHead, /^req_amt$/);
    const iImpSal   = _findColIdx_(impHead, /^salario$/);
    const iImpTiempo= _findColIdx_(impHead, /tiempo_en_la_empresa/);
    const iImpFecha = _findColIdx_(impHead, /fecha.*inicio/);
    const iImpTag   = _findColIdx_(impHead, /^r_tag$/);   // nuevo
    const iImpTipo  = _findColIdx_(impHead, /^(tipo|tipo_solicitud)$/); // << añade soporte tipo

    if ([iImpId,iImpReq,iImpSal,iImpTiempo,iImpFecha].some(i => i < 0)) {
      throw new Error('IMPORT sin columnas obligatorias');
    }

    const edVals   = shEd.getDataRange().getValues();
    const edHead   = edVals[0].map(_normHeader_);
    const iEdId    = _findColIdx_(edHead, /^solicitud_id$/);
    const iEdVerif = _findColIdx_(edHead, /^verificado$/);
    const iEdReq   = _findColIdx_(edHead, /^req_amt$/);
    const iEdSal   = _findColIdx_(edHead, /^salario$/);
    const iEdTiempo= _findColIdx_(edHead, /tiempo_en_la_empresa/);
    const iEdRiesgo= _findColIdx_(edHead, /riesgo.*1.*10/);
    const iEdDesem = _findColIdx_(edHead, /desempe[nñ]o.*1.*5/);
    const iEdFecha = _findColIdx_(edHead, /fecha.*inicio/);
    const iEdTipo  = _findColIdx_(edHead, /^(tipo|tipo_solicitud)$/);   // << para setear 'nuevo/retanqueo'
    let   iEdTag   = _findColIdx_(edHead, /^r_tag$/);                   // puede que no exista aún

    // si no existe R_tag en Edicion, créalo al final una vez
    if (iEdTag < 0) {
      shEd.insertColumnAfter(edHead.length);                 // agrega la col al final
      shEd.getRange(1, edHead.length + 1).setValue('R_tag'); // header visible
      iEdTag = edHead.length;                                // 0-based (nuevo índice)
      edHead.push('r_tag');                                  // normalizado
    }

    // Conjunto de claves existentes en Edicion: "Solicitud_ID|R_tag"
    const existentes = new Set(
      edVals.slice(1).map(r => {
        const id  = String(r[iEdId]||'').trim();
        const tag = iEdTag>-1 ? String(r[iEdTag]||'').trim() : '';
        return id ? (id + '|' + tag) : '';
      }).filter(Boolean)
    );

    const yaVistos   = new Set();
    const nuevosRows = [];

    for (let r = 1; r < impVals.length; r++) {
      const row = impVals[r];
      const id  = String(row[iImpId] || '').trim();
      if (!id) continue;
      const tag = iImpTag>-1 ? String(row[iImpTag]||'').trim() : '';

      const key = id + '|' + tag;
      if (yaVistos.has(key)) continue;
      yaVistos.add(key);

      if (existentes.has(key)) continue;   // ya existe ese ciclo

      const req   = (iImpReq   > -1) ? row[iImpReq]    : '';
      const sal   = (iImpSal   > -1) ? row[iImpSal]    : '';
      const tEmp  = (iImpTiempo> -1) ? row[iImpTiempo] : '';
      const fIni  = (iImpFecha > -1) ? row[iImpFecha]  : '';

      const nuevo = new Array(edHead.length).fill('');
      if (iEdId    > -1) nuevo[iEdId]     = id;
      if (iEdVerif > -1) nuevo[iEdVerif]  = 'PENDING';
      if (iEdReq   > -1) nuevo[iEdReq]    = req;
      if (iEdSal   > -1) nuevo[iEdSal]    = sal;
      if (iEdTiempo> -1) nuevo[iEdTiempo] = tEmp;
      if (iEdFecha > -1) nuevo[iEdFecha]  = fIni;

      // === Patch: tipo y R_tag coherentes con la lógica del motor ===
      if (iEdTag  > -1) nuevo[iEdTag] = tag;
      if (iEdTipo > -1) {
        const tipoImp = (iImpTipo > -1 && row[iImpTipo])
          ? String(row[iImpTipo]).toLowerCase().trim()
          : '';
        nuevo[iEdTipo] = tag ? 'retanqueo' : (tipoImp || 'nuevo');
      }

      nuevosRows.push(nuevo);     // << te faltaba esto
      existentes.add(key);        // << y esto también
    } // <-- cierre del for

    if (!nuevosRows.length) { Logger.log('✅ syncFromMaster ► nada nuevo.'); return; }
    shEd.getRange(shEd.getLastRow()+1, 1, nuevosRows.length, edHead.length).setValues(nuevosRows);
    Logger.log(`✅ syncFromMaster ► filas nuevas en Edicion: ${nuevosRows.length}`);

    // (Opcional) Anti-duplicado: si hay filas con y sin R_tag para el mismo ID, borra la que no tiene tag
    const nrows = Math.max(0, shEd.getLastRow()-1);
    if (nrows > 1) {
      const V2 = shEd.getRange(2,1,nrows,shEd.getLastColumn()).getDisplayValues();
      const map = {};
      for (let i=0;i<V2.length;i++){
        const id2  = String(V2[i][iEdId]||'').trim();
        const tag2 = String(V2[i][iEdTag]||'').trim();
        if (!id2) continue;
        if (!map[id2]) map[id2] = [];
        map[id2].push({r:i, tag:tag2});
      }
      const toDelete = [];
      Object.keys(map).forEach(idk=>{
        const arr = map[idk];
        if (arr.length<2) return;
        const withTag = arr.find(x=>!!x.tag);
        const without = arr.find(x=>!x.tag);
        if (withTag && without) toDelete.push(without.r+2);
      });
      toDelete.sort((a,b)=>b-a).forEach(rn => { shEd.deleteRow(rn); });
    }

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
    restoreIMPORTfromHR_();      // ← snapshot de Maestro.HR_verified → IMPORT
    syncFromMaster();            // ← añade a Edicion solo lo nuevo (ID + R_tag)
    Logger.log('✅ menuManualSync ► listo.');
  } catch (e) {
    Logger.log('❌ menuManualSync error: ' + e);
    throw e;
  }
}
/** ================= Lógica principal (helpers locales) ================= **/
function updateMasterFromPortal(e) {
  try {
    // ====== Helpers locales ======
    const U = (() => {
      const toStr      = v => String(v == null ? '' : v);
      const normStr    = v => toStr(v).trim();
      const stripAcc   = s => toStr(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '');
      const normHeader = s => stripAcc(toStr(s)).toLowerCase().trim().replace(/\s+/g, '_');
      const okNum      = (v, min, max) => {
        const n = Number(v);
        return Number.isFinite(n) && n >= min && n <= max;
      };
      const normYes    = v => {
        const t = normStr(v).toUpperCase();
        return (t === 'VERIFIED'  || t === 'VERIFICADO' || t === 'YES' || t === 'SI' || t === 'APPROVED' || t === '1') ? 'VERIFIED'
             : (t === 'REJECTED'  || t === 'RECHAZADO'  || t === 'NO') ? 'REJECTED'
             : (t || 'PENDING');
      };
      const findCol    = (headersNorm, candidates) => {
        for (let i = 0; i < headersNorm.length; i++) {
          const h = headersNorm[i];
          for (const c of candidates) {
            if (c instanceof RegExp) {
              if (c.test(h)) return i;
            } else {
              if (h === normHeader(c)) return i;
            }
          }
        }
        return -1;
      };
      return { toStr, normStr, normHeader, okNum, normYes, findCol };
    })();

    // Determina si debe escribirse req_amt_add
    const _shouldWriteReqAmtAdd_ = (tipoFinal, adicional) => {
      const t   = String(tipoFinal || '').toLowerCase().trim();
      const add = Number(adicional || 0);
      return (t === 'retanqueo' || t === 'refinanciamiento') && add > 0;
    };

    // 1) Validación de hoja/fila en Portal
    const hoja = e && e.range ? e.range.getSheet() : null;
    if (!hoja || U.normHeader(hoja.getName()) !== 'edicion') return;
    const row = e.range.getRow();
    if (row < 2) return;

    // 2) Encabezados de Edicion e índices
    const headers = hoja.getRange(1,1,1,hoja.getLastColumn()).getDisplayValues()[0];
    const HN      = headers.map(U.normHeader);
    const idx     = {
      solicitud_id : U.findCol(HN, ['solicitud_id','solicitud id']),
      verificado   : U.findCol(HN, ['verificado','verified']),
      riesgo       : U.findCol(HN, [/riesgo.*1.*10/i]),
      desempeno    : U.findCol(HN, [/desempe[nñ]o.*1.*5/i]),
      rtag         : U.findCol(HN, ['r_tag','rtag','r tag']),
      tipo         : U.findCol(HN, ['tipo','tipo_solicitud']),
      req_amt      : U.findCol(HN, ['req_amt','adicional','monto_adicional','additional'])
    };
    const getCell = i => (i > -1 ? hoja.getRange(row, i + 1).getValue() : '');

    const solicitudId = U.normStr(getCell(idx.solicitud_id));
    if (!solicitudId) return;

    const verifRaw      = getCell(idx.verificado);
    const riesgo        = getCell(idx.riesgo);
    const desempeno     = getCell(idx.desempeno);
    const rtagRaw       = U.normStr(getCell(idx.rtag));
    const tipoRaw       = U.normStr(getCell(idx.tipo)).toLowerCase();
    const adicionalEdit = getCell(idx.req_amt);

    // 3) Normaliza verificado y R_tag
    const verif = U.normYes(verifRaw);
    if (idx.verificado > -1 && verif !== verifRaw) {
      hoja.getRange(row, idx.verificado + 1).setValue(verif);
    }
    const rtag = /^R\d+$/i.test(rtagRaw) ? rtagRaw.toUpperCase() : '';
    const isRetanqueoByTipo = (tipoRaw === 'retanqueo' || tipoRaw === 'refinanciamiento');
    const tipoFinal         = (rtag || isRetanqueoByTipo) ? 'retanqueo' : 'nuevo';

    // 4) Gating fuerte: sólo sincronizar si verificado=VERIFIED y riesgo/desempeño están en rango
    if (!(verif === 'VERIFIED' && U.okNum(riesgo,1,10) && U.okNum(desempeno,1,5))) {
      Logger.log(`⏹ Edición incompleta → verif=${verif} | riesgo=${riesgo} | desempeño=${desempeno} — no sincronizo`);
      return;
    }

    // 5) Abre Maestro y asegura encabezados de HR_verified
    const ssM  = SpreadsheetApp.openById(MASTER_ID);
    const shHR = ssM.getSheetByName('HR_verified');
    if (!shHR) throw new Error('No existe HR_verified en Maestro');

    const headHR = shHR.getRange(1,1,1,Math.max(1, shHR.getLastColumn())).getDisplayValues()[0];
    const HN_HR  = headHR.map(U.normHeader);
    const ensureCol = (name) => {
      const nName = U.normHeader(name);
      let j = HN_HR.indexOf(nName);
      if (j === -1) {
        j = HN_HR.length;
        shHR.getRange(1, j+1).setValue(name);
        headHR.push(name);
        HN_HR.push(nName);
      }
      return j;
    };
    const col = {
      solicitud_id: ensureCol('solicitud_id'),
      verificado  : ensureCol('verificado'),
      riesgo      : ensureCol('Riesgo salida (1-10)'),
      desempeno   : ensureCol('Desempeño (1-5)'),
      tipo        : ensureCol('tipo_solicitud'),
      rtag        : ensureCol('R_tag'),
      updated_at  : ensureCol('updated_at'),
      req_add     : ensureCol('req_amt_add')
    };

    // 6) (NUEVO) Si es retanqueo, asegura R_tag ANTES de leer las filas de HR_verified
    if (tipoFinal === 'retanqueo') {
      try {
        if (typeof ensureRtagForRetanqueoInHR_ === 'function') {
          ensureRtagForRetanqueoInHR_(ssM, solicitudId);
        }
      } catch (errEns) {
        Logger.log('⚠️ ensureRtagForRetanqueoInHR_ error: ' + (errEns && errEns.message || errEns));
      }
    }

    // 7) Ahora lee las filas de HR_verified (ya con R_tag sembrado si aplicaba)
    const nrows = Math.max(0, shHR.getLastRow() - 1);
    const VHR   = nrows ? shHR.getRange(2,1,nrows,shHR.getLastColumn()).getDisplayValues() : [];

    // 8) Búsqueda con fallback
    let pos = -1;
    if (tipoFinal === 'retanqueo') {
      // 1) coincidencia exacta (ID + R_tag)
      pos = VHR.findIndex(r =>
        U.normStr(r[col.solicitud_id]) === solicitudId &&
        U.normStr(r[col.rtag]).toUpperCase() === rtag
      );
      // 2) fila con ID y R_tag vacío
      if (pos < 0) {
        pos = VHR.findIndex(r =>
          U.normStr(r[col.solicitud_id]) === solicitudId &&
          U.normStr(r[col.rtag]) === ''
        );
      }
      // 3) última fila con ese ID
      if (pos < 0) {
        for (let i = VHR.length - 1; i >= 0; i--) {
          if (U.normStr(VHR[i][col.solicitud_id]) === solicitudId) { pos = i; break; }
        }
      }
    } else {
      // “nuevo”: busca fila con ID y R_tag vacío
      pos = VHR.findIndex(r =>
        U.normStr(r[col.solicitud_id]) === solicitudId &&
        U.normStr(r[col.rtag]) === ''
      );
      // fallback: última fila con ese ID
      if (pos < 0) {
        for (let i = VHR.length - 1; i >= 0; i--) {
          if (U.normStr(VHR[i][col.solicitud_id]) === solicitudId) { pos = i; break; }
        }
      }
    }
    if (pos < 0) {
      Logger.log('🟡 No hallé en HR_verified: ' + solicitudId);
      return;
    }
    const rowA = pos + 2; // fila real en HR_verified

    // 9) Escribe actualización en HR_verified
    shHR.getRange(rowA, col.verificado+1).setValue('VERIFIED');
    shHR.getRange(rowA, col.riesgo+1)    .setValue(Number(riesgo));
    shHR.getRange(rowA, col.desempeno+1) .setValue(Number(desempeno));
    shHR.getRange(rowA, col.tipo+1)      .setValue(tipoFinal);
    if (tipoFinal === 'retanqueo') {
      shHR.getRange(rowA, col.rtag+1).setValue(rtag);
    } else {
      shHR.getRange(rowA, col.rtag+1).setValue('');
    }
    shHR.getRange(rowA, col.updated_at+1).setValue(new Date());
    if (_shouldWriteReqAmtAdd_(tipoFinal, adicionalEdit)) {
      shHR.getRange(rowA, col.req_add+1).setValue(Number(adicionalEdit));
    }

    Logger.log(`✅ HR_verified actualizado@${rowA} → ${solicitudId} (VERIFIED, Riesgo=${riesgo}, Desempeño=${desempeno}, Tipo=${tipoFinal}, R_tag=${rtag || '∅'})`);

    // 10) ACTUALIZA la hoja 'Solicitudes' con tipo_solicitud y R_tag (seleccionando la fila correcta)
    try {
      const shSol = ssM.getSheetByName('Solicitudes');
      if (shSol) {
        const dataSol = shSol.getDataRange().getDisplayValues();
        if (dataSol && dataSol.length > 0) {
          const headSol = dataSol[0].map(h => U.normHeader(h));
          let iIdSol   = headSol.indexOf('solicitud_id');
          if (iIdSol < 0) iIdSol = headSol.indexOf('id');
          let iTipoSol = headSol.indexOf('tipo_solicitud');
          if (iTipoSol < 0) iTipoSol = headSol.indexOf('tipo');
          let iRtagSol = headSol.indexOf('r_tag');

          // Asegura columnas tipo_solicitud y r_tag si faltan
          if (iTipoSol < 0) {
            iTipoSol = headSol.length;
            shSol.getRange(1, iTipoSol+1).setValue('tipo_solicitud');
            headSol.push('tipo_solicitud');
          }
          if (iRtagSol < 0) {
            iRtagSol = headSol.length;
            shSol.getRange(1, iRtagSol+1).setValue('R_tag');
            headSol.push('r_tag');
          }

          if (iIdSol > -1) {
            let targetRow = -1;
            const idCanon = U.normStr(solicitudId).toUpperCase();

            // Recorre desde abajo para encontrar la fila más reciente de este ID
            for (let r = dataSol.length - 1; r >= 1; r--) {
              const idVal  = U.normStr(dataSol[r][iIdSol]).toUpperCase();
              if (idVal !== idCanon) continue;

              const tipoVal = iTipoSol > -1 ? U.normStr(dataSol[r][iTipoSol]).toLowerCase() : '';
              const tagVal  = iRtagSol > -1 ? U.normStr(dataSol[r][iRtagSol]).toUpperCase() : '';

              if (tipoFinal === 'retanqueo') {
                // Para retanqueo, prioriza fila cuyo tipo sea retanqueo o cuyo r_tag coincida
                if (tipoVal === 'retanqueo' || (rtag && tagVal === rtag.toUpperCase())) {
                  targetRow = r; break;
                }
                if (targetRow < 0) targetRow = r; // fallback a la más reciente del ID
              } else {
                // Para “nuevo”, busca fila sin r_tag
                if (!tagVal) { targetRow = r; break; }
                if (targetRow < 0) targetRow = r;
              }
            }

            if (targetRow >= 1) {
              shSol.getRange(targetRow+1, iTipoSol+1).setValue(tipoFinal);
              shSol.getRange(targetRow+1, iRtagSol+1).setValue(tipoFinal === 'retanqueo' ? rtag : '');
            } else {
              Logger.log('🟡 No hallé fila en Solicitudes para actualizar: ' + solicitudId);
            }
          }
        }
      }
    } catch (errUp) {
      Logger.log('⚠️ Error actualizando Solicitudes: ' + (errUp && errUp.message || errUp));
    }

    // 11) Sincroniza Solicitudes.status=VERIFIED
    (function ensureSolicitudStatusHard_(ss, solicitudId, status) {
      const sh = ss.getSheetByName('Solicitudes');
      if (!sh || sh.getLastRow() < 2) return;
      const vals = sh.getDataRange().getDisplayValues();
      const hdr  = vals[0].map(h => String(h).toLowerCase().trim());
      const iId  = hdr.indexOf('solicitud_id');
      let   iSt  = hdr.indexOf('status');
      if (iId < 0) return;
      if (iSt < 0) {
        iSt = hdr.length;
        sh.getRange(1, iSt+1).setValue('Status');
      }
      for (let r = 1; r < vals.length; r++) {
        if (String(vals[r][iId]).trim() === String(solicitudId).trim()) {
          sh.getRange(r+1, iSt+1).setValue(String(status).toUpperCase());
          break;
        }
      }
    })(ssM, solicitudId, 'VERIFIED');

    // 12) Motor deshabilitado aquí; autoSyncPortalRH procesará todas las solicitudes.
// (No-op)
  } catch (err) {
    Logger.log('❌ Error en updateMasterFromPortal: ' + (err && err.message ? err.message : err));
  }
}

/** Inserta/actualiza una fila en PORTAL_TRIGGER (PORTAL) para pruebas */
function _queueEmailTest_(solicitudId) {
  const pSS = SpreadsheetApp.getActive(); // PORTAL
  let sh = pSS.getSheetByName('PORTAL_TRIGGER');
  if (!sh) {
    sh = pSS.insertSheet('PORTAL_TRIGGER');
    sh.getRange(1,1,1,4).setValues([['Solicitud_ID','status','empresa','fecha']]);
  }

  const data = sh.getDataRange().getValues();
  const hdr  = data[0].map(s=>String(s).toLowerCase().trim());
  const cId  = hdr.indexOf('solicitud_id');
  const cSt  = hdr.indexOf('status');
  const cEmp = hdr.indexOf('empresa');
  const cFec = hdr.indexOf('fecha');

  let pos = -1;
  for (let i=1;i<data.length;i++){
    if (String(data[i][cId]).trim()===String(solicitudId).trim()){ pos=i; break; }
  }
  const row = [solicitudId, 'PENDING_EMAIL', EMPRESA, new Date()];
  if (pos === -1) sh.appendRow(row);
  else sh.getRange(pos+1,1,1,row.length).setValues([row]);

  Logger.log(`📌 PORTAL_TRIGGER (PORTAL) ← PENDING_EMAIL para ${solicitudId}`);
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

/* ========= ⑤ Pequeños tests/diagnóstico ========= */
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

  const rowImp = impVals.find((r,ix)=>ix>0 && String(r[iImp.id]).trim() === id);
  if (!rowImp) { Logger.log('❌ No encuentro el ID en IMPORT'); return; }

  const tagImp = iImp.tag > -1 ? String(rowImp[iImp.tag]||'').trim() : '';
  Logger.log('🔖 R_tag en IMPORT: ' + (tagImp || '(vacío)'));

  const matchesEd = edVals
    .map((r,ix)=>({r,ix}))
    .filter(o => o.ix>0 && String(o.r[iEd.id]).trim() === id);

  const tagsEd = matchesEd.map(o => iEd.tag>-1 ? String(o.r[iEd.tag]||'').trim() : '');
  Logger.log('🔎 Tags existentes en Edicion para ese ID: ' + JSON.stringify(tagsEd));

  const existsSamePair = matchesEd.some(o => {
    const t = iEd.tag>-1 ? String(o.r[iEd.tag]||'').trim() : '';
    return t === tagImp;
  });

  if (existsSamePair){
    Logger.log('🟡 Ya existe en Edicion el par (ID, R_tag) → ('+id+', '+(tagImp||'∅')+')');
    return;
  }

  if ([iImp.id,iImp.req,iImp.sal,iImp.tiempo,iImp.fecha].some(i=>i<0)) {
    Logger.log('❌ IMPORT sin columnas obligatorias');
    return;
  }
  if ([iEd.id,iEd.ver,iEd.req,iEd.sal,iEd.tiempo,iEd.riesgo,iEd.perf,iEd.fecha].some(i=>i<0)) {
    Logger.log('❌ Edicion sin columnas obligatorias');
    return;
  }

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
function run_debugWhyNotInEdicionV2(){
  debugWhyNotInEdicionV2_('ANDRES_FELIPE_DIAZ_0987');
}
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

    const headersP = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(_normHeader_);
    const cSolicitud  = headersP.indexOf('solicitud_id');
    const cVerificado = headersP.indexOf('verificado');
    const cRiesgo     = _findColIdx_(headersP, /riesgo.*1.*10/);
    const cDesemp     = _findColIdx_(headersP, /desempe[nñ]o.*1.*5/);
    const cTipo       = headersP.indexOf('tipo');   // opcional
    const cRtag       = headersP.indexOf('r_tag');  // opcional
    const cReqAmt     = headersP.indexOf('req_amt'); // adicional digitado

    if ([cSolicitud,cVerificado,cRiesgo,cDesemp].some(i => i < 0)) {
      throw new Error('Faltan columnas obligatorias en "Edicion".');
    }

    const solicitudId   = String(sh.getRange(row, cSolicitud+1).getValue()).trim();
    const verificadoRaw = String(sh.getRange(row, cVerificado+1).getValue() || '').trim();
    const verificado    = normVerificado_(verificadoRaw);
    if (verificado !== verificadoRaw) sh.getRange(row, cVerificado+1).setValue(verificado);
    const riesgo        = sh.getRange(row, cRiesgo+1).getValue();
    const desempeno     = sh.getRange(row, cDesemp+1).getValue();
    const tipoPortal    = cTipo>-1 ? String(sh.getRange(row, cTipo+1).getValue()||'').toLowerCase().trim() : '';
    const rtag          = cRtag>-1 ? String(sh.getRange(row, cRtag+1).getValue()||'').trim() : '';
    const adicionalEdit = cReqAmt>-1 ? sh.getRange(row, cReqAmt+1).getValue() : '';
    const esRetanqueo   = !!rtag || /retanqueo/.test(tipoPortal);

    if (!solicitudId) throw new Error('La fila no tiene Solicitud_ID.');

    const res = _forcePushRowToMaster_(solicitudId, verificado, riesgo, desempeno, esRetanqueo, adicionalEdit);

    const completos = (verificado === 'VERIFIED') && riesgo !== '' && riesgo != null && desempeno !== '' && desempeno != null;
    if (completos) {
      try { evaluarSolicitudEnMaestro(solicitudId); } catch (_) {}
    }

    ui.alert(
      'Forzado OK',
      `Se actualizó HR_verified (fila ${res.row}) para ${solicitudId}.\n` +
      `Verificado=${verificado} | Riesgo=${riesgo} | Desempeño=${desempeno}` +
      (esRetanqueo ? ` | Tipo=retanqueo | req_amt_add=${adicionalEdit}` : ''),
      ui.ButtonSet.OK
    );
  } catch (err) {
    SpreadsheetApp.getUi().alert('Error', String(err && err.message || err), SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/** Helper: escribe en Maestro.HR_verified la última coincidencia del ID
 *  - Marca retanqueo si aplica
 *  - ✅ Escribe req_amt_add si es retanqueo y viene adicionalEdit
 */
function _forcePushRowToMaster_(solicitudId, verificado, riesgo, desempeno, esRetanqueo, adicionalEdit) {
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

    // ✅ req_amt_add solo para retanqueo
    if (esRetanqueo && adicionalEdit !== '' && adicionalEdit != null) {
      let iReqAdd = headHR.indexOf('req_amt_add');
      if (iReqAdd === -1) {
        iReqAdd = headHR.length;
        shHR.getRange(1, iReqAdd+1).setValue('req_amt_add');
      }
      shHR.getRange(posHR+1, iReqAdd+1).setValue(adicionalEdit);
    }

    // sincroniza Solicitudes.status si quedó VERIFICADO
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

    Logger.log(`✅ ForcePush ► HR_verified@${posHR+1} actualizado para ${solicitudId}`);
    return { row: posHR+1 };
  } finally {
    lock.releaseLock();
  }
}

