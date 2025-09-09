/** === HELPERS PARA TESTS ================================== */

// Obtiene params esperados para un monto:
// - Si existe loadParamsForAmount_ (tu matriz), la usa.
// - Si no, cae a TASA_BASE y CUOTAS_NUM de Parámetros.
function _expectParamsForAmount_(amount){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const P  = (typeof _loadParamsDict_==='function') ? _loadParamsDict_(ss)
          : (typeof loadParams_==='function' ? loadParams_() : {});
  if (typeof loadParamsForAmount_ === 'function') {
    try { return loadParamsForAmount_(amount) || {}; } catch(e) { Logger.log('ℹ️ loadParamsForAmount_ falló: '+e); }
  }
  return {
    TASA_BASE: Number(P.TASA_BASE)||0,
    CUOTAS_NUM: Number(P.CUOTAS_NUM)||12
  };
}

// Encuentra filas de calendario para un loanId sin asumir nombre de hoja/columna
function _calendarRowsForLoan_(ss, loanId){
  const names = ['Calendario_Cuotas','Calendar Cuotas','Calendario','Calendar','CALENDAR_CUOTAS'];
  let sh=null, picked='';
  for (const n of names){ sh = ss.getSheetByName(n); if (sh){ picked=n; break; } }
  if (!sh || sh.getLastRow()<2) return {name: picked||'(no encontrada)', count: 0};

  const V = sh.getDataRange().getDisplayValues();
  const H = V[0].map(x=>String(x||'').toLowerCase().trim());
  const iLoan = (()=>{
    const alts = ['loan_id','loan id','id_loan','prestamo_id'];
    for (const k of alts){ const j = H.indexOf(k); if (j>-1) return j; }
    return 0; // por compat: si no está, asumimos col A (como antes)
  })();

  let cnt = 0;
  for (let r=1; r<V.length; r++){
    if (String(V[r][iLoan]).trim() === String(loanId).trim()) cnt++;
  }
  return {name: picked, count: cnt};
}

/** === TEST RETANQUEO E2E (ROBUSTO) ======================== *
 * Ejecuta: testRetanqueoEndToEnd('ANDRES_FELIPE_KAKA_1234', 100);
 * Si pasas '' o undefined, intenta resolver el ID desde HR_verified.
 */
function testRetanqueoEndToEnd(solicitudIdRaw, montoSolicitado) {
  const ss = SpreadsheetApp.openById(MASTER_ID);

  // 0) Resolver ID y validar precondición de saldo pendiente
  const solicitudId   = _resolveSolicitudId_(solicitudIdRaw);
  Logger.log('🧪 E2E ► input="%s" → resolved="%s"', solicitudIdRaw, solicitudId);
  if (!solicitudId) { Logger.log('⛔ No pude resolver Solicitud_ID. Selecciona una fila en HR_verified o pásalo por parámetro.'); return; }

  const saldoPendiente = getSaldoPendiente(solicitudId);
  Logger.log('🔎 Precondición ► Solicitud_ID=%s | saldoPendiente=%s', solicitudId, saldoPendiente);
  if (saldoPendiente <= 0) {
    Logger.log('⚠️ Esta prueba requiere saldo pendiente > 0 en Loans/Calendario.');
    return;
  }

  const P = (typeof _loadParamsDict_==='function') ? _loadParamsDict_(ss)
        : (typeof loadParams_==='function' ? loadParams_() : {});
  const cupoMax = Number(P.CUPO_MAXIMO)||500;

  // 1) Simular retanqueo: crear nuevo ledger con monto adicional solicitado
  const { loanId, quota } = createLoanLedger(solicitudId, Number(montoSolicitado), { email: '' });
  if (!loanId) { Logger.log('⛔ No se creó nuevo préstamo (monto final 0, cupo lleno o bloqueo del motor).'); return; }
  Logger.log('✅ Nuevo loanId: %s | cuota aprox: %s', loanId, (quota && quota.toFixed ? quota.toFixed(2) : quota));

  // 2) Leer la fila recién escrita en Loans y validar campos
  const shL = ss.getSheetByName('Loans');
  if (!shL) { Logger.log('❌ Hoja Loans no encontrada'); return; }
  const data = shL.getDataRange().getValues();
  const H    = data[0].map(x => String(x||'').toLowerCase().trim());
  const idx  = (name) => H.indexOf(name);

  const iLoan = idx('loan_id');
  let row = null;
  for (let r = data.length-1; r>=1; r--){ // bottom-up: último insertado primero
    if (String(data[r][iLoan]).trim() === String(loanId).trim()) { row = data[r]; break; }
  }
  if (!row) { Logger.log('❌ No encontré la fila en Loans para loanId=%s', loanId); return; }

  const iPrincipal = (()=>{
    const cands = ['principal','monto','prestamo','préstamo'];
    for (const k of cands){ const j = idx(k); if (j>-1) return j; }
    return -1;
  })();
  const iRate      = idx('rate');
  const iN         = idx('n');
  const iRetanqueo = idx('retanqueo');

  const principal     = Number(row[iPrincipal]||0);
  const tasa          = Number(row[iRate]||0);
  const cuotas        = Number(row[iN]||0);
  const retanqueoVal  = iRetanqueo>-1 ? String(row[iRetanqueo]||'').trim().toUpperCase() : '';

  Logger.log('🧾 Loans ► principal=%s | rate=%s | n=%s | retanqueo=%s',
             principal, tasa, cuotas, retanqueoVal || '(sin-columna)');

  // 3) Validación de tope (P.CUPO_MAXIMO o 500)
  if (principal > cupoMax + 1e-6) {
    Logger.log('❌ FALLO: principal supera cupo (%s)', cupoMax);
  } else {
    Logger.log('✅ Tope %s respetado', cupoMax);
  }

  // 4) Validación de matriz de decisión (esperado vs actual)
  const esperado = _expectParamsForAmount_(principal);
  const tasaOk   = Math.abs(Number(esperado.TASA_BASE||0) - tasa) < 1e-9;
  const cuotasOk = Number(esperado.CUOTAS_NUM||0) === cuotas;

  Logger.log('🧮 Matriz ► esperado: tasa=%s cuotas=%s | actual: tasa=%s cuotas=%s',
             esperado.TASA_BASE, esperado.CUOTAS_NUM, tasa, cuotas);
  Logger.log(tasaOk && cuotasOk ? '✅ Parámetros aplicados correctamente'
                                : '🟠 Parámetros NO coinciden (revisa matriz o createLoanLedger)');

  // 5) Verificar calendario para ese loanId
  const cal = _calendarRowsForLoan_(ss, loanId);
  if (cal.count > 0){
    Logger.log('✅ Calendario creado (%s) con %s filas', cal.name, cal.count);
  } else {
    Logger.log('❌ No hay calendario para el loanId');
  }

  // 6) Resultado final
  const retanqueoOk = (retanqueoVal==='SI' || retanqueoVal==='YES' || retanqueoVal==='1');
  const todoOk = retanqueoOk && principal <= cupoMax && tasaOk && cuotasOk && cal.count > 0;

  Logger.log(todoOk ? '🎉 RETANQUEO OK (E2E)' : '🟠 Revisar detalles arriba');
}

/** Semilla + retanqueo (útil si no tienes saldo previo) */
function seedYRetanqueo(solicitudIdRaw, montoInicial, montoTopUp) {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const solicitudId = _resolveSolicitudId_(solicitudIdRaw) || solicitudIdRaw;
  if (!solicitudId) { Logger.log('⛔ Falta Solicitud_ID'); return; }

  Logger.log('🌱 Semilla (nuevo) ► %s por %s', solicitudId, montoInicial);
  let r1 = createLoanLedger(solicitudId, Number(montoInicial), { email: '' });
  if (!r1.loanId) { Logger.log('⛔ No se pudo crear el préstamo inicial'); return; }

  Logger.log('🔄 Retanqueo ► %s por %s', solicitudId, montoTopUp);
  let r2 = createLoanLedger(solicitudId, Number(montoTopUp), { email: '' });
  if (!r2.loanId) { Logger.log('⛔ No se pudo crear el retanqueo'); return; }

  // Verifica calendario del retanqueo
  const cal = _calendarRowsForLoan_(ss, r2.loanId);
  Logger.log(cal.count ? `✅ Calendario retanqueo ${r2.loanId} con ${cal.count} filas` : '🟠 Sin calendario para retanqueo');

  Logger.log('✅ Listo: loan inicial=%s | loan retanqueo=%s', r1.loanId, r2.loanId);
}

/** Runner cómodo: toma la fila seleccionada en HR_verified */
function run_testRetanqueoEndToEnd_debug(){
  const id = _resolveSolicitudId_('');
  if (!id) { Logger.log('Selecciona una fila en HR_verified o pasa un ID a testRetanqueoEndToEnd'); return; }
  testRetanqueoEndToEnd(id, 100); // cambia el monto si quieres
}





