/*****************************************************
 * Cambios de estado por Backoffice (hoja Desembolsos)
 *****************************************************/

/**
 * Esquema sugerido de "Desembolsos":
 *  A: Solicitud_ID
 *  B: Monto
 *  C: Banco/Txn
 *  D: Fecha_desembolso
 *  E: Marcar_ACTIVE (checkbox)
 */
function onEditDesembolsos(e){
  try{
    const sh = e && e.range && e.range.getSheet ? e.range.getSheet() : null;
    if (!sh || sh.getName().toLowerCase() !== 'desembolsos') return;

    const row = e.range.getRow();
    if (row < 2) return;

    const hdr = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(h=>String(h).toLowerCase().trim());
    const iId   = hdr.indexOf('solicitud_id');
    const iFec  = hdr.findIndex(h=>/fecha.*desembolso/.test(h));
    const iAct  = hdr.findIndex(h=>/marcar.*active/.test(h));

    const solicitudId = sh.getRange(row, iId+1).getValue();
    if (!solicitudId) return;

    // Si hay fecha de desembolso, pasa a DISBURSED
    const fecha = iFec>-1 ? sh.getRange(row, iFec+1).getValue() : '';
    if (fecha){
      setLoanStatus_(solicitudId, 'DISBURSED');
      Logger.log(`💸 ${solicitudId} → DISBURSED`);
    }

    // Si checkbox marcar ACTIVE = TRUE, pasa a ACTIVE
    const marcarActive = (iAct>-1) ? Boolean(sh.getRange(row, iAct+1).getValue()) : false;
    if (marcarActive){
      setLoanStatus_(solicitudId, 'ACTIVE');
      Logger.log(`🟢 ${solicitudId} → ACTIVE`);
    }
  }catch(err){
    Logger.log('onEditDesembolsos: '+err);
  }
}
