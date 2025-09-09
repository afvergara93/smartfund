/***********************************************
 * Reconciliador: ACTIVE → DONE cuando saldo=0
 ***********************************************/
function reconciliarLoansDone(){
  try{
    const ss = SpreadsheetApp.openById(MASTER_ID);
    const sh = ss.getSheetByName('Loans');
    if (!sh || sh.getLastRow() < 2) return;

    const vals = sh.getDataRange().getValues();
    const hdr  = vals[0].map(s=>String(s).toLowerCase().trim());
    const iId  = hdr.indexOf('solicitud_id');
    const iSta = hdr.indexOf('status');

    const afectados = [];
    for (let r=1; r<vals.length; r++){
      const status = String(vals[r][iSta]||'').toUpperCase();
      if (status !== 'ACTIVE') continue;
      const solicitudId = vals[r][iId];
      const saldo = (typeof getSaldoPendiente === 'function') ? Number(getSaldoPendiente(solicitudId)||0) : 0;
      if (saldo <= 0){
        sh.getRange(r+1, iSta+1).setValue('DONE');
        afectados.push(solicitudId);
        // (Opcional) correo corto al cliente
        try{
          const { email } = getEmailBySolicitud_(solicitudId);
          if (email){
            GmailApp.sendEmail(email, '🎉 Préstamo finalizado', 'Tu préstamo ha sido cerrado. ¡Gracias!', { name:'ResuYa' });
          }
        }catch(e){/*noop*/}
      }
    }
    if (afectados.length){
      Logger.log('✅ DONE: '+afectados.join(', '));
    }else{
      Logger.log('ℹ️ reconciliarLoansDone: sin cambios');
    }
  }catch(err){
    Logger.log('❌ reconciliarLoansDone: '+err);
  }
}
