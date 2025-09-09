/** ================== HR_verified: GUARDIA DE ESQUEMA ================== */
/** 1) Elimina columnas Processed_* si aparecen y
 *  2) Si tipo_solicitud ≠ 'retanqueo' → fuerza R_tag vacío y tipo='nuevo'
 */
function enforceHRSchema_() {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('HR_verified');
  if (!sh || sh.getLastRow() < 1) return;

  // -- a) eliminar Processed_* (si se colaron)
  const H = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  const kill = [];
  H.forEach((h,i)=>{
    const k = String(h).toLowerCase().trim();
    if (k === 'processed_new' || k === 'processed_r_tag') kill.push(i+1); // 1-based
  });
  kill.sort((a,b)=>b-a).forEach(c => sh.deleteColumn(c));
  if (kill.length) Logger.log(`🧹 HR_verified: quitadas ${kill.length} cols Processed_*`);

  // -- b) si NO es retanqueo, limpiar R_tag y normalizar tipo
  const hdr = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0]
               .map(s=>String(s).toLowerCase().trim());
  const iId   = hdr.indexOf('solicitud_id');
  let   iTipo = hdr.indexOf('tipo_solicitud'); if (iTipo < 0) iTipo = hdr.indexOf('tipo');
  const iTag  = hdr.indexOf('r_tag');

  if (iId < 0) return;

  const V = sh.getDataRange().getDisplayValues();
  for (let r=1; r<V.length; r++){
    const tipo = iTipo>-1 ? String(V[r][iTipo]).toLowerCase().trim() : '';
    const isRetanqueo = /retanqueo/.test(tipo);
    if (!isRetanqueo) {
      if (iTipo>-1 && tipo !== 'nuevo') sh.getRange(r+1, iTipo+1).setValue('nuevo');
      if (iTag>-1) sh.getRange(r+1, iTag+1).setValue(''); // R_tag vacío en "nuevo"
    }
  }
}

/** Ejecuta la guardia ahora (manual) */
function run_enforceHRSchemaNow(){ enforceHRSchema_(); }
