/** ========= MAESTRO: Helpers RETANQUEO (ID base intacto) ========= **/

function _hdrLc_(row){
  return row.map(s => String(s||'').trim()
    .normalize('NFD').replace(/[\u0300-\u036f]/g,'')
    .toLowerCase());
}
function _col_(hdrLc, aliases){
  for (const a of aliases){
    const i = hdrLc.indexOf(String(a).toLowerCase().trim());
    if (i > -1) return i;
  }
  return -1;
}
function _readSheet_(ss, name){
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 1) return {vals:[], hdr:[], hdrLc:[], sh:null};
  const vals = sh.getDataRange().getDisplayValues();
  const hdr  = (vals[0] || []).map(v => String(v||'').trim());
  const hdrLc= _hdrLc_(hdr);
  return {vals, hdr, hdrLc, sh};
}

// ¿Es retanqueo? (saldo > 0 o actividad previa no cerrada)
function _esRetanqueoPorSaldoOActividad_(solicitudId){
  const ss = SpreadsheetApp.getActive(); // MAESTRO
  const {vals,hdrLc} = _readSheet_(ss,'Loans');
  if (!vals.length) return false;

  const iSol   = _col_(hdrLc, ['solicitud_id']);
  if (iSol < 0) return false;

  const iSaldo = _col_(hdrLc, ['saldo','outstanding','balance']);
  const iStat  = _col_(hdrLc, ['status','estado']);

  let tieneSaldo = false, tieneActivo = false, totalPrevios = 0;
  for (let r=1; r<vals.length; r++){
    if (String(vals[r][iSol]).trim() !== String(solicitudId).trim()) continue;
    totalPrevios++;
    if (iSaldo > -1) {
      const s = Number(String(vals[r][iSaldo]).replace(/[^\d\.\-]/g,'')) || 0;
      if (s > 0) tieneSaldo = true;
    }
    if (iStat > -1) {
      const st = String(vals[r][iStat]||'').toUpperCase().trim();
      if (!/^(CLOSED|PAID|CANCEL(L)?ED|REJECTED)$/.test(st)) tieneActivo = true;
    }
  }
  return (tieneSaldo || tieneActivo) && totalPrevios > 0;
}

// Número de retanqueo previo para etiquetar R1/R2/…
function _retanqueoIndex_(solicitudId){
  const ss = SpreadsheetApp.getActive();
  const {vals,hdrLc} = _readSheet_(ss,'Loans');
  if (!vals.length) return 1;
  const iSol = _col_(hdrLc, ['solicitud_id']);
  if (iSol < 0) return 1;
  let count = 0;
  for (let r=1; r<vals.length; r++){
    if (String(vals[r][iSol]).trim() === String(solicitudId).trim()) count++;
  }
  return Math.max(1, count); // si ya hay 2 → devuelve 2 ⇒ “R2”
}

// Metadato compacto para correo/reportes
function retanqueoMeta_(solicitudId){
  const esRetanqueo = _esRetanqueoPorSaldoOActividad_(solicitudId);
  if (!esRetanqueo) return { tipo:'nuevo', rIndex:null, tag:'', subjectSuffix:'', label:'' };
  const r = _retanqueoIndex_(solicitudId);
  return {
    tipo:'retanqueo',
    rIndex:r,
    tag:`R${r}`,
    subjectSuffix:` (Retanqueo R${r})`,
    label:`Retanqueo R${r}`
  };
}
