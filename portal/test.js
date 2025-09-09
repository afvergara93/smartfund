function testFlujoCompleto() {
  const solicitudId = 'ANDRES_FELIPE_LUJAN_181818'; // usa un ID real

  // 1. Simula que RH lo marcó como VERIFIED manualmente
  const master = SpreadsheetApp.openById(MASTER_ID);
  const hrSheet = master.getSheetByName('HR_verified');
  const idx = hrSheet.getRange(1,1,1,hrSheet.getLastColumn())
                     .getValues()[0]
                     .map(t => t.toLowerCase().trim());
  const rowIdx = hrSheet.createTextFinder(solicitudId).findNext().getRow();
  hrSheet.getRange(rowIdx, idx.indexOf('verificado')+1).setValue('VERIFIED');

  // 2. Dispara el motor directamente
  evaluarSolicitudEnMaestro(solicitudId);

  Logger.log('🚀 Prueba terminada: Revisa si se agregó en PORTAL_TRIGGER y se envió correo');
}
function testMasterConnection() {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  Logger.log('✅ Libro abierto: ' + ss.getName());
}
function testOpenMaster() {
  const ss = SpreadsheetApp.openById('15lleVjnJeXo-NeW_Y0jRZdBcg45s2oH2iyLwWriQ5_8');
  Logger.log('✅ Hojas del libro:');
  ss.getSheets().forEach(s => Logger.log(s.getName()));
}
function dumpHeadersEdicion() {
  const h = SpreadsheetApp.getActive().getSheetByName('Edicion')
             .getRange(1,1,1,h.getLastColumn()).getValues()[0];
  Logger.log(h.join(' | '));
}
function cleanupEdicionDuplicados() {
  const shEd = SpreadsheetApp.getActive().getSheetByName('Edicion');
  const vals = shEd.getDataRange().getValues();
  if (vals.length < 2) return;
  const head = vals[0].map(s => String(s).trim());
  const iId   = findColIdx_(head, /(solicitud[_\s-]*id|id\s*solicitud)/i);
  const iTs   = findColIdx_(head, /(timestamp|fecha.*(ingreso|creac))/i); // ajusta si tu col de fecha tiene otro nombre

  const keepIndex = new Map(); // id -> rowIdx a conservar
  for (let r = 1; r < vals.length; r++) {
    const id = String(vals[r][iId] || '').trim();
    if (!id) continue;
    if (!keepIndex.has(id)) {
      keepIndex.set(id, r);
    } else {
      // si tienes timestamp, conserva la más nueva
      if (iTs >= 0) {
        const a = new Date(vals[keepIndex.get(id)][iTs] || 0).getTime();
        const b = new Date(vals[r][iTs] || 0).getTime();
        if (b > a) keepIndex.set(id, r);
      }
    }
  }

  // filas a eliminar = todas las que NO sean la elegida por id
  const toDelete = [];
  const chosen = new Set([...keepIndex.values()]);
  for (let r = 1; r < vals.length; r++) {
    if (!chosen.has(r)) toDelete.push(r+1); // +1 por 1‑based
  }
  // eliminar de abajo hacia arriba
  toDelete.sort((a,b)=>b-a).forEach(row => shEd.deleteRow(row));
  Logger.log(`🧹 Duplicados removidos: ${toDelete.length}`);
}
function setupOnEditTrigger() {
  // 1) Elimina cualquier activador previo que apunte a funciones que ya no existen
  ScriptApp.getProjectTriggers().forEach(tr => {
    const fn = tr.getHandlerFunction();
    if (['onEdit', 'onEditPortal', 'updateMasterFromPortal', 'handleEditFromPortal_'].includes(fn)) {
      ScriptApp.deleteTrigger(tr);
    }
  });

  // 2) Crea un activador instalable que invoque tu handler
  ScriptApp.newTrigger('handleEditFromPortal_')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  Logger.log('✅ Activador instalable creado correctamente');
}
