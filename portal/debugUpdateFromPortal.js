function debugUpdateFromPortal() {
  try {
    const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Edicion');
    const filaPortal = 2; // 🔁 Cambia a la fila que quieres probar

    const norm = t => String(t).trim().toLowerCase().replace(/[\s\-_]+/g, '_').normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0].map(norm);
    const idx = nombre => headers.indexOf(nombre);

    Logger.log("🧪 Encabezados detectados:");
    headers.forEach((h, i) => Logger.log(`   ${i + 1}: ${h}`));

    const solicitudId = hoja.getRange(filaPortal, idx('solicitud_id') + 1).getValue();
    const verificado = String(hoja.getRange(filaPortal, idx('verificado') + 1).getValue() || '').trim().toUpperCase();
    const riesgo     = hoja.getRange(filaPortal, idx('riesgo_salida_(1_10)') + 1).getValue();
    const desempeno  = hoja.getRange(filaPortal, idx('desempeno_(1_5)') + 1).getValue();

    Logger.log(`🔍 solicitud_id: ${solicitudId}`);
    Logger.log(`🔍 verificado: ${verificado}`);
    Logger.log(`🔍 riesgo: ${riesgo}`);
    Logger.log(`🔍 desempeño: ${desempeno}`);

    if (!solicitudId) throw new Error("❌ No hay solicitud_id en la fila especificada");

    const ssMaster = SpreadsheetApp.openById(MASTER_ID);
    Logger.log(`📁 Nombre del libro maestro: ${ssMaster.getName()}`);

    const hojaHR = ssMaster.getSheetByName('HR_verified');
    if (!hojaHR) throw new Error("❌ No existe la hoja 'HR_verified' en el maestro");

    const dataHR = hojaHR.getDataRange().getValues();
    const headersHR = dataHR[0].map(h => String(h).toLowerCase().trim());

    const idxSolicitud = headersHR.indexOf("solicitud_id");
    const idxVerificado = headersHR.indexOf("verificado");
    const idxRiesgo = headersHR.indexOf("riesgo salida (1-10)");
    const idxDesempeno = headersHR.indexOf("desempeño (1-5)");

    Logger.log(`📌 Índices HR → solicitud: ${idxSolicitud}, verificado: ${idxVerificado}, riesgo: ${idxRiesgo}, desempeño: ${idxDesempeno}`);

    const filaMaster = dataHR.findIndex(r => String(r[idxSolicitud]).trim() === String(solicitudId).trim());
    if (filaMaster === -1) throw new Error(`❌ No se encontró la solicitud ${solicitudId} en HR_verified`);

    hojaHR.getRange(filaMaster + 1, idxVerificado + 1).setValue(verificado);
    hojaHR.getRange(filaMaster + 1, idxRiesgo + 1).setValue(riesgo);
    hojaHR.getRange(filaMaster + 1, idxDesempeno + 1).setValue(desempeno);

    Logger.log(`✅ Actualización exitosa en HR_verified para ${solicitudId}`);

  } catch (err) {
    Logger.log("❌ Error en debugUpdateFromPortal: " + err.message);
  }
}
