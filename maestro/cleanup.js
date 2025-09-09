/** ===== cleanup.gs – borrar por Solicitud_ID o todo el proyecto ===== */
const CLEAN_TABS = [
  { name: 'Solicitudes',       keyColName: 'Solicitud_ID' },
  { name: 'HR_verified',       keyColName: 'Solicitud_ID' },
  { name: 'Decisiones',        keyColName: 'Solicitud_ID' },
  { name: 'Loans',             keyColName: 'Solicitud_ID' },
  { name: 'Calendario_Cuotas', keyColName: 'Solicitud_ID' },
  { name: 'PORTAL_TRIGGER',    keyColName: 'Solicitud_ID' },
  { name: 'Contratos',         keyColName: 'Solicitud_ID' } // si no existe, se ignora
];

// Menú personalizado
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Resuya')
    .addItem('Borrar por Solicitud_ID…', 'uiDeleteBySolicitudId')
    .addItem('⚠️ Limpiar todo proyecto…', 'uiLimpiarTodoProyecto')
    .addToUi();
}
function runRepairHeaders() {
  HRV_repairHeadersOnce_();
}

// Borrar por ID específico
function uiDeleteBySolicitudId() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Borrar filas', 'Escribe el Solicitud_ID exacto:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const id = String(resp.getResponseText() || '').trim();
  if (!id) return;
  const n = deleteRowsBySolicitudId_(id);
  ui.alert(`Listo. Filas borradas: ${n}`);
}

function deleteRowsBySolicitudId_(solicitudId) {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  let total = 0;
  CLEAN_TABS.forEach(({name, keyColName}) => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    const data = sh.getDataRange().getValues();
    const header = data[0].map(h => String(h).toLowerCase().trim());
    const idx = header.indexOf(keyColName.toLowerCase());
    if (idx < 0) return;

    for (let r = data.length - 1; r >= 1; r--) {
      if (String(data[r][idx]).trim() === solicitudId) {
        sh.deleteRow(r + 1);
        total++;
      }
    }
  });
  return total;
}

// 🔥 Borrar todo (Maestro + Portal)
function uiLimpiarTodoProyecto() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.alert(
    '⚠️ Confirmar limpieza',
    'Esto borrará TODOS los datos (excepto encabezados) en Maestro y Portal.\n\n¿Deseas continuar?',
    ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) {
    Logger.log("⏹ Limpieza cancelada por el usuario");
    return;
  }

  const LIBROS = [
    { id: MASTER_ID, nombre: '📒 Maestro' },
    { id: PORTAL_ID, nombre: '🌐 Portal' }
  ];

  const CLEAN_SHEET_NAMES = [
    'Solicitudes',
    'HR_verified',
    'Decisiones',
    'Loans',
    'Calendario_Cuotas',
    'PORTAL_TRIGGER',
    'Contratos',
    'Edicion'
  ];

  LIBROS.forEach(libro => {
    const ss = SpreadsheetApp.openById(libro.id);
    let total = 0;

    CLEAN_SHEET_NAMES.forEach(name => {
      const sh = ss.getSheetByName(name);
      if (sh && sh.getLastRow() > 1) {
        sh.deleteRows(2, sh.getLastRow() - 1);
        total++;
      }
    });

    Logger.log(`✅ ${libro.nombre}: ${total} hojas limpiadas`);
  });

  Logger.log("🚀 Limpieza completa en Maestro y Portal");
}
function run_dropProcessedColsOnce() {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('HR_verified');
  if (!sh) return;
  const H   = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(s=>String(s).toLowerCase().trim());
  const kill= [];
  H.forEach((k,i)=>{ if (k==='processed_new' || k==='processed_r_tag') kill.push(i+1); });
  kill.sort((a,b)=>b-a).forEach(c=>sh.deleteColumn(c));
  Logger.log('🧹 HR_verified: removidas ' + kill.length + ' columnas Processed_*');
}
function HRV_repairHeadersOnce_() {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('HR_verified');
  if (!sh) throw new Error('No existe la hoja HR_verified en el Maestro.');

  // Lee encabezados tal cual están
  const H = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0];

  // Normalizador local (sin dependencias)
  const norm = (h) => String(h || '')
    .trim()
    .toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '') // quita acentos
    .replace(/[^\w]+/g, '_'); // espacios y símbolos -> _

  const Hn = H.map(norm);

  // Búsqueda "inteligente" local (con sinónimos)
  function idxSmart(wanted) {
    const w = norm(wanted);
    let j = Hn.indexOf(w);
    if (j > -1) return j;

    const synonyms = {
      'solicitud_id': [
        'solicitud id', 'id_solicitud', 'id de solicitud', 'solicitudid',
        'id', 'la pestana', 'la_pestana', 'pestaña', 'la_pestaña'
      ],
      'verificado': [
        'verified', 'status', 'estado', 'aprobado', 'verificado?'
      ]
    };
    const pool = synonyms[w] || [];
    for (const s of pool) {
      j = Hn.indexOf(norm(s));
      if (j > -1) return j;
    }
    return -1;
  }

  // Localiza columnas reales
  const iId  = idxSmart('solicitud_id');
  const iVer = idxSmart('verificado');

  if (iId === -1) {
    throw new Error('No pude inferir la columna que corresponde a Solicitud_ID. Encabezados actuales: ' + JSON.stringify(H));
  }

  // Si existe otra col rotulada "Solicitud_ID" que NO es la correcta, renómbrala a *_OLD
  const iExact = Hn.indexOf('solicitud_id');
  if (iExact > -1 && iExact !== iId) {
    sh.getRange(1, iExact + 1).setValue('Solicitud_ID_OLD');
  }

  // Escribe los nombres canónicos en el lugar correcto (¡sin mover columnas!)
  sh.getRange(1, iId + 1).setValue('Solicitud_ID');
  if (iVer > -1) sh.getRange(1, iVer + 1).setValue('verificado');

  Logger.log('🩹 HRV_repairHeadersOnce_: encabezados normalizados (sin mover columnas).');
}
function HRV_hardFixOnce() {
  const ss  = SpreadsheetApp.openById(MASTER_ID);
  const sh  = ss.getSheetByName('HR_verified');
  if (!sh) throw new Error('No existe hoja HR_verified');

  const norm = s => String(s||'').toLowerCase()
                    .normalize('NFD').replace(/[\u0300-\u036f]/g,'')
                    .replace(/[^a-z0-9]+/g,'_')
                    .replace(/^_+|_+$/g,'');

  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2) { Logger.log('HR_verified vacío'); return; }

  let H  = sh.getRange(1,1,1,lastCol).getDisplayValues()[0];
  let Hn = H.map(norm);

  // 1) ► Mover "la pestana" → A:Solicitud_ID y eliminar la columna de origen
  let iLa  = Hn.indexOf('la_pestana'); if (iLa < 0) iLa = Hn.indexOf('la_pestana'); // por si ya normalizado
  if (iLa > -1) {
    // Asegura header exacto en A
    sh.getRange(1, 1).setValue('Solicitud_ID');

    const n = lastRow - 1;
    const vals = sh.getRange(2, iLa+1, n, 1).getValues();   // datos actuales bajo "la pestana"
    sh.getRange(2, 1, n, 1).setValues(vals);                // los pasamos a col A

    // Elimina la columna "la pestana"
    sh.deleteColumn(iLa+1);

    // Relee headers tras la eliminación
    H  = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
    Hn = H.map(norm);
  }

  // Renombra cualquier variante rara de solicitud a "Solicitud_ID" en A
  sh.getRange(1, 1).setValue('Solicitud_ID');

  // 2) ► Borrar columnas Processed_R_tag, Processed_New, PORTAL_ENQUEUED_AT
  const toDrop = [];
  Hn.forEach((h, i) => {
    if (h === 'processed_r_tag' || h === 'processed_new' || h === 'portal_enqueued_at') {
      toDrop.push(i+1);
    }
  });
  toDrop.sort((a,b)=>b-a).forEach(c => sh.deleteColumn(c));
  if (toDrop.length) {
    H  = sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
    Hn = H.map(norm);
  }

  // 3) ► "La columna Q reemplace a la P" = el vecino a la derecha de updated_at copia sobre updated_at y luego se elimina
  let iUpd = Hn.indexOf('updated_at'); // posición de P (lógica por header)
  if (iUpd > -1 && (iUpd+1) < sh.getLastColumn()) {
    const n = sh.getLastRow() - 1;
    const rightColIndex = iUpd + 2; // 1-based para Range
    const valsRight = sh.getRange(2, rightColIndex, n, 1).getValues();

    // Copiamos siempre; si quieres solo cuando P esté vacío, aquí se podría condicionar.
    sh.getRange(2, iUpd+1, n, 1).setValues(valsRight);

    // Eliminar la columna de la derecha (la que venía trayendo las fechas)
    sh.deleteColumn(rightColIndex);
  }

  Logger.log('✅ HRV_hardFixOnce: aplicado — IDs a col A, Processed_* y PORTAL_ENQUEUED_AT borradas, updated_at corregido.');
}


