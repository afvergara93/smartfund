function testEnviarCorreoConAdjuntos() {
  const loanId   = 'LN-PRUEBA-001';
  const datos = {
    DEUDOR_NOMBRE:    'Juan Pérez',
    DEUDOR_CEDULA:    'TEST12345',
    MONTO:            '350.00',
    NUM_CUOTAS:       '12',
    MONTO_CUOTAS:     '29.17',
    FECHA_INICIO:     '01/01/2025',
    FECHA_FINAL:      '15/06/2025',
    FECHA_GENERACION: Utilities.formatDate(new Date(),
                           Session.getScriptTimeZone(), 'dd/MM/yyyy')
  };

  // 2) Genera el contrato PDF
  const plantillaId = PropertiesService.getScriptProperties()
                            .getProperty('CONTRACT_TEMPLATE_ID');
  const contratoDocId = fillContractTemplate(plantillaId, loanId, datos);
  const contratoPdf   = DriveApp.getFileById(contratoDocId)
                               .getAs('application/pdf');

  // 3) Genera el calendario PDF (igual que antes)…
  const calSh = SpreadsheetApp.getActive()
                .getSheetByName('Calendario_Cuotas');
  const blobCalendarPdf = calSh.getParent().getBlob()
                            .setName(`Cuotas_${loanId}.pdf`);

  // 4) Construye el cuerpo HTML con botón
  const webAppUrl = ScriptApp.getService().getUrl() + `?loanId=${loanId}`;
  const htmlBody = `
    <p>Tu préstamo de <strong>$${datos.MONTO}</strong> fue aprobado.</p>
    <p>Cuota quincenal aproximada: <strong>$${datos.MONTO_CUOTAS}</strong></p>
    <p style="text-align:center; margin:30px;">
      <a href="${webAppUrl}"
         style="background-color:#28a745;color:#fff;
                padding:12px 24px;border-radius:6px;
                text-decoration:none;font-size:16px;">
        ✅ Aceptar y firmar
      </a>
    </p>
  `;

  // 5) Envía el correo de prueba a tu propio email
  const destinatario = Session.getActiveUser().getEmail();
  GmailApp.sendEmail(
    destinatario,
    `Prueba de contrato y calendario – ${loanId}`,
    'Tu cliente de correo no soporta HTML.',
    {
      htmlBody: htmlBody,
      attachments: [ contratoPdf, blobCalendarPdf ]
    }
  );
  Logger.log(`📬 Correo de prueba enviado a ${destinatario}`);
}
function validarTipoSolicitud() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("HR_verified");
  const data = hoja.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const idxTipo = headers.indexOf("tipo_solicitud");

  if (idxTipo === -1) throw new Error("No se encontró la columna 'tipo_solicitud'");

  const tipos = new Set();

  for (let i = 1; i < data.length; i++) {
    const val = String(data[i][idxTipo] || "").trim().toLowerCase();
    if (val) tipos.add(val);
  }

  Logger.log([...tipos]);
}
function test_mail_ok() {
  enviarContratoYCuo('ANDRES_FELIPE_OSO_17172');
}

function test_pdf_calendario() {
  const loanId = 'LN-408162e2-1845-41b7-9ced-5dcb674d9d03';
  const pdf = generarCalendarioPDF_(loanId);
  const f = DriveApp.createFile(pdf);
  Logger.log('✅ PDF creado: ' + f.getUrl());
}
function sanityCheckMaestro() {
  const ss = SpreadsheetApp.getActive();
  const nombres = ss.getSheets().map(s => s.getName());
  Logger.log('Hojas Maestro: ' + nombres.join(', '));

  // 1) ¿Existe PORTAL_TRIGGER por error?
  const tienePT = nombres.some(n => n.toLowerCase() === 'portal_trigger');
  if (tienePT) {
    Logger.log('⚠️ Encontré PORTAL_TRIGGER en Maestro. Puedes borrarla con ss.deleteSheet(ss.getSheetByName("PORTAL_TRIGGER")).');
  } else {
    Logger.log('✅ Maestro sin PORTAL_TRIGGER (correcto).');
  }

  // 2) Buscar funciones sospechosas en los triggers
  const triggers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  Logger.log('Triggers Maestro: ' + triggers.join(', '));
  const sospechosos = ['checkPortalTrigger','menuManualSync','syncFromMaster'];
  const cruces = triggers.filter(t => sospechosos.includes(t));
  if (cruces.length) {
    Logger.log('⚠️ En Maestro hay triggers que pertenecen al PORTAL: ' + cruces.join(', '));
  } else {
    Logger.log('✅ Triggers del Maestro lucen ok.');
  }
}
function _diag_enviarContratoYCuo_(solicitudId) {
  try {
    Logger.log('🧪 DIAG: iniciar enviarContratoYCuo para ' + solicitudId);
    enviarContratoYCuo(solicitudId);
    Logger.log('✅ DIAG: enviarContratoYCuo terminó OK');
  } catch (e) {
    Logger.log('❌ DIAG enviarContratoYCuo error: ' + e);
    try {
      const ss = SpreadsheetApp.openById(MASTER_ID);
      Logger.log('DIAG: Abierto Maestro OK: ' + ss.getName());
      const shCal = ss.getSheetByName('Calendario_Cuotas');
      Logger.log('DIAG: Calendario_Cuotas ' + (shCal ? 'OK' : 'NULL'));
    } catch (e2) {
      Logger.log('❌ DIAG secundario: ' + e2);
    }
  }
}

function test_diag_enviarContratoYCuo() {
  _diag_enviarContratoYCuo_('ANDRES_FELIPE_OSO_17172');
}
function testCorreoDecoradoDryRun() {
  const solicitudId = 'ANDRES_FELIPE_KLOSS_0987'; // tu caso reciente

  const base = makeEmailSubject_({ nombre: 'Prueba', style: 'approved' });
  const subject = _decorateSubjectWithRetanqueo_(base, solicitudId);
  const badge = _retanqueoBadge_(solicitudId);

  Logger.log('Subject ➜ ' + subject);
  Logger.log('Badge   ➜ ' + badge);

  // Simula la línea del título tal como quedará:
  const titulo = `¡Aprobado! Tu préstamo está listo ${badge} ✅`;
  Logger.log('Título  ➜ ' + titulo);
}
/** ==== ZapSign Self-Test (ejecutable) ==== */
/** Ejecuta: Run → zapSignSelfTest */
function zapSignSelfTest() {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const P  = (typeof _loadParamsDict_ === 'function') ? _loadParamsDict_(ss) : {};
  const base = _zapApiBaseLocal_(P);
  const key  = _nzLocal_(P['ZAPSIGN_API_KEY']);
  const sb   = String(P['ZAPSIGN_SANDBOX']||'').toLowerCase()==='true';

  // Elegimos “preferida” según sandbox/prod y una alternativa.
  const tplPrefer = sb
    ? _nzLocal_(P['CONTRACT_TEMPLATE_ID_SANDBOX'] || P['CONTRACT_TEMPLATE_ID'])
    : _nzLocal_(P['CONTRACT_TEMPLATE_ID_PROD']    || P['CONTRACT_TEMPLATE_ID']);
  const tplAlt = sb
    ? _nzLocal_(P['CONTRACT_TEMPLATE_ID_PROD']    || P['CONTRACT_TEMPLATE_ID'])
    : _nzLocal_(P['CONTRACT_TEMPLATE_ID_SANDBOX'] || P['CONTRACT_TEMPLATE_ID']);

  Logger.log('🔎 ZapSign SelfTest');
  Logger.log('base       = %s', base);
  Logger.log('sandbox    = %s', sb);
  Logger.log('apiKey     = %s', key ? (key.slice(0,4)+'…'+key.slice(-4)) : '(vacío)');
  Logger.log('tplPrefer  = %s', tplPrefer || '(vacío)');
  Logger.log('tplAlt     = %s', tplAlt    || '(vacío)');

  // 1) Ping a la base (sin /api/v1) para ver si está viva
  const root = base.replace(/\/api\/v\d+$/,'/');
  try {
    const ping = UrlFetchApp.fetch(root, { method:'get', muteHttpExceptions:true });
    Logger.log('GET %s → %s', root, ping.getResponseCode());
  } catch (e) {
    Logger.log('❌ Ping base falló: %s', e);
  }

  // 2) HEAD/GET a las plantillas (si existen). 200 = OK, 404 = ID en otro ambiente.
  function checkTpl(id, label){
    if (!id) return;
    const url = base + '/templates/' + encodeURIComponent(id) + '/';
    try {
      const r = UrlFetchApp.fetch(url, {
        method:'get',
        headers: { 'Authorization':'Bearer ' + key },
        muteHttpExceptions:true
      });
      Logger.log('%s → %s %s', label+': '+url, r.getResponseCode(), String(r.getContentText()).slice(0,120));
    } catch (e) {
      Logger.log('❌ %s error: %s', label, e);
    }
  }
  checkTpl(tplPrefer, 'Prefer');
  if (tplAlt && tplAlt !== tplPrefer) checkTpl(tplAlt, 'Alt');
}

/* Helpers locales (no pisan tus funciones globales) */
function _nzLocal_(s){ return String(s||'').trim(); }
function _zapApiBaseLocal_(P){
  let b = _nzLocal_(P['ZAPSIGN_URL'] || 'https://api.zapsign.com.br');
  b = b.replace(/\/+$/,'');
  if (!/\/api\/v\d+$/i.test(b)) b += '/api/v1';
  return b;
}

