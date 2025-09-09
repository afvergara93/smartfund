/*********************************************************
 * ZapSign – Webhook y utilidades de post-firma (Maestro)
 * Modo DOCX dinámico (models/create-doc/) – Endpoints legacy apagados
 *********************************************************/

const FOLDER_BASE_SIGNED = 'ResuYa/Signed'; // se crea si no existe
const ZAPSIGN_DOCX_ONLY  = true;            // <- Forzar SOLO DOCX dinámico

/** Crea (si no existe) y devuelve una carpeta Drive por ruta "a/b/c". */
function ensureFolderByPath_(path){
  const parts = String(path).split('/').map(s=>s.trim()).filter(Boolean);
  let cur = DriveApp.getRootFolder();
  for (const p of parts){
    const it = cur.getFoldersByName(p);
    cur = it.hasNext() ? it.next() : cur.createFolder(p);
  }
  return cur;
}

/** Sube un blob y devuelve {id,url}. */
function saveBlob_(blob, nombre, parentFolder){
  const f = parentFolder.createFile(blob.setName(nombre));
  return { id:f.getId(), url:f.getUrl() };
}

/** Garantiza columna Status en una hoja y devuelve índice. */
function ensureStatusCol_(sh){
  const hdr = sh.getDataRange().getValues()[0].map(h=>String(h).toLowerCase().trim());
  let i = hdr.indexOf('status');
  if (i === -1){
    i = hdr.length;
    sh.getRange(1, i+1).setValue('Status');
    sh.getRange(1, 1, 1, i+1).setFontWeight('bold');
  }
  return i;
}

/** Cambia PORTAL_TRIGGER.status para una solicitud. */
function setPortalTriggerStatus_(solicitudId, status){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('PORTAL_TRIGGER');
  if (!sh || sh.getLastRow() < 2) return 0;
  const vals = sh.getDataRange().getValues();
  const hdr  = vals[0].map(h=>String(h).toLowerCase().trim());
  const iId  = hdr.indexOf('solicitud_id');
  const iSta = hdr.indexOf('status') > -1 ? hdr.indexOf('status') : ensureStatusCol_(sh);
  let n = 0;
  for (let r=1;r<vals.length;r++){
    if (String(vals[r][iId]).trim() === String(solicitudId).trim()){
      sh.getRange(r+1, iSta+1).setValue(status);
      n++;
    }
  }
  return n;
}

/** Devuelve el último loan de una solicitud (obj con loanId, principal, quota). */
function getLastLoanBySolicitud_(solicitudId){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName('Loans');
  if (!sh || sh.getLastRow() < 2) return null;
  const L  = sh.getDataRange().getValues();
  const h  = L[0].map(s=>String(s).toLowerCase().trim());
  const idx = n => h.indexOf(n);
  const iSol = idx('solicitud_id');
  const rows = L.slice(1).filter(r => String(r[iSol]).trim() === String(solicitudId).trim());
  if (!rows.length) return null;
  const last = rows[rows.length-1];
  return {
    loanId: last[idx('loan_id')],
    principal: Number(last[idx('principal')]),
    quota: Number(last[idx('quota')])
  };
}

/** Genera PDF de Calendario para una solicitud (no por loanId). */
function generateSchedulePDFBySolicitud_(solicitudId){
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const cal = ss.getSheetByName('Calendario_Cuotas');
  if (!cal) throw new Error('No existe la hoja Calendario_Cuotas');

  const all = cal.getDataRange().getValues();
  const header = all[0];
  // col A: loan_id, col B: Solicitud_ID
  const data = all.slice(1).filter(r => String(r[1]).trim() === String(solicitudId).trim());
  if (!data.length) throw new Error('No hay calendario para ' + solicitudId);

  const tmp = SpreadsheetApp.create(`Temp_Cuotas_${solicitudId}`);
  const sh  = tmp.getSheets()[0];
  sh.clear();
  sh.getRange(1,1,1,header.length).setValues([header]);
  sh.getRange(2,1,data.length,header.length).setValues(data);

  const url = `https://docs.google.com/spreadsheets/d/${tmp.getId()}/export`
            + `?format=pdf&portrait=true&fitw=true&sheetnames=false&gridlines=false`;
  const resp = UrlFetchApp.fetch(url, { headers:{ Authorization: 'Bearer '+ ScriptApp.getOAuthToken() }});
  const blob = resp.getBlob().setName(`Calendario_${solicitudId}.pdf`);
  DriveApp.getFileById(tmp.getId()).setTrashed(true);
  return blob;
}

/** Reenvía por correo PDFs firmados a RRHH, administrador y cliente. */
function notifySignedDocuments_(solicitudId, clienteEmail, attachments, extras){
  try{
    const ss = SpreadsheetApp.openById(MASTER_ID);
    const hrEmail = (typeof getHrEmail_ === 'function' && extras?.empresa) ? getHrEmail_(extras.empresa) : '';
    const admin   = Session.getActiveUser().getEmail();

    const asunto  = `✅ Documentos firmados – ${solicitudId}`;
    const html    = `
      <div style="font-family:Arial, sans-serif;">
        <h3>Documentos firmados</h3>
        <p>La solicitud <b>${solicitudId}</b> fue firmada en ZapSign.</p>
        <p>Quedan listos para desembolso.</p>
        <p>— ResuYa</p>
      </div>`;

    const opts = { htmlBody: html, attachments };

    if (hrEmail) GmailApp.sendEmail(hrEmail, asunto, 'HTML', opts);
    GmailApp.sendEmail(admin, asunto, 'HTML', opts);
    if (clienteEmail) GmailApp.sendEmail(clienteEmail, asunto, 'HTML', opts);
  }catch(e){ Logger.log('⚠️ notifySignedDocuments_: '+e); }
  try { setPortalTriggerStatusAll_(solicitudId, 'EMAIL_SENT'); } catch(_){}
try { _setLoanStatusSoft_(solicitudId, 'EMAIL_SENT'); } catch(_){}

}

/**
 * Webhook público de ZapSign → actualiza SIGNATURES y LOANS al firmar.
 * Pega esta función en zapsign.gs (reemplaza la anterior).
 */
function doPost(e){
  try{
    // === Maestro + Parámetros (auth opcional) ===
    __logWebhookPing_('zapsign', e && e.postData ? e.postData.contents : {});
    var ss = SpreadsheetApp.openById(MASTER_ID);
    var P  = (typeof _loadParamsDict_ === 'function') ? _loadParamsDict_(ss) : {};
    var SECRET = String(P['SIGN_WEBHOOK_SECRET'] || P['WEBHOOK_SECRET'] || '').trim();

    // --- Auth opcional (puedes dejar SECRET vacío si no lo usas) ---
    var qp      = (e && e.parameter) || {};
    var headers = (e && e.headers)   || {};
    var sentSecret = qp.secret || headers['x-resuya-secret'] || headers['X-Resuya-Secret'] || '';
    if (SECRET && String(SECRET) !== String(sentSecret)) {
      return ContentService.createTextOutput(JSON.stringify({ ok:false, error:'unauthorized' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // === Parse payload ===
    var bodyStr = (e && e.postData && e.postData.contents) ? e.postData.contents : '';
    var data = {};
    if (bodyStr) { try { data = JSON.parse(bodyStr); } catch(_) {} }
    if ((!data || typeof data !== 'object') && qp.payload) { try { data = JSON.parse(qp.payload); } catch(_) { data = { raw: qp.payload }; } }

    function pick(){ for (var i=0;i<arguments.length;i++){ var k=arguments[i]; if (data && data[k]!=null && String(data[k]).trim()!=='') return data[k]; if (qp && qp[k]!=null && String(qp[k]).trim()!=='') return qp[k]; } return ''; }
    function low(s){ return String(s||'').toLowerCase(); }

    var solicitudId  = String(pick('solicitud_id','solicitudId','request_id','external_id','ext_id')).trim();
    var loanId       = String(pick('loan_id','loanId')).trim();
    var empresa      = String(pick('empresa','company','empresa_nombre')).trim();
    var clienteEmail = String(pick('cliente_email','email')).trim();
    var event        = low(pick('event','status','document_status','state'));

    if (!solicitudId && !loanId) {
      Logger.log('📥 Webhook sin identificadores. body=%s', bodyStr);
      return ContentService.createTextOutput(JSON.stringify({ ok:false, error:'missing id' }))
        .setMimeType(ContentService.MimeType.JSON);
        
    }

    Logger.log('📥 ZapSign webhook: event=%s | solicitud=%s | loan=%s', event, solicitudId||'∅', loanId||'∅');

    // === Mapeo de estado ===
    var isSigned   = /(signed|completed|concluded|finalized|finished|approved|document\.completed)/.test(event);
    var isDeclined = /(declined|rejected|canceled|cancelled|expired|voided|document\.canceled)/.test(event);

    var statusForSignatures = isSigned ? 'SIGNED' : (isDeclined ? 'FIRMA_FALLIDA' : 'AWAITING_SIGNATURE');
    var statusForLoans      = isSigned ? 'TRANSFERIR' : (isDeclined ? 'FIRMA_FALLIDA' : 'AWAITING_SIGNATURE');

    // === Guardar archivos firmados (best-effort) ===
    try {
      var baseFolder = (P['FOLDER_BASE_SIGNED'] || 'ResuYa/Signed');
      var folder = (typeof ensureFolderByPath_ === 'function')
        ? ensureFolderByPath_(baseFolder + '/' + (solicitudId || loanId || 'SIN_ID'))
        : null;

      var filesPayload = Array.isArray(data.files) ? data.files : [];
      filesPayload.forEach(function(f){
        try{
          var blob = null;
          if (f.base64) {
            var bytes = Utilities.base64Decode(f.base64);
            blob = Utilities.newBlob(bytes, f.mime || 'application/pdf', f.name || 'doc.pdf');
          } else if (f.url) {
            var resp = UrlFetchApp.fetch(f.url);
            blob = resp.getBlob().setName(f.name || 'doc.pdf');
          }
          if (blob && folder && typeof saveBlob_ === 'function') saveBlob_(blob, blob.getName(), folder);
        }catch(err){ Logger.log('file save err: '+err); }
      });

      // Adjunta calendario (si existe helper)
      if (typeof generateSchedulePDFBySolicitud_ === 'function') {
        try {
          var calBlob = generateSchedulePDFBySolicitud_(solicitudId || loanId);
          if (calBlob && folder && typeof saveBlob_ === 'function') saveBlob_(calBlob, calBlob.getName(), folder);
        } catch(_) {}
      }
    } catch(_) {}

    // === Actualiza hoja Signatures (si existe) ===
     try {
     var shS = ss.getSheetByName('Signatures');
     if (shS) {
     var vals = shS.getDataRange().getValues();
     if (vals.length >= 2) {
      var H = vals[0].map(function(h){ return String(h).toLowerCase().trim(); });
      var iId = H.indexOf('solicitud_id');
      var iLn = H.indexOf('loan_id');
      var iSt = H.indexOf('status');
      var iTs = H.indexOf('timestamp');
      var iExt= H.indexOf('ext_id');

      var rIdx = -1;
      for (var r=vals.length-1; r>=1; r--) {
        var okId = (iId>-1 && String(vals[r][iId]).trim()===(solicitudId||'')); 
        var okLn = (iLn>-1 && String(vals[r][iLn]).trim()===(loanId||'')); 
        if ((solicitudId && okId) || (loanId && okLn)) { rIdx = r; break; }
      }

      if (rIdx > -1) {
        // update en la fila existente
        if (iSt>-1) shS.getRange(rIdx+1, iSt+1).setValue(statusForSignatures);
        if (iTs>-1) shS.getRange(rIdx+1, iTs+1).setValue(new Date());
        if (iExt>-1) {
          var ext = String(pick('document_id','id','uuid','signature_request_id','envelope_id')).trim();
          if (ext) shS.getRange(rIdx+1, iExt+1).setValue(ext);
        }
      } else {
        // ⬅️ upsert: no hay fila previa → crear una nueva
        var now = new Date();

        function idx(name){
          var i = H.indexOf(name);
          if (i < 0) { H.push(name); i = H.length - 1; shS.getRange(1, i+1).setValue(name); }
          return i;
        }
        var cSol = idx('solicitud_id');
        var cLn  = idx('loan_id');
        var cEm  = idx('email');
        var cUrl = idx('sign_url');
        var cSta = idx('status');
        var cCre = idx('created_at');
        var cUpd = idx('last_update');
        var cExt = idx('ext_id');
        var cPrv = idx('provider');
        var cTs  = H.indexOf('timestamp')>-1 ? H.indexOf('timestamp') : -1;

        var newRow = new Array(H.length).fill('');
        newRow[cSol] = solicitudId || '';
        newRow[cLn]  = loanId || '';
        newRow[cEm]  = clienteEmail || '';
        newRow[cSta] = statusForSignatures;
        newRow[cCre] = now;
        newRow[cUpd] = now;
        newRow[cPrv] = 'ZAPSIGN';
        if (cTs>-1) newRow[cTs] = now;

        var ext2 = String(pick('document_id','id','uuid','signature_request_id','envelope_id')).trim();
        if (ext2) newRow[cExt] = ext2;

        shS.appendRow(newRow);
       }
     }
   }
  } catch(err) { Logger.log('update Signatures err: ' + err); }

    // === PORTAL_TRIGGER (Maestro) → SIGNED / FIRMA_FALLIDA / AWAITING_SIGNATURE ===
    try {
      var portalStatus = isSigned ? 'SIGNED' : (isDeclined ? 'FIRMA_FALLIDA' : 'AWAITING_SIGNATURE');
      if (typeof setPortalTriggerStatus_ === 'function') setPortalTriggerStatus_(solicitudId || loanId, portalStatus);
    } catch(_) {}

    // === Loans → TRANSFERIR cuando firmado ===
    try {
      if (typeof setLoanStatus_ === 'function') {
        setLoanStatus_(solicitudId || loanId, statusForLoans);
      } else if (typeof _setLoanStatusSoft_ === 'function') {
        _setLoanStatusSoft_(solicitudId || loanId, statusForLoans);
      } else {
        // Fallback directo a la hoja Loans
        var shL = ss.getSheetByName('Loans');
        if (shL && shL.getLastRow() >= 2) {
          var VL = shL.getDataRange().getValues();
          var HL = VL[0].map(function(h){ return String(h).toLowerCase().trim(); });
          var iSid = HL.indexOf('solicitud_id');
          var iLid = HL.indexOf('loan_id');
          var iSt  = HL.indexOf('status');
          if (iSt < 0) { iSt = HL.length; shL.getRange(1, iSt+1).setValue('status'); }
          for (var r2=1; r2<VL.length; r2++) {
            var match = (solicitudId && iSid>-1 && String(VL[r2][iSid]).trim()===solicitudId) ||
                        (loanId      && iLid>-1 && String(VL[r2][iLid]).trim()===loanId);
            if (match) { shL.getRange(r2+1, iSt+1).setValue(statusForLoans); break; }
          }
        }
      }
    } catch (err) { Logger.log('set loan status err: '+err); }

    // === Notificaciones (si la tienes definida) ===
    try {
      if (typeof notifySignedDocuments_ === 'function' && isSigned) {
        var filesBlobs = [];
        var filesPayload2 = Array.isArray(data.files) ? data.files : [];
        filesPayload2.forEach(function(f){
          try{
            if (f.base64) {
              var bytes = Utilities.base64Decode(f.base64);
              filesBlobs.push(Utilities.newBlob(bytes, f.mime || 'application/pdf', f.name || 'doc.pdf'));
            } else if (f.url) {
              var b = UrlFetchApp.fetch(f.url).getBlob().setName(f.name || 'doc.pdf');
              filesBlobs.push(b);
            }
          }catch(_){}
        });
        try {
          if (typeof generateSchedulePDFBySolicitud_ === 'function') {
            var calBlob2 = generateSchedulePDFBySolicitud_(solicitudId || loanId);
            if (calBlob2) filesBlobs.push(calBlob2);
          }
        } catch(_){}
        notifySignedDocuments_(solicitudId || loanId, clienteEmail, filesBlobs, { empresa: empresa });
      }
    } catch(err) { Logger.log('notify err: ' + err); }

    return ContentService
      .createTextOutput(JSON.stringify({ ok:true, solicitudId: solicitudId, loanId: loanId, signed: !!isSigned, loans_status: statusForLoans }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err){
    Logger.log('❌ doPost error: '+err);
    return ContentService.createTextOutput(JSON.stringify({ ok:false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
      
  }
}
// ✅ Permite probar el webhook con GET (dos modos):
//   a) /exec?payload={...JSON...}
//   b) /exec?event=document.completed&external_id=SID&cliente_email=mail@dominio.com
function doGet(e){
  try{
    var qp = (e && e.parameter) || {};
    if (qp.payload) {
      // Modo (a): ya viene JSON
      e.postData = { contents: qp.payload };
    } else {
      // Modo (b): armar JSON desde los query params típicos
      var q = {};
      ['event','solicitud_id','solicitudId','request_id','external_id','ext_id','loan_id','loanId','empresa','cliente_email','email']
        .forEach(function(k){ if (qp[k] != null) q[k] = qp[k]; });
      e.postData = { contents: JSON.stringify(q) };
    }
    return doPost(e);
  } catch(err){
    return ContentService.createTextOutput(JSON.stringify({ ok:false, error:String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/* =========================
 *  Auth + Parámetros (DOCX)
 * =========================*/

/** Abre el MAESTRO. */
function _getMaster_() {
  const id = (typeof MASTER_ID !== 'undefined' && MASTER_ID) ||
             PropertiesService.getScriptProperties().getProperty('MASTER_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

/** Lee un parámetro de la hoja Parámetros. */
function _readParamFromSheet_(key) {
  const ss = _getMaster_();
  const sh = ss.getSheetByName('Parámetros') || ss.getSheetByName('PARAMETROS') || ss.getSheetByName('PARAMETERS');
  if (!sh) return '';
  try { const nr = ss.getRangeByName(key); if (nr) return String(nr.getDisplayValue()||nr.getValue()||'').trim(); } catch(_){}
  const last = sh.getLastRow(); if (last < 1) return '';
  const rows = sh.getRange(1,1,last,2).getValues();
  for (let i=0;i<rows.length;i++){
    const k = String(rows[i][0]||'').trim();
    if (k.toUpperCase() === String(key).toUpperCase()) return String(rows[i][1]||'').trim();
  }
  return '';
}

/** Token ZapSign priorizando Parámetros (fallback ScriptProperties). */
function _getZapToken_() {
  const fromSheet = _readParamFromSheet_('ZAPSIGN_API_KEY'); if (fromSheet) return fromSheet.trim();
  const fromProps = PropertiesService.getScriptProperties().getProperty('ZAPSIGN_API_KEY') || '';
  return String(fromProps).trim();
}
function _mask_(s){ if(!s) return '(empty)'; const str=String(s); return (str.length<=8)?'****':str.slice(0,4)+'…'+str.slice(-4); }

/** Detecta ambiente y esquema (Bearer/Token) probando /info-plan. */
function zapSignDetectEnv() {
  const token = _getZapToken_();
  if (!token) throw new Error('ZAPSIGN_API_KEY vacío en MAESTRO→Parámetros.');

  const bases = ['https://api.zapsign.com.br','https://sandbox.api.zapsign.com.br'];
  const headers = { Authorization: 'Bearer ' + token, Accept: 'application/json' };
  for (const base of bases) {
    const r = UrlFetchApp.fetch(base + '/api/v1/info-plan', { headers, muteHttpExceptions:true });
    Logger.log(base + ' → HTTP ' + r.getResponseCode());
    if (r.getResponseCode() === 200) return base + '::Bearer';
  }
  // Alternativa "Token " por si aplica
  const headersAlt = { Authorization: 'Token ' + token, Accept: 'application/json' };
  for (const base of bases) {
    const r = UrlFetchApp.fetch(base + '/api/v1/info-plan', { headers: headersAlt, muteHttpExceptions:true });
    Logger.log('[ALT Token] ' + base + ' → HTTP ' + r.getResponseCode());
    if (r.getResponseCode() === 200) return base + '::Token';
  }
  throw new Error('Token inválido para sandbox y producción. Revisa Parámetros.');
}

/** Devuelve BASE + headers (unificado). */
function _zapAuth_() {
  const det = zapSignDetectEnv();                 // "BASE::Bearer" o "BASE::Token"
  const [BASE, scheme] = det.split('::');
  const token = _getZapToken_();
  const headers = {
    Authorization: (scheme === 'Token' ? 'Token ' : 'Bearer ') + token,
    Accept: 'application/json',
    'Content-Type': 'application/json',
  };
  Logger.log('[ZAP AUTH] BASE=' + BASE + ' | scheme=' + scheme + ' | token=' + _mask_(token));
  return { BASE, headers, scheme };
}

/** Utilidades de depuración. */
function zapSignListTemplates() {
  const det = zapSignDetectEnv();
  const [BASE, scheme] = det.split('::');
  const token = _getZapToken_();
  const authHeader = (scheme === 'Token') ? ('Token ' + token) : ('Bearer ' + token);
  Logger.log('Origen token: MAESTRO/Parámetros. Token: ' + _mask_(token));
  Logger.log('Base: ' + BASE + ' | Auth: ' + scheme);
  let url = BASE + '/api/v1/templates/';
  const headers = { Authorization: authHeader, Accept: 'application/json' };
  while (url) {
    const r = UrlFetchApp.fetch(url, { headers, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error(r.getContentText());
    const data = JSON.parse(r.getContentText());
    const items = data.results || data;
    items.forEach(t => Logger.log(`NAME: ${t.name || t.title} | TEMPLATE_ID: ${t.token || t.uuid || t.id}`));
    url = data.next || null;
  }
}
function debugZapTokenSource() {
  const sheetVal = _readParamFromSheet_('ZAPSIGN_API_KEY');
  const propVal  = PropertiesService.getScriptProperties().getProperty('ZAPSIGN_API_KEY') || '';
  Logger.log('Sheet Parámetros → ' + _mask_(sheetVal) + ' (len=' + (sheetVal||'').length + ')');
  Logger.log('ScriptProperties → ' + _mask_(propVal) + ' (len=' + (propVal||'').length + ')');
  Logger.log('Usando → ' + _mask_(_getZapToken_()));
}

/* ==============================
 *   DOCX dinámico – helpers
 * ==============================*/

/** Convierte { campo: valor } → [{de:"{{campo}}", para:"valor"}] */
function _zapPairsFromTplData_(tplData) {
  const data = [];
  for (const k in tplData) {
    if (!Object.prototype.hasOwnProperty.call(tplData, k)) continue;
    const key  = String(k).trim();
    const de   = key.startsWith('{{') ? key : `{{${key}}}`;
    const para = String(tplData[k] == null ? '' : tplData[k]);
    data.push({ de, para });
  }
  return data;
}

// Crea doc desde Template DOCX dinámico (endpoint correcto) + external_id + webhook_url opcional
function _zapCreateDoc_fromDocxTemplate_(templateId, docName, signer, tplData, webhookUrl) {
  const { BASE, headers } = _zapAuth_();  // usa el token/ambiente detectado
  const url = `${BASE}/api/v1/models/create-doc/`;

  // Identificador externo (para que el webhook nos devuelva la solicitud/loan)
  const externalId =
    String(tplData && (tplData.solicitud_id || tplData.solicitudId || tplData.loan_id || tplData.loanId) || '')
      .trim() || ('RESUYA_' + Date.now());

  const payload = {
    template_id: templateId,                // UUID del template DOCX (dinámico)
    signer_name: signer.name || 'Cliente',  // requerido por ZapSign
    signer_email: signer.email || '',       // si usas correo automático
    data: _zapPairsFromTplData_(tplData || {}),
    lang: 'es',
    send_automatic_email: false,            // nosotros enviamos el email
    name: docName,                          // nombre interno del documento
    external_id: externalId                 // 👈 clave para identificar la solicitud en el webhook
  };

  // 🔗 webhook hacia tu Web App (opcional pero RECOMENDADO)
  if (webhookUrl) payload.webhook_url = String(webhookUrl).trim();

  // (opcional) si quisieras redirigir al terminar:
  // if (tplData && tplData.redirect_url) payload.redirect_url = String(tplData.redirect_url).trim();

  const r = UrlFetchApp.fetch(url, {
    method: 'post',
    headers,
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  Logger.log(`[ZAP] POST ${url} → ${r.getResponseCode()} | BODY: ${r.getContentText()}`);
  return { code: r.getResponseCode(), body: r.getContentText() };
}

// Extrae lo útil de la respuesta de ZapSign (url directa, id del doc y token del firmante)
function _zapExtractSignUrlOrId_(respText) {
  var signUrl = '', docId = '', signerToken = '';
  try {
    var o = JSON.parse(respText);

    // ids de documento
    docId = o.token || o.id || o.document_id || '';

    // urls directas (algunas cuentas las traen)
    signUrl = o.sign_url || o.signing_url || o.url || o.link || o.document_url || '';

    // anidado en "document"
    if (!signUrl && o.document && typeof o.document === 'object') {
      signUrl = o.document.sign_url || o.document.signing_url || o.document.url || o.document.link || '';
    }

    // array de firmantes
    if (Array.isArray(o.signers) && o.signers.length) {
      var s0 = o.signers[0] || {};
      signerToken = s0.token || signerToken;
      signUrl = signUrl || s0.sign_url || s0.signing_url || s0.url || s0.link || '';
    }
  } catch(_) {}

  return {
    signUrl: String(signUrl||'').trim(),
    docId: String(docId||'').trim(),
    signerToken: String(signerToken||'').trim()
  };
}

// Fallback: consulta el doc y, si trae tokens de firmantes, arma el link
function _zapGetDocSignUrlById_(docId) {
  docId = String(docId||'').trim();
  if (!docId) return '';
  var auth = _zapAuth_();  // { BASE, headers }
  var url  = auth.BASE + '/api/v1/docs/' + encodeURIComponent(docId) + '/';
  var r = UrlFetchApp.fetch(url, { headers: auth.headers, muteHttpExceptions: true });
  Logger.log('[ZAP] GET %s → %s | BODY: %s', url, r.getResponseCode(), (r.getContentText()||'').slice(0,400));
  if (r.getResponseCode() !== 200) return '';

  try {
    var o = JSON.parse(r.getContentText());
    // si hubiera una url directa, úsala
    var u = o.sign_url || o.signing_url || o.url || o.link || '';
    if (u && /^https?:\/\//i.test(String(u))) return String(u).trim();

    // arma desde el token del primer firmante
    if (Array.isArray(o.signers) && o.signers.length) {
      var tok = o.signers[0].token || '';
      if (tok) return _zapBuildSignerUrl_(tok);
    }
  } catch(_) {}

  return '';
}
/**
 * Anexa un documento EXTRA al sobre usando **otro template** (con variables).
 * - mainDocToken: token del **documento principal ya creado** (NO es el template).
 * - authTemplateId: template_id del documento a anexar (p.ej., Autorización).
 * - tplData: objeto { campo: valor } con placeholders del template.
 * Devuelve el JSON de ZapSign (incluye token del extra).
 */
function _zapUploadExtraFromTemplate_(mainDocToken, authTemplateId, tplData) {
  var tMain = String(mainDocToken || '').trim();
  var tAuth = String(authTemplateId || '').trim();
  if (!tMain) throw new Error('upload-extra: mainDocToken vacío');
  if (!tAuth) throw new Error('upload-extra: authTemplateId vacío');

  var auth = _zapAuth_(); // { BASE, headers }
  var url  = auth.BASE + '/api/v1/models/' + encodeURIComponent(tMain) + '/upload-extra-doc/';

  var payload = {
    template_id: tAuth,
    data: _zapPairsFromTplData_(tplData || {})
  };

  var r = UrlFetchApp.fetch(url, {
    method: 'post',
    headers: auth.headers,
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  Logger.log('[ZAP] POST %s → %s | BODY: %s', url, r.getResponseCode(), (r.getContentText() || '').slice(0,400));
  if (r.getResponseCode() !== 200) {
    throw new Error('ZapSign EXTRA/TPL ERROR ' + r.getResponseCode() + ': ' + r.getContentText());
  }
  try { return JSON.parse(r.getContentText()); } catch(_){ return { raw: r.getContentText() }; }
}


/**
 * Anexa un documento EXTRA al sobre como **PDF estático** (URL o Base64).
 * - mainDocToken: token del documento principal ya creado.
 * - name: nombre a mostrar del anexo.
 * - pdfUrlOrBase64: URL pública o string Base64 del PDF.
 * - isBase64: true si pdfUrlOrBase64 es Base64; false si es URL.
 * Devuelve el JSON de ZapSign (incluye token del extra).
 */
function _zapUploadExtraPdf_(mainDocToken, name, pdfUrlOrBase64, isBase64) {
  var tMain = String(mainDocToken || '').trim();
  if (!tMain) throw new Error('upload-extra-pdf: mainDocToken vacío');
  if (!pdfUrlOrBase64) throw new Error('upload-extra-pdf: faltan datos del PDF');

  var auth = _zapAuth_(); // { BASE, headers }
  var url  = auth.BASE + '/api/v1/docs/' + encodeURIComponent(tMain) + '/upload-extra-doc/';

  var body = { name: name || 'Autorización de descuento' };
  if (isBase64) body.base64_pdf = pdfUrlOrBase64;
  else          body.url_pdf    = pdfUrlOrBase64;

  var r = UrlFetchApp.fetch(url, {
    method: 'post',
    headers: auth.headers,
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });

  Logger.log('[ZAP] POST %s → %s | BODY: %s', url, r.getResponseCode(), (r.getContentText() || '').slice(0,400));
  if (r.getResponseCode() !== 200) {
    throw new Error('ZapSign EXTRA/PDF ERROR ' + r.getResponseCode() + ': ' + r.getContentText());
  }
  try { return JSON.parse(r.getContentText()); } catch(_){ return { raw: r.getContentText() }; }
}


/**
 * (Opcional) Define el **orden** de visualización/firma dentro del sobre.
 * - mainDocToken: token del documento principal.
 * - tokensInOrder: array con TODOS los tokens del sobre en el orden deseado
 *                  (p.ej., [tokenPrincipal, tokenExtra1, tokenExtra2])
 */
function _zapReorderEnvelope_(mainDocToken, tokensInOrder) {
  var tMain = String(mainDocToken || '').trim();
  if (!tMain) throw new Error('reorder: mainDocToken vacío');
  if (!Array.isArray(tokensInOrder) || !tokensInOrder.length) {
    throw new Error('reorder: tokensInOrder vacío');
  }

  var auth = _zapAuth_(); // { BASE, headers }
  var url  = auth.BASE + '/api/v1/docs/' + encodeURIComponent(tMain) + '/document-display-order/';

  var r = UrlFetchApp.fetch(url, {
    method: 'put',
    headers: auth.headers,
    payload: JSON.stringify({ document_display_order: tokensInOrder }),
    muteHttpExceptions: true
  });

  Logger.log('[ZAP] PUT %s → %s | BODY: %s', url, r.getResponseCode(), (r.getContentText() || '').slice(0,400));
  if (r.getResponseCode() !== 200) {
    throw new Error('ZapSign REORDER ERROR ' + r.getResponseCode() + ': ' + r.getContentText());
  }
}

/** Inspecciona un template y lista variables (inputs) para cross-check. */
function zapSignDebugTemplateVars(templateId) {
  const { BASE, headers } = _zapAuth_();
  const r = UrlFetchApp.fetch(`${BASE}/api/v1/templates/${templateId}/`, { headers, muteHttpExceptions: true });
  Logger.log(`[ZAP] GET TEMPLATE ${templateId} → ${r.getResponseCode()} | BODY: ${r.getContentText()}`);
  // La respuesta incluye: template_type (debe ser "docx") e "inputs": ["{{campo}}", ...]
}

/** Devuelve sign_url para la solicitud, usando hoja Signatures como caché.
    Si no existe, crea el doc desde el template DOCX y guarda el sign_url. */
function ensureSignUrlForSolicitud_(ss, P, solicitudId, loanId, signer, tplData) {
  const sh = ss.getSheetByName('Signatures') || ss.insertSheet('Signatures');
  if (sh.getLastRow() === 0) {
    sh.getRange(1,1,1,4).setValues([['solicitud_id','loan_id','sign_url','created_at']]);
  }

  // 1) Buscar en caché
  const rng = sh.getRange(2,1,Math.max(sh.getLastRow()-1,0), 3).getValues();
  for (let i=0; i<rng.length; i++) {
    const [sol, loan, url] = rng[i];
    if ((String(sol)===String(solicitudId)) || (loanId && String(loan)===String(loanId))) {
      if (url && String(url).startsWith('http')) {
        Logger.log(`[ZAP] Signatures cache hit → ${url}`);
        return url;
      }
    }
  }

  // 2) Crear desde DOCX dinámico (único camino para contrato)
  const templateId = String(P['CONTRACT_TEMPLATE_ID'] || '').trim();
  if (!templateId) throw new Error('CONTRACT_TEMPLATE_ID vacío en Parámetros.');
  const docName    = `Contrato RESUYA — ${solicitudId}`;
  const hook = String(P['SIGN_WEBHOOK_URL'] || '').trim();
  const res  = _zapCreateDoc_fromDocxTemplate_(templateId, docName, signer, tplData, hook);

  if (res.code < 200 || res.code >= 300) {
    throw new Error(`ZapSign DOCX ERROR ${res.code}: ${res.body}`);
  }

  const { signUrl, docId } = _zapExtractSignUrlOrId_(res.body);
  let finalUrl = signUrl;

  if (!finalUrl && docId) finalUrl = _zapGetDocSignUrlById_(docId);
  if (!finalUrl) throw new Error('No encontré sign_url en la respuesta de ZapSign.');

  // 3) Guardar en Signatures
  sh.appendRow([solicitudId, loanId || '', finalUrl, new Date()]);
  return finalUrl;
}

/* ==============================
 *    ⚠️ Endpoints legacy OFF
 * ==============================*/

/** NO USAR: /templates/<id>/documents – solo para flujos legacy (PDF). */
function zapSignCreateDocFromTemplate() {
  if (ZAPSIGN_DOCX_ONLY) {
    throw new Error('Endpoint legacy /templates/<id>/documents deshabilitado (DOCX-only).');
  }
  // (Si alguna vez necesitas reactivar, implementa aquí el flujo legacy)
}

/** =========================
 *  Back-compat: legacy → DOCX
 *  ========================= */

/**
 * Compat wrapper:
 *  - Algunas partes del proyecto todavía llaman a esta función “legacy”.
 *  - Ahora redirige al flujo DOCX dinámico (models/create-doc/).
 *  - Devuelve sign_url (o lanza con mensaje claro).
 */
function zs__createDocWithDataAndReturnSignUrl_(signerName, signerEmail, data, externalId) {
  // 1) Parametría
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const P  = (typeof _loadParamsDict_ === 'function') ? _loadParamsDict_(ss) : {};
  const TEMPLATE_ID = String(
    P['CONTRACT_TEMPLATE_ID'] ||
    P['CONTRACT_TEMPLATE_ID_PROD'] ||
    P['CONTRACT_TEMPLATE_ID_SANDBOX'] ||
    ''
  ).trim();
  if (!TEMPLATE_ID) throw new Error('CONTRACT_TEMPLATE_ID no definido en Parámetros.');

  // 2) Doc name + signer
  const extId = String(externalId || (data && (data.solicitud_id || data.solicitudId)) || '').trim();
  const docName = `Contrato RESUYA — ${extId || (signerName || 'Cliente')}`;
  const signer  = { name: (signerName || 'Cliente'), email: (signerEmail || '') };

  // 3) Crear DOCX dinámico (endpoint correcto)
  const res = _zapCreateDoc_fromDocxTemplate_(TEMPLATE_ID, docName, signer, data || {});
  Logger.log(`[ZAP LEGACY→DOCX] POST models/create-doc → HTTP ${res.code}`);

  if (res.code < 200 || res.code >= 300) {
    throw new Error(`ZapSign DOCX ERROR ${res.code}: ${res.body}`);
  }

  // 4) sign_url directo o por id
  const parsed = _zapExtractSignUrlOrId_(res.body);
  const url    = parsed.signUrl || _zapGetDocSignUrlById_(parsed.docId);
  if (!url) throw new Error('ZapSign OK pero sin sign_url utilizable.');
  return url;
}

/**
 * Otra firma legacy frecuente:
 *  - La reencaminamos al wrapper anterior con un mínimo de data (solicitud_id).
 */
function zs__createDocAndGetSignUrl_(signerName, signerEmail, solicitudId) {
  const data = solicitudId ? { solicitud_id: String(solicitudId) } : {};
  return zs__createDocWithDataAndReturnSignUrl_(signerName, signerEmail, data, solicitudId);
}
/** ---- Helpers para escribir en ambos portal_trigger ---- **/

/** Extrae el ID de un Spreadsheet a partir de su URL. */
function _sheetIdFromUrl_(url){
  var m = String(url||'').match(/\/d\/([a-zA-Z0-9-_]+)/);
  return m ? m[1] : '';
}

/** Escribe estado en portal_trigger de MAESTRO y PORTAL (si está configurado). */
function setPortalTriggerStatusAll_(solicitudId, newStatus){
  newStatus = String(newStatus||'').toUpperCase().trim();
  try {
    // MAESTRO (usa tu función existente)
    try { if (typeof setPortalTriggerStatus_ === 'function') setPortalTriggerStatus_(solicitudId, newStatus); } catch(e){ Logger.log('pt maestro: '+e); }

    // PORTAL (si Parametros tiene PORTAL_SPREADSHEET_ID o PORTAL_URL)
    var ssM = SpreadsheetApp.openById(MASTER_ID);
    var P   = (typeof _loadParamsDict_==='function') ? _loadParamsDict_(ssM) : {};
    var portalId = String(P['PORTAL_SPREADSHEET_ID'] || _sheetIdFromUrl_(P['PORTAL_URL'])).trim();
    if (!portalId) return;

    var ssP = SpreadsheetApp.openById(portalId);
    var sh  = ssP.getSheetByName('portal_trigger') || ssP.getSheetByName('PORTAL_TRIGGER');
    if (!sh || sh.getLastRow()<2) return;

    var vals = sh.getDataRange().getValues();
    var H    = vals[0].map(function(h){ return String(h||'').toLowerCase().trim(); });
    var iId  = H.indexOf('solicitud_id');
    var iSt  = H.indexOf('status');
    var iAc  = H.indexOf('action');     // compatibilidad
    var iUpd = H.indexOf('updated_at');

    if (iSt<0 && iAc<0){ iSt = H.length; sh.getRange(1,iSt+1).setValue('status'); }

    for (var r=1;r<vals.length;r++){
      if (String(vals[r][iId]).trim() === String(solicitudId).trim()){
        if (iSt>-1) sh.getRange(r+1, iSt+1).setValue(newStatus);
        if (iAc>-1) sh.getRange(r+1, iAc+1).setValue(newStatus);
        if (iUpd>-1) sh.getRange(r+1, iUpd+1).setValue(new Date());
        break;
      }
    }
  } catch(e){ Logger.log('portal_trigger both err: ' + e); }
}
function __logWebhookPing_(label, payload){
  try{
    var ss = SpreadsheetApp.openById(MASTER_ID);
    var sh = ss.getSheetByName('Webhook_Events') || ss.insertSheet('Webhook_Events');
    if (sh.getLastRow() === 0) sh.appendRow(['ts','label','payload']);
    sh.appendRow([new Date(), String(label||''), JSON.stringify(payload||{})]);
  }catch(_){}
}


