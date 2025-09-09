function doGet(e){
  try{
    const p = (e && e.parameter) || {};
    if (p.ping) return HtmlService.createHtmlOutput('ok');

    // ¿viene con intención de firmar? (sign=1 / action=sign / 'sign' presente)
    const wantsSign =
      String(p.sign || '').toLowerCase() === '1' ||
      String(p.action || '').toLowerCase() === 'sign' ||
      Object.prototype.hasOwnProperty.call(p, 'sign');

    const loanId      = String(p.loanId      || p.loan_id      || '').trim();
    const solicitudId = String(p.solicitudId || p.solicitud_id || '').trim();

    // Endpoint vivo sin acción ni identificadores: simple "OK"
    if (!wantsSign && !loanId && !solicitudId) {
      return HtmlService.createHtmlOutput('<p>ResuYa – backend OK</p>');
    }

    // Aceptamos que llegue solo uno de los dos (antes pedías ambos)
    if (!loanId && !solicitudId) {
      return HtmlService.createHtmlOutput('<h3>Faltan parámetros: loanId o solicitudId</h3>');
    }

    const ss = SpreadsheetApp.openById(MASTER_ID);
    const P  = (typeof _loadParamsDict_ === 'function') ? _loadParamsDict_(ss) : {};

    // 1) Buscar en hojas (Signatures → Loans), tomando SIEMPRE el registro más reciente
    let signUrl = getSignUrlFromSheets_(ss, solicitudId, loanId);

    // 2) Si no hay, intentar generador propio (si existe) — típicamente también lee de Signatures
    if (!/^https?:\/\//i.test(signUrl || '')) {
      if (typeof buildSignUrl_ === 'function') {
        try { signUrl = buildSignUrl_(P, loanId, solicitudId) || ''; } catch(_) {}
      }
    }

    // 3) Validaciones finales: nunca redirigir a Drive/Docs
    const isDrive = u => /(?:docs|drive)\.google\.com/i.test(String(u||''));
    const isHttp  = u => /^https?:\/\//i.test(String(u||''));
    if (!isHttp(signUrl) || isDrive(signUrl)) {
      // Página amable sin exponer Portal/Drive al cliente
      const msg =
        '<div style="font-family:Arial,sans-serif;max-width:560px;margin:40px auto">' +
        '<h2>No encontramos tu enlace de firma</h2>' +
        '<p>Solicitud: <b>'+esc_(solicitudId || '—')+'</b><br>Préstamo: <b>'+esc_(loanId || '—')+'</b></p>' +
        '<p>Por favor contacta a tu empresa o a soporte de ResuYa para que habiliten el enlace de firma.</p>' +
        '</div>';
      return HtmlService.createHtmlOutput(msg).setTitle('Firma no disponible');
    }

    // 4) Redirigir a la URL de firma válida (ZapSign u otro proveedor externo)
    const html = HtmlService.createHtmlOutput(
      '<meta http-equiv="refresh" content="0;url=' + esc_(signUrl) + '">' +
      '<p>Redirigiendo a la plataforma de firma… Si no avanza, <a href="'+esc_(signUrl)+'">haz clic aquí</a>.</p>'
    ).setTitle('Firma digital');
    html.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    return html;

  } catch (err) {
    return HtmlService.createHtmlOutput('<pre>'+esc_(String(err && err.message || err))+'</pre>');
  }
}

/** Busca primero en Signatures (por solicitud_id / loan_id) y luego en Loans.sign_url.
 *  Retorna SIEMPRE el match más reciente (última fila), y nunca un link de Google Drive/Docs.
 */
function getSignUrlFromSheets_(ss, solicitudId, loanId){
  const isHttp  = u => /^https?:\/\//i.test(String(u||''));
  const isDrive = u => /(?:docs|drive)\.google\.com/i.test(String(u||''));
  const clean   = u => String(u || '').trim();

  // ---- Signatures (de abajo hacia arriba = más reciente)
  const shS = ss.getSheetByName('Signatures');
  if (shS && shS.getLastRow() >= 2) {
    const vals = shS.getDataRange().getValues();
    const hdr  = vals[0].map(h => String(h || '').toLowerCase().trim());
    const iSol = hdr.indexOf('solicitud_id');
    const iLoan= hdr.indexOf('loan_id');
    const iUrl = hdr.findIndex(h => /^(sign(_)?url|zapsign.*url|firma.*url)$/.test(h));
    if (iUrl > -1) {
      for (let r = vals.length - 1; r >= 1; r--) {
        const hitSol  = solicitudId && iSol  > -1 && String(vals[r][iSol]).trim()  === solicitudId;
        const hitLoan = loanId      && iLoan > -1 && String(vals[r][iLoan]).trim() === loanId;
        if (hitSol || hitLoan) {
          const u = clean(vals[r][iUrl]);
          if (isHttp(u) && !isDrive(u)) return u;
        }
      }
    }
  }

  // ---- Loans (de abajo hacia arriba)
  const shL = ss.getSheetByName('Loans');
  if (shL && shL.getLastRow() >= 2) {
    const v = shL.getDataRange().getValues();
    const h = v[0].map(x => String(x || '').toLowerCase().trim());
    const iSol = h.indexOf('solicitud_id');
    const iLoan= h.indexOf('loan_id');
    const iUrl = h.findIndex(x => /^(sign(_)?url|zapsign.*url|firma.*url)$/.test(x));
    if (iUrl > -1) {
      for (let r = v.length - 1; r >= 1; r--) {
        const hitSol  = solicitudId && iSol  > -1 && String(v[r][iSol]).trim()  === solicitudId;
        const hitLoan = loanId      && iLoan > -1 && String(v[r][iLoan]).trim() === loanId;
        if (hitSol || hitLoan) {
          const u = clean(v[r][iUrl]);
          if (isHttp(u) && !isDrive(u)) return u;
        }
      }
    }
  }

  return '';
}

function esc_(s){ return String(s || '').replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])); }
