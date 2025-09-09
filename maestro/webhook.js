// ✅ Probar el webhook con GET:
//   a) /exec?payload={...JSON...}
//   b) /exec?event=document.completed&external_id=SID&cliente_email=mail@dominio.com
//   (si usas SECRET, añade &secret=TU_SECRET)
function doGet(e){
  try{
    var qp = (e && e.parameter) || {};
    if (qp.payload) {
      // Modo (a): ya viene JSON en 'payload'
      e.postData = { contents: qp.payload };
    } else {
      // Modo (b): construir JSON a partir de los query params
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

