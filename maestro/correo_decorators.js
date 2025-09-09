function testRetanqueoMeta(){
  const id = 'ANDRES_FELIPE_KLOSS_0987'; // un Solicitud_ID real con saldo/activo
  const meta = retanqueoMeta_(id);
  Logger.log(JSON.stringify(meta, null, 2));
}
function testDecorateSubject(){
  const id = 'ANDRES_FELIPE_KLOSS_0987'; // ID real
  const base = 'Resuya | Préstamo aprobado';
  const out  = _decorateSubjectWithRetanqueo_(base, id);
  Logger.log('Subject decorado: ' + out);
}

function testBadge(){
  const id = 'ANDRES_FELIPE_KLOSS_0987'; // ID real
  const badge = _retanqueoBadge_(id);
  Logger.log('Badge: ' + badge);
}
