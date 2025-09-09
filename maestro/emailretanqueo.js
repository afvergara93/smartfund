function _decorateSubjectWithRetanqueo_(baseSubject, solicitudId){
  const meta = retanqueoMeta_(solicitudId);
  return baseSubject + (meta && meta.subjectSuffix ? meta.subjectSuffix : '');
}
function _retanqueoBadge_(solicitudId){
  const meta = retanqueoMeta_(solicitudId);
  return (meta && meta.label) ? ' · ' + meta.label : '';
}