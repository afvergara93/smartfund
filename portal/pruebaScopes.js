function pruebaScopes() {
  // 1) document scope
  DocumentApp.openById(CONTRACT_TEMPLATE_ID);
  // 2) drive scope
  DriveApp.getFileById(CONTRACT_TEMPLATE_ID);
  // 3) sheets scope
  SpreadsheetApp.getActive().getSheets()[0].getName();
  // 4) gmail scope
  GmailApp.sendEmail(Session.getActiveUser().getEmail(),
    'Test Scopes OK', '👍');
  Logger.log('Scopes autorizados');
}
