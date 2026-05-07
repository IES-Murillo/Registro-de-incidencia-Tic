function doGet() {
  const email = Session.getActiveUser().getEmail();
  if (!email) {
    return HtmlService.createHtmlOutput(
      '<h2 style="font-family:sans-serif;color:#d32f2f">Acceso denegado.</h2>' +
      '<p style="font-family:sans-serif">Debes acceder con tu cuenta corporativa del IES.</p>'
    );
  }

  const tmpl = HtmlService.createTemplateFromFile('Index');
  return tmpl.evaluate()
    .setTitle('Reservas de Espacios TIC')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
