function doGet() {
  const email = Session.getActiveUser().getEmail();
  if (!email) {
    return HtmlService.createHtmlOutput(
      '<h2 style="font-family:sans-serif;color:#d32f2f">Acceso denegado.</h2>' +
      '<p style="font-family:sans-serif">Debes acceder con tu cuenta corporativa del IES.</p>'
    );
  }

  // Check whitelist early so we can show a friendly page instead of a JS error
  try {
    getCurrentUser();
  } catch(e) {
    if (String(e.message).startsWith('ACCESO_DENEGADO:')) {
      return HtmlService.createHtmlOutput(
        '<div style="font-family:sans-serif;max-width:480px;margin:80px auto;text-align:center">' +
        '<h2 style="color:#d32f2f">Acceso no autorizado</h2>' +
        '<p>Tu cuenta <strong>' + email + '</strong> no está en la lista de profesores autorizados.</p>' +
        '<p>Contacta con el coordinador TIC para solicitar acceso.</p>' +
        '</div>'
      );
    }
    // Any other error (e.g. sheet not yet initialized) — let the app load and handle it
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
