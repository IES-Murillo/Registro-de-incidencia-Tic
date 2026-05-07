function getCurrentUser() {
  const email = Session.getActiveUser().getEmail();
  if (!email) throw new Error('No autenticado');

  const ss = getSpreadsheet();

  // Check admins
  const adminSheet = ss.getSheetByName(SHEETS.ADMINISTRADORES);
  const lastAdminRow = adminSheet.getLastRow();
  const admins = lastAdminRow > 1
    ? adminSheet.getRange(2, 1, lastAdminRow - 1, 1).getValues().flat()
        .map(e => String(e).toLowerCase().trim()).filter(Boolean)
    : [];

  const esAdmin = admins.includes(email.toLowerCase());

  // Non-admins must be in the Profesores whitelist (if it exists and has entries)
  if (!esAdmin) {
    const profSheet = ss.getSheetByName(SHEETS.PROFESORES);
    if (profSheet) {
      const lastProfRow = profSheet.getLastRow();
      if (lastProfRow > 1) {
        // columns: email(0), nombre(1), activo(2)
        const profRows = profSheet.getRange(2, 1, lastProfRow - 1, 3).getValues()
          .filter(r => r[0]);
        const match = profRows.find(r => String(r[0]).toLowerCase().trim() === email.toLowerCase());
        if (!match) {
          throw new Error('ACCESO_DENEGADO: Tu cuenta no está autorizada. Contacta con el coordinador TIC.');
        }
        if (!match[2]) {
          throw new Error('ACCESO_DENEGADO: Tu cuenta está desactivada. Contacta con el coordinador TIC.');
        }
      }
      // If sheet exists but has no rows → open access (initial setup)
    }
    // If sheet doesn't exist → open access (compatibility while setting up)
  }

  const nombre = email.split('@')[0].replace(/\./g, ' ');

  return {
    email:   email.toLowerCase(),
    nombre:  nombre.charAt(0).toUpperCase() + nombre.slice(1),
    esAdmin
  };
}

function verificarAdmin() {
  const user = getCurrentUser();
  if (!user.esAdmin) throw new Error('Acceso denegado: se requieren permisos de administrador.');
  return user;
}
