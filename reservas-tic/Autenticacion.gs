function getCurrentUser() {
  const email = Session.getActiveUser().getEmail();
  if (!email) throw new Error('No autenticado');

  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.ADMINISTRADORES);
  const lastRow = sheet.getLastRow();
  const admins = lastRow > 1
    ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(e => String(e).toLowerCase().trim())
    : [];

  const nombre = email.split('@')[0].replace(/\./g, ' ');

  return {
    email:   email.toLowerCase(),
    nombre:  nombre.charAt(0).toUpperCase() + nombre.slice(1),
    esAdmin: admins.includes(email.toLowerCase())
  };
}

function verificarAdmin() {
  const user = getCurrentUser();
  if (!user.esAdmin) throw new Error('Acceso denegado: se requieren permisos de administrador.');
  return user;
}
