function normalizarFecha(valor) {
  if (!valor) return '';
  if (valor instanceof Date) {
    return Utilities.formatDate(valor, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(valor).substring(0, 10);
}

function formatDate(date) {
  const d = date instanceof Date ? date : new Date(date);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function generarId() {
  return Date.now().toString(36) + Math.random().toString(36).substring(2, 7);
}

// Devuelve el lunes de la semana a la que pertenece la fecha dada
function lunesDeSemana(fecha) {
  const d = new Date(fecha);
  const dia = d.getDay(); // 0=dom, 1=lun...
  const diff = dia === 0 ? -6 : 1 - dia;
  d.setDate(d.getDate() + diff);
  return d;
}
