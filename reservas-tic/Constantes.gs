// ============================================================
// Sistema de Reservas de Espacios TIC — IES Murillo
// ============================================================

const SHEETS = {
  ESPACIOS:        'Espacios',
  RESERVAS:        'Reservas',
  PERIODOS:        'Periodos',
  CONFIGURACION:   'Configuracion',
  ADMINISTRADORES: 'Administradores',
  FESTIVOS:        'Festivos',
  PROFESORES:      'Profesores'
};

const ESTADOS = {
  PENDIENTE: 'pendiente',
  APROBADA:  'aprobada',
  RECHAZADA: 'rechazada',
  CANCELADA: 'cancelada'
};

function getSpreadsheetId() {
  return PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
}

function getSpreadsheet() {
  const id = getSpreadsheetId();
  if (!id) throw new Error('Sistema no inicializado. Ejecuta inicializarSistema() primero.');
  return SpreadsheetApp.openById(id);
}
