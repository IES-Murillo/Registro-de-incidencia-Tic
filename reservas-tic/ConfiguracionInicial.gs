/**
 * PRIMER PASO: Ejecuta esta función UNA sola vez desde el editor de Apps Script.
 * Crea la hoja de cálculo y configura el sistema.
 */
function inicializarSistema() {
  const ss = SpreadsheetApp.create('Reservas TIC - IES Murillo');
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());

  _crearHojaConfiguracion(ss);
  _crearHojaEspacios(ss);
  _crearHojaPeriodos(ss);
  _crearHojaReservas(ss);
  _crearHojaAdministradores(ss);

  // Eliminar la hoja por defecto
  const hoja1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (hoja1) ss.deleteSheet(hoja1);

  const url = ss.getUrl();
  Logger.log('=== SISTEMA INICIALIZADO ===');
  Logger.log('Spreadsheet ID: ' + ss.getId());
  Logger.log('URL: ' + url);
  Logger.log('IMPORTANTE: Configura el email del coordinador TIC en la hoja "Configuracion"');

  return { spreadsheetId: ss.getId(), url };
}

function _fmtHoja(sheet, color) {
  const last = Math.max(sheet.getLastColumn(), 2);
  sheet.getRange(1, 1, 1, last)
    .setBackground(color)
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
}

function _crearHojaConfiguracion(ss) {
  const sheet = ss.insertSheet(SHEETS.CONFIGURACION);
  sheet.getRange(1, 1, 1, 2).setValues([['parametro', 'valor']]);
  sheet.getRange(2, 1, 5, 2).setValues([
    ['cursoAcademico',  '2025-2026'],
    ['fechaInicioCurso','2025-09-08'],
    ['fechaFinCurso',   '2026-06-20'],
    ['adminEmail',      ''],      // ← rellenar con email del coordinador TIC
    ['nombreIES',       'IES Murillo']
  ]);
  _fmtHoja(sheet, '#1a73e8');
}

function _crearHojaEspacios(ss) {
  const sheet   = ss.insertSheet(SHEETS.ESPACIOS);
  const headers = ['id','nombre','tipo','planta','capacidad','descripcion','requiereAprobacionSiempre','activo'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  const base = Date.now();
  const filas = [
    [base+'1', 'Carro Portátiles Planta 1', 'carro',         '1ª planta', 15,  'Carro de portátiles — 1ª planta',          false, true],
    [base+'2', 'Carro Portátiles Planta 2', 'carro',         '2ª planta', 15,  'Carro de portátiles — 2ª planta',          false, true],
    [base+'3', 'Carro Portátiles Planta 3', 'carro',         '3ª planta', 15,  'Carro de portátiles — 3ª planta',          false, true],
    [base+'4', 'Aula TIC 1',                'aula-tic',      '',          30,  'Aula de informática con equipos fijos',    false, true],
    [base+'5', 'Aula TIC 2',                'aula-tic',      '',          30,  'Segunda aula de informática',              false, true],
    [base+'6', 'Salón de Actos',            'salon',         '',          200, 'Salón de actos principal',                 true,  true],
    [base+'7', 'Sala de Radio',             'radio',         '',          10,  'Sala de grabación y radio escolar',        true,  true],
    [base+'8', 'Sala de Audiovisuales',     'audiovisuales', '',          40,  'Sala de proyecciones y audiovisuales',     true,  true],
  ];
  sheet.getRange(2, 1, filas.length, headers.length).setValues(filas);
  _fmtHoja(sheet, '#34a853');
}

function _crearHojaPeriodos(ss) {
  const sheet   = ss.insertSheet(SHEETS.PERIODOS);
  const headers = ['id','nombre','horaInicio','horaFin','activo'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  const periodos = [
    [1, '1ª hora',  '08:00', '09:00', true],
    [2, '2ª hora',  '09:00', '10:00', true],
    [3, '3ª hora',  '10:00', '11:00', true],
    [4, '4ª hora',  '11:30', '12:30', true],
    [5, '5ª hora',  '12:30', '13:30', true],
    [6, '6ª hora',  '13:30', '14:30', true],
  ];
  sheet.getRange(2, 1, periodos.length, headers.length).setValues(periodos);
  _fmtHoja(sheet, '#fbbc04');
}

function _crearHojaReservas(ss) {
  const sheet   = ss.insertSheet(SHEETS.RESERVAS);
  const headers = [
    'id','espacioId','espacioNombre','profesorEmail','profesorNombre',
    'titulo','descripcion','fecha','periodoInicio','periodoFin',
    'esRecurrente','patronRecurrencia','fechaFinRecurrencia','grupoRecurrencia',
    'estado','comentarioAdmin','fechaCreacion'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  _fmtHoja(sheet, '#ea4335');
  sheet.setFrozenColumns(1);
  sheet.setColumnWidth(1, 160);
}

function _crearHojaAdministradores(ss) {
  const sheet = ss.insertSheet(SHEETS.ADMINISTRADORES);
  sheet.getRange(1, 1, 1, 2).setValues([['email', 'nombre']]);
  const email = Session.getActiveUser().getEmail();
  const nombre = email.split('@')[0];
  sheet.getRange(2, 1, 1, 2).setValues([[email, nombre]]);
  _fmtHoja(sheet, '#9c27b0');
}
