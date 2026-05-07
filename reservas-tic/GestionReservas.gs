// Columnas hoja Reservas (0-indexed):
// 0:id  1:espacioId  2:espacioNombre  3:profesorEmail  4:profesorNombre
// 5:titulo  6:descripcion  7:fecha  8:periodoInicio  9:periodoFin
// 10:esRecurrente  11:patronRecurrencia(JSON)  12:fechaFinRecurrencia
// 13:grupoRecurrencia  14:estado  15:comentarioAdmin  16:fechaCreacion
// 17:googleCalendarEventId

// ── Festivos ───────────────────────────────────────────────

function getFestivos() {
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.FESTIVOS);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues()
    .filter(r => r[0])
    .map(r => ({
      fecha:       normalizarFecha(r[0]),
      descripcion: r[1] || '',
      tipo:        r[2] || 'festivo'
    }));
}

function esFestivo(fecha) {
  return getFestivos().some(f => f.fecha === fecha);
}

// ── Períodos y configuración ───────────────────────────────

function getPeriodos() {
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.PERIODOS);
  if (sheet.getLastRow() < 2) return [];

  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues()
    .filter(r => r[0] && r[4]) // activo
    .map(r => ({
      id:         Number(r[0]),
      nombre:     r[1],
      horaInicio: r[2],
      horaFin:    r[3],
      activo:     !!r[4]
    }));
}

function getConfiguracion() {
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.CONFIGURACION);
  if (sheet.getLastRow() < 2) return {};

  const config = {};
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues()
    .forEach(r => { if (r[0]) config[r[0]] = r[1] instanceof Date ? normalizarFecha(r[1]) : String(r[1]); });
  return config;
}

// ── Lectura de reservas ────────────────────────────────────

function rowToReserva(r) {
  let patron = null;
  try { patron = r[11] ? JSON.parse(r[11]) : null; } catch(e) {}
  return {
    id:                    String(r[0]),
    espacioId:             String(r[1]),
    espacioNombre:         r[2],
    profesorEmail:         r[3],
    profesorNombre:        r[4],
    titulo:                r[5],
    descripcion:           r[6],
    fecha:                 normalizarFecha(r[7]),
    periodoInicio:         Number(r[8]),
    periodoFin:            Number(r[9]),
    esRecurrente:          !!r[10],
    patronRecurrencia:     patron,
    fechaFinRecurrencia:   normalizarFecha(r[12]),
    grupoRecurrencia:      String(r[13] || ''),
    estado:                r[14],
    comentarioAdmin:       r[15] || '',
    fechaCreacion:         r[16] instanceof Date ? normalizarFecha(r[16]) : String(r[16] || ''),
    googleCalendarEventId: String(r[17] || '')
  };
}

function aplicaRecurrencia(r, fechaTarget) {
  const origen = normalizarFecha(r[7]);
  const finRec = normalizarFecha(r[12]);
  if (!r[10] || !r[11] || !finRec) return false;
  if (fechaTarget < origen || fechaTarget > finRec)  return false;

  const diaSemana = new Date(fechaTarget + 'T12:00:00').getDay();
  try {
    const patron = typeof r[11] === 'string' ? JSON.parse(r[11]) : r[11];
    return Array.isArray(patron.diasSemana) && patron.diasSemana.includes(diaSemana);
  } catch(e) { return false; }
}

function todosLosRows() {
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.RESERVAS);
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 18).getValues()
    .filter(r => r[0]);
}

function getReservasPorFecha(fecha) {
  return todosLosRows()
    .filter(r => {
      if (r[14] === ESTADOS.CANCELADA || r[14] === ESTADOS.RECHAZADA) return false;
      const fRow = normalizarFecha(r[7]);
      return r[10] ? aplicaRecurrencia(r, fecha) : fRow === fecha;
    })
    .map(r => { const rv = rowToReserva(r); rv.fechaEfectiva = fecha; return rv; });
}

function getReservasPorSemana(fechaInicio, fechaFin) {
  const filas = todosLosRows().filter(r =>
    r[14] !== ESTADOS.CANCELADA && r[14] !== ESTADOS.RECHAZADA
  );

  // Construir lista de fechas lun-vie en el rango
  const fechas = [];
  const d = new Date(fechaInicio + 'T12:00:00');
  const fin = new Date(fechaFin + 'T12:00:00');
  while (d <= fin) {
    const dia = d.getDay();
    if (dia >= 1 && dia <= 5) fechas.push(formatDate(d));
    d.setDate(d.getDate() + 1);
  }

  const resultado = [];
  filas.forEach(r => {
    if (!r[10]) {
      const f = normalizarFecha(r[7]);
      if (fechas.includes(f)) {
        const rv = rowToReserva(r); rv.fechaEfectiva = f; resultado.push(rv);
      }
    } else {
      fechas.forEach(f => {
        if (aplicaRecurrencia(r, f)) {
          const rv = rowToReserva(r); rv.fechaEfectiva = f; resultado.push(rv);
        }
      });
    }
  });
  return resultado;
}

function getMisReservas() {
  const user = getCurrentUser();
  return todosLosRows()
    .filter(r => String(r[3]).toLowerCase() === user.email && r[14] !== ESTADOS.CANCELADA)
    .map(rowToReserva)
    .sort((a, b) => (b.fecha > a.fecha ? 1 : -1));
}

// ── Creación ───────────────────────────────────────────────

function crearReserva(data) {
  const user    = getCurrentUser();
  const espacio = getEspacioById(data.espacioId);
  if (!espacio) throw new Error('Espacio no encontrado');

  // Block holidays
  if (esFestivo(data.fecha)) {
    throw new Error('No se pueden hacer reservas en días festivos o no lectivos.');
  }

  const periodoInicio = Number(data.periodoInicio);
  const periodoFin    = Number(data.periodoFin);
  if (periodoFin < periodoInicio) throw new Error('El período fin debe ser ≥ al período inicio');

  const numPeriodos        = periodoFin - periodoInicio + 1;
  const requiereAprobacion = data.esRecurrente || numPeriodos > 1 || espacio.requiereAprobacionSiempre;
  const estado             = requiereAprobacion ? ESTADOS.PENDIENTE : ESTADOS.APROBADA;

  const conflictos = verificarConflictos(data, null);
  if (conflictos.length > 0) {
    throw new Error(
      'Conflicto: "' + conflictos[0].titulo + '" ya tiene reservado ese espacio en esa franja.'
    );
  }

  const id               = generarId();
  const grupoRecurrencia = data.esRecurrente ? id : '';
  const diaSemana        = new Date(data.fecha + 'T12:00:00').getDay();
  const patron           = data.esRecurrente ? JSON.stringify({ diasSemana: [diaSemana] }) : '';

  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.RESERVAS);

  // Create calendar event immediately only for auto-approved reservations
  let calEventId = '';
  if (estado === ESTADOS.APROBADA) {
    const reservaTemp = {
      fecha: data.fecha, periodoInicio, periodoFin,
      titulo: data.titulo, descripcion: data.descripcion || '',
      profesorNombre: user.nombre,
      esRecurrente: !!data.esRecurrente,
      fechaFinRecurrencia: data.fechaFinRecurrencia || ''
    };
    try { calEventId = crearEventoGoogleCalendar(reservaTemp, espacio); } catch(e) { Logger.log(e); }
  }

  sheet.appendRow([
    id, data.espacioId, espacio.nombre,
    user.email, user.nombre,
    data.titulo, data.descripcion || '',
    data.fecha, periodoInicio, periodoFin,
    !!data.esRecurrente, patron, data.fechaFinRecurrencia || '',
    grupoRecurrencia, estado, '',
    new Date(), calEventId
  ]);

  try { notificarCreacionReserva(user, espacio, data, estado, periodoInicio, periodoFin); } catch(e) { Logger.log(e); }
  if (requiereAprobacion) {
    try { notificarAdminPendiente(user, espacio, data, periodoInicio, periodoFin); } catch(e) { Logger.log(e); }
  }

  return {
    success: true, id, estado, requiereAprobacion,
    mensaje: requiereAprobacion
      ? 'Reserva creada. Pendiente de aprobación del coordinador TIC.'
      : 'Reserva confirmada.'
  };
}

// ── Conflictos ─────────────────────────────────────────────

function verificarConflictos(data, excludeId) {
  const filas = todosLosRows().filter(r => {
    if (!r[0]) return false;
    if (excludeId && String(r[0]) === String(excludeId)) return false;
    if (String(r[1]) !== String(data.espacioId)) return false;
    if (r[14] === ESTADOS.CANCELADA || r[14] === ESTADOS.RECHAZADA) return false;
    return true;
  });

  const pIni  = Number(data.periodoInicio);
  const pFin  = Number(data.periodoFin);
  const fecha = data.fecha;
  const diaSemana = new Date(fecha + 'T12:00:00').getDay();
  const conflictos = [];

  filas.forEach(r => {
    const rPIni = Number(r[8]);
    const rPFin = Number(r[9]);

    // Sin solapamiento de períodos → no hay conflicto
    if (pFin < rPIni || pIni > rPFin) return;

    const esRecNueva    = !!data.esRecurrente;
    const esRecExistente = !!r[10];

    if (!esRecNueva && !esRecExistente) {
      if (normalizarFecha(r[7]) === fecha) conflictos.push(rowToReserva(r));

    } else if (!esRecNueva && esRecExistente) {
      if (aplicaRecurrencia(r, fecha)) conflictos.push(rowToReserva(r));

    } else if (esRecNueva && !esRecExistente) {
      // ¿La fecha de la reserva existente caería bajo la nueva recurrente?
      const fExistente = normalizarFecha(r[7]);
      const finNueva   = data.fechaFinRecurrencia || '';
      if (fExistente >= fecha && (!finNueva || fExistente <= finNueva)) {
        const diaExistente = new Date(fExistente + 'T12:00:00').getDay();
        if (diaExistente === diaSemana) conflictos.push(rowToReserva(r));
      }

    } else {
      // Ambas recurrentes: mismo día de semana + rango solapado
      try {
        const patronExistente = typeof r[11] === 'string' ? JSON.parse(r[11]) : r[11];
        if (patronExistente.diasSemana.includes(diaSemana)) {
          const inicioExistente = normalizarFecha(r[7]);
          const finExistente    = normalizarFecha(r[12]);
          const finNueva        = data.fechaFinRecurrencia || '';
          if (!(finNueva < inicioExistente || fecha > finExistente)) {
            conflictos.push(rowToReserva(r));
          }
        }
      } catch(e) {}
    }
  });

  return conflictos;
}

// ── Cancelación ────────────────────────────────────────────

function cancelarReserva(id) {
  const user   = getCurrentUser();
  const ss     = getSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.RESERVAS);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      if (String(values[i][3]).toLowerCase() !== user.email && !user.esAdmin) {
        throw new Error('Solo puedes cancelar tus propias reservas');
      }
      sheet.getRange(i + 1, 15).setValue(ESTADOS.CANCELADA);
      // Remove calendar event if present
      const calEventId = String(values[i][17] || '');
      if (calEventId) try { eliminarEventoCalendario(calEventId); } catch(e) { Logger.log(e); }
      return { success: true };
    }
  }
  throw new Error('Reserva no encontrada');
}

function cancelarGrupoRecurrencia(grupoId) {
  const user   = getCurrentUser();
  const ss     = getSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.RESERVAS);
  const values = sheet.getDataRange().getValues();
  let count    = 0;

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][13]) === String(grupoId)) {
      if (String(values[i][3]).toLowerCase() !== user.email && !user.esAdmin) {
        throw new Error('Solo puedes cancelar tus propias reservas');
      }
      sheet.getRange(i + 1, 15).setValue(ESTADOS.CANCELADA);
      const calEventId = String(values[i][17] || '');
      if (calEventId) try { eliminarEventoCalendario(calEventId); } catch(e) { Logger.log(e); }
      count++;
    }
  }
  if (!count) throw new Error('Grupo no encontrado');
  return { success: true };
}
