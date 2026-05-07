function getReservasPendientes() {
  verificarAdmin();
  return todosLosRows()
    .filter(r => r[14] === ESTADOS.PENDIENTE)
    .map(rowToReserva)
    .sort((a, b) => (a.fechaCreacion < b.fechaCreacion ? -1 : 1));
}

function getTodasReservas(filtros) {
  verificarAdmin();
  let reservas = todosLosRows().map(rowToReserva);
  if (filtros) {
    if (filtros.estado)    reservas = reservas.filter(r => r.estado    === filtros.estado);
    if (filtros.espacioId) reservas = reservas.filter(r => r.espacioId === String(filtros.espacioId));
    if (filtros.email)     reservas = reservas.filter(r => r.profesorEmail === filtros.email);
  }
  return reservas.sort((a, b) => (b.fechaCreacion > a.fechaCreacion ? 1 : -1));
}

function aprobarReserva(id, comentario) {
  verificarAdmin();
  return _cambiarEstado(id, ESTADOS.APROBADA, comentario || '');
}

function rechazarReserva(id, comentario) {
  verificarAdmin();
  if (!comentario || !comentario.trim()) throw new Error('Indica el motivo del rechazo');
  return _cambiarEstado(id, ESTADOS.RECHAZADA, comentario);
}

function _cambiarEstado(id, nuevoEstado, comentario) {
  const ss     = getSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.RESERVAS);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.getRange(i + 1, 15).setValue(nuevoEstado);
      sheet.getRange(i + 1, 16).setValue(comentario);

      const r = rowToReserva(values[i]);
      r.estado = nuevoEstado;
      r.comentarioAdmin = comentario;

      // Google Calendar hooks
      if (nuevoEstado === ESTADOS.APROBADA) {
        try {
          const espacio = getEspacioById(r.espacioId);
          if (espacio) {
            const calEventId = crearEventoGoogleCalendar(r, espacio);
            if (calEventId) sheet.getRange(i + 1, 18).setValue(calEventId);
          }
        } catch(e) { Logger.log('Cal create error: ' + e); }

      } else if (nuevoEstado === ESTADOS.RECHAZADA) {
        const calEventId = String(values[i][17] || '');
        if (calEventId) try { eliminarEventoCalendario(calEventId); } catch(e) { Logger.log(e); }
      }

      try { notificarCambioEstado(r); } catch(e) { Logger.log(e); }
      return { success: true };
    }
  }
  throw new Error('Reserva no encontrada');
}

// ── Administradores ────────────────────────────────────────

function getAdministradores() {
  verificarAdmin();
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.ADMINISTRADORES);
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues()
    .filter(r => r[0])
    .map(r => ({ email: r[0], nombre: r[1] }));
}

function agregarAdministrador(email, nombre) {
  verificarAdmin();
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.ADMINISTRADORES);
  sheet.appendRow([email.toLowerCase().trim(), nombre]);
  return { success: true };
}

function eliminarAdministrador(email) {
  verificarAdmin();
  const ss     = getSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.ADMINISTRADORES);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).toLowerCase() === email.toLowerCase()) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  throw new Error('Administrador no encontrado');
}

// ── Períodos ────────────────────────────────────────────────

function guardarPeriodos(periodos) {
  verificarAdmin();
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.PERIODOS);
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).clearContent();
  }
  periodos.forEach((p, i) => {
    sheet.getRange(i + 2, 1, 1, 5).setValues([[
      p.id || i + 1, p.nombre, p.horaInicio, p.horaFin, !!p.activo
    ]]);
  });
  return { success: true };
}

// ── Configuración ──────────────────────────────────────────

function actualizarConfiguracion(config) {
  verificarAdmin();
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.CONFIGURACION);
  const data  = sheet.getDataRange().getValues();

  Object.entries(config).forEach(([key, value]) => {
    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === key) {
        sheet.getRange(i + 1, 2).setValue(value);
        found = true; break;
      }
    }
    if (!found) sheet.appendRow([key, value]);
  });
  return { success: true };
}

// ── Festivos ────────────────────────────────────────────────

function getFestivosByAdmin() {
  verificarAdmin();
  return getFestivos();
}

function agregarFestivo(fecha, descripcion, tipo) {
  verificarAdmin();
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.FESTIVOS);
  // Avoid duplicates
  if (sheet.getLastRow() > 1) {
    const existing = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat()
      .map(v => normalizarFecha(v));
    if (existing.includes(fecha)) throw new Error('Ya existe un festivo para esa fecha.');
  }
  sheet.appendRow([fecha, descripcion || '', tipo || 'festivo']);
  return { success: true };
}

function eliminarFestivo(fecha) {
  verificarAdmin();
  const ss     = getSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.FESTIVOS);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (normalizarFecha(values[i][0]) === fecha) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  throw new Error('Festivo no encontrado');
}

// ── Profesores ─────────────────────────────────────────────

function getProfesores() {
  verificarAdmin();
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.PROFESORES);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues()
    .filter(r => r[0])
    .map(r => ({
      email:     String(r[0]).toLowerCase().trim(),
      nombre:    r[1] || '',
      activo:    !!r[2],
      fechaAlta: r[3] instanceof Date ? normalizarFecha(r[3]) : String(r[3] || '')
    }));
}

function agregarProfesor(email, nombre) {
  verificarAdmin();
  const emailN = email.toLowerCase().trim();
  const ss     = getSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.PROFESORES);
  if (sheet.getLastRow() > 1) {
    const existing = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat()
      .map(e => String(e).toLowerCase().trim());
    if (existing.includes(emailN)) throw new Error('Ese email ya está en la lista.');
  }
  sheet.appendRow([emailN, nombre || emailN.split('@')[0], true, new Date()]);
  return { success: true };
}

function eliminarProfesor(email) {
  verificarAdmin();
  const emailN = email.toLowerCase().trim();
  const ss     = getSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.PROFESORES);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).toLowerCase().trim() === emailN) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  throw new Error('Profesor no encontrado');
}

function activarProfesor(email, activo) {
  verificarAdmin();
  const emailN = email.toLowerCase().trim();
  const ss     = getSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.PROFESORES);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).toLowerCase().trim() === emailN) {
      sheet.getRange(i + 1, 3).setValue(!!activo);
      return { success: true };
    }
  }
  throw new Error('Profesor no encontrado');
}
