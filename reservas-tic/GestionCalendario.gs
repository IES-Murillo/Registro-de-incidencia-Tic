// ── Google Calendar integration ────────────────────────────

function _getCalId() {
  return PropertiesService.getScriptProperties().getProperty('CALENDAR_ID') || '';
}

function _getCalendar() {
  const calId = _getCalId();
  if (!calId) return null;
  try { return CalendarApp.getCalendarById(calId); } catch(e) { return null; }
}

/** Admin: creates the shared calendar and stores its ID. */
function crearCalendarioReservas() {
  verificarAdmin();
  const existing = _getCalId();
  if (existing) {
    const cal = _getCalendar();
    if (cal) return { success: true, calendarId: existing, nombre: cal.getName(), yaExistia: true };
  }

  const cfg = getConfiguracion();
  const nombre = 'Reservas TIC — ' + (cfg.nombreIES || 'IES Murillo');
  const cal = CalendarApp.createCalendar(nombre, {
    timeZone: Session.getScriptTimeZone(),
    summary:  'Reservas de espacios TIC aprobadas'
  });
  cal.setSelected(true);

  PropertiesService.getScriptProperties().setProperty('CALENDAR_ID', cal.getId());
  return { success: true, calendarId: cal.getId(), nombre: cal.getName(), yaExistia: false };
}

/** Returns calendar status for the admin config panel. */
function getEstadoCalendario() {
  const calId = _getCalId();
  if (!calId) return { configurado: false };
  const cal = _getCalendar();
  if (!cal) return { configurado: false, error: 'Calendario no encontrado (ID obsoleto)' };
  return { configurado: true, nombre: cal.getName(), calendarId: calId };
}

/**
 * Creates a calendar event (or series) for an approved reservation.
 * Returns the event ID string, or '' on failure.
 */
function crearEventoGoogleCalendar(reserva, espacio) {
  try {
    const cal = _getCalendar();
    if (!cal) return '';

    const periodos = getPeriodos();
    const pIni = periodos.find(p => p.id === Number(reserva.periodoInicio));
    const pFin = periodos.find(p => p.id === Number(reserva.periodoFin));
    if (!pIni || !pFin) return '';

    const titulo = '[' + espacio.nombre + '] ' + reserva.titulo;
    const desc   = (reserva.profesorNombre || '') +
                   (reserva.descripcion ? '\n' + reserva.descripcion : '');

    const [hIni, mIni] = pIni.horaInicio.split(':').map(Number);
    const [hFin, mFin] = pFin.horaFin.split(':').map(Number);

    const startDate = new Date(reserva.fecha + 'T' + pIni.horaInicio + ':00');
    const endDate   = new Date(reserva.fecha + 'T' + pFin.horaFin + ':00');

    if (reserva.esRecurrente && reserva.fechaFinRecurrencia) {
      // Build recurrence rule
      const recFin    = new Date(reserva.fechaFinRecurrencia + 'T23:59:59');
      const recurrence = CalendarApp.newRecurrence()
        .addWeeklyRule()
        .until(recFin);

      const series = cal.createEventSeries(titulo, startDate, endDate, recurrence, { description: desc });
      return series.getId();
    } else {
      const event = cal.createEvent(titulo, startDate, endDate, { description: desc });
      return event.getId();
    }
  } catch(e) {
    Logger.log('crearEventoGoogleCalendar error: ' + e);
    return '';
  }
}

/** Deletes a calendar event or series by its stored event ID. */
function eliminarEventoCalendario(eventId) {
  if (!eventId) return;
  try {
    // Try series first (recurring), then single event
    let deleted = false;
    try {
      const series = CalendarApp.getEventSeriesById(eventId);
      if (series) { series.deleteEventSeries(); deleted = true; }
    } catch(e) {}

    if (!deleted) {
      try {
        const event = CalendarApp.getEventById(eventId);
        if (event) event.deleteEvent();
      } catch(e) {}
    }
  } catch(e) {
    Logger.log('eliminarEventoCalendario error: ' + e);
  }
}
