function _adminEmail() {
  const cfg = getConfiguracion();
  return cfg.adminEmail || '';
}

function _periodoStr(periodos, ini, fin) {
  const p1 = periodos.find(p => p.id === ini);
  const p2 = periodos.find(p => p.id === fin);
  if (!p1) return `Períodos ${ini}–${fin}`;
  if (ini === fin) return `${p1.nombre} (${p1.horaInicio}–${p1.horaFin})`;
  return `${p1.nombre} (${p1.horaInicio}) – ${p2 ? p2.nombre + ' (' + p2.horaFin + ')' : 'período ' + fin}`;
}

function notificarCreacionReserva(user, espacio, data, estado, periodoInicio, periodoFin) {
  const periodos   = getPeriodos();
  const periodoStr = _periodoStr(periodos, periodoInicio, periodoFin);
  const recStr     = data.esRecurrente ? `\nRecurrencia semanal hasta: ${data.fechaFinRecurrencia}` : '';
  const estadoStr  = estado === ESTADOS.APROBADA ? 'CONFIRMADA' : 'PENDIENTE DE APROBACION';

  GmailApp.sendEmail(
    user.email,
    `[Reserva ${estadoStr}] ${espacio.nombre} - ${data.titulo}`,
    `Hola ${user.nombre},\n\n` +
    `Tu reserva ha sido registrada con el estado: ${estadoStr}\n\n` +
    `Espacio:  ${espacio.nombre}\n` +
    `Titulo:   ${data.titulo}\n` +
    `Fecha:    ${data.fecha}\n` +
    `Horario:  ${periodoStr}${recStr}\n` +
    (data.descripcion ? `Descripcion: ${data.descripcion}\n` : '') +
    '\n' + (estado === ESTADOS.PENDIENTE
      ? 'Recibiras otro correo cuando el coordinador TIC gestione tu solicitud.\n'
      : '') +
    '\nSistema de Reservas TIC - IES Murillo'
  );
}

function notificarAdminPendiente(user, espacio, data, periodoInicio, periodoFin) {
  const adminEmail = _adminEmail();
  if (!adminEmail) return;
  const recStr = data.esRecurrente ? ` (RECURRENTE hasta ${data.fechaFinRecurrencia})` : '';

  GmailApp.sendEmail(
    adminEmail,
    `[Pendiente de aprobacion] ${user.nombre} -> ${espacio.nombre}`,
    `Hay una nueva reserva pendiente de aprobacion:\n\n` +
    `Profesor: ${user.nombre} (${user.email})\n` +
    `Espacio:  ${espacio.nombre}\n` +
    `Titulo:   ${data.titulo}\n` +
    `Fecha:    ${data.fecha}${recStr}\n` +
    `Periodos: ${periodoInicio} al ${periodoFin}\n\n` +
    `Accede al panel de administracion para gestionar esta solicitud.\n\n` +
    `Sistema de Reservas TIC - IES Murillo`
  );
}

function notificarCambioEstado(reserva) {
  const estadoStr = reserva.estado === ESTADOS.APROBADA ? 'APROBADA' : 'RECHAZADA';
  GmailApp.sendEmail(
    reserva.profesorEmail,
    `[Reserva ${estadoStr}] ${reserva.espacioNombre} - ${reserva.titulo}`,
    `Hola ${reserva.profesorNombre},\n\n` +
    `Tu reserva ha sido ${reserva.estado.toUpperCase()}:\n\n` +
    `Espacio: ${reserva.espacioNombre}\n` +
    `Titulo:  ${reserva.titulo}\n` +
    `Fecha:   ${reserva.fecha}\n` +
    (reserva.esRecurrente ? `Recurrente hasta: ${reserva.fechaFinRecurrencia}\n` : '') +
    (reserva.comentarioAdmin ? `\nComentario del coordinador: ${reserva.comentarioAdmin}\n` : '') +
    '\nSistema de Reservas TIC - IES Murillo'
  );
}
