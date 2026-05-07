// Columnas hoja Espacios (0-indexed):
// 0:id  1:nombre  2:tipo  3:planta  4:capacidad  5:descripcion
// 6:requiereAprobacionSiempre  7:activo

function getEspacios() {
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.ESPACIOS);
  if (sheet.getLastRow() < 2) return [];

  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues()
    .filter(r => r[0] && r[7])
    .map(rowToEspacio);
}

function rowToEspacio(r) {
  return {
    id:                       String(r[0]),
    nombre:                   r[1],
    tipo:                     r[2],
    planta:                   r[3],
    capacidad:                r[4],
    descripcion:              r[5],
    requiereAprobacionSiempre: !!r[6],
    activo:                   !!r[7]
  };
}

function getEspacioById(id) {
  return getEspacios().find(e => e.id === String(id)) || null;
}

// ── Admin ──────────────────────────────────────────────────

function crearEspacio(data) {
  verificarAdmin();
  const ss    = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.ESPACIOS);
  const id    = generarId();
  sheet.appendRow([
    id, data.nombre, data.tipo, data.planta || '',
    Number(data.capacidad) || 0, data.descripcion || '',
    !!data.requiereAprobacionSiempre, true
  ]);
  return { success: true, id };
}

function actualizarEspacio(id, data) {
  verificarAdmin();
  const ss     = getSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.ESPACIOS);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      const r = values[i];
      sheet.getRange(i + 1, 1, 1, 8).setValues([[
        id,
        data.nombre                    !== undefined ? data.nombre                    : r[1],
        data.tipo                      !== undefined ? data.tipo                      : r[2],
        data.planta                    !== undefined ? data.planta                    : r[3],
        data.capacidad                 !== undefined ? Number(data.capacidad)         : r[4],
        data.descripcion               !== undefined ? data.descripcion               : r[5],
        data.requiereAprobacionSiempre !== undefined ? !!data.requiereAprobacionSiempre : r[6],
        data.activo                    !== undefined ? !!data.activo                  : r[7]
      ]]);
      return { success: true };
    }
  }
  throw new Error('Espacio no encontrado');
}
