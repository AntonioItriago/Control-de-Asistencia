// ==================== RECIBIR PETICIONES ====================
function doPost(e) {
  let data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (error) {
    data = e.parameter;
  }

  let respuesta = {};

  try {
    switch (data.accion) {
    // --- Existentes ---
    case 'login':
      respuesta = procesarLogin(data.usuario, data.password);
      break;
    case 'registrar_asistencia':
      respuesta = registrarAsistencia(data);
      break;
    case 'crear_empleado':
      respuesta = crearEmpleado(data);
      break;
    case 'listar_empleados':
      respuesta = listarEmpleados();
      break;
    case 'eliminar_empleado':
      respuesta = eliminarEmpleado(data.usuario);
      break;
    case 'editar_empleado':
      respuesta = editarEmpleado(data);
      break;
    case 'listar_asistencias':
      respuesta = listarAsistencias();
      break;
    case 'cambiar_password':
      respuesta = cambiarPassword(data.usuario, data.passwordActual, data.passwordNueva);
      break;
    case 'guardar_empresa':
      respuesta = guardarEmpresa(data);
      break;
    case 'obtener_empresa':
      respuesta = obtenerEmpresa();
      break;
    case 'marcar_salida_admin':
      respuesta = marcarSalidaAdmin(data);
      break;
    // --- Turnos ---
    case 'crear_turno':
      respuesta = crearTurno(data);
      break;
    case 'listar_turnos':
      respuesta = listarTurnos();
      break;
    case 'editar_turno':
      respuesta = editarTurno(data);
      break;
    case 'eliminar_turno':
      respuesta = eliminarTurno(data.id);
      break;
    // --- Configuración Nómina ---
    case 'obtener_config_nomina':
      respuesta = obtenerConfigNomina();
      break;
    case 'guardar_config_nomina':
      respuesta = guardarConfigNomina(data);
      break;
    // --- Nómina ---
    case 'calcular_pre_nomina':
      respuesta = calcularPreNomina(data);
      break;
    case 'confirmar_nomina':
      respuesta = confirmarNomina(data);
      break;
    case 'generar_nomina':
      respuesta = generarNomina(data);
      break;
    case 'listar_nominas':
      respuesta = listarNominas();
      break;
    case 'obtener_detalle_nomina':
      respuesta = obtenerDetalleNomina(data.idNomina);
      break;
    case 'actualizar_linea_nomina':
      respuesta = actualizarLineaNomina(data);
      break;
    case 'eliminar_nomina':
      respuesta = eliminarNomina(data.idNomina);
      break;
    case 'obtener_ultima_nomina_empleado':
      respuesta = obtenerUltimaNominaEmpleado(data.usuario);
      break;
    default:
      respuesta = { exito: false, mensaje: "Acción no reconocida: " + data.accion };
    }
  } catch (err) {
    respuesta = { exito: false, mensaje: "Error en servidor (" + data.accion + "): " + err.message };
  }

  return ContentService.createTextOutput(JSON.stringify(respuesta))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  return doPost(e);
}

// ==================== LOGIN ====================
function procesarLogin(usuario, password) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuarios');
  if (!sheet) return { exito: false, mensaje: "No existe hoja 'Usuarios'" };
  const datos = sheet.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim() === String(usuario).trim() &&
        String(datos[i][1]).trim() === String(password).trim()) {
      return {
        exito: true,
        rol: String(datos[i][5]).trim().toLowerCase(),
        nombre: String(datos[i][2]).trim(),
        area: String(datos[i][3]).trim(),
        cargo: String(datos[i][4]).trim()
      };
    }
  }
  return { exito: false, mensaje: "Usuario o contraseña incorrectos" };
}

// ==================== REGISTRAR ASISTENCIA ====================
function registrarAsistencia(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Asistencias');
  if (!sheet) return { exito: false, mensaje: "No existe hoja 'Asistencias'" };

  const datos = sheet.getDataRange().getValues();
  const ahora = new Date();

  const fechaHoyISO = Utilities.formatDate(ahora, 'America/Caracas', 'yyyy-MM-dd');
  const fechaHoyDisplay = Utilities.formatDate(ahora, 'America/Caracas', 'dd/MM/yyyy');
  const horaAhora = Utilities.formatDate(ahora, 'America/Caracas', 'HH:mm:ss');
  const ubicacion = data.lat.toFixed(6) + ', ' + data.lng.toFixed(6);

  Logger.log('=== DEBUG registrarAsistencia ===');
  Logger.log('Usuario: ' + data.usuario + ' | Tipo: ' + data.tipo);

  let filaRegistro = -1;

  for (let i = 1; i < datos.length; i++) {
    const usuarioFila = String(datos[i][1]).trim();
    const fechaFilaRaw = datos[i][3];

    let fechaFilaISO = '';
    if (fechaFilaRaw instanceof Date) {
      fechaFilaISO = Utilities.formatDate(fechaFilaRaw, 'America/Caracas', 'yyyy-MM-dd');
    } else {
      const fechaStr = String(fechaFilaRaw).trim();
      if (fechaStr.match(/^\d{2}\/\d{2}\/\d{4}$/)) {
        const partes = fechaStr.split('/');
        fechaFilaISO = partes[2] + '-' + partes[1] + '-' + partes[0];
      } else if (fechaStr.match(/^\d{4}-\d{2}-\d{2}$/)) {
        fechaFilaISO = fechaStr;
      } else {
        fechaFilaISO = fechaStr;
      }
    }

    if (usuarioFila === data.usuario && fechaFilaISO === fechaHoyISO) {
      filaRegistro = i + 1;
      break;
    }
  }

  try {
    switch (data.tipo) {
      case 'entrada':
        if (filaRegistro !== -1) return { exito: false, mensaje: "Ya registraste entrada hoy." };
        let fotoEntradaUrl = '';
        if (data.foto && data.foto.length > 100) {
          fotoEntradaUrl = guardarFoto(data.foto, data.usuario + '_entrada_' + Date.now());
        }
        sheet.appendRow(['AS-' + ahora.getTime(), data.usuario, data.nombre || data.usuario, fechaHoyDisplay, horaAhora, ubicacion, fotoEntradaUrl, '', '', '', '', '', '', '', '', '', '', '']);
        return { exito: true, mensaje: 'Entrada registrada a las ' + horaAhora };

      case 'comida-in':
        if (filaRegistro === -1) return { exito: false, mensaje: "Primero registra la Entrada." };
        if (sheet.getRange(filaRegistro, 8).getValue()) return { exito: false, mensaje: "Ya registraste Comida-In." };
        sheet.getRange(filaRegistro, 8).setValue(horaAhora);
        sheet.getRange(filaRegistro, 9).setValue(ubicacion);
        return { exito: true, mensaje: 'Comida-In registrada a las ' + horaAhora };

      case 'comida-out':
        if (filaRegistro === -1) return { exito: false, mensaje: "Primero registra la Entrada." };
        if (!sheet.getRange(filaRegistro, 8).getValue()) return { exito: false, mensaje: "Primero registra Comida-In." };
        if (sheet.getRange(filaRegistro, 10).getValue()) return { exito: false, mensaje: "Ya registraste Comida-Out." };
        sheet.getRange(filaRegistro, 10).setValue(horaAhora);
        sheet.getRange(filaRegistro, 11).setValue(ubicacion);
        return { exito: true, mensaje: 'Comida-Out registrada a las ' + horaAhora };

      case 'salida':
        if (filaRegistro === -1) return { exito: false, mensaje: "Primero registra la Entrada." };
        if (sheet.getRange(filaRegistro, 8).getValue() && !sheet.getRange(filaRegistro, 10).getValue()) {
          return { exito: false, mensaje: "Registra Comida-Out antes de salir." };
        }
        let fotoSalidaUrl = '';
        if (data.foto && data.foto.length > 100) {
          fotoSalidaUrl = guardarFoto(data.foto, data.usuario + '_salida_' + Date.now());
        }
        sheet.getRange(filaRegistro, 12).setValue(fechaHoyDisplay);
        sheet.getRange(filaRegistro, 13).setValue(horaAhora);
        sheet.getRange(filaRegistro, 14).setValue(ubicacion);
        sheet.getRange(filaRegistro, 15).setValue(fotoSalidaUrl);
        const tiempos = calcularTiempos(filaRegistro, sheet);
        sheet.getRange(filaRegistro, 16).setValue(tiempos.productivo);
        sheet.getRange(filaRegistro, 17).setValue(tiempos.total);
        return { exito: true, mensaje: 'Salida registrada. Total: ' + tiempos.total + ' | Productivo: ' + tiempos.productivo };

      default:
        return { exito: false, mensaje: "Tipo no válido" };
    }
  } catch (error) {
    Logger.log('❌ Error: ' + error.message);
    return { exito: false, mensaje: "Error: " + error.message };
  }
}

// ==================== SALIDA ADMIN ====================
function marcarSalidaAdmin(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Asistencias');
  if (!sheet) return { exito: false, mensaje: "No existe hoja 'Asistencias'" };
  if (!data.justificacion || String(data.justificacion).trim().length < 10) {
    return { exito: false, mensaje: "Justificación insuficiente (mín. 10 caracteres)" };
  }
  const datos = sheet.getDataRange().getValues();
  const ahora = new Date();
  const horaAhora = Utilities.formatDate(ahora, 'America/Caracas', 'HH:mm:ss');
  const fechaHoyDisplay = Utilities.formatDate(ahora, 'America/Caracas', 'dd/MM/yyyy');

  for (let i = 1; i < datos.length; i++) {
    const usuarioFila = String(datos[i][1]).trim();
    const fechaFila = formatearFecha(datos[i][3]);
    if (usuarioFila === String(data.usuario).trim() && fechaFila === String(data.fecha).trim()) {
      const fila = i + 1;
      sheet.getRange(fila, 12).setValue(fechaHoyDisplay);
      sheet.getRange(fila, 13).setValue(horaAhora);
      sheet.getRange(fila, 14).setValue('Cierre Admin: ' + (data.admin || '') + ' | ' + data.justificacion);
      const tiempos = calcularTiempos(fila, sheet);
      sheet.getRange(fila, 16).setValue(tiempos.productivo);
      sheet.getRange(fila, 17).setValue(tiempos.total);
      return { exito: true, mensaje: 'Salida registrada administrativamente a las ' + horaAhora };
    }
  }
  return { exito: false, mensaje: 'Registro no encontrado para ese trabajador y fecha' };
}

// ==================== EMPRESA ====================
function guardarEmpresa(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Empresa');
  if (!sheet) return { exito: false, mensaje: "No existe hoja 'Empresa'. Créala con encabezados: Nombre, Slogan, Direccion, Latitud, Longitud" };
  sheet.getRange(2, 1).setValue(data.nombre || '');
  sheet.getRange(2, 2).setValue(data.slogan || '');
  sheet.getRange(2, 3).setValue(data.direccion || '');
  sheet.getRange(2, 4).setValue(data.latitud || '');
  sheet.getRange(2, 5).setValue(data.longitud || '');
  return { exito: true, mensaje: 'Datos de la empresa guardados' };
}

function obtenerEmpresa() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Empresa');
  if (!sheet) return { exito: false, mensaje: "No existe hoja 'Empresa'" };
  const datos = sheet.getRange(2, 1, 1, 5).getValues()[0];
  return {
    exito: true,
    empresa: {
      nombre: String(datos[0] || '').trim(),
      slogan: String(datos[1] || '').trim(),
      direccion: String(datos[2] || '').trim(),
      latitud: String(datos[3] || '').trim(),
      longitud: String(datos[4] || '').trim()
    }
  };
}

// ==================== EMPLEADOS ====================
function crearEmpleado(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuarios');
  const datos = sheet.getDataRange().getValues();
  const cedula = String(data.cedula || '').trim();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim() === String(data.usuario).trim()) {
      return { exito: false, mensaje: "El usuario ya existe" };
    }
    if (cedula !== '' && String(datos[i][8] || '').trim() === cedula) {
      return { exito: false, mensaje: 'La cédula "' + cedula + '" ya está registrada' };
    }
  }
  sheet.appendRow([
    data.usuario, data.password, data.nombre, data.area, data.cargo, data.perfil,
    data.celular || '', data.correo || '',
    cedula,
    parseFloat(data.salarioBase) || 0,
    data.tipoSalario || 'hora',
    data.turnoId || '',
    data.fechaIngreso || ''
  ]);
  return { exito: true, mensaje: 'Empleado "' + data.nombre + '" creado' };
}

function listarEmpleados() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuarios');
  const datos = sheet.getDataRange().getValues();
  const empleados = [];
  for (let i = 1; i < datos.length; i++) {
    if (datos[i][0] && String(datos[i][0]).trim() !== '') {
      empleados.push({
        usuario: String(datos[i][0]).trim(),
        password: String(datos[i][1]).trim(),
        nombre: String(datos[i][2]).trim(),
        area: String(datos[i][3]).trim(),
        cargo: String(datos[i][4]).trim(),
        perfil: String(datos[i][5]).trim(),
        celular: String(datos[i][6] || '').trim(),
        correo: String(datos[i][7] || '').trim(),
        cedula: String(datos[i][8] || '').trim(),
        salarioBase: parseFloat(datos[i][9]) || 0,
        tipoSalario: String(datos[i][10] || 'hora').trim(),
        turnoId: String(datos[i][11] || '').trim(),
        fechaIngreso: String(datos[i][12] || '').trim()
      });
    }
  }
  return { exito: true, empleados: empleados, total: empleados.length };
}

function eliminarEmpleado(usuario) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuarios');
  const datos = sheet.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim() === String(usuario).trim()) {
      sheet.deleteRow(i + 1);
      return { exito: true, mensaje: 'Empleado "' + usuario + '" eliminado' };
    }
  }
  return { exito: false, mensaje: "Empleado no encontrado" };
}

function editarEmpleado(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuarios');
  const datos = sheet.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim() === String(data.usuario).trim()) {
      const fila = i + 1;
      if (data.area !== undefined) sheet.getRange(fila, 4).setValue(data.area);
      if (data.cargo !== undefined) sheet.getRange(fila, 5).setValue(data.cargo);
      if (data.celular !== undefined) sheet.getRange(fila, 7).setValue(data.celular);
      if (data.correo !== undefined) sheet.getRange(fila, 8).setValue(data.correo);
      if (data.perfil !== undefined) sheet.getRange(fila, 6).setValue(String(data.perfil).trim().toLowerCase());
      // Nuevos campos (cédula col 9 NO es editable)
      if (data.salarioBase !== undefined) sheet.getRange(fila, 10).setValue(parseFloat(data.salarioBase) || 0);
      if (data.tipoSalario !== undefined) sheet.getRange(fila, 11).setValue(data.tipoSalario);
      if (data.turnoId !== undefined) sheet.getRange(fila, 12).setValue(data.turnoId);
      return { exito: true, mensaje: 'Datos de "' + data.usuario + '" actualizados' };
    }
  }
  return { exito: false, mensaje: 'Empleado no encontrado' };
}

function cambiarPassword(usuario, passwordActual, passwordNueva) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Usuarios');
  const datos = sheet.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim() === String(usuario).trim()) {
      if (String(datos[i][1]).trim() !== String(passwordActual).trim()) {
        return { exito: false, mensaje: "La contraseña actual es incorrecta" };
      }
      sheet.getRange(i + 1, 2).setValue(passwordNueva);
      return { exito: true, mensaje: "Contraseña actualizada" };
    }
  }
  return { exito: false, mensaje: "Usuario no encontrado" };
}

// ==================== ASISTENCIAS ====================
function listarAsistencias() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Asistencias');
  const datos = sheet.getDataRange().getValues();
  const registros = [];
  for (let i = 1; i < datos.length; i++) {
    if (datos[i][1] && String(datos[i][1]).trim() !== '') {
      registros.push({
        id: String(datos[i][0]).trim(),
        usuario: String(datos[i][1]).trim(),
        nombre: String(datos[i][2]).trim(),
        fechaEntrada: formatearFecha(datos[i][3]),
        horaEntrada: formatearHora(datos[i][4]),
        ubicacionEntrada: String(datos[i][5]).trim(),
        fotoEntrada: String(datos[i][6]).trim(),
        horaIniRef: formatearHora(datos[i][7]),
        ubicacionIniRef: String(datos[i][8]).trim(),
        horaFinRef: formatearHora(datos[i][9]),
        ubicacionFinRef: String(datos[i][10]).trim(),
        fechaSalida: formatearFecha(datos[i][11]),
        horaSalida: formatearHora(datos[i][12]),
        ubicacionSalida: String(datos[i][13]).trim(),
        fotoSalida: String(datos[i][14]).trim(),
        tiempoProductivo: formatearHora(datos[i][15]),
        tiempoTotal: formatearHora(datos[i][16])
      });
    }
  }
  return { exito: true, registros: registros, total: registros.length };
}

// ==================== TURNOS ====================
function obtenerHojaTurnos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Turnos');
  if (!sheet) {
    sheet = ss.insertSheet('Turnos');
    sheet.appendRow(['ID', 'Nombre', 'HoraEntrada', 'HoraSalida', 'ToleranciaMins', 'DiasLaborables', 'Descripcion']);
  }
  return sheet;
}

function crearTurno(data) {
  const sheet = obtenerHojaTurnos();
  const datos = sheet.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][1]).trim().toLowerCase() === String(data.nombre || '').trim().toLowerCase()) {
      return { exito: false, mensaje: 'Ya existe un turno con ese nombre' };
    }
  }
  const id = 'TRN-' + Date.now();
  sheet.appendRow([id, data.nombre, data.horaEntrada, data.horaSalida, parseInt(data.toleranciaMinutos) || 0, data.diasLaborables || '1,2,3,4,5', data.descripcion || '']);
  return { exito: true, mensaje: 'Turno "' + data.nombre + '" creado', id: id };
}

function listarTurnos() {
  const sheet = obtenerHojaTurnos();
  const datos = sheet.getDataRange().getValues();
  const turnos = [];
  for (let i = 1; i < datos.length; i++) {
    if (datos[i][0] && String(datos[i][0]).trim() !== '') {
      turnos.push({
        id: String(datos[i][0]).trim(),
        nombre: String(datos[i][1]).trim(),
        horaEntrada: (datos[i][2] instanceof Date ? formatearHora(datos[i][2]).slice(0, 5) : String(datos[i][2]).trim()),
        horaSalida: (datos[i][3] instanceof Date ? formatearHora(datos[i][3]).slice(0, 5) : String(datos[i][3]).trim()),
        toleranciaMinutos: parseInt(datos[i][4]) || 0,
        diasLaborables: String(datos[i][5]).trim(),
        descripcion: String(datos[i][6] || '').trim()
      });
    }
  }
  return { exito: true, turnos: turnos };
}

function editarTurno(data) {
  const sheet = obtenerHojaTurnos();
  const datos = sheet.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim() === String(data.id).trim()) {
      const fila = i + 1;
      if (data.nombre !== undefined) sheet.getRange(fila, 2).setValue(data.nombre);
      if (data.horaEntrada !== undefined) sheet.getRange(fila, 3).setValue(data.horaEntrada);
      if (data.horaSalida !== undefined) sheet.getRange(fila, 4).setValue(data.horaSalida);
      if (data.toleranciaMinutos !== undefined) sheet.getRange(fila, 5).setValue(parseInt(data.toleranciaMinutos) || 0);
      if (data.diasLaborables !== undefined) sheet.getRange(fila, 6).setValue(data.diasLaborables);
      if (data.descripcion !== undefined) sheet.getRange(fila, 7).setValue(data.descripcion);
      return { exito: true, mensaje: 'Turno actualizado' };
    }
  }
  return { exito: false, mensaje: 'Turno no encontrado' };
}

function eliminarTurno(id) {
  const sheet = obtenerHojaTurnos();
  const datos = sheet.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim() === String(id).trim()) {
      sheet.deleteRow(i + 1);
      return { exito: true, mensaje: 'Turno eliminado' };
    }
  }
  return { exito: false, mensaje: 'Turno no encontrado' };
}

// ==================== CONFIG NÓMINA ====================
function obtenerHojaConfigNomina() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('ConfigNomina');
  if (!sheet) {
    sheet = ss.insertSheet('ConfigNomina');
    sheet.appendRow(['RecargoExtraDiurno', 'RecargoExtraNocturno', 'RecargoBonoNocturno', 'RecargoFeriado', 'HoraInicioNoche', 'HoraFinNoche', 'HorasJornadaNormal', 'FactorDeducRetardo', 'Moneda']);
    // Defaults según LOTTT: extra diurna 50% → ×1.50 | extra nocturna 50%+30%=80% → ×1.80 | bono nocturno 30% | feriado 100% → ×2.00
    sheet.appendRow([1.50, 1.80, 0.30, 2.00, '19:00', '05:00', 8, 1.0, 'Bs.']);
  }
  return sheet;
}

function obtenerConfigNomina() {
  const sheet = obtenerHojaConfigNomina();
  const datos = sheet.getRange(2, 1, 1, 9).getValues()[0];
  return {
    exito: true,
    config: {
      recargoExtraDiurno: parseFloat(datos[0]) || 1.50,
      recargoExtraNocturno: parseFloat(datos[1]) || 1.80,
      recargoBonoNocturno: parseFloat(datos[2]) || 0.30,
      recargoFeriado: parseFloat(datos[3]) || 2.00,
      horaInicioNoche: (datos[4] instanceof Date ? formatearHora(datos[4]).slice(0, 5) : String(datos[4] || '19:00').trim()),
      horaFinNoche: (datos[5] instanceof Date ? formatearHora(datos[5]).slice(0, 5) : String(datos[5] || '05:00').trim()),
      horasJornadaNormal: isNaN(parseFloat(datos[6])) ? 8 : parseFloat(datos[6]),
      factorDeducRetardo: isNaN(parseFloat(datos[7])) ? 1.0 : parseFloat(datos[7]),
      moneda: String(datos[8] || 'Bs.').trim()
    }
  };
}

function guardarConfigNomina(data) {
  const sheet = obtenerHojaConfigNomina();
  sheet.getRange(2, 1).setValue(isNaN(parseFloat(data.recargoExtraDiurno)) ? 1.50 : parseFloat(data.recargoExtraDiurno));
  sheet.getRange(2, 2).setValue(isNaN(parseFloat(data.recargoExtraNocturno)) ? 1.80 : parseFloat(data.recargoExtraNocturno));
  sheet.getRange(2, 3).setValue(isNaN(parseFloat(data.recargoBonoNocturno)) ? 0.30 : parseFloat(data.recargoBonoNocturno));
  sheet.getRange(2, 4).setValue(isNaN(parseFloat(data.recargoFeriado)) ? 2.00 : parseFloat(data.recargoFeriado));
  sheet.getRange(2, 5).setValue(data.horaInicioNoche || '19:00');
  sheet.getRange(2, 6).setValue(data.horaFinNoche || '05:00');
  sheet.getRange(2, 7).setValue(isNaN(parseFloat(data.horasJornadaNormal)) ? 8 : parseFloat(data.horasJornadaNormal));
  sheet.getRange(2, 8).setValue(isNaN(parseFloat(data.factorDeducRetardo)) ? 1.0 : parseFloat(data.factorDeducRetardo));
  sheet.getRange(2, 9).setValue(data.moneda || 'Bs.');
  return { exito: true, mensaje: 'Configuración de nómina guardada' };
}

// ==================== HOJAS NÓMINA ====================
function obtenerHojaNominas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Nominas');
  if (!sheet) {
    sheet = ss.insertSheet('Nominas');
    sheet.appendRow(['IDNomina', 'Periodo', 'FechaInicio', 'FechaFin', 'FeriadosAdicionales', 'FechaProcesado', 'TotalEmpleados', 'TotalBruto', 'Estado', 'ProcesadoPor']);
  }
  return sheet;
}

function obtenerHojaDetalleNomina() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('DetalleNomina');
  if (!sheet) {
    sheet = ss.insertSheet('DetalleNomina');
    sheet.appendRow(['IDDetalle','IDNomina','Usuario','Nombre','TurnoNombre','DiasLaborables','DiasTrabajados','Inasistencias','HorasOrdinarias','HorasNoctOrdinarias','MinutosRetardo','HorasExtDiurnas','HorasExtNocturnas','HorasFeriado','SalarioBase','TipoSalario','MontoOrdinario','MontoBonoNocturno','MontoExtDiurno','MontoExtNocturno','MontoFeriado','Bonificaciones','Deducciones','DeducRetardos','TotalNeto','Observaciones']);
  }
  return sheet;
}

// ==================== HELPERS DE TIEMPO Y CÁLCULO ====================
// Parsear "dd/MM/yyyy", "yyyy-MM-dd" o string Date a Date
function esFechaGS(v) {
  return Boolean(v && (v instanceof Date || Object.prototype.toString.call(v) === '[object Date]' || typeof v.getTime === 'function'));
}

function parsearFechaGS(fechaStr) {
  if (!fechaStr) return null;
  if (esFechaGS(fechaStr)) return fechaStr;
  const s = String(fechaStr).trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(parseInt(m[3]), parseInt(m[2]) - 1, parseInt(m[1]));
  const m2 = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m2) return new Date(parseInt(m2[1]), parseInt(m2[2]) - 1, parseInt(m2[3]));
  const f = new Date(s);
  if (!isNaN(f.getTime())) return f;
  return null;
}

// Parsear "HH:MM" o "HH:MM:SS" a minutos totales desde medianoche
function parsearHoraAMinutos(hora) {
  if (!hora || hora === '' || hora === '-') return -1;
  const partes = String(hora).trim().split(':');
  if (partes.length < 2) return -1;
  const h = parseInt(partes[0]);
  const m = parseInt(partes[1]);
  if (isNaN(h) || isNaN(m)) return -1;
  return h * 60 + m;
}

// ¿Es un valor de minuto (0-1439) parte de la franja nocturna?
function esMinutoNocturno(minuto, inicioNocheMin, finNocheMin) {
  // Franja nocturna LOTTT: 19:00 (1140) a 05:00 (300) del día siguiente → cruza medianoche
  if (inicioNocheMin > finNocheMin) {
    return minuto >= inicioNocheMin || minuto < finNocheMin;
  }
  return minuto >= inicioNocheMin && minuto < finNocheMin;
}

// Calcular cuántas horas del rango [entradaMin, salidaMin) caen en franja nocturna
function calcularHorasNocturnasEnRango(entradaMin, salidaMin, inicioNocheMin, finNocheMin) {
  if (entradaMin < 0 || salidaMin < 0) return 0;
  let duracion = salidaMin - entradaMin;
  if (duracion < 0) duracion += 1440; // cruza medianoche
  if (duracion === 0) return 0;
  let nocturnos = 0;
  // Muestreo cada 30 minutos
  for (let offset = 0; offset < duracion; offset += 30) {
    const curMin = (entradaMin + offset) % 1440;
    const bloque = Math.min(30, duracion - offset);
    if (esMinutoNocturno(curMin, inicioNocheMin, finNocheMin)) {
      nocturnos += bloque;
    }
  }
  return nocturnos / 60;
}

// Calcular minutos de retardo
function calcularRetardoMin(horaEntradaReal, horaEntradaTurno, toleranciaMinutos) {
  const eReal = parsearHoraAMinutos(horaEntradaReal);
  const eTurno = parsearHoraAMinutos(horaEntradaTurno);
  if (eReal < 0 || eTurno < 0) return 0;
  const limite = eTurno + (parseInt(toleranciaMinutos) || 0);
  return Math.max(0, eReal - limite);
}

// Redondear a 2 decimales
function redondear2(n) { return Math.round(n * 100) / 100; }

// Calcular desglose de horas de un día según LOTTT
function calcularHorasJornada(horaEntrada, horaSalida, horaComidaIn, horaComidaOut, config, esFeriado) {
  const entMin = parsearHoraAMinutos(horaEntrada);
  const salMin = parsearHoraAMinutos(horaSalida);
  const vacio = { horasOrdinarias: 0, horasNoctOrdinarias: 0, horasExtDiurnas: 0, horasExtNocturnas: 0, horasFeriado: 0 };
  if (entMin < 0 || salMin < 0) return vacio;

  let totalMin = salMin - entMin;
  if (totalMin < 0) totalMin += 1440; // cruza medianoche

  // Restar descanso de comida
  const comInMin = parsearHoraAMinutos(horaComidaIn);
  const comOutMin = parsearHoraAMinutos(horaComidaOut);
  if (comInMin >= 0 && comOutMin >= 0) {
    let comida = comOutMin - comInMin;
    if (comida < 0) comida += 1440;
    totalMin = Math.max(0, totalMin - comida);
  }

  const totalHoras = totalMin / 60;
  const horasJornadaNormal = parseFloat(config.horasJornadaNormal) || 8;
  const inicioNocheMin = parsearHoraAMinutos(config.horaInicioNoche || '19:00');
  const finNocheMin = parsearHoraAMinutos(config.horaFinNoche || '05:00');

  // Si es día feriado todas las horas cuentan como "feriado" (recargo ×2)
  if (esFeriado) {
    return { horasOrdinarias: 0, horasNoctOrdinarias: 0, horasExtDiurnas: 0, horasExtNocturnas: 0, horasFeriado: redondear2(totalHoras) };
  }

  const horasOrdinarias = Math.min(totalHoras, horasJornadaNormal);
  const horasExtra = Math.max(0, totalHoras - horasJornadaNormal);

  // Proporción nocturna en el tiempo total trabajado
  const horasNocturnasTotal = calcularHorasNocturnasEnRango(entMin, salMin, inicioNocheMin, finNocheMin);
  const ratioNocturno = totalHoras > 0 ? Math.min(1, horasNocturnasTotal / totalHoras) : 0;

  // Horas ordinarias nocturnas (para bono nocturno art.117)
  const horasNoctOrdinarias = redondear2(horasOrdinarias * ratioNocturno);

  // Horas extra nocturnas (art.118+117: recargo acumulado)
  const horasExtNocturnas = redondear2(Math.min(horasExtra, Math.max(0, horasNocturnasTotal - horasNoctOrdinarias)));
  const horasExtDiurnas = redondear2(horasExtra - horasExtNocturnas);

  return {
    horasOrdinarias: redondear2(horasOrdinarias),
    horasNoctOrdinarias: horasNoctOrdinarias,
    horasExtDiurnas: horasExtDiurnas,
    horasExtNocturnas: horasExtNocturnas,
    horasFeriado: 0
  };
}

// ==================== MOTOR DE CÁLCULO DE NÓMINA (COMPARTIDO) ====================
function calcularNominaInterna(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const configResult = obtenerConfigNomina();
  if (!configResult.exito) return { exito: false, mensaje: 'Error al obtener configuración de nómina' };
  const config = configResult.config;

  const fechaInicioObj = parsearFechaGS(data.fechaInicio);
  const fechaFinObj = parsearFechaGS(data.fechaFin);
  if (!fechaInicioObj || !fechaFinObj) return { exito: false, mensaje: 'Fechas de período inválidas' };
  if (fechaFinObj < fechaInicioObj) return { exito: false, mensaje: 'La fecha de fin debe ser posterior a la de inicio' };

  const feriadosSet = new Set(Array.isArray(data.feriados) ? data.feriados : []);

  const empResult = listarEmpleados();
  if (!empResult.exito) return { exito: false, mensaje: 'Error al obtener empleados' };

  const turnosResult = listarTurnos();
  const turnosMap = {};
  if (turnosResult.exito) {
    turnosResult.turnos.forEach(function(t) { turnosMap[t.id] = t; });
  }

  const asistIndex = {};
  const sheetAsist = ss.getSheetByName('Asistencias');
  let totalFilasAsist = 0;
  let primerasFechasAsist = [];
  let ultimasFechasAsist = [];
  if (sheetAsist) {
    const asistData = sheetAsist.getDataRange().getValues();
    totalFilasAsist = Math.max(0, asistData.length - 1);
    for (let i = 1; i < asistData.length; i++) {
      const usr = String(asistData[i][1] || '').trim();
      const fec = formatearFecha(asistData[i][3]);
      if (usr && fec) {
        if (primerasFechasAsist.length < 3) primerasFechasAsist.push(usr + ':' + fec);
        ultimasFechasAsist.push(usr + ':' + fec);
        if (ultimasFechasAsist.length > 3) ultimasFechasAsist.shift();
        asistIndex[usr + '_' + fec] = {
          horaEntrada: formatearHora(asistData[i][4]),
          horaComidaIn: formatearHora(asistData[i][7]),
          horaComidaOut: formatearHora(asistData[i][9]),
          horaSalida: formatearHora(asistData[i][12])
        };
      }
    }
  }

  let totalBruto = 0;
  let totalEmpleados = 0;
  const alertas = [];
  const detalles = [];

  for (let ei = 0; ei < empResult.empleados.length; ei++) {
    const emp = empResult.empleados[ei];
    if (!emp.turnoId || !turnosMap[emp.turnoId]) continue;

    const turno = turnosMap[emp.turnoId];
    const salarioBase = parseFloat(emp.salarioBase) || 0;
    const tipoSalario = emp.tipoSalario || 'hora';
    const horasJornadaNormal = parseFloat(config.horasJornadaNormal) || 8;
    const tarifaHora = tipoSalario === 'jornada' ? (salarioBase / horasJornadaNormal) : salarioBase;
    const diasLaborablesTurno = String(turno.diasLaborables).split(',').map(function(d) { return parseInt(d.trim()); });

    let diasLaborables = 0;
    let diasTrabajados = 0;
    let inasistencias = 0;
    let totalHorasOrd = 0;
    let totalHorasNoctOrd = 0;
    let totalMinRetardo = 0;
    let totalHorasExtD = 0;
    let totalHorasExtN = 0;
    let totalHorasFer = 0;
    let acumExtSemana = 0;
    let diasSemana = 0;

    const currentDate = new Date(fechaInicioObj.getTime());
    while (currentDate <= fechaFinObj) {
      const diaSemana = currentDate.getDay();
      const fechaStr = pad2(currentDate.getDate()) + '/' + pad2(currentDate.getMonth() + 1) + '/' + currentDate.getFullYear();
      const esFeriado = feriadosSet.has(fechaStr);
      const esDiaLaboral = diasLaborablesTurno.indexOf(diaSemana) !== -1;

      diasSemana++;
      if (diasSemana % 7 === 0) {
        if (acumExtSemana > 10) {
          alertas.push('⚠️ ' + emp.nombre + ': supera 10h extra en la semana del ' + fechaStr + ' (LOTTT Art.178)');
        }
        acumExtSemana = 0;
      }

      if (esDiaLaboral || esFeriado) {
        if (!esFeriado) diasLaborables++;

        const key = emp.usuario + '_' + fechaStr;
        const reg = asistIndex[key];

        if (!reg || !reg.horaEntrada) {
          if (!esFeriado) inasistencias++;
        } else {
          diasTrabajados++;
          const retardo = calcularRetardoMin(reg.horaEntrada, turno.horaEntrada, turno.toleranciaMinutos);
          totalMinRetardo += retardo;

          if (reg.horaSalida && reg.horaSalida !== '') {
            const horas = calcularHorasJornada(reg.horaEntrada, reg.horaSalida, reg.horaComidaIn, reg.horaComidaOut, config, esFeriado);
            totalHorasOrd += horas.horasOrdinarias;
            totalHorasNoctOrd += horas.horasNoctOrdinarias;
            totalHorasExtD += horas.horasExtDiurnas;
            totalHorasExtN += horas.horasExtNocturnas;
            totalHorasFer += horas.horasFeriado;
            const extDia = horas.horasExtDiurnas + horas.horasExtNocturnas;
            if (extDia > 2) alertas.push('⚠️ ' + emp.nombre + ': más de 2h extra el ' + fechaStr + ' (LOTTT Art.178)');
            acumExtSemana += extDia;
          }
        }
      }
      currentDate.setDate(currentDate.getDate() + 1);
    }

    const montoOrd = redondear2(totalHorasOrd * tarifaHora);
    const montoBono = redondear2(totalHorasNoctOrd * tarifaHora * parseFloat(config.recargoBonoNocturno));
    const montoExtD = redondear2(totalHorasExtD * tarifaHora * parseFloat(config.recargoExtraDiurno));
    const montoExtN = redondear2(totalHorasExtN * tarifaHora * parseFloat(config.recargoExtraNocturno));
    const montoFer = redondear2(totalHorasFer * tarifaHora * parseFloat(config.recargoFeriado));
    const deducRet = redondear2(totalMinRetardo * (tarifaHora / 60) * parseFloat(config.factorDeducRetardo));
    const totalNeto = redondear2(montoOrd + montoBono + montoExtD + montoExtN + montoFer - deducRet);

    totalBruto = redondear2(totalBruto + totalNeto);
    totalEmpleados++;

    detalles.push({
      usuario: emp.usuario,
      nombre: emp.nombre,
      turnoNombre: turno.nombre,
      diasLaborables: diasLaborables,
      diasTrabajados: diasTrabajados,
      inasistencias: inasistencias,
      horasOrdinarias: redondear2(totalHorasOrd),
      horasNoctOrdinarias: redondear2(totalHorasNoctOrd),
      minutosRetardo: totalMinRetardo,
      horasExtDiurnas: redondear2(totalHorasExtD),
      horasExtNocturnas: redondear2(totalHorasExtN),
      horasFeriado: redondear2(totalHorasFer),
      salarioBase: salarioBase,
      tipoSalario: tipoSalario,
      montoOrdinario: montoOrd,
      montoBonoNocturno: montoBono,
      montoExtDiurno: montoExtD,
      montoExtNocturno: montoExtN,
      montoFeriado: montoFer,
      bonificaciones: 0,
      deducciones: 0,
      deducRetardos: deducRet,
      totalNeto: totalNeto,
      observaciones: ''
    });
  }

  return {
    exito: true,
    periodo: data.periodo,
    fechaInicio: data.fechaInicio,
    fechaFin: data.fechaFin,
    feriados: Array.isArray(data.feriados) ? data.feriados : [],
    config: config,
    totalEmpleados: totalEmpleados,
    totalBruto: totalBruto,
    alertas: alertas,
    detalles: detalles,
    debugInfo: {
      totalFilasAsist: totalFilasAsist,
      primerasAsist: primerasFechasAsist,
      ultimasAsist: ultimasFechasAsist,
      tzSheet: ss.getSpreadsheetTimeZone()
    }
  };
}

// ==================== PRE-NÓMINA (SOLO CÁLCULO SIN PERSISTIR) ====================
function calcularPreNomina(data) {
  return calcularNominaInterna(data);
}

// ==================== CONFIRMAR Y PERSISTIR NÓMINA ====================
function confirmarNomina(data) {
  if (!Array.isArray(data.detalles) || data.detalles.length === 0) {
    return { exito: false, mensaje: 'No hay empleados en la pre-nómina para procesar' };
  }
  const sheetNominas = obtenerHojaNominas();
  const sheetDetalle = obtenerHojaDetalleNomina();
  const configResult = obtenerConfigNomina();
  if (!configResult.exito) return { exito: false, mensaje: 'Error al obtener configuración de nómina' };
  const config = configResult.config;

  const idNomina = 'NOM-' + Utilities.formatDate(new Date(), 'America/Caracas', 'yyyyMMddHHmmss');
  let totalBruto = 0;
  let totalEmpleados = 0;
  const horasJornadaNormal = parseFloat(config.horasJornadaNormal) || 8;

  for (let i = 0; i < data.detalles.length; i++) {
    const d = data.detalles[i];
    const salarioBase = parseFloat(d.salarioBase) || 0;
    const tipoSalario = d.tipoSalario || 'hora';
    const tarifaHora = tipoSalario === 'jornada' ? (salarioBase / horasJornadaNormal) : salarioBase;

    const hOrd = parseFloat(d.horasOrdinarias) || 0;
    const hNoctOrd = parseFloat(d.horasNoctOrdinarias) || 0;
    const minRet = parseInt(d.minutosRetardo) || 0;
    const hExtD = parseFloat(d.horasExtDiurnas) || 0;
    const hExtN = parseFloat(d.horasExtNocturnas) || 0;
    const hFer = parseFloat(d.horasFeriado) || 0;
    const bonif = parseFloat(d.bonificaciones) || 0;
    const deduc = parseFloat(d.deducciones) || 0;

    const montoOrd = redondear2(hOrd * tarifaHora);
    const montoBono = redondear2(hNoctOrd * tarifaHora * parseFloat(config.recargoBonoNocturno));
    const montoExtD = redondear2(hExtD * tarifaHora * parseFloat(config.recargoExtraDiurno));
    const montoExtN = redondear2(hExtN * tarifaHora * parseFloat(config.recargoExtraNocturno));
    const montoFer = redondear2(hFer * tarifaHora * parseFloat(config.recargoFeriado));
    const deducRet = redondear2(minRet * (tarifaHora / 60) * parseFloat(config.factorDeducRetardo));
    const totalNeto = redondear2(montoOrd + montoBono + montoExtD + montoExtN + montoFer + bonif - deduc - deducRet);

    totalBruto = redondear2(totalBruto + totalNeto);
    totalEmpleados++;

    const idDetalle = 'DET-' + Date.now() + '-' + Math.floor(Math.random() * 9999) + '-' + d.usuario;
    sheetDetalle.appendRow([
      idDetalle, idNomina, d.usuario, d.nombre, d.turnoNombre,
      parseInt(d.diasLaborables) || 0, parseInt(d.diasTrabajados) || 0, parseInt(d.inasistencias) || 0,
      redondear2(hOrd), redondear2(hNoctOrd), minRet,
      redondear2(hExtD), redondear2(hExtN), redondear2(hFer),
      salarioBase, tipoSalario,
      montoOrd, montoBono, montoExtD, montoExtN, montoFer,
      bonif, deduc, deducRet, totalNeto, d.observaciones || ''
    ]);
  }

  sheetNominas.appendRow([
    idNomina, data.periodo, data.fechaInicio, data.fechaFin,
    (data.feriados || []).join(','),
    Utilities.formatDate(new Date(), 'America/Caracas', 'dd/MM/yyyy HH:mm:ss'),
    totalEmpleados, totalBruto, 'procesada', data.admin || ''
  ]);

  return { exito: true, idNomina: idNomina, totalEmpleados: totalEmpleados, totalBruto: totalBruto };
}

// ==================== GENERAR NÓMINA DIRECTA ====================
function generarNomina(data) {
  const calc = calcularNominaInterna(data);
  if (!calc.exito) return calc;
  const res = confirmarNomina({
    periodo: calc.periodo,
    fechaInicio: calc.fechaInicio,
    fechaFin: calc.fechaFin,
    feriados: calc.feriados,
    admin: data.admin || '',
    detalles: calc.detalles
  });
  if (res.exito) res.alertas = calc.alertas;
  return res;
}

// ==================== LISTAR / DETALLE / EDITAR / ELIMINAR NÓMINAS ====================
function listarNominas() {
  const sheet = obtenerHojaNominas();
  const datos = sheet.getDataRange().getValues();
  const nominas = [];
  for (let i = 1; i < datos.length; i++) {
    if (datos[i][0] && String(datos[i][0]).trim() !== '') {
      nominas.push({
        idNomina: String(datos[i][0]).trim(),
        periodo: String(datos[i][1]).trim(),
        fechaInicio: String(datos[i][2]).trim(),
        fechaFin: String(datos[i][3]).trim(),
        feriadosAdicionales: String(datos[i][4] || '').trim(),
        fechaProcesado: String(datos[i][5]).trim(),
        totalEmpleados: parseInt(datos[i][6]) || 0,
        totalBruto: parseFloat(datos[i][7]) || 0,
        estado: String(datos[i][8]).trim(),
        procesadoPor: String(datos[i][9] || '').trim()
      });
    }
  }
  nominas.reverse(); // Más recientes primero
  return { exito: true, nominas: nominas };
}

function obtenerDetalleNomina(idNomina) {
  const sheet = obtenerHojaDetalleNomina();
  const datos = sheet.getDataRange().getValues();
  const detalles = [];
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][1]).trim() === String(idNomina).trim()) {
      detalles.push({
        idDetalle: String(datos[i][0]).trim(),
        idNomina: String(datos[i][1]).trim(),
        usuario: String(datos[i][2]).trim(),
        nombre: String(datos[i][3]).trim(),
        turnoNombre: String(datos[i][4]).trim(),
        diasLaborables: parseInt(datos[i][5]) || 0,
        diasTrabajados: parseInt(datos[i][6]) || 0,
        inasistencias: parseInt(datos[i][7]) || 0,
        horasOrdinarias: parseFloat(datos[i][8]) || 0,
        horasNoctOrdinarias: parseFloat(datos[i][9]) || 0,
        minutosRetardo: parseInt(datos[i][10]) || 0,
        horasExtDiurnas: parseFloat(datos[i][11]) || 0,
        horasExtNocturnas: parseFloat(datos[i][12]) || 0,
        horasFeriado: parseFloat(datos[i][13]) || 0,
        salarioBase: parseFloat(datos[i][14]) || 0,
        tipoSalario: String(datos[i][15] || 'hora').trim(),
        montoOrdinario: parseFloat(datos[i][16]) || 0,
        montoBonoNocturno: parseFloat(datos[i][17]) || 0,
        montoExtDiurno: parseFloat(datos[i][18]) || 0,
        montoExtNocturno: parseFloat(datos[i][19]) || 0,
        montoFeriado: parseFloat(datos[i][20]) || 0,
        bonificaciones: parseFloat(datos[i][21]) || 0,
        deducciones: parseFloat(datos[i][22]) || 0,
        deducRetardos: parseFloat(datos[i][23]) || 0,
        totalNeto: parseFloat(datos[i][24]) || 0,
        observaciones: String(datos[i][25] || '').trim()
      });
    }
  }
  return { exito: true, detalles: detalles };
}

function actualizarLineaNomina(data) {
  const sheetDet = obtenerHojaDetalleNomina();
  const datos = sheetDet.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim() === String(data.idDetalle).trim()) {
      const fila = i + 1;
      const bonif = parseFloat(data.bonificaciones) || 0;
      const deduc = parseFloat(data.deducciones) || 0;
      const obs = data.observaciones || '';
      sheetDet.getRange(fila, 22).setValue(bonif);
      sheetDet.getRange(fila, 23).setValue(deduc);
      sheetDet.getRange(fila, 26).setValue(obs);
      // Recalcular total neto
      const montoOrd = parseFloat(datos[i][16]) || 0;
      const montoBono = parseFloat(datos[i][17]) || 0;
      const montoExtD = parseFloat(datos[i][18]) || 0;
      const montoExtN = parseFloat(datos[i][19]) || 0;
      const montoFer = parseFloat(datos[i][20]) || 0;
      const deducRet = parseFloat(datos[i][23]) || 0;
      const totalNeto = redondear2(montoOrd + montoBono + montoExtD + montoExtN + montoFer + bonif - deduc - deducRet);
      sheetDet.getRange(fila, 25).setValue(totalNeto);
      // Actualizar total de la nómina padre
      actualizarTotalNomina(data.idNomina);
      return { exito: true, mensaje: 'Línea actualizada', totalNeto: totalNeto };
    }
  }
  return { exito: false, mensaje: 'Línea no encontrada' };
}

function actualizarTotalNomina(idNomina) {
  const sheetDet = obtenerHojaDetalleNomina();
  const sheetNom = obtenerHojaNominas();
  const detData = sheetDet.getDataRange().getValues();
  const nomData = sheetNom.getDataRange().getValues();
  let total = 0;
  for (let i = 1; i < detData.length; i++) {
    if (String(detData[i][1]).trim() === String(idNomina).trim()) {
      total = redondear2(total + (parseFloat(detData[i][24]) || 0));
    }
  }
  for (let i = 1; i < nomData.length; i++) {
    if (String(nomData[i][0]).trim() === String(idNomina).trim()) {
      sheetNom.getRange(i + 1, 8).setValue(total);
      break;
    }
  }
}

function eliminarNomina(idNomina) {
  const sheetNom = obtenerHojaNominas();
  const sheetDet = obtenerHojaDetalleNomina();
  // Eliminar detalles (de atrás hacia adelante para no corromper índices)
  const detData = sheetDet.getDataRange().getValues();
  for (let i = detData.length - 1; i >= 1; i--) {
    if (String(detData[i][1]).trim() === String(idNomina).trim()) {
      sheetDet.deleteRow(i + 1);
    }
  }
  // Eliminar cabecera
  const nomData = sheetNom.getDataRange().getValues();
  for (let i = 1; i < nomData.length; i++) {
    if (String(nomData[i][0]).trim() === String(idNomina).trim()) {
      sheetNom.deleteRow(i + 1);
      return { exito: true, mensaje: 'Nómina eliminada' };
    }
  }
  return { exito: false, mensaje: 'Nómina no encontrada' };
}

// ==================== ÚLTIMA NÓMINA DEL EMPLEADO ====================
function obtenerUltimaNominaEmpleado(usuario) {
  const sheetNom = obtenerHojaNominas();
  const sheetDet = obtenerHojaDetalleNomina();
  const nomData = sheetNom.getDataRange().getValues();
  const detData = sheetDet.getDataRange().getValues();
  if (nomData.length <= 1) return { exito: false, mensaje: 'No hay nóminas procesadas aún' };

  // Recorrer nóminas de más reciente a más antigua
  for (let n = nomData.length - 1; n >= 1; n--) {
    const idNomina = String(nomData[n][0]).trim();
    for (let d = 1; d < detData.length; d++) {
      if (String(detData[d][1]).trim() === idNomina && String(detData[d][2]).trim() === String(usuario).trim()) {
        const configRes = obtenerConfigNomina();
        const moneda = configRes.exito ? configRes.config.moneda : 'Bs.';
        return {
          exito: true,
          nomina: {
            idNomina: idNomina,
            periodo: String(nomData[n][1]).trim(),
            fechaInicio: String(nomData[n][2]).trim(),
            fechaFin: String(nomData[n][3]).trim(),
            fechaProcesado: String(nomData[n][5]).trim()
          },
          detalle: {
            nombre: String(detData[d][3]).trim(),
            turnoNombre: String(detData[d][4]).trim(),
            diasLaborables: parseInt(detData[d][5]) || 0,
            diasTrabajados: parseInt(detData[d][6]) || 0,
            inasistencias: parseInt(detData[d][7]) || 0,
            horasOrdinarias: parseFloat(detData[d][8]) || 0,
            horasNoctOrdinarias: parseFloat(detData[d][9]) || 0,
            minutosRetardo: parseInt(detData[d][10]) || 0,
            horasExtDiurnas: parseFloat(detData[d][11]) || 0,
            horasExtNocturnas: parseFloat(detData[d][12]) || 0,
            horasFeriado: parseFloat(detData[d][13]) || 0,
            montoOrdinario: parseFloat(detData[d][16]) || 0,
            montoBonoNocturno: parseFloat(detData[d][17]) || 0,
            montoExtDiurno: parseFloat(detData[d][18]) || 0,
            montoExtNocturno: parseFloat(detData[d][19]) || 0,
            montoFeriado: parseFloat(detData[d][20]) || 0,
            bonificaciones: parseFloat(detData[d][21]) || 0,
            deducciones: parseFloat(detData[d][22]) || 0,
            deducRetardos: parseFloat(detData[d][23]) || 0,
            totalNeto: parseFloat(detData[d][24]) || 0,
            observaciones: String(detData[d][25] || '').trim()
          },
          moneda: moneda
        };
      }
    }
  }
  return { exito: false, mensaje: 'No se encontró nómina para este empleado' };
}

// ==================== AUXILIARES ====================
function formatearFecha(valor) {
  if (!valor) return '';
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'America/Caracas';
  if (esFechaGS(valor)) {
    return Utilities.formatDate(valor, tz, 'dd/MM/yyyy');
  }
  const d = parsearFechaGS(valor);
  if (d) return pad2(d.getDate()) + '/' + pad2(d.getMonth() + 1) + '/' + d.getFullYear();
  return String(valor).trim();
}

function formatearHora(valor) {
  if (!valor) return '';
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'America/Caracas';
  if (esFechaGS(valor)) return Utilities.formatDate(valor, tz, 'HH:mm:ss');
  const s = String(valor).trim();
  const m = s.match(/(\d{2}:\d{2}:\d{2})/);
  if (m && s.indexOf('GMT') !== -1) return m[1];
  return s;
}

function calcularTiempos(fila, sheet) {
  const entrada = sheet.getRange(fila, 5).getValue();
  const salida = sheet.getRange(fila, 13).getValue();
  if (!entrada || !salida) return { productivo: 'N/A', total: 'N/A' };
  const e = parsearHora(entrada);
  const s = parsearHora(salida);
  let totalMs = s - e;
  let productivoMs = totalMs;
  const iniRef = sheet.getRange(fila, 8).getValue();
  const finRef = sheet.getRange(fila, 10).getValue();
  if (iniRef && finRef) productivoMs = totalMs - (parsearHora(finRef) - parsearHora(iniRef));
  return { total: formatearDuracion(totalMs), productivo: formatearDuracion(productivoMs) };
}

function parsearHora(valor) {
  if (valor instanceof Date) return valor;
  const partes = String(valor).trim().split(':');
  const hoy = new Date();
  hoy.setHours(parseInt(partes[0]), parseInt(partes[1]), parseInt(partes[2]) || 0, 0);
  return hoy;
}

function formatearDuracion(ms) {
  if (ms < 0) return '00:00:00';
  const h = Math.floor(ms / 3600000);
  const m = Math.floor((ms % 3600000) / 60000);
  const s = Math.floor((ms % 60000) / 1000);
  return pad2(h) + ':' + pad2(m) + ':' + pad2(s);
}

function pad2(n) { return n < 10 ? '0' + n : '' + n; }

function guardarFoto(base64, nombre) {
  try {
    const carpeta = DriveApp.getFoldersByName('Fotos_Asistencia').hasNext()
      ? DriveApp.getFoldersByName('Fotos_Asistencia').next()
      : DriveApp.createFolder('Fotos_Asistencia');
    const blob = Utilities.newBlob(Utilities.base64Decode(base64.split(',')[1]), 'image/jpeg', nombre + '.jpg');
    const archivo = carpeta.createFile(blob);
    archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return archivo.getUrl();
  } catch (error) {
    return 'Error: ' + error.message;
  }
}