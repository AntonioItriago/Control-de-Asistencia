const SPREADSHEET_ID = '16lNZjqLUGSRWVnWEGgWw3VnnN425FouaLEGtGzR6s2c';

function getSS() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}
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
      case 'reporte_asistencia_personal':
        respuesta = generarReporteAsistenciaPersonal(data);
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
  const usuarioBuscado = String(data.usuario || '').trim().toLowerCase();

  let filaRegistro = -1;

  for (let i = 1; i < datos.length; i++) {
    const usuarioFila = String(datos[i][1] || '').trim().toLowerCase();
    const fechaFilaRaw = datos[i][3];

    let fechaFilaISO = '';
    if (fechaFilaRaw instanceof Date) {
      fechaFilaISO = Utilities.formatDate(fechaFilaRaw, 'America/Caracas', 'yyyy-MM-dd');
    } else {
      const fechaStr = String(fechaFilaRaw || '').trim();
      const matchDMY = fechaStr.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (matchDMY) {
        fechaFilaISO = matchDMY[3] + '-' + pad2(parseInt(matchDMY[2], 10)) + '-' + pad2(parseInt(matchDMY[1], 10));
      } else if (fechaStr.match(/^\d{4}-\d{2}-\d{2}$/)) {
        fechaFilaISO = fechaStr;
      } else {
        fechaFilaISO = fechaStr;
      }
    }

    if (usuarioFila === usuarioBuscado && fechaFilaISO === fechaHoyISO) {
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
    '',
    '',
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

function normalizarHoraTextoTurno(valor) {
  if (!valor && valor !== 0) return '';
  if (esFechaGS(valor)) {
    return Utilities.formatDate(valor, 'America/Caracas', 'HH:mm');
  }
  const s = String(valor).trim().replace(/^'/, '');
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  return m ? pad2(parseInt(m[1], 10)) + ':' + m[2] : s;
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
  const horaEntradaTxt = "'" + normalizarHoraTextoTurno(data.horaEntrada);
  const horaSalidaTxt = "'" + normalizarHoraTextoTurno(data.horaSalida);
  sheet.appendRow([id, data.nombre, horaEntradaTxt, horaSalidaTxt, parseInt(data.toleranciaMinutos) || 0, data.diasLaborables || '1,2,3,4,5', data.descripcion || '']);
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
        horaEntrada: normalizarHoraTextoTurno(datos[i][2]),
        horaSalida: normalizarHoraTextoTurno(datos[i][3]),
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
      if (data.horaEntrada !== undefined) sheet.getRange(fila, 3).setValue("'" + normalizarHoraTextoTurno(data.horaEntrada));
      if (data.horaSalida !== undefined) sheet.getRange(fila, 4).setValue("'" + normalizarHoraTextoTurno(data.horaSalida));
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

// ==================== REPORTE ASISTENCIA PERSONAL POR FECHAS ====================
function esFechaGS(v) {
  return Boolean(v && (v instanceof Date || Object.prototype.toString.call(v) === '[object Date]' || typeof v.getTime === 'function'));
}

function parsearFechaGS(fechaStr) {
  if (!fechaStr) return null;
  if (esFechaGS(fechaStr)) return new Date(fechaStr.getFullYear(), fechaStr.getMonth(), fechaStr.getDate());
  const s = String(fechaStr).trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(parseInt(m[3]), parseInt(m[2]) - 1, parseInt(m[1]));
  const m2 = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m2) return new Date(parseInt(m2[1]), parseInt(m2[2]) - 1, parseInt(m2[3]));
  const f = new Date(s);
  if (!isNaN(f.getTime())) return new Date(f.getFullYear(), f.getMonth(), f.getDate());
  return null;
}

function parsearHoraAMinutos(hora) {
  if (!hora || hora === '' || hora === '-') return -1;
  const partes = String(hora).trim().split(':');
  if (partes.length < 2) return -1;
  const h = parseInt(partes[0]);
  const m = parseInt(partes[1]);
  if (isNaN(h) || isNaN(m)) return -1;
  return h * 60 + m;
}

function redondear2(n) { return Math.round(n * 100) / 100; }

function calcularHorasJornadaLite(horaEntrada, horaSalida, horaComidaIn, horaComidaOut, turno) {
  const entMin = parsearHoraAMinutos(horaEntrada);
  const salMin = parsearHoraAMinutos(horaSalida);
  if (entMin < 0 || salMin < 0) return { horasTrabajadas: 0, horasExtras: 0 };

  let totalMin = salMin - entMin;
  if (totalMin < 0) totalMin += 1440;

  const comInMin = parsearHoraAMinutos(horaComidaIn);
  const comOutMin = parsearHoraAMinutos(horaComidaOut);
  if (comInMin >= 0 && comOutMin >= 0) {
    let comida = comOutMin - comInMin;
    if (comida < 0) comida += 1440;
    totalMin = Math.max(0, totalMin - comida);
  }

  let horasJornadaNormal = 8;
  if (turno && turno.horaEntrada && turno.horaSalida) {
    const tEnt = parsearHoraAMinutos(turno.horaEntrada);
    const tSal = parsearHoraAMinutos(turno.horaSalida);
    if (tEnt >= 0 && tSal >= 0) {
      let durTurno = tSal - tEnt;
      if (durTurno < 0) durTurno += 1440;
      const horasBrutasTurno = durTurno / 60;
      horasJornadaNormal = horasBrutasTurno > 6 ? redondear2(horasBrutasTurno - 1) : redondear2(horasBrutasTurno);
    }
  }

  const totalHoras = totalMin / 60;
  const horasExtras = Math.max(0, totalHoras - horasJornadaNormal);
  return {
    horasTrabajadas: redondear2(totalHoras),
    horasExtras: redondear2(horasExtras)
  };
}

function generarReporteAsistenciaPersonal(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fechaInicioObj = parsearFechaGS(data.fechaInicio);
  const fechaFinObj = parsearFechaGS(data.fechaFin);
  if (!fechaInicioObj || !fechaFinObj) return { exito: false, mensaje: 'Fechas inválidas' };
  if (fechaFinObj < fechaInicioObj) return { exito: false, mensaje: 'La fecha fin debe ser posterior o igual a la fecha inicio' };

  const empResult = listarEmpleados();
  if (!empResult.exito) return { exito: false, mensaje: 'Error al obtener empleados' };

  const turnosResult = listarTurnos();
  const turnosMap = {};
  if (turnosResult.exito) {
    turnosResult.turnos.forEach(function(t) { turnosMap[t.id] = t; });
  }

  const asistPorUsuario = {};
  const sheetAsist = ss.getSheetByName('Asistencias');
  if (sheetAsist) {
    const asistData = sheetAsist.getDataRange().getValues();
    for (let i = 1; i < asistData.length; i++) {
      const usr = String(asistData[i][1] || '').trim();
      const fecObj = parsearFechaGS(asistData[i][3]);
      if (!usr || !fecObj) continue;
      if (fecObj < fechaInicioObj || fecObj > fechaFinObj) continue;

      const fechaStr = pad2(fecObj.getDate()) + '/' + pad2(fecObj.getMonth() + 1) + '/' + fecObj.getFullYear();
      const hEnt = formatearHora(asistData[i][4]);
      const hComIn = formatearHora(asistData[i][7]);
      const hComOut = formatearHora(asistData[i][9]);
      const hSal = formatearHora(asistData[i][12]);

      if (!asistPorUsuario[usr]) asistPorUsuario[usr] = [];
      asistPorUsuario[usr].push({
        ts: fecObj.getTime(),
        fecha: fechaStr,
        horaEntrada: hEnt,
        horaSalida: hSal,
        horaComidaIn: hComIn,
        horaComidaOut: hComOut
      });
    }
  }

  const reporte = [];
  for (let ei = 0; ei < empResult.empleados.length; ei++) {
    const emp = empResult.empleados[ei];
    const turno = emp.turnoId && turnosMap[emp.turnoId] ? turnosMap[emp.turnoId] : null;
    const regs = (asistPorUsuario[emp.usuario] || []).sort(function(a, b) { return a.ts - b.ts; });

    const fechasTrabajadas = [];
    let totalHorasTrabajadas = 0;
    let totalHorasExtras = 0;

    for (let r = 0; r < regs.length; r++) {
      const reg = regs[r];
      if (!reg.horaEntrada) continue;
      fechasTrabajadas.push(reg.fecha);
      if (reg.horaSalida) {
        const calc = calcularHorasJornadaLite(reg.horaEntrada, reg.horaSalida, reg.horaComidaIn, reg.horaComidaOut, turno);
        totalHorasTrabajadas = redondear2(totalHorasTrabajadas + calc.horasTrabajadas);
        totalHorasExtras = redondear2(totalHorasExtras + calc.horasExtras);
      }
    }

    reporte.push({
      usuario: emp.usuario,
      cedula: emp.cedula || '-',
      nombre: emp.nombre,
      area: emp.area || '-',
      cargo: emp.cargo || '-',
      turnoNombre: turno ? turno.nombre : 'Sin turno',
      diasTrabajados: fechasTrabajadas.length,
      fechasTrabajadas: fechasTrabajadas,
      horasTrabajadas: totalHorasTrabajadas,
      horasExtras: totalHorasExtras
    });
  }

  return {
    exito: true,
    fechaInicio: pad2(fechaInicioObj.getDate()) + '/' + pad2(fechaInicioObj.getMonth() + 1) + '/' + fechaInicioObj.getFullYear(),
    fechaFin: pad2(fechaFinObj.getDate()) + '/' + pad2(fechaFinObj.getMonth() + 1) + '/' + fechaFinObj.getFullYear(),
    reporte: reporte
  };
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