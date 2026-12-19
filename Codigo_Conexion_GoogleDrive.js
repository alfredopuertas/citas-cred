/**
 * BACKEND GOOGLE APPS SCRIPT - SISTEMA DE CITAS CRED Y SULFATO FERROSO (C.S. CHILCA)
 * ====================================================================================
 * INSTRUCCIONES PASO A PASO:
 * 1. Sube y abre tu archivo 'Plantilla_Maestra_GoogleDrive_CRED.xlsx' en Google Drive
 *    y guárdalo como Hoja de Cálculo de Google (Archivo > Guardar como hojas de cálculo de Google).
 * 2. En el menú superior, haz clic en Extensiones > Apps Script.
 * 3. Borra todo el texto que salga y pega este código completo.
 * 4. Haz clic en el botón azul "Implementar" > "Nueva implementación".
 * 5. En "Seleccionar tipo" elige "Aplicación web".
 * 6. En "Ejecutar como" elige "Yo".
 * 7. En "Quién tiene acceso" elige "Cualquier persona".
 * 8. Haz clic en "Implementar", autoriza los permisos y copia la URL de la Aplicación Web.
 * 9. Pega esa URL en el panel de Ajustes de Administrador (PIN 9999) dentro del aplicativo.
 */

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).toUpperCase() : '';

  if (action === 'GET_TABLERO_1A') {
    const res = construirTablero1A(ss);
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  }

  ensureSheetsExist(ss);

  const personal = getSheetData(ss.getSheetByName('Personal_Autorizado'));
  const consultorios = getSheetData(ss.getSheetByName('Habilitar_Consultorio_B'));
  const citas = getSheetData(ss.getSheetByName('Registro_Citas_En_Vivo'));

  return ContentService.createTextOutput(JSON.stringify({
    status: 'ok',
    timestamp: new Date().toISOString(),
    personal: personal,
    consultorios: consultorios,
    citas: citas
  })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // Evita cruces si 2 enfermeras agendan al mismo segundo

  try {
    const rawContent = e.postData ? e.postData.contents : '{}';
    const payload = JSON.parse(rawContent);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheetsExist(ss);

    if (payload.action === 'CREAR_CITA') {
      const sheet = ss.getSheetByName('Registro_Citas_En_Vivo');
      const d = payload.data || {};
      const fecha = d.date || d.fecha || '';
      const turno = d.shift === 'TARDE' ? 'Tarde' : (d.shift === 'MANANA' ? 'Mañana' : (d.turno || 'Mañana'));
      const hora = d.time || d.hora || '';
      const bloques = Number(d.blocks || d.bloques || 1);
      const consultorio = String(d.consultorio || 'A').replace('Consultorio ', '');
      const hcl = d.hcl || '';
      const dni = d.dni || '';
      const nombreMenor = d.name || d.nombreMenor || '';
      const fechaNac = d.dob || d.fechaNac || '';
      const servicio = d.service || d.servicio || 'CRED';
      const prematuro = (d.isPrematuro || d.prematuro === 'SI' || d.prematuro === true) ? 'SI' : 'NO';
      const nombrePadre = d.parentName || d.nombrePadre || '';
      const celular1 = d.phone1 || d.celular1 || '';
      const celular2 = d.phone2 || d.celular2 || '';
      const estado = d.status || d.estado || 'PENDIENTE';
      const registradoPor = d.bookedBy || d.registradoPor || '';
      const detalle = d.detail || '';

      // Si ya existe ese ID (ej. reprogramación), actualiza la fila en lugar de duplicarla
      const rows = sheet.getDataRange().getValues();
      let updated = false;
      for (let i = 3; i < rows.length; i++) {
        if (String(rows[i][0]) === String(d.id)) {
          sheet.getRange(i + 1, 1, 1, 19).setValues([[
            d.id, fecha, turno, hora, bloques, bloques * 20,
            'Consultorio ' + consultorio, hcl, dni, nombreMenor, fechaNac,
            servicio, prematuro, nombrePadre, celular1, celular2, estado, registradoPor, detalle
          ]]);
          updated = true;
          break;
        }
      }

      if (!updated) {
        sheet.appendRow([
          d.id, fecha, turno, hora, bloques, bloques * 20,
          'Consultorio ' + consultorio, hcl, dni, nombreMenor, fechaNac,
          servicio, prematuro, nombrePadre, celular1, celular2, estado, registradoPor, detalle
        ]);
      }

    } else if (payload.action === 'ACTUALIZAR_ESTADO') {
      const sheet = ss.getSheetByName('Registro_Citas_En_Vivo');
      const rows = sheet.getDataRange().getValues();
      let citaDni = '';
      let citaServicio = '';
      for (let i = 3; i < rows.length; i++) {
        if (String(rows[i][0]) === String(payload.id)) {
          sheet.getRange(i + 1, 17).setValue(payload.estado);
          if (payload.nuevaFecha) sheet.getRange(i + 1, 2).setValue(payload.nuevaFecha);
          if (payload.nuevoTurno || payload[' nuevoTurno']) sheet.getRange(i + 1, 3).setValue(payload.nuevoTurno || payload[' nuevoTurno']);
          if (payload.nuevaHora) sheet.getRange(i + 1, 4).setValue(payload.nuevaHora);
          if (payload.nuevoConsultorio) sheet.getRange(i + 1, 7).setValue('Consultorio ' + String(payload.nuevoConsultorio).replace('Consultorio ', ''));
          citaDni = String(rows[i][8] || '').trim();
          citaServicio = String(rows[i][11] || '').trim();
          break;
        }
      }
      if (payload.estado === 'ATENDIDO' && (payload.dni || citaDni)) {
        avanzarControlEnMasterDesdeCita(
          ss,
          String(payload.dni || citaDni),
          String(payload.servicio || citaServicio),
          payload.controlNum ? Number(payload.controlNum) : 0,
          payload.fechaAtencion || formatCellDate(new Date())
        );
      }

    } else if (payload.action === 'ELIMINAR_CITA') {
      const sheet = ss.getSheetByName('Registro_Citas_En_Vivo');
      const rows = sheet.getDataRange().getValues();
      for (let i = 3; i < rows.length; i++) {
        if (String(rows[i][0]) === String(payload.id)) {
          sheet.deleteRow(i + 1);
          break;
        }
      }

    } else if (payload.action === 'TOGGLE_CONSULTORIO_B') {
      const sheet = ss.getSheetByName('Habilitar_Consultorio_B');
      const rows = sheet.getDataRange().getValues();
      let found = false;
      for (let i = 3; i < rows.length; i++) {
        const cellDate = formatCellDate(rows[i][0]);
        if (cellDate === payload.fecha) {
          sheet.getRange(i + 1, 3).setValue(payload.habilitarB ? 'SI' : 'NO');
          found = true;
          break;
        }
      }
      if (!found) {
        sheet.appendRow([payload.fecha, 'ACTIVO', payload.habilitarB ? 'SI' : 'NO', '', '']);
      }

    } else if (payload.action === 'GUARDAR_PERSONAL') {
      const sheet = ss.getSheetByName('Personal_Autorizado');
      if (Array.isArray(payload.personal) && payload.personal.length > 0) {
        const lastRow = sheet.getLastRow();
        if (lastRow >= 4) {
          sheet.getRange(4, 1, lastRow - 3, 6).clearContent();
        }
        const newRows = payload.personal.map(u => [
          u.id || '',
          u.name || '',
          u.role || 'Enfermera',
          u.code || '',
          u.pin || '1001',
          u.active ? 'ACTIVO' : 'SUSPENDIDO'
        ]);
        sheet.getRange(4, 1, newRows.length, 6).setValues(newRows);
      }
      sincronizarPersonalAFirebase(ss);

    } else if (payload.action === 'IMPORTAR_HIS_FILTRADO') {
      const expectedToken = PropertiesService.getScriptProperties().getProperty('IMPORT_TOKEN');
      if (expectedToken && payload.token !== expectedToken) {
        return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Token inválido' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const resumen = importarHisFiltradoEnMaster(ss, payload.registros || []);
      const td1aGuardados = guardarTd1ACache(ss, payload.registros || []);
      resumen.td1a_cache = td1aGuardados;
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', resumen: resumen }))
        .setMimeType(ContentService.MimeType.JSON);

    } else if (payload.action === 'ACTUALIZAR_DATOS_MASTER') {
      actualizarDatosNominalesMaster(ss, payload.data || {});

    } else if (payload.action === 'ACTUALIZAR_HOJA_1A') {
      const upd1A = actualizarHoja1ADesdeApp(ss, payload.data || payload);
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', resultado: upd1A }))
        .setMimeType(ContentService.MimeType.JSON);

    } else if (payload.action === 'ACTUALIZAR_HOJA_1A_LOTE') {
      const updLote = actualizarHoja1ALoteDesdeApp(ss, payload.dni, payload.items || []);
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', resultado: updLote }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function formatCellDate(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]') {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || 'America/Lima', 'yyyy-MM-dd');
  }
  return String(val).substring(0, 10);
}

function getSheetData(sheet) {
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length < 4) return [];
  const headers = values[2];
  return values.slice(3).filter(r => r[0] !== '').map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      if (!h) return;
      let val = row[i];
      if (Object.prototype.toString.call(val) === '[object Date]') {
        // Si la columna es Hora_Inicio, formatear HH:mm; si es fecha, yyyy-MM-dd
        if (String(h).toLowerCase().indexOf('hora') !== -1) {
          val = Utilities.formatDate(val, Session.getScriptTimeZone() || 'America/Lima', 'HH:mm');
        } else {
          val = Utilities.formatDate(val, Session.getScriptTimeZone() || 'America/Lima', 'yyyy-MM-dd');
        }
      }
      obj[h] = val;
    });
    return obj;
  });
}

function ensureSheetsExist(ss) {
  if (!ss.getSheetByName('Personal_Autorizado')) {
    const s1 = ss.insertSheet('Personal_Autorizado');
    s1.getRange(1, 1).setValue('CENTRO DE SALUD CHILCA - GESTIÓN DE PERSONAL AUTORIZADO (CRED / SULFATO FERROSO)');
    s1.getRange(3, 1, 1, 6).setValues([['ID_Usuario', 'Nombre_Completo', 'Rol_Sistema', 'DNI_Personal', 'PIN_Acceso', 'Estado']]);
  }
  if (!ss.getSheetByName('Habilitar_Consultorio_B')) {
    const s2 = ss.insertSheet('Habilitar_Consultorio_B');
    s2.getRange(1, 1).setValue('PROGRAMACIÓN DE CONSULTORIOS POR FECHA (ORDEN DE JEFATURA)');
    s2.getRange(3, 1, 1, 5).setValues([['Fecha (AAAA-MM-DD)', 'Consultorio_A', 'Habilitar_Consultorio_B', 'Enfermera_Turno_Mañana', 'Enfermera_Turno_Tarde']]);
  }
  if (!ss.getSheetByName('Registro_Citas_En_Vivo')) {
    const s3 = ss.insertSheet('Registro_Citas_En_Vivo');
    s3.getRange(1, 1).setValue('BASE DE DATOS EN VIVO DE CITAS AGENDADAS (CRED Y SULFATO FERROSO)');
    s3.getRange(3, 1, 1, 19).setValues([[
      'ID_Cita', 'Fecha_Cita', 'Turno', 'Hora_Inicio', 'Bloques_20min', 'Duracion_Min',
      'Consultorio', 'Nro_HCl', 'DNI_Menor', 'Nombre_Menor', 'Fecha_Nacimiento',
      'Servicio', 'CRED_Prematuro', 'Nombre_Padre_Madre', 'Celular_Principal',
      'Celular_Secundario', 'Estado_Cita', 'Registrado_Por', 'Detalle_Nota'
    ]]);
  }
  if (!ss.getSheetByName('Master')) {
    const s4 = ss.insertSheet('Master');
    s4.getRange(1, 1).setValue('PADRON MAESTRO NOMINAL CRED Y SULFATO FERROSO (1 AÑO - C.S. CHILCA)');
    s4.getRange(3, 1, 1, 25).setValues([MASTER_HEADERS]);
  }
}

const MASTER_HEADERS = [
  'DNI', 'HCL', 'Apellidos_Nombres', 'Sexo', 'Fecha_Nac', 'Edad_Meses',
  'Celular', 'Sector', 'Direccion', 'Estado_Paciente',
  'Ultimo_CRED_Num', 'Fecha_Ultimo_CRED', 'Prox_CRED_Num', 'Fecha_Prox_CRED', 'Mes_Prox_CRED', 'Estado_Control_CRED',
  'Ultimo_SF_Num', 'Fecha_Ultimo_SF', 'Prox_SF_Num', 'Fecha_Prox_SF', 'Mes_Prox_SF',
  'Ultima_Hb', 'Alerta_Datos', 'Fuente', 'Observaciones'
];

const CRED_1A_MESES = { 1: 12, 2: 15, 3: 18, 4: 21 };
const SF_1A_MESES = { 1: 15, 2: 17, 3: 19 };

function addMonthsIso(fechaNacStr, months) {
  if (!fechaNacStr) return '';
  const parts = String(fechaNacStr).substring(0, 10).split('-');
  if (parts.length !== 3) return '';
  const y = Number(parts[0]);
  const m = Number(parts[1]) - 1;
  const d = Number(parts[2]);
  const dt = new Date(y, m + months, d);
  // Ajuste fin de mes si desborda (ej. 31 -> 30/28)
  if (dt.getDate() !== d) dt.setDate(0);
  return Utilities.formatDate(dt, Session.getScriptTimeZone() || 'America/Lima', 'yyyy-MM-dd');
}

function calcMesesEdad(fechaNacStr) {
  if (!fechaNacStr) return '';
  const parts = String(fechaNacStr).substring(0, 10).split('-');
  if (parts.length !== 3) return '';
  const fnac = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  const hoy = new Date();
  let meses = (hoy.getFullYear() - fnac.getFullYear()) * 12 + (hoy.getMonth() - fnac.getMonth());
  if (hoy.getDate() < fnac.getDate()) meses--;
  return Math.max(0, meses);
}

function calcSiguienteControl(fechaNacStr, ultimoNum, tablaMeses, maxNum) {
  if (!fechaNacStr) return { prox: '', fecha: '', mes: '' };
  const ult = Number(ultimoNum || 0);
  const prox = ult + 1;
  if (prox > maxNum) return { prox: 'COMPLETO', fecha: '', mes: '' };
  const fecha = addMonthsIso(fechaNacStr, tablaMeses[prox]);
  return { prox: String(prox), fecha: fecha, mes: fecha ? fecha.substring(0, 7) : '' };
}

function calcEstadoControlCred(proxNum, fechaProxStr) {
  if (proxNum === 'COMPLETO') return 'COMPLETO';
  if (!fechaProxStr) return '';
  const hoyStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'America/Lima', 'yyyy-MM-dd');
  if (fechaProxStr < hoyStr) return 'ATRASADO';
  const limite30 = new Date();
  limite30.setDate(limite30.getDate() + 30);
  const limStr = Utilities.formatDate(limite30, Session.getScriptTimeZone() || 'America/Lima', 'yyyy-MM-dd');
  return fechaProxStr <= limStr ? 'PROXIMO_30D' : 'FUTURO';
}

function buildAlertaDatos(rowObj) {
  const faltan = [];
  if (!rowObj.DNI) faltan.push('DNI');
  if (!rowObj.Apellidos_Nombres) faltan.push('Nombres');
  if (!rowObj.Celular) faltan.push('Celular');
  if (!rowObj.Direccion && !rowObj.Sector) faltan.push('Dirección');
  return faltan.length ? ('⚠️ Completar: ' + faltan.join(', ')) : 'OK';
}

function importarHisFiltradoEnMaster(ss, registros) {
  const sheet = ss.getSheetByName('Master');
  const values = sheet.getDataRange().getValues();
  const headers = MASTER_HEADERS;

  // Mapear filas existentes por DNI o HCL
  const existingRows = [];
  const indexByKey = {};
  for (let i = 3; i < values.length; i++) {
    const row = values[i];
    if (!row[0] && !row[1] && !row[2]) continue;
    const obj = {};
    headers.forEach((h, idx) => {
      let val = row[idx];
      if (Object.prototype.toString.call(val) === '[object Date]') {
        val = Utilities.formatDate(val, Session.getScriptTimeZone() || 'America/Lima', 'yyyy-MM-dd');
      }
      obj[h] = val === null || val === undefined ? '' : String(val).trim();
    });
    const key = obj.DNI ? obj.DNI : (obj.HCL ? 'HCL:' + obj.HCL : '');
    if (key) indexByKey[key] = existingRows.length;
    existingRows.push(obj);
  }

  let insertados = 0;
  let actualizados = 0;
  const fechasAtencionPorDni = {};

  registros.forEach(reg => {
    const dni = String(reg.DNI || reg.dni || '').trim();
    const hcl = String(reg.HCL || reg.hcl || '').trim();
    const key = dni ? dni : (hcl ? 'HCL:' + hcl : '');
    if (!key) return;

    const regUltCred = Number(reg.Ultimo_CRED_Num || 0);
    const regFechaCred = String(reg.Fecha_Ultimo_CRED || '').substring(0, 10);
    const regUltSf = Number(reg.Ultimo_SF_Num || 0);
    const regFechaSf = String(reg.Fecha_Ultimo_SF || '').substring(0, 10);

    if (dni && (regFechaCred || regFechaSf)) {
      fechasAtencionPorDni[dni] = { cred: regFechaCred, sf: regFechaSf };
    }

    if (indexByKey[key] === undefined) {
      const fnac = String(reg.Fecha_Nac || '').substring(0, 10);
      const nextCred = calcSiguienteControl(fnac, regUltCred, CRED_1A_MESES, 4);
      const nextSf = calcSiguienteControl(fnac, regUltSf, SF_1A_MESES, 3);
      const nuevo = {
        DNI: dni,
        HCL: hcl,
        Apellidos_Nombres: String(reg.Apellidos_Nombres || '').trim(),
        Sexo: String(reg.Sexo || '').trim(),
        Fecha_Nac: fnac,
        Edad_Meses: String(reg.Edad_Meses || calcMesesEdad(fnac)),
        Celular: String(reg.Celular || '').trim(),
        Sector: String(reg.Sector || '').trim(),
        Direccion: String(reg.Direccion || '').trim(),
        Estado_Paciente: String(reg.Estado_Paciente || 'ACTIVO').trim(),
        Ultimo_CRED_Num: regUltCred ? String(regUltCred) : '',
        Fecha_Ultimo_CRED: regFechaCred,
        Prox_CRED_Num: nextCred.prox,
        Fecha_Prox_CRED: nextCred.fecha,
        Mes_Prox_CRED: nextCred.mes,
        Estado_Control_CRED: calcEstadoControlCred(nextCred.prox, nextCred.fecha),
        Ultimo_SF_Num: regUltSf ? String(regUltSf) : '',
        Fecha_Ultimo_SF: regFechaSf,
        Prox_SF_Num: nextSf.prox,
        Fecha_Prox_SF: nextSf.fecha,
        Mes_Prox_SF: nextSf.mes,
        Ultima_Hb: String(reg.Ultima_Hb || '').trim(),
        Alerta_Datos: '',
        Fuente: String(reg.Fuente || 'TD_HIS').trim(),
        Observaciones: String(reg.Observaciones || '').trim()
      };
      nuevo.Alerta_Datos = buildAlertaDatos(nuevo);
      indexByKey[key] = existingRows.length;
      existingRows.push(nuevo);
      insertados++;
    } else {
      const cur = existingRows[indexByKey[key]];
      // Preservar datos nominales existentes; solo completar si estaban vacíos
      if (!cur.HCL && hcl) cur.HCL = hcl;
      if (!cur.Apellidos_Nombres && reg.Apellidos_Nombres) cur.Apellidos_Nombres = String(reg.Apellidos_Nombres).trim();
      if (!cur.Sexo && reg.Sexo) cur.Sexo = String(reg.Sexo).trim();
      if (!cur.Fecha_Nac && reg.Fecha_Nac) cur.Fecha_Nac = String(reg.Fecha_Nac).substring(0, 10);
      if (!cur.Celular && reg.Celular) cur.Celular = String(reg.Celular).trim();
      if (!cur.Sector && reg.Sector) cur.Sector = String(reg.Sector).trim();
      if (!cur.Direccion && reg.Direccion) cur.Direccion = String(reg.Direccion).trim();
      if (reg.Ultima_Hb) cur.Ultima_Hb = String(reg.Ultima_Hb).trim();
      if (!cur.Observaciones && reg.Observaciones) cur.Observaciones = String(reg.Observaciones).trim();

      // Regla de avance monotónico CRED (solo hacia adelante, o sella fecha HIS si es igual)
      const curCred = Number(cur.Ultimo_CRED_Num || 0);
      if (regUltCred > curCred) {
        cur.Ultimo_CRED_Num = String(regUltCred);
        cur.Fecha_Ultimo_CRED = regFechaCred;
      } else if (regUltCred === curCred && regUltCred > 0 && regFechaCred) {
        cur.Fecha_Ultimo_CRED = regFechaCred;
      }

      // Regla de avance monotónico SF
      const curSf = Number(cur.Ultimo_SF_Num || 0);
      if (regUltSf > curSf) {
        cur.Ultimo_SF_Num = String(regUltSf);
        cur.Fecha_Ultimo_SF = regFechaSf;
      } else if (regUltSf === curSf && regUltSf > 0 && regFechaSf) {
        cur.Fecha_Ultimo_SF = regFechaSf;
      }

      const nextCred = calcSiguienteControl(cur.Fecha_Nac, cur.Ultimo_CRED_Num, CRED_1A_MESES, 4);
      cur.Prox_CRED_Num = nextCred.prox;
      cur.Fecha_Prox_CRED = nextCred.fecha;
      cur.Mes_Prox_CRED = nextCred.mes;
      cur.Estado_Control_CRED = calcEstadoControlCred(nextCred.prox, nextCred.fecha);

      const nextSf = calcSiguienteControl(cur.Fecha_Nac, cur.Ultimo_SF_Num, SF_1A_MESES, 3);
      cur.Prox_SF_Num = nextSf.prox;
      cur.Fecha_Prox_SF = nextSf.fecha;
      cur.Mes_Prox_SF = nextSf.mes;

      cur.Edad_Meses = String(calcMesesEdad(cur.Fecha_Nac));
      cur.Alerta_Datos = buildAlertaDatos(cur);
      actualizados++;
    }
  });

  if (existingRows.length > 0) {
    const outMatrix = existingRows.map(obj => headers.map(h => obj[h] || ''));
    const lastRow = sheet.getLastRow();
    if (lastRow >= 4) {
      sheet.getRange(4, 1, lastRow - 3, headers.length).clearContent();
    }
    sheet.getRange(4, 1, outMatrix.length, headers.length).setValues(outMatrix);
  }

  // Cruce automático contra Registro_Citas_En_Vivo: marcar PENDIENTE -> ATENDIDO si ya figura en HIS
  const citasCerradas = cruzarCitasPendientesConHis(ss, fechasAtencionPorDni);
  try {
    generarColasDiariasFirebase();
  } catch (e) {
    Logger.log('Aviso colas Firebase: ' + e.message);
  }
  return {
    insertados: insertados,
    actualizados: actualizados,
    totalMaster: existingRows.length,
    citasAutoAtendidas: citasCerradas.length,
    citasAtendidasIds: citasCerradas
  };
}

function cruzarCitasPendientesConHis(ss, fechasAtencionPorDni) {
  const sheet = ss.getSheetByName('Registro_Citas_En_Vivo');
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  if (rows.length < 4) return [];

  const cerradas = [];
  let changed = false;
  for (let i = 3; i < rows.length; i++) {
    const estado = String(rows[i][16] || '').trim().toUpperCase();
    if (estado !== 'PENDIENTE') continue;

    const dni = String(rows[i][8] || '').trim();
    const atInfo = fechasAtencionPorDni[dni];
    if (!atInfo) continue;

    const fechaCita = formatCellDate(rows[i][1]);
    const servicio = String(rows[i][11] || '').toUpperCase();
    const fechaAt = servicio.indexOf('SULFATO') !== -1 || servicio === 'SF' ? atInfo.sf : atInfo.cred;
    if (!fechaCita || !fechaAt) continue;

    const diffDias = Math.abs((new Date(fechaAt) - new Date(fechaCita)) / (1000 * 60 * 60 * 24));
    if (diffDias <= 15 || fechaAt >= fechaCita) {
      rows[i][16] = 'ATENDIDO';
      changed = true;
      cerradas.push(String(rows[i][0]));
    }
  }
  if (changed) {
    const estadosCol = rows.slice(3).map(r => [r[16]]);
    sheet.getRange(4, 17, estadosCol.length, 1).setValues(estadosCol);
  }
  return cerradas;
}

function avanzarControlEnMasterDesdeCita(ss, dni, servicio, controlNum, fechaAtencion) {
  const sheet = ss.getSheetByName('Master');
  if (!sheet || !dni) return;
  const rows = sheet.getDataRange().getValues();
  for (let i = 3; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === dni) {
      const fnac = formatCellDate(rows[i][4]);
      const esSf = servicio.toUpperCase().indexOf('SULFATO') !== -1 || servicio.toUpperCase() === 'SF';
      if (esSf) {
        const cur = Number(rows[i][16] || 0);
        const nuevo = controlNum > 0 ? Math.max(cur, controlNum) : Math.min(3, cur + 1);
        if (nuevo > cur) {
          rows[i][16] = String(nuevo);
          rows[i][17] = fechaAtencion;
          const nextSf = calcSiguienteControl(fnac, nuevo, SF_1A_MESES, 3);
          rows[i][18] = nextSf.prox;
          rows[i][19] = nextSf.fecha;
          rows[i][20] = nextSf.mes;
        }
      } else {
        const cur = Number(rows[i][10] || 0);
        const nuevo = controlNum > 0 ? Math.max(cur, controlNum) : Math.min(4, cur + 1);
        if (nuevo > cur) {
          rows[i][10] = String(nuevo);
          rows[i][11] = fechaAtencion;
          const nextCred = calcSiguienteControl(fnac, nuevo, CRED_1A_MESES, 4);
          rows[i][12] = nextCred.prox;
          rows[i][13] = nextCred.fecha;
          rows[i][14] = nextCred.mes;
          rows[i][15] = calcEstadoControlCred(nextCred.prox, nextCred.fecha);
        }
      }
      sheet.getRange(i + 1, 11, 1, 11).setValues([rows[i].slice(10, 21)]);
      break;
    }
  }
}

function actualizarDatosNominalesMaster(ss, d) {
  const sheet = ss.getSheetByName('Master');
  if (!sheet) return;
  const dni = String(d.dni || '').trim();
  if (!dni) return;
  const rows = sheet.getDataRange().getValues();
  for (let i = 3; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === dni) {
      if (d.hcl !== undefined) rows[i][1] = String(d.hcl).trim();
      if (d.apellidosNombres !== undefined) rows[i][2] = String(d.apellidosNombres).trim().toUpperCase();
      if (d.celular !== undefined) rows[i][6] = String(d.celular).trim();
      if (d.sector !== undefined) rows[i][7] = String(d.sector).trim();
      if (d.direccion !== undefined) {
        const dirBase = String(d.direccion).trim();
        const ref = String(d.referencia || '').trim();
        rows[i][8] = ref ? (dirBase + ' | Ref: ' + ref) : dirBase;
      }
      if (d.estadoPaciente !== undefined) rows[i][9] = String(d.estadoPaciente).trim();
      const obsParts = [];
      if (d.celular2) obsParts.push('Cel2: ' + String(d.celular2).trim());
      if (d.motivoNoControl && d.motivoNoControl !== 'NINGUNO') {
        const det = d.motivoDetalle ? (' (' + String(d.motivoDetalle).trim() + ')') : '';
        obsParts.push('NoControl: ' + d.motivoNoControl + det);
      }
      if (d.observaciones !== undefined && String(d.observaciones).trim()) {
        obsParts.push(String(d.observaciones).trim());
      }
      if (obsParts.length > 0) rows[i][24] = obsParts.join(' | ');
      const obj = {
        DNI: dni,
        Apellidos_Nombres: String(rows[i][2] || '').trim(),
        Celular: String(rows[i][6] || '').trim(),
        Sector: String(rows[i][7] || '').trim(),
        Direccion: String(rows[i][8] || '').trim()
      };
      rows[i][22] = buildAlertaDatos(obj);
      sheet.getRange(i + 1, 1, 1, 25).setValues([rows[i].slice(0, 25)]);
      break;
    }
  }
}

// ============================================================================
// PASO 3: TRIGGERS DIARIOS Y COLAS LIGERAS EN FIRESTORE (ap-citas)
// ============================================================================
const FIREBASE_PROJECT_ID = 'ap-citas';

function instalarTriggerDiario07AM() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'generarColasDiariasFirebase') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('generarColasDiariasFirebase')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .nearMinute(0)
    .create();
}

function generarColasDiariasFirebase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheetsExist(ss);

  const tz = Session.getScriptTimeZone() || 'America/Lima';
  const hoy = new Date();
  const hoyStr = Utilities.formatDate(hoy, tz, 'yyyy-MM-dd');

  const manana = new Date(hoy.getTime());
  manana.setDate(manana.getDate() + 1);
  const mananaStr = Utilities.formatDate(manana, tz, 'yyyy-MM-dd');

  const limite30 = new Date(hoy.getTime());
  limite30.setDate(limite30.getDate() + 30);
  const limite30Str = Utilities.formatDate(limite30, tz, 'yyyy-MM-dd');

  // 1. Leer citas PENDIENTE desde Registro_Citas_En_Vivo
  const citasSheet = ss.getSheetByName('Registro_Citas_En_Vivo');
  const citasRows = citasSheet ? citasSheet.getDataRange().getValues() : [];
  const dnisConCitaPendiente = {};
  const recordatorios1d = [];

  for (let i = 3; i < citasRows.length; i++) {
    const r = citasRows[i];
    if (!r[0]) continue;
    const estado = String(r[16] || '').trim().toUpperCase();
    if (estado !== 'PENDIENTE') continue;

    const fechaCita = formatCellDate(r[1]);
    const dni = String(r[8] || '').trim();
    if (dni) {
      dnisConCitaPendiente[dni] = {
        id: String(r[0]),
        fecha: fechaCita,
        hora: String(r[3] || ''),
        consultorio: String(r[6] || ''),
        servicio: String(r[11] || '')
      };
    }

    if (fechaCita === mananaStr) {
      recordatorios1d.push({
        id: String(r[0]),
        fecha: fechaCita,
        hora: String(r[3] || ''),
        turno: String(r[2] || ''),
        consultorio: String(r[6] || ''),
        dni: dni,
        nombreMenor: String(r[9] || ''),
        servicio: String(r[11] || 'CRED'),
        celular: String(r[14] || '')
      });
    }
  }

  // 2. Evaluar hoja Master para cola_gestion_30d y vista mensual
  const masterSheet = ss.getSheetByName('Master');
  const masterRows = masterSheet ? masterSheet.getDataRange().getValues() : [];
  const cola30d = [];

  for (let i = 3; i < masterRows.length; i++) {
    const r = masterRows[i];
    if (!r[0] && !r[2]) continue;

    const estadoPac = String(r[9] || 'ACTIVO').trim().toUpperCase();
    if (estadoPac !== 'ACTIVO') continue;

    const dni = String(r[0] || '').trim();
    const proxCredNum = String(r[12] || '').trim();
    const fechaProxCred = formatCellDate(r[13]);
    const mesProxCred = fechaProxCred ? fechaProxCred.substring(0, 7) : formatCellDate(r[14]).substring(0, 7);
    const proxSfNum = String(r[18] || '').trim();
    const fechaProxSf = formatCellDate(r[19]);
    const mesProxSf = fechaProxSf ? fechaProxSf.substring(0, 7) : formatCellDate(r[20]).substring(0, 7);

    const tieneCita = Boolean(dni && dnisConCitaPendiente[dni]);
    const credEnVentana = proxCredNum && proxCredNum !== 'COMPLETO' && fechaProxCred && fechaProxCred <= limite30Str;
    const sfEnVentana = proxSfNum && proxSfNum !== 'COMPLETO' && fechaProxSf && fechaProxSf <= limite30Str;

    if ((credEnVentana || sfEnVentana) && !tieneCita) {
      cola30d.push({
        dni: dni,
        hcl: String(r[1] || ''),
        apellidosNombres: String(r[2] || ''),
        fechaNac: formatCellDate(r[4]),
        edadMeses: String(r[5] || ''),
        celular: String(r[6] || ''),
        sector: String(r[7] || ''),
        direccion: String(r[8] || ''),
        proxCredNum: proxCredNum,
        fechaProxCred: fechaProxCred,
        mesProxCred: mesProxCred,
        estadoCred: fechaProxCred ? (fechaProxCred < hoyStr ? 'ATRASADO' : 'PROXIMO_30D') : '',
        proxSfNum: proxSfNum,
        fechaProxSf: fechaProxSf,
        mesProxSf: mesProxSf,
        alertaDatos: String(r[22] || '')
      });
    }
  }

  const timestamp = new Date().toISOString();
  writeFirestoreDoc('citen_chilca_colas', 'cola_gestion_30d', {
    updatedAt: timestamp,
    fechaCorte: hoyStr,
    total: cola30d.length,
    items: cola30d
  });

  writeFirestoreDoc('citen_chilca_colas', 'cola_recordatorios_1d', {
    updatedAt: timestamp,
    fechaObjetivo: mananaStr,
    total: recordatorios1d.length,
    items: recordatorios1d
  });

  sincronizarPersonalAFirebase(ss);

  return { cola30d: cola30d.length, recordatorios1d: recordatorios1d.length };
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('CITEN')
    .addItem('Sincronizar Personal a App (Firebase)', 'sincronizarPersonalManual')
    .addItem('Actualizar Colas de Seguimiento a App (Firebase)', 'generarColasManual')
    .addItem('Activar Sincronización Automática al Editar', 'instalarTriggerPersonal')
    .addToUi();
}

function generarColasManual() {
  const res = generarColasDiariasFirebase();
  SpreadsheetApp.getUi().alert('Colas actualizadas en Firebase: ' + res.cola30d + ' en Por Citar y ' + res.recordatorios1d + ' en Recordatorios 1d.');
}

function sincronizarPersonalManual() {
  const total = sincronizarPersonalAFirebase(SpreadsheetApp.getActiveSpreadsheet());
  SpreadsheetApp.getUi().alert('Personal sincronizado a Firebase: ' + total + ' usuarios.');
}

function _limpiarTriggersObsoletos() {
  const obsoletos = ['descargarFirebaseHaciaDrive', 'respaldarFirebaseHaciaDrive', 'sincronizarDriveHaciaFirebase'];
  ScriptApp.getProjectTriggers().forEach(t => {
    if (obsoletos.indexOf(t.getHandlerFunction()) !== -1) {
      ScriptApp.deleteTrigger(t);
    }
  });
}

function instalarTriggerPersonal() {
  _limpiarTriggersObsoletos();
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'alEditarHojaPersonal') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('alEditarHojaPersonal')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();
  SpreadsheetApp.getUi().alert('Listo: al editar Personal_Autorizado o Estado_Paciente en Master se actualizará en la App.');
}

// Limpian automáticamente los triggers antiguos obsoletos si aún siguen activos
function descargarFirebaseHaciaDrive() { _limpiarTriggersObsoletos(); }
function respaldarFirebaseHaciaDrive() { _limpiarTriggersObsoletos(); }
function sincronizarDriveHaciaFirebase() { _limpiarTriggersObsoletos(); }

function alEditarHojaPersonal(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const name = sheet.getName();
  if (name === 'Personal_Autorizado' && e.range.getRow() >= 4) {
    sincronizarPersonalAFirebase(e.source);
  } else if (name === 'Master' && e.range.getRow() >= 4 && e.range.getColumn() === 10) {
    generarColasDiariasFirebase();
  }
}

function sincronizarPersonalAFirebase(ss) {
  const book = ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = book.getSheetByName('Personal_Autorizado');
  if (!sheet) return 0;

  const values = sheet.getDataRange().getValues();
  if (values.length < 4) return 0;

  const users = [];
  for (let i = 3; i < values.length; i++) {
    const row = values[i];
    const id = String(row[0] || '').trim();
    const name = String(row[1] || '').trim();
    if (!id && !name) continue;

    const role = String(row[2] || 'Enfermera').trim() || 'Enfermera';
    let pin = String(row[4] || '').trim();
    if (/^\d{1,4}$/.test(pin)) pin = pin.padStart(4, '0');
    const active = String(row[5] || '').trim().toUpperCase() === 'ACTIVO';

    users.push({
      id: id || ('U' + (users.length + 1)),
      name: name,
      role: role,
      pin: pin,
      active: active
    });
  }

  writeFirestoreDoc('citen_chilca', 'database', { authorizedUsers: users }, ['authorizedUsers']);
  return users.length;
}

function writeFirestoreDoc(collectionName, docId, dataObj, updateMaskFields) {
  let url = 'https://firestore.googleapis.com/v1/projects/' + FIREBASE_PROJECT_ID +
    '/databases/(default)/documents/' + collectionName + '/' + docId;
  if (Array.isArray(updateMaskFields) && updateMaskFields.length > 0) {
    url += '?' + updateMaskFields.map(f => 'updateMask.fieldPaths=' + encodeURIComponent(f)).join('&');
  }
  const fields = {};
  Object.keys(dataObj).forEach(k => {
    fields[k] = toFirestoreValue(dataObj[k]);
  });

  const options = {
    method: 'patch',
    contentType: 'application/json',
    payload: JSON.stringify({ fields: fields }),
    muteHttpExceptions: true
  };
  const resp = UrlFetchApp.fetch(url, options);
  const code = resp.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('Firestore HTTP ' + code + ': ' + resp.getContentText());
  }
}

function toFirestoreValue(val) {
  if (val === null || val === undefined) return { nullValue: null };
  if (typeof val === 'boolean') return { booleanValue: val };
  if (typeof val === 'number') {
    return Number.isInteger(val) ? { integerValue: String(val) } : { doubleValue: val };
  }
  if (Array.isArray(val)) {
    return { arrayValue: { values: val.map(v => toFirestoreValue(v)) } };
  }
  if (typeof val === 'object') {
    const f = {};
    Object.keys(val).forEach(k => { f[k] = toFirestoreValue(val[k]); });
    return { mapValue: { fields: f } };
  }
  return { stringValue: String(val) };
}


// ====================================================================================
// MÓDULO CRED 1 AÑO EN LA NUBE (RETROALIMENTACIÓN DRIVE ↔ TD ↔ CITEN / TABLERO)
// ====================================================================================

const VAC_DEFS_1A = [
  ['1º SPR', 'SPR_1', '1° SPR', 12],
  ['2º SPR', 'SPR_2', '2° SPR', 18],
  ['NEUMO 3', 'NEUMO_3', 'Neumo 3°', 12],
  ['VARICELA', 'VARICELA', 'Varicela', 12],
  ['INFLUENZA', 'INFLUENZA', 'Influenza', 12],
  ['AMA', 'AMA', 'AMA', 15],
  ['HVA', 'HVA', 'HVA', 15],
  ['RF PENTA', 'RF_PENTA_1', 'RF Penta 1°', 18],
  ['IPV 1', 'IPV_1_REF', 'IPV 1° Ref', 18]
];

function findSheet1A_(ss) {
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const n = sheets[i].getName().trim().toUpperCase();
    if (n.indexOf('CRED DE 1 AÑO') !== -1 || n.indexOf('CRED 1 AÑO') !== -1) {
      return sheets[i];
    }
  }
  return null;
}

function guardarTd1ACache(ss, registros) {
  let sheet = ss.getSheetByName('TD_1A_Cache');
  if (!sheet) {
    sheet = ss.insertSheet('TD_1A_Cache');
    sheet.hideSheet();
    sheet.getRange(1, 1, 1, 8).setValues([[
      'DNI', 'Fecha_Nac', 'CRED_Fechas_JSON', 'SF_Fechas_JSON',
      'SF_TA_Fecha', 'Ultima_Hb', 'Vacunas_JSON', 'Actualizado_En'
    ]]);
  }
  const existing = {};
  const vals = sheet.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    const d = String(vals[i][0] || '').trim();
    if (d) existing[d] = vals[i];
  }
  const nowIso = new Date().toISOString();
  (registros || []).forEach(r => {
    const dni = String(r.DNI || '').trim();
    if (!dni) return;
    existing[dni] = [
      dni,
      String(r.Fecha_Nac || ''),
      JSON.stringify(r.CRED_Fechas || {}),
      JSON.stringify(r.SF_Fechas || {}),
      String(r.SF_TA_Fecha || ''),
      String(r.Ultima_Hb || ''),
      JSON.stringify(r.Vacunas || {}),
      nowIso
    ];
  });
  const rows = Object.keys(existing).sort().map(k => existing[k]);
  if (rows.length > 0) {
    if (sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).clearContent();
    }
    sheet.getRange(2, 1, rows.length, 8).setValues(rows);
  }
  return rows.length;
}

function leerTd1ACache_(ss) {
  const sheet = ss.getSheetByName('TD_1A_Cache');
  const map = {};
  let maxTdDate = '';
  if (!sheet || sheet.getLastRow() < 2) return { byDni: map, fechaCorteTd: '' };
  const vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
  vals.forEach(row => {
    const dni = String(row[0] || '').trim();
    if (!dni) return;
    const creds = safeJsonParse_(row[2], {});
    const sfs = safeJsonParse_(row[3], {});
    const vacs = safeJsonParse_(row[6], {});
    Object.values(creds).concat(Object.values(vacs)).forEach(d => {
      if (d && d > maxTdDate) maxTdDate = d;
    });
    map[dni] = {
      DNI: dni,
      Fecha_Nac: String(row[1] || ''),
      CRED_Fechas: creds,
      SF_Fechas: sfs,
      SF_TA_Fecha: String(row[4] || ''),
      Ultima_Hb: String(row[5] || ''),
      Vacunas: vacs
    };
  });
  return { byDni: map, fechaCorteTd: maxTdDate };
}

function safeJsonParse_(s, fallback) {
  try { return s ? JSON.parse(s) : fallback; } catch (e) { return fallback; }
}

function classifyColor1A_(hex) {
  const u = String(hex || '').toUpperCase().replace('#', '');
  if (['00FFFF', '66FFFF', 'D9E1F2'].indexOf(u) !== -1) return 'CELESTE';
  if (['4A86E8', '0000FF', '8EB4E3', '95B3D7', 'A4C2F4', '3C78D8', '6D9EEB'].indexOf(u) !== -1) return 'AZUL';
  if (['99FF99', '00FF00', '00B050', '6AA84F', 'E2EFDA'].indexOf(u) !== -1) return 'VERDE';
  if (['FF0000', 'CC0000', 'F4CCCC'].indexOf(u) !== -1) return 'ROJO';
  if (['FF9900', 'FF6600', 'F6B26B', 'E69138'].indexOf(u) !== -1) return 'NARANJA';
  if (['FFFF00', 'FFE599', 'FFF2CC'].indexOf(u) !== -1) return 'AMARILLO';
  return '';
}

function parseSheetDate1A_(val, hoyDate) {
  if (val === null || val === undefined || val === '') return { dt: null, fut: false, raw: '' };
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    const dt = new Date(val.getFullYear(), val.getMonth(), val.getDate());
    return { dt: dt, fut: dt > hoyDate, raw: Utilities.formatDate(dt, Session.getScriptTimeZone() || 'America/Lima', 'yyyy-MM-dd') };
  }
  const s = String(val).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) {
    const dt = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    if (dt.getFullYear() < 2024 || dt.getFullYear() > 2028) return { dt: null, fut: true, raw: s };
    return { dt: dt, fut: dt > hoyDate, raw: s };
  }
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (m) {
    let y = Number(m[3]);
    if (y < 100) y += 2000;
    const dt = new Date(y, Number(m[2]) - 1, Number(m[1]));
    if (dt.getFullYear() < 2024 || dt.getFullYear() > 2028) return { dt: null, fut: true, raw: s };
    return { dt: dt, fut: dt > hoyDate, raw: s };
  }
  return { dt: null, fut: true, raw: s };
}

function isoDate1A_(dt) {
  if (!dt) return '';
  return Utilities.formatDate(dt, Session.getScriptTimeZone() || 'America/Lima', 'yyyy-MM-dd');
}

function parseIsoDate1A_(s) {
  if (!s) return null;
  const p = String(s).substring(0, 10).split('-');
  if (p.length !== 3) return null;
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
}

function monthsDiff1A_(birth, target) {
  if (!birth || !target) return 0;
  let m = (target.getFullYear() - birth.getFullYear()) * 12 + (target.getMonth() - birth.getMonth());
  if (target.getDate() < birth.getDate()) m--;
  return Math.max(0, m);
}

function addDays1A_(dt, days) {
  const r = new Date(dt.getTime());
  r.setDate(r.getDate() + days);
  return r;
}

function detectCols1A_(headerRow) {
  const findCol = function(prefix) {
    const p = prefix.toUpperCase();
    for (let i = 0; i < headerRow.length; i++) {
      if (String(headerRow[i] || '').trim().toUpperCase().indexOf(p) === 0) return i;
    }
    return -1;
  };
  const hbCols = [];
  const sfCols = [];
  headerRow.forEach((txt, idx) => {
    const u = String(txt || '').trim().toUpperCase();
    if (u === 'HB') hbCols.push(idx);
    if (/^SF\d+$/.test(u)) sfCols.push(idx);
  });
  const vacCols = [];
  VAC_DEFS_1A.forEach(def => {
    const c = findCol(def[0]);
    if (c !== -1) vacCols.push({ col: c, vkey: def[1], vlabel: def[2], emin: def[3] });
  });
  return {
    dni: findCol('DOC. DE IDENTIDAD') !== -1 ? findCol('DOC. DE IDENTIDAD') : 4,
    nombre: findCol('APELLIDOS Y NOMBRES') !== -1 ? findCol('APELLIDOS Y NOMBRES') : 5,
    obsH: findCol('OBSERVACION') !== -1 ? findCol('OBSERVACION') : 7,
    indicador: findCol('INDI') !== -1 ? findCol('INDI') : 9,
    mes: findCol('MES') !== -1 ? findCol('MES') : 10,
    fnac: findCol('FECHA DE NACIMIENTO') !== -1 ? findCol('FECHA DE NACIMIENTO') : 11,
    celular: findCol('CELULAR') !== -1 ? findCol('CELULAR') : 22,
    obsF: findCol('OBSERVACIONES') !== -1 ? findCol('OBSERVACIONES') : (headerRow.length - 1),
    cred: [findCol('FECHA 1°C'), findCol('FECHA 2°C'), findCol('FECHA 3°C'), findCol('FECHA 4°C')].filter(x => x !== -1),
    hb: hbCols,
    sf: sfCols,
    vac: vacCols
  };
}

function construirTablero1A(ss) {
  const sheet = findSheet1A_(ss);
  if (!sheet) return { status: 'error', message: 'No se encontró la pestaña CRED DE 1 AÑO' };
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 5) return { status: 'ok', hoja_1a: sheet.getName(), records: [], summary: { total: 0 } };

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const bgs = sheet.getRange(1, 1, lastRow, lastCol).getBackgrounds();
  const cols = detectCols1A_(values[2]); // Fila 3 (índice 2)
  const tdInfo = leerTd1ACache_(ss);
  const now = new Date();
  const hoy = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const fechaCorteTd = tdInfo.fechaCorteTd ? parseIsoDate1A_(tdInfo.fechaCorteTd) : hoy;

  const seenDnis = {};
  const records = [];

  for (let r = 4; r < values.length; r++) {
    const row = values[r];
    const bgRow = bgs[r];
    let dni = String(row[cols.dni] || '').trim().replace(/\.0$/, '');
    if (dni.indexOf('E') !== -1 && !isNaN(Number(row[cols.dni]))) {
      dni = String(Math.round(Number(row[cols.dni])));
    }
    const nombre = String(row[cols.nombre] || '').trim();
    if (!dni && !nombre) continue;
    if (!dni) continue;

    const td = tdInfo.byDni[dni] || {};
    const obsCol = (String(row[cols.obsH] || '') + ' ' + String(row[cols.obsF] || '')).trim();
    const fnacHoja = parseSheetDate1A_(row[cols.fnac], hoy).dt;
    const fnacTd = td.Fecha_Nac ? parseIsoDate1A_(td.Fecha_Nac) : null;
    const fnac = fnacTd || fnacHoja;
    const edadMeses = fnac ? monthsDiff1A_(fnac, hoy) : 0;
    const cumple2a = fnac ? new Date(fnac.getFullYear() + 2, fnac.getMonth(), fnac.getDate()) : null;

    const isDup = !!seenDnis[dni];
    seenDnis[dni] = (seenDnis[dni] || 0) + 1;

    const colColors = bgRow.map(h => classifyColor1A_(h));
    const filaNaranja = colColors.filter(x => x === 'NARANJA').length >= 15;
    const filaAmarilla = colColors.filter(x => x === 'AMARILLO').length >= 15;
    const marcadoPerdidoHoja = cols.cred.some(ci => colColors[ci] === 'ROJO');

    const tdCreds = {};
    Object.keys(td.CRED_Fechas || {}).forEach(k => { tdCreds[Number(k)] = parseIsoDate1A_(td.CRED_Fechas[k]); });

    const hojaCreds = {};
    const citasConfirmadas = [];
    const citasProbables = [];
    cols.cred.forEach((ci, idx0) => {
      const idx = idx0 + 1;
      const cellVal = row[ci];
      if (cellVal === '' || cellVal === null || cellVal === undefined) return;
      const cellColor = colColors[ci];
      const parsed = parseSheetDate1A_(cellVal, hoy);
      const fmtDt = parsed.dt ? isoDate1A_(parsed.dt) : parsed.raw;
      if (tdCreds[idx]) {
        hojaCreds[idx] = (parsed.dt && !parsed.fut) ? parsed.dt : tdCreds[idx];
      } else if (cellColor === 'AZUL' || (cellColor === 'NARANJA' && !filaNaranja)) {
        citasConfirmadas.push('CRED ' + idx + ': ' + fmtDt);
      } else if (cellColor === 'AMARILLO' && !filaAmarilla) {
        citasProbables.push('CRED ' + idx + ': ' + fmtDt);
      } else if (parsed.dt && !parsed.fut) {
        hojaCreds[idx] = parsed.dt;
      } else {
        citasProbables.push('CRED ' + idx + ': ' + parsed.raw);
      }
    });

    const mergedCreds = Object.assign({}, tdCreds);
    const discrepancias = [];
    const pendientesTd = [];
    Object.keys(hojaCreds).forEach(kStr => {
      const k = Number(kStr);
      const hDt = hojaCreds[k];
      if (tdCreds[k]) {
        const diff = Math.abs(Math.round((hDt - tdCreds[k]) / 86400000));
        if (diff > 7) discrepancias.push('CRED ' + k + ': Hoja ' + isoDate1A_(hDt) + ' vs TD ' + isoDate1A_(tdCreds[k]));
      } else {
        mergedCreds[k] = hDt;
        const diasDesde = Math.round((fechaCorteTd - hDt) / 86400000);
        if (diasDesde > 15) discrepancias.push('CRED ' + k + ' (' + isoDate1A_(hDt) + ') no figura en TD (>' + diasDesde + 'd)');
        else pendientesTd.push('CRED ' + k + ' (' + isoDate1A_(hDt) + ')');
      }
    });

    const credKeys = Object.keys(mergedCreds).map(Number);
    const ultCredNum = credKeys.length ? Math.max.apply(null, credKeys) : 0;
    const ultCredDt = ultCredNum ? mergedCreds[ultCredNum] : null;

    // Hb y Anemia
    const hbVals = [];
    cols.hb.forEach(hi => {
      const s = String(row[hi] || '').trim().replace(',', '.');
      if (/^\d{1,2}(\.\d{1,2})?$/.test(s)) {
        const v = parseFloat(s);
        if (v >= 5 && v <= 18) hbVals.push(v);
      }
    });
    if (td.Ultima_Hb) {
      const vTd = parseFloat(String(td.Ultima_Hb).replace(',', '.'));
      if (!isNaN(vTd) && vTd >= 5 && vTd <= 18) hbVals.push(vTd);
    }
    const ultHb = hbVals.length ? hbVals[hbVals.length - 1] : null;
    const tieneAnemia = (obsCol.toUpperCase().indexOf('ANEMIA') !== -1) || (ultHb !== null && ultHb < 10.5);

    // SF
    const sfAtendidos = [];
    cols.sf.forEach(si => {
      const cc = colColors[si];
      if (cc === 'AZUL' || (cc === 'NARANJA' && !filaNaranja) || (cc === 'AMARILLO' && !filaAmarilla)) return;
      const p = parseSheetDate1A_(row[si], hoy);
      if (p.dt && !p.fut) sfAtendidos.push(p.dt);
    });
    const tdSfDts = Object.values(td.SF_Fechas || {}).map(parseIsoDate1A_).filter(Boolean);
    if (tieneAnemia && td.SF_TA_Fecha) {
      const taDt = parseIsoDate1A_(td.SF_TA_Fecha);
      if (taDt) tdSfDts.push(taDt);
    }
    const sfUnicos = [];
    sfAtendidos.concat(tdSfDts).sort((a, b) => a - b).forEach(dt => {
      if (!sfUnicos.length || Math.round((dt - sfUnicos[sfUnicos.length - 1]) / 86400000) > 20) sfUnicos.push(dt);
    });
    const sfNum = sfUnicos.length;
    const ultSfDt = sfNum ? sfUnicos[sfNum - 1] : null;
    const sfMeta = tieneAnemia ? 6 : 3;
    const sfFaltan = Math.max(0, sfMeta - sfNum);

    // Vacunas
    const tdVacs = td.Vacunas || {};
    const vacsFaltan = [];
    const vacCircles = [];
    cols.vac.forEach(vc => {
      const p = parseSheetDate1A_(row[vc.col], hoy);
      const cc = colColors[vc.col];
      const tieneH = (cc !== 'AZUL') && !(cc === 'NARANJA' && !filaNaranja) && !(cc === 'AMARILLO' && !filaAmarilla) && (p.dt && !p.fut);
      const tieneTd = !!tdVacs[vc.vkey];
      if (tieneH && !tieneTd && Math.round((fechaCorteTd - p.dt) / 86400000) > 15) {
        discrepancias.push('Vac ' + vc.vlabel + ' (' + isoDate1A_(p.dt) + ') no en TD');
      }
      if (tieneTd) {
        vacCircles.push({ n: vc.vlabel, st: 'verde', tip: vc.vlabel + ': ' + tdVacs[vc.vkey] + ' (Cumplido · Validado TD)' });
      } else if (tieneH) {
        const dv = Math.round((fechaCorteTd - p.dt) / 86400000);
        vacCircles.push({ n: vc.vlabel, st: dv > 15 ? 'disc' : 'verde', tip: vc.vlabel + ': ' + isoDate1A_(p.dt) + (dv > 15 ? ' (En hoja · Discrepancia >15d sin TD)' : ' (Cumplido · Pendiente TD)') });
      } else if (edadMeses >= vc.emin) {
        vacsFaltan.push(vc.vlabel);
        vacCircles.push({ n: vc.vlabel, st: 'amarillo', tip: vc.vlabel + ': Pendiente (≥' + vc.emin + 'm)' });
      } else {
        vacCircles.push({ n: vc.vlabel, st: 'gris', tip: vc.vlabel + ': Aún no corresponde (<' + vc.emin + 'm)' });
      }
    });

    let proxCredDt = null;
    if (ultCredNum < 4 && fnac) {
      proxCredDt = ultCredDt ? addDays1A_(ultCredDt, 90) : new Date(fnac.getFullYear() + 1, fnac.getMonth(), fnac.getDate());
    }
    const proxSfDt = ultSfDt ? addDays1A_(ultSfDt, (ultHb !== null && ultHb < 10.5) ? 30 : 60) : null;

    const obsUp = obsCol.toUpperCase();
    const esInactivo = ['MIGRO', 'MUDO', 'VIAJO', 'VIVE EN ', 'VIVE ACTUALMENTE', 'RECHAZO', 'NO REGRE'].some(w => obsUp.indexOf(w) !== -1);
    let semaforo = 'AMARILLO', estadoPaquete = 'EN_CURSO', motivo = '';
    if (esInactivo) {
      semaforo = 'INACTIVO'; estadoPaquete = 'INACTIVO'; motivo = 'Migró / Rechazo / Inactivo';
    } else if (marcadoPerdidoHoja) {
      semaforo = 'ROJO'; estadoPaquete = 'PERDIDO'; motivo = 'Perdido (marcado en rojo en hoja)';
    } else if (ultCredNum >= 4 && sfFaltan === 0 && vacsFaltan.length === 0) {
      semaforo = 'VERDE'; estadoPaquete = 'COMPLETO'; motivo = 'Paquete Completo (4 CRED + SF + Vacunas)';
    } else if (ultCredNum >= 4) {
      const fTxt = [];
      if (sfFaltan > 0) fTxt.push('SF (' + sfNum + '/' + sfMeta + ')');
      if (vacsFaltan.length) fTxt.push('Vacunas (' + vacsFaltan.length + ')');
      if (cumple2a && hoy < cumple2a) {
        semaforo = 'AMARILLO'; estadoPaquete = 'SOLO_CRED'; motivo = '4 CRED listos; falta: ' + fTxt.join(', ');
      } else {
        semaforo = 'ROJO'; estadoPaquete = 'PERDIDO'; motivo = 'Cumplió 2 años; faltó: ' + fTxt.join(', ');
      }
    } else if (cumple2a) {
      const faltanCred = 4 - ultCredNum;
      const primerProx = proxCredDt && proxCredDt > hoy ? proxCredDt : hoy;
      const fechaEst4 = addDays1A_(primerProx, 90 * (faltanCred - 1));
      const margen = Math.round((cumple2a - fechaEst4) / 86400000);
      if (margen > 0) {
        semaforo = 'AMARILLO'; estadoPaquete = 'EN_CURSO'; motivo = 'Rescatable: faltan ' + faltanCred + ' CRED (margen ' + margen + 'd)';
      } else {
        semaforo = 'ROJO'; estadoPaquete = 'PERDIDO'; motivo = 'Perdido: faltan ' + faltanCred + ' CRED (excede por ' + (-margen) + 'd)';
      }
    }

    if (semaforo === 'ROJO') {
      vacCircles.forEach(vc => { if (vc.st === 'amarillo') vc.st = 'rojo'; });
    }

    const credCircles = [];
    for (let idx = 1; idx <= 4; idx++) {
      const inTd = !!tdCreds[idx];
      const inH = !!hojaCreds[idx];
      const dtShow = inTd ? isoDate1A_(tdCreds[idx]) : (inH ? isoDate1A_(hojaCreds[idx]) : '');
      if (inTd && inH && Math.abs(Math.round((hojaCreds[idx] - tdCreds[idx]) / 86400000)) > 7) {
        credCircles.push({ n: String(idx), st: 'disc', tip: 'CRED ' + idx + ': Hoja ' + isoDate1A_(hojaCreds[idx]) + ' vs TD ' + isoDate1A_(tdCreds[idx]) });
      } else if (inTd) {
        credCircles.push({ n: String(idx), st: 'verde', tip: 'CRED ' + idx + ': ' + dtShow + ' (Cumplido · Validado TD)' });
      } else if (inH) {
        const dd = Math.round((fechaCorteTd - hojaCreds[idx]) / 86400000);
        credCircles.push({ n: String(idx), st: dd > 15 ? 'disc' : 'verde', tip: 'CRED ' + idx + ': ' + dtShow + (dd > 15 ? ' (Discrepancia >15d sin TD)' : ' (Cumplido · Pendiente TD)') });
      } else {
        const conf = citasConfirmadas.filter(x => x.indexOf('CRED ' + idx + ':') === 0);
        const prob = citasProbables.filter(x => x.indexOf('CRED ' + idx + ':') === 0);
        if (conf.length) credCircles.push({ n: String(idx), st: 'azul', tip: conf[0] + ' (Cita programada / confirmada)' });
        else if (prob.length) credCircles.push({ n: String(idx), st: 'amarillo', tip: prob[0] + ' (Cita probable / por llamar)' });
        else if (semaforo === 'ROJO') credCircles.push({ n: String(idx), st: 'rojo', tip: 'CRED ' + idx + ': No realizado (perdido)' });
        else credCircles.push({ n: String(idx), st: 'gris', tip: 'CRED ' + idx + ': Pendiente' });
      }
    }

    const sfCircles = [];
    for (let sIdx = 1; sIdx <= sfMeta; sIdx++) {
      if (sIdx <= sfUnicos.length) {
        const sfDt = sfUnicos[sIdx - 1];
        const inTdS = tdSfDts.some(tdt => Math.abs(Math.round((sfDt - tdt) / 86400000)) <= 20);
        const ds = Math.round((fechaCorteTd - sfDt) / 86400000);
        const stS = inTdS ? 'verde' : (ds > 15 ? 'disc' : 'verde');
        const tipS = 'SF ' + sIdx + ': ' + isoDate1A_(sfDt) + (inTdS ? ' (Cumplido · Validado TD)' : (ds > 15 ? ' (En hoja · Discrepancia >15d sin TD)' : ' (Cumplido · Pendiente TD)'));
        sfCircles.push({ n: String(sIdx), st: stS, tip: tipS });
      } else {
        sfCircles.push({ n: String(sIdx), st: semaforo === 'ROJO' ? 'rojo' : 'gris', tip: 'SF ' + sIdx + ': Pendiente' });
      }
    }

    const celDigits = String(row[cols.celular] || '').replace(/\D/g, '');
    const cel = celDigits.length >= 9 ? celDigits.slice(-9) : '';
    const validadoTd = !!td.DNI && discrepancias.length === 0 && pendientesTd.length === 0;

    records.push({
      DNI: dni,
      Nombre: nombre,
      Indicador: String(row[cols.indicador] || '').trim().toUpperCase() || 'SIN_IND',
      Mes_Cohorte: String(row[cols.mes] || '').trim().toUpperCase() || 'SIN_MES',
      Fecha_Nac: fnac ? isoDate1A_(fnac) : '',
      Edad_Meses: edadMeses,
      Celular: cel,
      Semaforo: semaforo,
      Estado_Paquete: estadoPaquete,
      Motivo: motivo,
      CRED_Num: ultCredNum,
      CRED_Circles: credCircles,
      SF_Circles: sfCircles,
      Vac_Circles: vacCircles,
      Fecha_Ult_CRED: ultCredDt ? isoDate1A_(ultCredDt) : '',
      Prox_CRED_90d: proxCredDt ? isoDate1A_(proxCredDt) : '',
      Ult_Hb: ultHb !== null ? ultHb.toFixed(1) : '',
      Anemia_30d: tieneAnemia ? 'SI' : 'NO',
      SF_Progress: sfNum + '/' + sfMeta,
      Falta_CRED: ultCredNum < 4,
      Falta_SF: sfFaltan > 0,
      Falta_Vacuna: vacsFaltan.length > 0,
      Fecha_Ult_SF: ultSfDt ? isoDate1A_(ultSfDt) : '',
      Prox_SF: proxSfDt ? isoDate1A_(proxSfDt) : '',
      Vacunas_Faltan: vacsFaltan.join(', '),
      Estado_TD: validadoTd ? 'VALIDADO_TD' : (discrepancias.length ? 'DISCREPANCIA' : (pendientesTd.length ? 'PENDIENTE_TD' : 'SIN_TD')),
      Estado_Cita: citasConfirmadas.length ? 'CONFIRMADA' : (citasProbables.length ? 'PROBABLE' : 'SIN_CITA'),
      Discrepancias: discrepancias.join(' | '),
      Citas_Confirmadas: citasConfirmadas.join(' | '),
      Citas_Probables: citasProbables.join(' | '),
      Duplicado_Hoja: isDup ? 'SI' : '',
      Observaciones: obsCol
    });
  }

  return {
    status: 'ok',
    hoja_1a: sheet.getName(),
    fecha_corte_td: isoDate1A_(fechaCorteTd),
    total: records.length,
    records: records
  };
}

function actualizarHoja1ADesdeApp(ss, data) {
  return actualizarHoja1ALoteDesdeApp(ss, data.dni, [data]);
}

function actualizarHoja1ALoteDesdeApp(ss, dniRaw, items) {
  const sheet = findSheet1A_(ss);
  if (!sheet) throw new Error('No se encontró la pestaña CRED DE 1 AÑO');
  const dniTarget = String(dniRaw || '').trim();
  if (!dniTarget) throw new Error('Falta DNI');

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const cols = detectCols1A_(values[2]);

  let targetRowIdx = -1;
  for (let r = 4; r < values.length; r++) {
    let d = String(values[r][cols.dni] || '').trim().replace(/\.0$/, '');
    if (d.indexOf('E') !== -1 && !isNaN(Number(values[r][cols.dni]))) d = String(Math.round(Number(values[r][cols.dni])));
    if (d === dniTarget) { targetRowIdx = r; break; }
  }
  if (targetRowIdx === -1) return { updated: false, reason: 'DNI no encontrado en ' + sheet.getName() };

  const targetRow = targetRowIdx + 1;
  const colorMap = {
    AZUL: '#4A86E8',
    AMARILLO: '#FFFF00',
    VERDE: '#99FF99',
    TURQUESA: '#00FFFF',
    BLANCO: '#FFFFFF',
    ROJO: '#FF0000'
  };

  let applied = 0;
  (items || []).forEach(it => {
    let targetCol = -1;
    const tipo = String(it.tipo || 'CRED').toUpperCase();
    if (tipo === 'CRED') {
      const idx = Number(it.slot || 1) - 1;
      if (idx >= 0 && idx < cols.cred.length) targetCol = cols.cred[idx] + 1;
    } else if (tipo === 'SF') {
      const idx = Number(it.slot || 1) - 1;
      if (idx >= 0 && idx < cols.sf.length) targetCol = cols.sf[idx] + 1;
    } else if (tipo === 'VAC') {
      const v = cols.vac.find(x => x.vkey === it.slot || x.vlabel === it.slot);
      if (v) targetCol = v.col + 1;
    } else if (tipo === 'HB' && cols.hb.length > 0) {
      let emptyHb = cols.hb.find(ci => values[targetRowIdx][ci] === '' || values[targetRowIdx][ci] === null);
      if (emptyHb === undefined) emptyHb = cols.hb[cols.hb.length - 1];
      targetCol = emptyHb + 1;
    } else if (tipo === 'OBS' && cols.obsF >= 0) {
      targetCol = cols.obsF + 1;
    }
    if (targetCol === -1) return;

    const cell = sheet.getRange(targetRow, targetCol);
    if (it.valor !== undefined && it.valor !== '') cell.setValue(it.valor);
    const bg = colorMap[String(it.estado_color || '').toUpperCase()];
    if (bg) cell.setBackground(bg);
    applied++;
  });

  return { updated: applied > 0, applied: applied, sheet: sheet.getName(), row: targetRow };
}
