/**
 * Lógica de requerimientos de necesidad
 */

function generarIdReq_() {
  const ss   = SpreadsheetApp.getActive();
  const sh   = ss.getSheetByName(HOJA_REQUERIMIENTOS);
  const last = sh.getLastRow();
  const num  = String(last).padStart(4, '0');
  return 'REQ-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd') + '-' + num;
}

/**
 * Devuelve los datos necesarios para armar el formulario de requerimiento
 */
function getDatosFormRequerimiento(token) {
  const sesion = validarSesion(token);
  if (!sesion) return { ok: false, mensaje: 'Sesión inválida.' };

  return {
    ok:        true,
    catalogo:  getCatalogoParaForm(),
    urgencias: URGENCIAS,
    unidades:  UNIDADES,
    sector:    getSectorEmpleado_(sesion.email)
  };
}

function getSectorEmpleado_(email) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_EMPLEADOS);
  if (!sh) return '';
  const datos = sh.getDataRange().getValues();
  const headers = datos[0];
  const idxEmail  = headers.indexOf('Email');
  const idxSector = headers.indexOf('Sector');
  const emailLower = email.toLowerCase().trim();
  for (let i = 1; i < datos.length; i++) {
    if ((datos[i][idxEmail] || '').toString().toLowerCase().trim() === emailLower) {
      return (datos[i][idxSector] || '').toString().trim();
    }
  }
  return '';
}

/**
 * Guarda un requerimiento nuevo
 */
function enviarRequerimiento(token, datos) {
  try {
    const sesion = validarSesion(token);
    if (!sesion) return { ok: false, mensaje: 'Sesión inválida.' };

    const { producto, descripcion, cantidad, unidad, urgencia, justificacion } = datos;
    if (!producto)    return { ok: false, mensaje: 'El producto es obligatorio.' };
    if (!descripcion) return { ok: false, mensaje: 'La descripción es obligatoria.' };
    if (!cantidad)    return { ok: false, mensaje: 'La cantidad es obligatoria.' };
    if (!urgencia)    return { ok: false, mensaje: 'La urgencia es obligatoria.' };

    const ss    = SpreadsheetApp.getActive();
    const sh    = ss.getSheetByName(HOJA_REQUERIMIENTOS);
    const ahora = new Date();
    const idReq = generarIdReq_();
    const sector = getSectorEmpleado_(sesion.email);

    sh.appendRow([
      idReq,
      ahora,
      sesion.email,
      sesion.nombre,
      sector,
      producto,
      descripcion,
      cantidad,
      unidad    || 'Unidades',
      urgencia,
      justificacion || '',
      'Enviado',
      ''
    ]);

    // Notificar al solicitante asignado
    const jerarquia = buscarJerarquia_(sesion.email);
    if (jerarquia && jerarquia.emailSupervisor) {
      _notificarNuevoRequerimiento_(jerarquia.emailSupervisor, sesion.nombre, idReq, producto, descripcion, urgencia);
    }

    return { ok: true, idReq: idReq };

  } catch (e) {
    Logger.log('Error enviarRequerimiento: ' + e.toString());
    return { ok: false, mensaje: 'Error al guardar. Intente nuevamente.' };
  }
}

function _notificarNuevoRequerimiento_(emailSolicitante, nombreRequirente, idReq, producto, descripcion, urgencia) {
  const colorUrgencia = urgencia === 'Alta' ? '#C53030' : urgencia === 'Media' ? '#B7791F' : '#276749';
  const asunto  = '[Requerimiento ' + urgencia.toUpperCase() + '] ' + idReq + ' — ' + nombreRequirente;
  const cuerpo  = `
    <div style="font-family:Arial,sans-serif;max-width:600px;">
      <h2 style="color:#023E8A;">Nuevo requerimiento de necesidad</h2>
      <p><strong>Requirente:</strong> ${nombreRequirente}</p>
      <p><strong>ID:</strong> ${idReq}</p>
      <p><strong>Producto:</strong> ${producto}</p>
      <p><strong>Descripción:</strong> ${descripcion}</p>
      <p><strong>Urgencia:</strong> <span style="color:${colorUrgencia};font-weight:700;">${urgencia}</span></p>
      <p style="margin-top:16px;color:#555;">Ingresá al sistema para revisar y convertirlo en solicitud formal.</p>
    </div>`;
  try {
    MailApp.sendEmail({ to: emailSolicitante, subject: asunto, htmlBody: cuerpo });
  } catch (e) {
    Logger.log('Error notificando requerimiento: ' + e.toString());
  }
}

/**
 * Devuelve los requerimientos del usuario logueado
 */
function getMisRequerimientos(token) {
  const sesion = validarSesion(token);
  if (!sesion) return { ok: false, mensaje: 'Sesión inválida.' };

  const ss   = SpreadsheetApp.getActive();
  const sh   = ss.getSheetByName(HOJA_REQUERIMIENTOS);
  if (!sh) return { ok: true, requerimientos: [] };

  const datos   = sh.getDataRange().getValues();
  const headers = datos[0];
  const idxEmail = headers.indexOf('Email');
  const emailLower = sesion.email.toLowerCase().trim();

  const reqs = datos.slice(1)
    .filter(row => (row[idxEmail] || '').toString().toLowerCase().trim() === emailLower)
    .map(row => ({
      id:          String(row[headers.indexOf('ID_REQ')]                    || ''),
      fecha:       row[headers.indexOf('Fecha')] ? formatFecha_(row[headers.indexOf('Fecha')]) : '',
      producto:    String(row[headers.indexOf('Producto')]                  || ''),
      descripcion: String(row[headers.indexOf('Descripción de necesidad')] || ''),
      cantidad:    String(row[headers.indexOf('Cantidad')]                  || ''),
      unidad:      String(row[headers.indexOf('Unidad')]                   || ''),
      urgencia:    String(row[headers.indexOf('Urgencia')]                 || ''),
      estado:      String(row[headers.indexOf('Estado')]                   || ''),
      obs:         String(row[headers.indexOf('Observaciones')]            || '')
    }))
    .reverse(); // más recientes primero

  return { ok: true, requerimientos: reqs };
}

/**
 * Devuelve los requerimientos pendientes que corresponden al solicitante logueado
 * (los requirente cuyo supervisor sea este solicitante en la hoja Jerarquia)
 */
function getRequerimientosPendientesSolicitante(token) {
  const sesion = validarSesion(token);
  if (!sesion || !['solicitante', 'admin'].includes(sesion.rol))
    return { ok: false, mensaje: 'Sin permisos.' };

  const ss = SpreadsheetApp.getActive();

  // Obtener emails del equipo a cargo
  const shJer = ss.getSheetByName(HOJA_JERARQUIA);
  const emailsEquipo = new Set();
  if (shJer && shJer.getLastRow() > 1) {
    const datosJer = shJer.getDataRange().getValues();
    const hJer     = datosJer[0];
    const idxEmpl  = hJer.indexOf('Email Empleado');
    const idxSup   = hJer.indexOf('Email Supervisor');
    const miEmail  = sesion.email.toLowerCase().trim();
    for (let i = 1; i < datosJer.length; i++) {
      if ((datosJer[i][idxSup] || '').toLowerCase().trim() === miEmail) {
        emailsEquipo.add((datosJer[i][idxEmpl] || '').toLowerCase().trim());
      }
    }
  }

  const sh = ss.getSheetByName(HOJA_REQUERIMIENTOS);
  if (!sh) return { ok: true, requerimientos: [] };

  const datos   = sh.getDataRange().getValues();
  const headers = datos[0];
  const idxEmail  = headers.indexOf('Email');
  const idxEstado = headers.indexOf('Estado');
  const pendientes = ['Enviado', 'En revisión'];

  const reqs = datos.slice(1)
    .filter(row => {
      const emailReq = (row[idxEmail] || '').toLowerCase().trim();
      const estado   = (row[idxEstado] || '').toString();
      // Admin ve todos; solicitante solo los de su equipo
      return (sesion.rol === 'admin' || emailsEquipo.has(emailReq)) && pendientes.includes(estado);
    })
    .map(row => ({
      id:           String(row[headers.indexOf('ID_REQ')]                    || ''),
      fecha:        row[headers.indexOf('Fecha')] ? formatFecha_(row[headers.indexOf('Fecha')]) : '',
      email:        String(row[headers.indexOf('Email')]                     || ''),
      nombre:       String(row[headers.indexOf('Nombre')]                    || ''),
      sector:       String(row[headers.indexOf('Sector')]                    || ''),
      producto:     String(row[headers.indexOf('Producto')]                  || ''),
      descripcion:  String(row[headers.indexOf('Descripción de necesidad')] || ''),
      cantidad:     String(row[headers.indexOf('Cantidad')]                  || ''),
      unidad:       String(row[headers.indexOf('Unidad')]                   || ''),
      urgencia:     String(row[headers.indexOf('Urgencia')]                 || ''),
      justificacion:String(row[headers.indexOf('Justificación')]            || ''),
      estado:       String(row[headers.indexOf('Estado')]                   || ''),
      obs:          String(row[headers.indexOf('Observaciones')]            || '')
    }))
    .reverse();

  return { ok: true, requerimientos: reqs };
}

/**
 * Actualiza el estado y/o observaciones de un requerimiento
 */
function actualizarEstadoReq(token, idReq, nuevoEstado, obs) {
  const sesion = validarSesion(token);
  if (!sesion) return { ok: false, mensaje: 'Sesión inválida.' };

  const ss      = SpreadsheetApp.getActive();
  const sh      = ss.getSheetByName(HOJA_REQUERIMIENTOS);
  if (!sh) return { ok: false, mensaje: 'Hoja no encontrada.' };

  const datos   = sh.getDataRange().getValues();
  const headers = datos[0];
  const idxId     = headers.indexOf('ID_REQ');
  const idxEstado = headers.indexOf('Estado');
  const idxObs    = headers.indexOf('Observaciones');

  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][idxId]) === String(idReq)) {
      sh.getRange(i + 1, idxEstado + 1).setValue(nuevoEstado);
      if (obs !== undefined) sh.getRange(i + 1, idxObs + 1).setValue(obs);
      return { ok: true };
    }
  }
  return { ok: false, mensaje: 'Requerimiento no encontrado.' };
}

function formatFecha_(val) {
  if (!val) return '';
  const d = val instanceof Date ? val : new Date(val);
  if (isNaN(d)) return String(val);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
}
