/**
 * Lógica de solicitudes de compra formales
 */

function prepararHojaSolicitudes_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(HOJA_SOLICITUDES);
  if (!sh) {
    sh = ss.insertSheet(HOJA_SOLICITUDES);
    sh.appendRow(HEADERS_SOLICITUDES);
    sh.getRange(1, 1, 1, HEADERS_SOLICITUDES.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function generarIdSol_() {
  const ss   = SpreadsheetApp.getActive();
  const sh   = prepararHojaSolicitudes_();
  const last = sh.getLastRow();
  const num  = String(last).padStart(4, '0');
  return 'SOL-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd') + '-' + num;
}

/**
 * Crea una solicitud de compra formal a partir de un requerimiento
 */
function crearSolicitudDesdeReq(token, datos) {
  try {
    const sesion = validarSesion(token);
    if (!sesion || !['solicitante', 'admin'].includes(sesion.rol))
      return { ok: false, mensaje: 'Sin permisos.' };

    const {
      idReq, emailRequirente, nombreRequirente, sector,
      producto, descripcion, cantidad, unidad, urgencia,
      categoria, proveedor, precioEstimado, observaciones
    } = datos;

    if (!idReq)     return { ok: false, mensaje: 'ID de requerimiento requerido.' };
    if (!producto)  return { ok: false, mensaje: 'El producto es obligatorio.' };
    if (!categoria) return { ok: false, mensaje: 'La categoría es obligatoria.' };

    const sh    = prepararHojaSolicitudes_();
    const ahora = new Date();
    const idSol = generarIdSol_();

    sh.appendRow([
      idSol,
      idReq,
      ahora,
      sesion.email,
      sesion.nombre,
      emailRequirente  || '',
      nombreRequirente || '',
      sector           || '',
      producto,
      descripcion      || '',
      cantidad         || '',
      unidad           || '',
      urgencia         || '',
      categoria,
      proveedor        || '',
      precioEstimado   || '',
      observaciones    || '',
      'Pendiente gerencia',
      '',
      ''
    ]);

    // Marcar requerimiento como convertido
    actualizarEstadoReq(token, idReq, 'Convertido a solicitud', 'SOL: ' + idSol);

    // Notificar a usuarios de gerencia
    _notificarNuevaSolicitud_(sesion.nombre, idSol, idReq, producto, urgencia);

    return { ok: true, idSol: idSol };

  } catch (e) {
    Logger.log('Error crearSolicitudDesdeReq: ' + e.toString());
    return { ok: false, mensaje: 'Error al crear la solicitud. Intente nuevamente.' };
  }
}

function _notificarNuevaSolicitud_(nombreSolicitante, idSol, idReq, producto, urgencia) {
  const ss      = SpreadsheetApp.getActive();
  const shUsers = ss.getSheetByName(HOJA_USUARIOS);
  if (!shUsers) return;

  const datos    = shUsers.getDataRange().getValues();
  const headers  = datos[0];
  const idxEmail = headers.indexOf('Email');
  const idxRol   = headers.indexOf('Rol');
  const idxActivo= headers.indexOf('Activo');

  const emails = datos.slice(1)
    .filter(r => r[idxRol] === 'gerencia' &&
                 (r[idxActivo] === true || r[idxActivo] === 'TRUE' || r[idxActivo] === 1))
    .map(r => (r[idxEmail] || '').toString().trim())
    .filter(Boolean);

  if (!emails.length) return;

  const colorUrg = urgencia === 'Alta' ? '#C53030' : urgencia === 'Media' ? '#B7791F' : '#276749';
  const asunto   = '[Solicitud para autorizar] ' + idSol + ' — ' + producto;
  const cuerpo   = `
    <div style="font-family:Arial,sans-serif;max-width:600px;">
      <h2 style="color:#023E8A;">Nueva solicitud de compra para autorizar</h2>
      <p><strong>ID Solicitud:</strong> ${idSol}</p>
      <p><strong>ID Requerimiento origen:</strong> ${idReq}</p>
      <p><strong>Solicitante:</strong> ${nombreSolicitante}</p>
      <p><strong>Producto:</strong> ${producto}</p>
      <p><strong>Urgencia:</strong> <span style="color:${colorUrg};font-weight:700;">${urgencia}</span></p>
      <p style="margin-top:16px;color:#555;">Ingresá al sistema para revisar y autorizar la solicitud.</p>
    </div>`;

  try {
    emails.forEach(e => MailApp.sendEmail({ to: e, subject: asunto, htmlBody: cuerpo }));
  } catch (ex) {
    Logger.log('Error notificando nueva solicitud: ' + ex.toString());
  }
}

/**
 * Devuelve todas las solicitudes pendientes de autorización (para gerencia y admin)
 */
function getSolicitudesPendientesGerencia(token) {
  const sesion = validarSesion(token);
  if (!sesion || !['gerencia', 'admin'].includes(sesion.rol))
    return { ok: false, mensaje: 'Sin permisos.' };

  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_SOLICITUDES);
  if (!sh) return { ok: true, solicitudes: [] };

  const datos   = sh.getDataRange().getValues();
  const headers = datos[0];
  const idxEstado = headers.indexOf('Estado');

  const sols = datos.slice(1)
    .filter(row => (row[idxEstado] || '').toString() === 'Pendiente gerencia')
    .map(row => ({
      id:          String(row[headers.indexOf('ID_SOL')]            || ''),
      idReq:       String(row[headers.indexOf('ID_REQ')]            || ''),
      fecha:       row[headers.indexOf('Fecha')] ? formatFecha_(row[headers.indexOf('Fecha')]) : '',
      solicitante: String(row[headers.indexOf('Nombre_Solicitante')]|| ''),
      requirente:  String(row[headers.indexOf('Nombre_Requirente')] || ''),
      sector:      String(row[headers.indexOf('Sector')]            || ''),
      producto:    String(row[headers.indexOf('Producto')]          || ''),
      descripcion: String(row[headers.indexOf('Descripción')]       || ''),
      cantidad:    String(row[headers.indexOf('Cantidad')]          || ''),
      unidad:      String(row[headers.indexOf('Unidad')]            || ''),
      urgencia:    String(row[headers.indexOf('Urgencia')]          || ''),
      categoria:   String(row[headers.indexOf('Categoría')]         || ''),
      proveedor:   String(row[headers.indexOf('Proveedor')]         || ''),
      precio:      String(row[headers.indexOf('Precio_Estimado')]   || ''),
      obsSol:      String(row[headers.indexOf('Obs_Solicitante')]   || ''),
      estado:      String(row[headers.indexOf('Estado')]            || '')
    }))
    .reverse();

  return { ok: true, solicitudes: sols };
}

/**
 * Aprueba o rechaza una solicitud
 */
function resolverSolicitud(token, idSol, decision, obsGerencia) {
  try {
    const sesion = validarSesion(token);
    if (!sesion || !['gerencia', 'admin'].includes(sesion.rol))
      return { ok: false, mensaje: 'Sin permisos.' };

    if (!['Aprobada', 'Rechazada'].includes(decision))
      return { ok: false, mensaje: 'Decisión inválida.' };

    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(HOJA_SOLICITUDES);
    if (!sh) return { ok: false, mensaje: 'Hoja Solicitudes no encontrada.' };

    const datos   = sh.getDataRange().getValues();
    const headers = datos[0];
    const idxId        = headers.indexOf('ID_SOL');
    const idxEstado    = headers.indexOf('Estado');
    const idxObsGer    = headers.indexOf('Obs_Gerencia');
    const idxFechaRes  = headers.indexOf('Fecha_Resolucion');
    const idxEmailSol  = headers.indexOf('Email_Solicitante');
    const idxProducto  = headers.indexOf('Producto');

    for (let i = 1; i < datos.length; i++) {
      if (String(datos[i][idxId]) !== String(idSol)) continue;

      sh.getRange(i + 1, idxEstado   + 1).setValue(decision);
      sh.getRange(i + 1, idxObsGer   + 1).setValue(obsGerencia || '');
      sh.getRange(i + 1, idxFechaRes + 1).setValue(new Date());

      // Notificar al solicitante
      const emailSol  = String(datos[i][idxEmailSol] || '');
      const producto  = String(datos[i][idxProducto] || '');
      _notificarResolucionSolicitud_(emailSol, idSol, producto, decision, obsGerencia, sesion.nombre);

      return { ok: true };
    }
    return { ok: false, mensaje: 'Solicitud no encontrada.' };

  } catch (e) {
    Logger.log('Error resolverSolicitud: ' + e.toString());
    return { ok: false, mensaje: 'Error al procesar. Intente nuevamente.' };
  }
}

function _notificarResolucionSolicitud_(emailSol, idSol, producto, decision, obs, nombreGerente) {
  if (!emailSol) return;
  const esAprobada = decision === 'Aprobada';
  const color  = esAprobada ? '#276749' : '#C53030';
  const emoji  = esAprobada ? '✅' : '❌';
  const asunto = emoji + ' Solicitud ' + idSol + ' ' + decision.toLowerCase() + ' — ' + producto;
  const cuerpo = `
    <div style="font-family:Arial,sans-serif;max-width:600px;">
      <h2 style="color:${color};">${emoji} Solicitud ${decision.toLowerCase()}</h2>
      <p><strong>ID Solicitud:</strong> ${idSol}</p>
      <p><strong>Producto:</strong> ${producto}</p>
      <p><strong>Decisión:</strong> <span style="color:${color};font-weight:700;">${decision}</span></p>
      ${obs ? '<p><strong>Observaciones de gerencia:</strong> ' + obs + '</p>' : ''}
      <p><strong>Autorizado por:</strong> ${nombreGerente}</p>
    </div>`;
  try {
    MailApp.sendEmail({ to: emailSol, subject: asunto, htmlBody: cuerpo });
  } catch (e) {
    Logger.log('Error notificando resolución: ' + e.toString());
  }
}

/**
 * Devuelve solicitudes aprobadas (para generar OC)
 */
function getSolicitudesAprobadas(token) {
  const sesion = validarSesion(token);
  if (!sesion || !['admin', 'gerencia', 'solicitante'].includes(sesion.rol))
    return { ok: false, mensaje: 'Sin permisos.' };

  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_SOLICITUDES);
  if (!sh) return { ok: true, solicitudes: [] };

  const datos   = sh.getDataRange().getValues();
  const headers = datos[0];
  const idxEstado = headers.indexOf('Estado');
  const idxOcUrl  = headers.indexOf('OC_URL');

  const sols = datos.slice(1)
    .filter(row => (row[idxEstado] || '').toString() === 'Aprobada')
    .map(row => ({
      id:          String(row[headers.indexOf('ID_SOL')]            || ''),
      idReq:       String(row[headers.indexOf('ID_REQ')]            || ''),
      fecha:       row[headers.indexOf('Fecha')] ? formatFecha_(row[headers.indexOf('Fecha')]) : '',
      solicitante: String(row[headers.indexOf('Nombre_Solicitante')]|| ''),
      requirente:  String(row[headers.indexOf('Nombre_Requirente')] || ''),
      sector:      String(row[headers.indexOf('Sector')]            || ''),
      producto:    String(row[headers.indexOf('Producto')]          || ''),
      cantidad:    String(row[headers.indexOf('Cantidad')]          || ''),
      unidad:      String(row[headers.indexOf('Unidad')]            || ''),
      urgencia:    String(row[headers.indexOf('Urgencia')]          || ''),
      proveedor:   String(row[headers.indexOf('Proveedor')]         || ''),
      precio:      String(row[headers.indexOf('Precio_Estimado')]   || ''),
      fechaRes:    row[headers.indexOf('Fecha_Resolucion')] ? formatFecha_(row[headers.indexOf('Fecha_Resolucion')]) : '',
      ocUrl:       idxOcUrl !== -1 ? String(row[idxOcUrl] || '') : ''
    }))
    .reverse();

  return { ok: true, solicitudes: sols };
}

/**
 * Devuelve las solicitudes creadas por el solicitante logueado
 */
function getMisSolicitudes(token) {
  const sesion = validarSesion(token);
  if (!sesion) return { ok: false, mensaje: 'Sesión inválida.' };

  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_SOLICITUDES);
  if (!sh) return { ok: true, solicitudes: [] };

  const datos   = sh.getDataRange().getValues();
  const headers = datos[0];
  const idxEmail = headers.indexOf('Email_Solicitante');
  const emailLower = sesion.email.toLowerCase().trim();

  const sols = datos.slice(1)
    .filter(row => (row[idxEmail] || '').toLowerCase().trim() === emailLower)
    .map(row => ({
      id:          String(row[headers.indexOf('ID_SOL')]            || ''),
      idReq:       String(row[headers.indexOf('ID_REQ')]            || ''),
      fecha:       row[headers.indexOf('Fecha')] ? formatFecha_(row[headers.indexOf('Fecha')]) : '',
      requirente:  String(row[headers.indexOf('Nombre_Requirente')] || ''),
      sector:      String(row[headers.indexOf('Sector')]            || ''),
      producto:    String(row[headers.indexOf('Producto')]          || ''),
      cantidad:    String(row[headers.indexOf('Cantidad')]          || ''),
      unidad:      String(row[headers.indexOf('Unidad')]            || ''),
      urgencia:    String(row[headers.indexOf('Urgencia')]          || ''),
      categoria:   String(row[headers.indexOf('Categoría')]         || ''),
      proveedor:   String(row[headers.indexOf('Proveedor')]         || ''),
      precio:      String(row[headers.indexOf('Precio_Estimado')]   || ''),
      estado:      String(row[headers.indexOf('Estado')]            || ''),
      obsGerencia: String(row[headers.indexOf('Obs_Gerencia')]      || '')
    }))
    .reverse();

  return { ok: true, solicitudes: sols };
}
