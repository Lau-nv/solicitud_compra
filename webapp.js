/**
 * Web App — formulario de solicitud de compra multi-producto
 */

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('app')
    .setTitle('Equimedica — Compras')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Devuelve la lista de proveedores para el select del formulario
 */
function getProveedoresParaForm() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_PROVEEDORES);
  if (!sh) return [];

  const datos = sh.getDataRange().getValues();
  if (datos.length < 2) return [];

  const headers = datos[0];
  const idxCodigo = headers.indexOf("Código");
  const idxRazon  = headers.indexOf("Razón Social");

  return datos.slice(1)
    .filter(row => row[idxCodigo] || row[idxRazon])
    .map(row => ({
      codigo:     (row[idxCodigo] || '').toString().trim(),
      razonSocial: (row[idxRazon]  || '').toString().trim()
    }));
}

/**
 * Devuelve las categorías configuradas
 */
function getCategoriasParaForm() {
  return CATEGORIAS;
}

/**
 * Devuelve la lista de empleados para el select del formulario
 */
function getEmpleadosParaForm() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_EMPLEADOS);
  if (!sh) return [];
  const datos = sh.getDataRange().getValues();
  if (datos.length < 2) return [];
  const headers = datos[0];
  const idxNombre = headers.indexOf("Nombre");
  const idxEmail  = headers.indexOf("Email");
  const idxSector = headers.indexOf("Sector");
  return datos.slice(1)
    .filter(row => row[idxNombre])
    .map(row => ({
      nombre: (row[idxNombre] || '').toString().trim(),
      email:  (row[idxEmail]  || '').toString().trim(),
      sector: (row[idxSector] || '').toString().trim()
    }));
}

/**
 * Devuelve el catálogo de productos para el autocomplete
 */
function getCatalogoParaForm() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_CATALOGO);
  if (!sh) return [];
  const datos = sh.getDataRange().getValues();
  if (datos.length < 2) return [];
  const headers     = datos[0];
  const idxCodigo   = headers.indexOf("Código");
  const idxDesc     = headers.indexOf("Descripción");
  const idxCategoria = headers.indexOf("Categoría");
  return datos.slice(1)
    .filter(row => row[idxDesc])
    .map(row => ({
      codigo:    (row[idxCodigo]    || '').toString().trim(),
      descripcion: (row[idxDesc]   || '').toString().trim(),
      categoria: (row[idxCategoria] || '').toString().trim()
    }));
}

/**
 * Recibe el payload del formulario, escribe en Para_Autorizar y notifica al supervisor
 * payload: { nombre, email, sector, categoria, proveedorStr, observaciones,
 *            items: [{ descripcion, codigo, cantidad, precio }] }
 */
function submitSolicitud(payload) {
  try {
    const { nombre, email, sector, categoria, proveedorStr, observaciones, items } = payload;

    if (!nombre || !email) throw new Error("Nombre y email son obligatorios.");
    if (!items || items.length === 0) throw new Error("Debe agregar al menos un producto.");

    const ss    = SpreadsheetApp.getActive();
    const shPara = ss.getSheetByName(HOJA_PARA_AUTORIZAR);
    if (!shPara) throw new Error("No se encontró la hoja '" + HOJA_PARA_AUTORIZAR + "'.");

    const ahora       = new Date();
    const idSolicitud = 'SOL-' + Utilities.formatDate(ahora, Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
    const provNorm    = normalizarProveedor_(proveedorStr || '');

    // Una fila por producto; todas comparten el mismo ID_Solicitud
    const rows = items.map(item => [
      ahora,                    // Marca temporal
      email,                    // Email solicitante
      nombre,                   // Apellido y Nombre
      sector        || '',      // Sector
      categoria     || '',      // Categorías
      item.descripcion || '',   // Descripción
      item.codigo      || '',   // Código
      item.cantidad    || '',   // Cantidad
      provNorm,                 // Proveedores
      observaciones  || '',     // Observaciones
      item.precio      || '',   // Precio
      '',                       // Adjuntar presupuesto (no aplica en web form)
      idSolicitud               // ID_Solicitud
    ]);

    shPara.getRange(shPara.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

    // Notificar al supervisor si está configurado en la jerarquía
    const jerarquia = buscarJerarquia_(email);
    if (jerarquia && jerarquia.emailSupervisor) {
      enviarEmailNuevaSolicitud_(jerarquia.emailSupervisor, nombre, idSolicitud, items, proveedorStr || '');
    }

    return { success: true, idSolicitud: idSolicitud };

  } catch (e) {
    Logger.log('Error en submitSolicitud: ' + e.toString());
    return { success: false, message: e.message };
  }
}
