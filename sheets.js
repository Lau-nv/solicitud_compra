/**
 * Funciones para manipular las hojas de cálculo
 */

/**
 * Prepara la estructura básica de todas las hojas
 */
function prepararEstructura() {
  const ss = SpreadsheetApp.getActive();

  // Para_Autorizar: HEADERS_BASE + ID_Solicitud
  const shPara = getOrCreateSheet_(HOJA_PARA_AUTORIZAR);
  asegurarEncabezadosMinimos_(shPara, HEADERS_PARA_AUTORIZAR);

  // Pendiente_Gerencia: ID_Solicitud + base + supervisor
  const shPend = getOrCreateSheet_(HOJA_PENDIENTE_GERENCIA);
  asegurarEncabezadosMinimos_(shPend, HEADERS_PENDIENTE_GERENCIA);

  // Autorizadas: ID + base + Fecha + Email gerente
  const shAut = getOrCreateSheet_(HOJA_AUTORIZADAS);
  asegurarEncabezadosMinimos_(shAut, [COL_ID, ...HEADERS_BASE, COL_FECHA_AUT, COL_AUTORIZADO_POR]);

  // Jerarquia
  const shJer = getOrCreateSheet_(HOJA_JERARQUIA);
  asegurarEncabezadosMinimos_(shJer, HEADERS_JERARQUIA);

  // ListadoProveedores
  const shProv = getOrCreateSheet_(HOJA_PROVEEDORES);
  asegurarEncabezadosMinimos_(shProv, HEADERS_PROVEEDORES);

  // Empleados
  const shEmp = getOrCreateSheet_(HOJA_EMPLEADOS);
  asegurarEncabezadosMinimos_(shEmp, HEADERS_EMPLEADOS);

  // Catalogo de productos
  const shCat = getOrCreateSheet_(HOJA_CATALOGO);
  asegurarEncabezadosMinimos_(shCat, HEADERS_CATALOGO);

  // Usuarios del sistema
  const shUsr = getOrCreateSheet_(HOJA_USUARIOS);
  asegurarEncabezadosMinimos_(shUsr, HEADERS_USUARIOS);

  // Hoja para importación masiva de usuarios
  const shAlta = getOrCreateSheet_('Alta_Masiva');
  asegurarEncabezadosMinimos_(shAlta, ['Nombre', 'Email', 'Contraseña', 'Rol', 'Activo']);

  // Requerimientos de necesidad
  const shReq = getOrCreateSheet_(HOJA_REQUERIMIENTOS);
  asegurarEncabezadosMinimos_(shReq, HEADERS_REQUERIMIENTOS);
}

/**
 * Escribe los encabezados en la fila 1 sin tocar el resto de la hoja.
 */
function asegurarEncabezadosMinimos_(sheet, headers) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
}

// ─────────────────────────────────────────────
// NIVEL 1: Supervisor aprueba desde Para_Autorizar
// ─────────────────────────────────────────────

function procesarAutorizaciones() {
  prepararEstructura();

  const ss     = SpreadsheetApp.getActive();
  const shPara = ss.getSheetByName(HOJA_PARA_AUTORIZAR);
  const datos  = shPara.getDataRange().getValues();

  if (datos.length < 2) {
    SpreadsheetApp.getUi().alert("Aprobar (Supervisor)", "No hay solicitudes pendientes.", SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }

  const headers  = datos[0];
  const idxDesc  = headers.indexOf("Descripción del material o servicio solicitado");
  const idxCant  = headers.indexOf("Cantidad");
  const idxPrecio= headers.indexOf("Precio");
  const idxIdSol = headers.indexOf(COL_ID_SOLICITUD);

  const seleccion = [];
  for (let i = 1; i < datos.length; i++) {
    const row          = datos[i];
    const descripcion  = idxDesc   !== -1 ? row[idxDesc]   : '';
    const cantidad     = idxCant   !== -1 ? row[idxCant]   : '';
    const precio       = idxPrecio !== -1 ? row[idxPrecio] : '';
    const idSolicitud  = idxIdSol  !== -1 ? row[idxIdSol]  : '';
    const precioNum    = parsePrecioNumeric_(precio);

    seleccion.push({
      rowNumber:    i + 1,
      descripcion:  String(descripcion),
      cantidad:     String(cantidad),
      precio:       precioNum != null ? precioNum : String(precio),
      idSolicitud:  String(idSolicitud)
    });
  }

  mostrarModalAutorizaciones_(seleccion);
}

/**
 * Mueve las filas aprobadas por el supervisor a Pendiente_Gerencia
 * y notifica al gerente correspondiente.
 */
function procesarAutorizacionesConfirmado(payloadJson) {
  const ss     = SpreadsheetApp.getActive();
  const shPara = ss.getSheetByName(HOJA_PARA_AUTORIZAR);
  const shPend = ss.getSheetByName(HOJA_PENDIENTE_GERENCIA);

  const payload = JSON.parse(payloadJson || "[]");
  if (!Array.isArray(payload) || payload.length === 0) return;

  const datosPara  = shPara.getDataRange().getValues();
  const headersPara = datosPara[0];
  const idxIdSol   = headersPara.indexOf(COL_ID_SOLICITUD);

  const ahora        = new Date();
  const emailSupervisor = getAuthorEmail_();

  const filasAAgregar = [];
  const filasAEliminar = [];

  for (const item of payload) {
    const r = item.rowNumber;
    if (!r || r < 2 || r > datosPara.length) continue;

    const row = datosPara[r - 1];

    // Extraer columnas de HEADERS_BASE (posiciones 0..11 en Para_Autorizar)
    const base = HEADERS_BASE.map((_, j) => row[j] ?? "");

    // Normalizar proveedor
    const idxProvBase = HEADERS_BASE.indexOf("Proveedores");
    if (idxProvBase !== -1 && base[idxProvBase]) {
      base[idxProvBase] = normalizarProveedor_(base[idxProvBase]);
    }

    const idSolicitud = idxIdSol !== -1 ? (row[idxIdSol] || '') : '';

    // Pendiente_Gerencia: [ID_Solicitud, ...base, aprobadoPor, fechaAprobacion]
    filasAAgregar.push([idSolicitud, ...base, emailSupervisor, ahora]);
    filasAEliminar.push(r);
  }

  const cant = filasAAgregar.length;
  if (cant === 0) {
    SpreadsheetApp.getUi().alert("Aprobar (Supervisor)", "Ninguna fila disponible para procesar.", SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }

  shPend.getRange(shPend.getLastRow() + 1, 1, cant, filasAAgregar[0].length).setValues(filasAAgregar);
  filasAEliminar.sort((a, b) => b - a).forEach(r => shPara.deleteRow(r));

  // Notificar al gerente de cada solicitante único
  _notificarGerentePorSolicitudes_(filasAAgregar);

  SpreadsheetApp.getUi().alert(
    "Aprobación supervisora completada",
    `Se movieron ${cant} item(s) a "Pendiente Gerencia". El gerente fue notificado.`,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function _notificarGerentePorSolicitudes_(filas) {
  // filas: [ID_Solicitud, Marca temporal, email, nombre, sector, ...]
  const idxEmail = 2; // posición del email en la fila (0=ID_Sol, 1=Marca, 2=Email)
  const idxProv  = 1 + HEADERS_BASE.indexOf("Proveedores");

  const gerentesNotificados = new Set();
  const grupos = {};

  filas.forEach(row => {
    const idSol  = String(row[0]);
    const email  = String(row[idxEmail] || '');
    const prov   = String(row[idxProv]  || '');

    if (!grupos[idSol]) grupos[idSol] = { email, prov, cant: 0 };
    grupos[idSol].cant++;
  });

  for (const idSol in grupos) {
    const g          = grupos[idSol];
    const jerarquia  = buscarJerarquia_(g.email);
    if (!jerarquia || !jerarquia.emailGerente) continue;
    if (gerentesNotificados.has(jerarquia.emailGerente + idSol)) continue;

    enviarEmailPendienteGerencia_(jerarquia.emailGerente, idSol, g.cant, g.prov);
    gerentesNotificados.add(jerarquia.emailGerente + idSol);
  }
}

// ─────────────────────────────────────────────
// NIVEL 2: Gerente aprueba desde Pendiente_Gerencia
// ─────────────────────────────────────────────

function aprobarGerencia() {
  prepararEstructura();

  const ss     = SpreadsheetApp.getActive();
  const shPend = ss.getSheetByName(HOJA_PENDIENTE_GERENCIA);
  const datos  = shPend.getDataRange().getValues();

  if (datos.length < 2) {
    SpreadsheetApp.getUi().alert("Aprobar (Gerencia)", "No hay solicitudes pendientes de aprobación gerencial.", SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }

  const headers  = datos[0];
  // En Pendiente_Gerencia: [ID_Solicitud, ...HEADERS_BASE, Aprobado_sup, Fecha_sup]
  const idxIdSol = headers.indexOf(COL_ID_SOLICITUD);
  const idxDesc  = headers.indexOf("Descripción del material o servicio solicitado");
  const idxCant  = headers.indexOf("Cantidad");
  const idxPrecio= headers.indexOf("Precio");
  const idxProv  = headers.indexOf("Proveedores");

  const seleccion = [];
  for (let i = 1; i < datos.length; i++) {
    const row = datos[i];
    const precio    = idxPrecio !== -1 ? row[idxPrecio] : '';
    const precioNum = parsePrecioNumeric_(precio);

    seleccion.push({
      rowNumber:   i + 1,
      descripcion: String(idxDesc  !== -1 ? row[idxDesc]  : ''),
      cantidad:    String(idxCant  !== -1 ? row[idxCant]  : ''),
      precio:      precioNum != null ? precioNum : String(precio),
      idSolicitud: String(idxIdSol !== -1 ? row[idxIdSol] : ''),
      proveedor:   String(idxProv  !== -1 ? row[idxProv]  : '')
    });
  }

  mostrarModalGerencia_(seleccion);
}

function aprobarGerenciaConfirmado(payloadJson) {
  const ss     = SpreadsheetApp.getActive();
  const shPend = ss.getSheetByName(HOJA_PENDIENTE_GERENCIA);
  const shAut  = ss.getSheetByName(HOJA_AUTORIZADAS);

  const payload = JSON.parse(payloadJson || "[]");
  if (!Array.isArray(payload) || payload.length === 0) return;

  const datosPend  = shPend.getDataRange().getValues();
  const headersPend = datosPend[0];

  const ahora     = new Date();
  const emailGer  = getAuthorEmail_();

  // Calcular último ID en Autorizadas
  const datosAut = shAut.getDataRange().getValues();
  let ultimoId = 0;
  for (let i = 1; i < datosAut.length; i++) {
    const id = parseInt(datosAut[i][0]) || 0;
    if (id > ultimoId) ultimoId = id;
  }

  const filasAAgregar = [];
  const filasAEliminar = [];

  for (const item of payload) {
    const r = item.rowNumber;
    if (!r || r < 2 || r > datosPend.length) continue;

    const row = datosPend[r - 1];

    // Pendiente_Gerencia: [ID_Solicitud(0), ...HEADERS_BASE(1..12), Aprobado_sup(13), Fecha_sup(14)]
    const base = HEADERS_BASE.map((_, j) => row[1 + j] ?? "");

    ultimoId++;
    // Autorizadas: [ID, ...HEADERS_BASE, Fecha_Aut, Autorizado_por]
    filasAAgregar.push([ultimoId, ...base, ahora, emailGer]);
    filasAEliminar.push(r);
  }

  const cant = filasAAgregar.length;
  if (cant === 0) {
    SpreadsheetApp.getUi().alert("Aprobar (Gerencia)", "Ninguna fila disponible.", SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }

  shAut.getRange(shAut.getLastRow() + 1, 1, cant, filasAAgregar[0].length).setValues(filasAAgregar);
  filasAEliminar.sort((a, b) => b - a).forEach(r => shPend.deleteRow(r));

  SpreadsheetApp.getUi().alert(
    "Aprobación gerencial completada",
    `Se autorizaron ${cant} item(s). Ya pueden generarse órdenes de compra.`,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

// ─────────────────────────────────────────────
// Generar Orden de Compra (sin cambios de lógica)
// ─────────────────────────────────────────────

function generarOrdenCompra() {
  const ui    = SpreadsheetApp.getUi();
  const ss    = SpreadsheetApp.getActive();
  const shAut = ss.getSheetByName(HOJA_AUTORIZADAS);
  const datos = shAut.getDataRange().getValues();

  if (datos.length < 2) {
    ui.alert("Generar Orden de Compra", "No hay items autorizados.", ui.ButtonSet.OK);
    return;
  }

  const headers        = datos[0];
  const idxOrdenCompra = headers.indexOf("Orden de Compra");

  const datosFiltrados = [headers];
  for (let i = 1; i < datos.length; i++) {
    const row       = datos[i];
    const ordenCompra = idxOrdenCompra !== -1 ? row[idxOrdenCompra] : "";
    if (!ordenCompra || String(ordenCompra).trim() === "") {
      datosFiltrados.push(row);
    }
  }

  if (datosFiltrados.length < 2) {
    ui.alert("Generar Orden de Compra", "Todos los items ya tienen orden asignada.", ui.ButtonSet.OK);
    return;
  }

  mostrarDialogoSeleccionItems_(datosFiltrados);
}

// ─────────────────────────────────────────────
// ABM Proveedores
// ─────────────────────────────────────────────

function agregarProveedor(payloadJson) {
  try {
    const p  = JSON.parse(payloadJson);
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(HOJA_PROVEEDORES);
    if (!sh) throw new Error("Hoja de proveedores no encontrada.");

    const nuevaFila = [
      p.codigo       || '',
      p.nombre       || '',
      p.razonSocial  || '',
      p.direccion    || '',
      p.localidad    || '',
      p.provincia    || '',
      p.cuit         || '',
      p.condicionIVA || ''
    ];

    sh.appendRow(nuevaFila);
    return { success: true };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ─────────────────────────────────────────────
// Helpers
// ─────────────────────────────────────────────

function getOrCreateSheet_(name) {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
