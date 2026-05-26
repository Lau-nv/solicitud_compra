/**
 * Funciones para generar y manipular documentos
 */

/**
 * Obtiene los datos del proveedor desde la hoja ListadoProveedores
 */
function obtenerDatosProveedor_(nombreProveedor) {
  const ss = SpreadsheetApp.getActive();
  const shProveedores = ss.getSheetByName(HOJA_PROVEEDORES);
  
  if (!shProveedores) {
    return { 
      razonSocial: '', 
      direccion: '', 
      localidad: '', 
      provincia: '', 
      cuit: '', 
      condicionIVA: '' 
    };
  }
  
  const datosProveedores = shProveedores.getDataRange().getValues();
  const headersProveedores = datosProveedores[0];
  
  const idxCodigo = headersProveedores.indexOf("ID_Proveedor");
  const idxNombre = headersProveedores.indexOf("Nombre Comercial");
  const idxRazon = headersProveedores.indexOf("Razón Social");
  const idxDireccion = headersProveedores.indexOf("Dirección");
  const idxLocalidad = headersProveedores.indexOf("Localidad");
  const idxProvincia = headersProveedores.indexOf("Provincia");
  const idxCuit = headersProveedores.indexOf("C.U.I.T.");
  const idxCondicionIVA = headersProveedores.indexOf("Condición de IVA");
  
  // Log del valor original del proveedor
  Logger.log('Proveedor recibido: [' + nombreProveedor + ']');
  
  // Extraer el código del proveedor si viene en formato "código — razón social" o "código - razón social"
  let codigoProveedor = nombreProveedor;
  if (nombreProveedor) {
    // Buscar guión largo (—) o guión normal (-)
    if (nombreProveedor.includes(' — ')) {
      codigoProveedor = nombreProveedor.split(' — ')[0].trim();
      Logger.log('Código extraído (guión largo): [' + codigoProveedor + ']');
    } else if (nombreProveedor.includes(' - ')) {
      codigoProveedor = nombreProveedor.split(' - ')[0].trim();
      Logger.log('Código extraído (guión normal): [' + codigoProveedor + ']');
    }
  }
  
  Logger.log('Buscando proveedor con código: [' + codigoProveedor + ']');
  Logger.log('Índices: Código=' + idxCodigo + ', Nombre=' + idxNombre + ', Razón=' + idxRazon);
  
  for (let i = 1; i < datosProveedores.length; i++) {
    const row = datosProveedores[i];
    const codigo = row[idxCodigo] ? row[idxCodigo].toString().trim() : '';
    const nombre = row[idxNombre] ? row[idxNombre].toString().trim() : '';
    
    // Log de cada fila para debug
    if (i <= 3) {
      Logger.log('Fila ' + i + ': Código=[' + codigo + '], Nombre=[' + nombre + ']');
    }
    
    // Buscar por código o por nombre
    if ((codigo && codigo.toLowerCase() === codigoProveedor.toLowerCase()) ||
        (nombre && nombre.toLowerCase() === nombreProveedor.toLowerCase())) {
      Logger.log('¡Proveedor encontrado en fila ' + i + '!');
      const resultado = {
        razonSocial: idxRazon !== -1 ? (row[idxRazon] || '') : '',
        direccion: idxDireccion !== -1 ? (row[idxDireccion] || '') : '',
        localidad: idxLocalidad !== -1 ? (row[idxLocalidad] || '') : '',
        provincia: idxProvincia !== -1 ? (row[idxProvincia] || '') : '',
        cuit: idxCuit !== -1 ? (row[idxCuit] || '') : '',
        condicionIVA: idxCondicionIVA !== -1 ? (row[idxCondicionIVA] || '') : ''
      };
      Logger.log('Datos del proveedor: ' + JSON.stringify(resultado));
      return resultado;
    }
  }
  
  Logger.log('¡Proveedor NO encontrado!');
  
  return { 
    razonSocial: '', 
    direccion: '', 
    localidad: '', 
    provincia: '', 
    cuit: '', 
    condicionIVA: '' 
  };
}

/**
 * Mapea los datos de los items autorizados a un objeto con los campos de la plantilla
 */
function mapearDatosParaPlantilla_(itemIds) {
  const ss = SpreadsheetApp.getActive();
  const shAut = ss.getSheetByName(HOJA_AUTORIZADAS);
  const datosAutorizadas = shAut.getDataRange().getValues();
  const headersAutorizadas = datosAutorizadas[0];
  
  const idxId = 0;
  const idxDesc = headersAutorizadas.indexOf("Descripción del material o servicio solicitado");
  const idxCod = headersAutorizadas.indexOf("Código del material o servicio solicitado");
  const idxCant = headersAutorizadas.indexOf("Cantidad");
  const idxPrecio = headersAutorizadas.indexOf("Precio");
  const idxProveedor = headersAutorizadas.indexOf("Proveedores");
  const idxFechaAut = headersAutorizadas.indexOf("Fecha de Autorización");
  
  const items = [];
  let primerProveedor = "";
  let fechaAutorizacion = "";
  let subtotalSuma = 0;
  
  for (let i = 1; i < datosAutorizadas.length; i++) {
    const row = datosAutorizadas[i];
    const id = row[idxId].toString();
    
    if (!itemIds.includes(id)) continue;
    
    const precio = (idxPrecio !== -1) ? row[idxPrecio] : 0;
    const precioNumerico = parsePrecioNumeric_(precio) || 0;
    const cantidadTexto = (idxCant !== -1) ? String(row[idxCant]) : "1";
    const cantidadNumerica = parseFloat(cantidadTexto) || 1;
    const subtotal = precioNumerico * cantidadNumerica;
    
    items.push({
      codigo: row[idxCod] || "",
      descripcion: row[idxDesc] || "",
      cantidad: cantidadTexto,
      precioUnitario: precioNumerico,
      subtotal: subtotal
    });
    
    subtotalSuma += subtotal;
    
    if (!primerProveedor && idxProveedor !== -1) {
      primerProveedor = row[idxProveedor] || "";
    }
    
    if (!fechaAutorizacion && idxFechaAut !== -1 && row[idxFechaAut]) {
      fechaAutorizacion = row[idxFechaAut];
    }
  }
  
  const datosProveedor = obtenerDatosProveedor_(primerProveedor);
  
  // Calcular IVA según condición
  const condicionIVA = datosProveedor.condicionIVA.toLowerCase();
  const tasaIVA = condicionIVA.includes('exento') ? 0 : 0.21;
  
  // Cálculos
  const descuento = 0; // Por ahora 0, para implementar más adelante
  const subtotal = subtotalSuma - descuento;
  const montoIVA = subtotal * tasaIVA;
  const total = subtotal + montoIVA;
  
  // Formatear fecha de autorización
  let fechaAutFormateada = "";
  if (fechaAutorizacion) {
    if (fechaAutorizacion instanceof Date) {
      fechaAutFormateada = Utilities.formatDate(fechaAutorizacion, Session.getScriptTimeZone(), "dd/MM/yyyy");
    } else {
      fechaAutFormateada = String(fechaAutorizacion);
    }
  }
  
  // Preparar objeto de mapping con campos individuales para cada producto (1-10)
  const mapping = {
    'Fecha de Autorización': fechaAutFormateada,
    'Razón Social': datosProveedor.razonSocial,
    'Dirección': datosProveedor.direccion,
    'Localidad': datosProveedor.localidad,
    'Provincia': datosProveedor.provincia,
    'Condición de IVA': datosProveedor.condicionIVA,
    'C.U.I.T.': datosProveedor.cuit,
    'subtotalSuma': formatPrecioARS_(subtotalSuma),
    'descuento': formatPrecioARS_(descuento),
    'subtotal': formatPrecioARS_(subtotal),
    'IVA': formatPrecioARS_(montoIVA),
    'Total': formatPrecioARS_(total)
  };
  
  // Agregar campos de productos individuales (1-10)
  for (let i = 1; i <= 10; i++) {
    if (i <= items.length) {
      const item = items[i - 1];
      mapping['Codigo' + i] = item.codigo;
      mapping['Descripción' + i] = item.descripcion;
      mapping['Cantidad' + i] = item.cantidad;
      mapping['pcioU' + i] = formatPrecioARS_(item.precioUnitario);
      mapping['subtotal' + i] = formatPrecioARS_(item.subtotal);
    } else {
      mapping['Codigo' + i] = '';
      mapping['Descripción' + i] = '';
      mapping['Cantidad' + i] = '';
      mapping['pcioU' + i] = '';
      mapping['subtotal' + i] = '';
    }
  }
  
  return mapping;
}

/**
 * Reemplaza los campos en el documento
 */
function reemplazarCamposEnDocumento_(body, datosMapping) {
  for (const campo in datosMapping) {
    const patron = '<' + campo + '>';
    const valor = String(datosMapping[campo] || '');
    body.replaceText(patron, valor);
  }
}

/**
 * Verifica si un proveedor existe en el maestro ListadoProveedores
 */
function verificarProveedor(token, nombre) {
  const sesion = validarSesion(token);
  if (!sesion || !['admin', 'solicitante'].includes(sesion.rol))
    return { ok: false, mensaje: 'Sin permisos.' };

  if (!nombre || !nombre.trim())
    return { ok: true, encontrado: false };

  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_PROVEEDORES);
  if (!sh) return { ok: true, encontrado: false };

  const datos    = sh.getDataRange().getValues();
  const headers  = datos[0];
  const idxCodigo = headers.indexOf('ID_Proveedor');
  const idxNombre = headers.indexOf('Nombre Comercial');

  let codigoProveedor = nombre.trim();
  if (nombre.includes(' — '))      codigoProveedor = nombre.split(' — ')[0].trim();
  else if (nombre.includes(' - ')) codigoProveedor = nombre.split(' - ')[0].trim();

  for (let i = 1; i < datos.length; i++) {
    const codigo  = idxCodigo !== -1 ? (datos[i][idxCodigo] || '').toString().trim() : '';
    const nomFila = idxNombre !== -1 ? (datos[i][idxNombre] || '').toString().trim() : '';
    if ((codigo  && codigo.toLowerCase()  === codigoProveedor.toLowerCase()) ||
        (nomFila && nomFila.toLowerCase() === nombre.toLowerCase().trim())) {
      return { ok: true, encontrado: true };
    }
  }
  return { ok: true, encontrado: false };
}

/**
 * Agrega un nuevo proveedor al maestro ListadoProveedores
 */
function crearProveedor(token, datos) {
  try {
    const sesion = validarSesion(token);
    if (!sesion || !['admin', 'solicitante'].includes(sesion.rol))
      return { ok: false, mensaje: 'Sin permisos.' };

    const { razonSocial, cuit, condicionIVA, direccion, localidad, provincia } = datos;
    if (!razonSocial) return { ok: false, mensaje: 'La razón social es obligatoria.' };
    if (!cuit)        return { ok: false, mensaje: 'El CUIT es obligatorio.' };

    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(HOJA_PROVEEDORES);
    if (!sh) {
      sh = ss.insertSheet(HOJA_PROVEEDORES);
      sh.appendRow(HEADERS_PROVEEDORES);
      sh.getRange(1, 1, 1, HEADERS_PROVEEDORES.length).setFontWeight('bold');
      sh.setFrozenRows(1);
    }

    const codigo = 'PROV-' + String(sh.getLastRow()).padStart(4, '0');
    const ahora  = new Date();
    sh.appendRow([
      codigo,                          // ID_Proveedor
      razonSocial,                     // Razón Social
      razonSocial,                     // Nombre Comercial
      direccion    || '',              // Dirección
      localidad    || '',              // Localidad
      provincia    || '',              // Provincia
      '',                             // País
      '',                             // Email
      '',                             // Teléfono
      '',                             // Contacto
      '',                             // Horario
      '',                             // Condición de pago
      '',                             // Rubro
      'ARS',                          // Moneda
      cuit,                           // C.U.I.T.
      condicionIVA || 'Responsable Inscripto', // Condición de IVA
      '',                             // CBU/Alias
      'Activo',                       // Estado
      ahora                           // Fecha de Alta
    ]);

    return { ok: true, codigo: codigo };
  } catch (e) {
    Logger.log('Error crearProveedor: ' + e.toString());
    return { ok: false, mensaje: 'Error al guardar el proveedor.' };
  }
}

function generarNumeroOC_() {
  const props  = PropertiesService.getScriptProperties();
  const ultimo = parseInt(props.getProperty(PROP_ULTIMO_NUM_OC) || '0', 10);
  const nuevo  = ultimo + 1;
  props.setProperty(PROP_ULTIMO_NUM_OC, String(nuevo));
  return 'OC-' + String(nuevo).padStart(4, '0');
}

/**
 * Genera una OC a partir de una solicitud aprobada del nuevo flujo
 */
function generarOCdesdeSolicitud(token, idSol, datosProveedorOverride) {
  try {
    const sesion = validarSesion(token);
    if (!sesion || !['admin', 'solicitante'].includes(sesion.rol))
      return { ok: false, mensaje: 'Sin permisos.' };

    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(HOJA_SOLICITUDES);
    if (!sh) return { ok: false, mensaje: 'Hoja Solicitudes no encontrada.' };

    const datos   = sh.getDataRange().getValues();
    const headers = datos[0];
    const idxId   = headers.indexOf('ID_SOL');

    let solRow = null, solFila = -1;
    for (let i = 1; i < datos.length; i++) {
      if (String(datos[i][idxId]) === String(idSol)) {
        solRow  = datos[i];
        solFila = i + 1;
        break;
      }
    }

    if (!solRow) return { ok: false, mensaje: 'Solicitud no encontrada.' };

    const estado = String(solRow[headers.indexOf('Estado')] || '');
    if (estado !== 'Aprobada')
      return { ok: false, mensaje: 'La solicitud debe estar aprobada para generar OC.' };

    const producto    = String(solRow[headers.indexOf('Producto')]        || '');
    const descripcion = String(solRow[headers.indexOf('Descripción')]     || '');
    const cantidad    = String(solRow[headers.indexOf('Cantidad')]        || '1');
    const unidad      = String(solRow[headers.indexOf('Unidad')]          || '');
    const proveedor   = String(solRow[headers.indexOf('Proveedor')]       || '');
    const precioRaw   = solRow[headers.indexOf('Precio_Estimado')]        || 0;
    const fechaRes    = solRow[headers.indexOf('Fecha_Resolucion')];

    const precio   = parsePrecioNumeric_(precioRaw) || 0;
    const cantNum  = parseFloat(cantidad) || 1;
    const subtotal = precio * cantNum;
    const montoIVA = subtotal * 0.21;
    const total    = subtotal + montoIVA;

    let fechaFormateada = '';
    if (fechaRes) {
      const d = fechaRes instanceof Date ? fechaRes : new Date(fechaRes);
      if (!isNaN(d)) fechaFormateada = Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy');
    }
    if (!fechaFormateada)
      fechaFormateada = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');

    const datProv = datosProveedorOverride
      ? { razonSocial:   datosProveedorOverride.razonSocial   || proveedor,
          direccion:     datosProveedorOverride.direccion     || '',
          localidad:     datosProveedorOverride.localidad     || '',
          provincia:     datosProveedorOverride.provincia     || '',
          cuit:          datosProveedorOverride.cuit          || '',
          condicionIVA:  datosProveedorOverride.condicionIVA  || '' }
      : obtenerDatosProveedor_(proveedor);

    const mapping = {
      'Fecha de Autorización': fechaFormateada,
      'Razón Social':     datProv.razonSocial || proveedor,
      'Dirección':        datProv.direccion,
      'Localidad':        datProv.localidad,
      'Provincia':        datProv.provincia,
      'Condición de IVA': datProv.condicionIVA,
      'C.U.I.T.':         datProv.cuit,
      'subtotalSuma':     formatPrecioARS_(subtotal),
      'descuento':        formatPrecioARS_(0),
      'subtotal':         formatPrecioARS_(subtotal),
      'IVA':              formatPrecioARS_(montoIVA),
      'Total':            formatPrecioARS_(total),
      'Codigo1':          '',
      'Descripción1':     producto + (descripcion ? ' — ' + descripcion : ''),
      'Cantidad1':        cantidad + (unidad ? ' ' + unidad : ''),
      'pcioU1':           formatPrecioARS_(precio),
      'subtotal1':        formatPrecioARS_(subtotal)
    };
    for (let i = 2; i <= 10; i++) {
      mapping['Codigo' + i] = ''; mapping['Descripción' + i] = '';
      mapping['Cantidad' + i] = ''; mapping['pcioU' + i] = ''; mapping['subtotal' + i] = '';
    }

    const numOC    = generarNumeroOC_();
    const plantilla = DriveApp.getFileById(PLANTILLA_OC_ID);
    const nombreOC  = numOC + ' — ' + (datProv.razonSocial || proveedor).substring(0, 40).replace(/[\/\\:*?"<>|]/g, '');
    const copia     = plantilla.makeCopy(nombreOC);
    copia.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    const doc  = DocumentApp.openById(copia.getId());
    const body = doc.getBody();
    reemplazarCamposEnDocumento_(body, mapping);
    doc.saveAndClose();

    const urlOC = copia.getUrl();

    // Guardar OC_NUM (agrega columna si no existe)
    let idxOcNum = headers.indexOf('OC_NUM');
    if (idxOcNum === -1) {
      idxOcNum = headers.length;
      sh.getRange(1, idxOcNum + 1).setValue('OC_NUM');
      headers.push('OC_NUM');
    }
    sh.getRange(solFila, idxOcNum + 1).setValue(numOC);

    // Guardar OC_URL (agrega columna si no existe)
    let idxOcUrl = headers.indexOf('OC_URL');
    if (idxOcUrl === -1) {
      idxOcUrl = headers.length;
      sh.getRange(1, idxOcUrl + 1).setValue('OC_URL');
    }
    sh.getRange(solFila, idxOcUrl + 1).setValue(urlOC);

    return { ok: true, url: urlOC, nombre: nombreOC, numOC: numOC };

  } catch (e) {
    Logger.log('Error generarOCdesdeSolicitud: ' + e.toString());
    return { ok: false, mensaje: 'Error al generar la OC: ' + e.message };
  }
}

/**
 * Genera un documento de orden de compra con los items seleccionados usando la plantilla
 */
function generarOrdenCompraConItems(itemsJson) {
  try {
    const items = JSON.parse(itemsJson || "[]");
    if (!Array.isArray(items) || items.length === 0) {
      throw new Error("No se seleccionaron items para la orden de compra");
    }
    
    if (items.length > 10) {
      throw new Error("No se pueden seleccionar más de 10 items por orden de compra");
    }

    const datosMapping = mapearDatosParaPlantilla_(items);
    const plantilla = DriveApp.getFileById(PLANTILLA_OC_ID);
    
    // Usar la fecha de autorización para el nombre del archivo
    const fechaParaNombre = datosMapping['Fecha de Autorización'] || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MM-yyyy");
    const nombreOC = 'OC-' + fechaParaNombre + ' - ' + datosMapping['Razón Social'];
    const copia = plantilla.makeCopy(nombreOC);
    
    copia.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    const doc = DocumentApp.openById(copia.getId());
    const body = doc.getBody();
    
    reemplazarCamposEnDocumento_(body, datosMapping);
    
    doc.saveAndClose();
    
    // Actualizar la columna "Orden de Compra" en la hoja Autorizadas
    const ss = SpreadsheetApp.getActive();
    const shAut = ss.getSheetByName(HOJA_AUTORIZADAS);
    const datosAut = shAut.getDataRange().getValues();
    const headersAut = datosAut[0];
    const idxId = 0;
    const idxOrdenCompra = headersAut.indexOf("Orden de Compra");
    
    if (idxOrdenCompra !== -1) {
      const urlOC = copia.getUrl();
      // Actualizar cada item incluido en esta OC
      for (let i = 1; i < datosAut.length; i++) {
        const row = datosAut[i];
        const id = row[idxId].toString();
        
        if (items.includes(id)) {
          shAut.getRange(i + 1, idxOrdenCompra + 1).setValue(urlOC);
        }
      }
    }
    
    return {
      success: true,
      message: "Orden de compra generada exitosamente",
      url: copia.getUrl()
    };
    
  } catch (error) {
    Logger.log('Error al generar OC: ' + error.toString());
    return {
      success: false,
      message: "Error al generar orden de compra: " + error.message
    };
  }
}
