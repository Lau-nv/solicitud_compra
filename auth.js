/**
 * Sistema de autenticación con email + contraseña y sesiones por token
 */

function hashContrasena_(contrasena) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    contrasena,
    Utilities.Charset.UTF_8
  );
  return bytes.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

/**
 * Intenta loguear un usuario. Devuelve { ok, token, nombre, rol } o { ok, mensaje }.
 */
function login(email, contrasena) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(HOJA_USUARIOS);
    if (!sh) return { ok: false, mensaje: 'Sistema no configurado. Contacte al administrador.' };

    const datos   = sh.getDataRange().getValues();
    const headers = datos[0];
    const idxEmail  = headers.indexOf('Email');
    const idxHash   = headers.indexOf('Password_Hash');
    const idxRol    = headers.indexOf('Rol');
    const idxNombre = headers.indexOf('Nombre');
    const idxActivo = headers.indexOf('Activo');

    const emailLower = email.toLowerCase().trim();
    const hash       = hashContrasena_(contrasena);

    for (let i = 1; i < datos.length; i++) {
      const row = datos[i];
      if ((row[idxEmail] || '').toString().toLowerCase().trim() !== emailLower) continue;

      if (idxActivo !== -1 && !row[idxActivo]) {
        return { ok: false, mensaje: 'Usuario inactivo. Contacte al administrador.' };
      }
      if (row[idxHash].toString() !== hash) {
        return { ok: false, mensaje: 'Contraseña incorrecta.' };
      }

      const token  = Utilities.getUuid();
      const sesion = JSON.stringify({ email: emailLower, nombre: String(row[idxNombre]), rol: String(row[idxRol]) });
      CacheService.getScriptCache().put('sess_' + token, sesion, 21600); // 6 horas

      return { ok: true, token, nombre: String(row[idxNombre]), rol: String(row[idxRol]) };
    }

    return { ok: false, mensaje: 'Email no encontrado.' };
  } catch (e) {
    Logger.log('Error en login: ' + e.toString());
    return { ok: false, mensaje: 'Error interno. Intente nuevamente.' };
  }
}

/**
 * Valida un token de sesión. Devuelve { email, nombre, rol } o null.
 */
function validarSesion(token) {
  if (!token) return null;
  try {
    const data = CacheService.getScriptCache().get('sess_' + token);
    return data ? JSON.parse(data) : null;
  } catch (e) {
    return null;
  }
}

/**
 * Cierra la sesión eliminando el token del cache.
 */
function logout(token) {
  if (token) CacheService.getScriptCache().remove('sess_' + token);
  return { ok: true };
}

// ─────────────────────────────────────────────
// Gestión de usuarios (solo admin)
// ─────────────────────────────────────────────

function listarUsuarios(token) {
  const sesion = validarSesion(token);
  if (!sesion || sesion.rol !== 'admin') return { ok: false, mensaje: 'Sin permisos.' };

  const ss   = SpreadsheetApp.getActive();
  const sh   = ss.getSheetByName(HOJA_USUARIOS);
  if (!sh) return { ok: true, usuarios: [] };

  const datos   = sh.getDataRange().getValues();
  const headers = datos[0];
  const idxEmail  = headers.indexOf('Email');
  const idxNombre = headers.indexOf('Nombre');
  const idxRol    = headers.indexOf('Rol');
  const idxActivo = headers.indexOf('Activo');

  const usuarios = datos.slice(1)
    .filter(row => row[idxEmail])
    .map(row => ({
      email:  String(row[idxEmail] || ''),
      nombre: String(row[idxNombre] || ''),
      rol:    String(row[idxRol]    || ''),
      activo: row[idxActivo] === true || row[idxActivo] === 'TRUE' || row[idxActivo] === 1
    }));

  return { ok: true, usuarios };
}

function crearUsuario(token, datos) {
  const sesion = validarSesion(token);
  if (!sesion || sesion.rol !== 'admin') return { ok: false, mensaje: 'Sin permisos.' };

  const { email, nombre, contrasena, rol } = datos;
  if (!email || !nombre || !contrasena || !rol) return { ok: false, mensaje: 'Todos los campos son obligatorios.' };
  if (!ROLES_DISPONIBLES.includes(rol)) return { ok: false, mensaje: 'Rol inválido.' };

  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_USUARIOS);
  if (!sh) return { ok: false, mensaje: 'Hoja de usuarios no encontrada.' };

  // Verificar que no exista
  const existentes = sh.getDataRange().getValues();
  const emailLower = email.toLowerCase().trim();
  for (let i = 1; i < existentes.length; i++) {
    if ((existentes[i][0] || '').toString().toLowerCase().trim() === emailLower) {
      return { ok: false, mensaje: 'Ya existe un usuario con ese email.' };
    }
  }

  sh.appendRow([emailLower, nombre.trim(), hashContrasena_(contrasena), rol, true]);
  return { ok: true };
}

function actualizarUsuario(token, datos) {
  const sesion = validarSesion(token);
  if (!sesion || sesion.rol !== 'admin') return { ok: false, mensaje: 'Sin permisos.' };

  const { email, nombre, rol, activo, nuevaContrasena } = datos;
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_USUARIOS);
  if (!sh) return { ok: false, mensaje: 'Hoja no encontrada.' };

  const filas   = sh.getDataRange().getValues();
  const headers = filas[0];
  const idxEmail  = headers.indexOf('Email');
  const idxNombre = headers.indexOf('Nombre');
  const idxHash   = headers.indexOf('Password_Hash');
  const idxRol    = headers.indexOf('Rol');
  const idxActivo = headers.indexOf('Activo');
  const emailLower = email.toLowerCase().trim();

  for (let i = 1; i < filas.length; i++) {
    if ((filas[i][idxEmail] || '').toString().toLowerCase().trim() !== emailLower) continue;
    const fila = i + 1;
    if (nombre)        sh.getRange(fila, idxNombre + 1).setValue(nombre.trim());
    if (rol)           sh.getRange(fila, idxRol    + 1).setValue(rol);
    if (activo !== undefined) sh.getRange(fila, idxActivo + 1).setValue(!!activo);
    if (nuevaContrasena) sh.getRange(fila, idxHash + 1).setValue(hashContrasena_(nuevaContrasena));
    return { ok: true };
  }

  return { ok: false, mensaje: 'Usuario no encontrado.' };
}

/**
 * Lee la hoja Alta_Masiva (Nombre | Email | Contraseña | Rol | Activo)
 * y crea todos los usuarios de una vez. Borra las contraseñas al terminar.
 */
function importarUsuariosDesdeListado() {
  prepararEstructura();
  const ss      = SpreadsheetApp.getActive();
  const shAlta  = ss.getSheetByName('Alta_Masiva');

  if (!shAlta) {
    SpreadsheetApp.getUi().alert('No existe la hoja "Alta_Masiva". Creala con las columnas:\nNombre | Email | Contraseña | Rol | Activo');
    return;
  }

  const datos   = shAlta.getDataRange().getValues();
  if (datos.length < 2) {
    SpreadsheetApp.getUi().alert('La hoja Alta_Masiva no tiene datos para importar.');
    return;
  }

  const headers   = datos[0];
  const idxNombre = headers.indexOf('Nombre');
  const idxEmail  = headers.indexOf('Email');
  const idxPass   = headers.indexOf('Contraseña');
  const idxRol    = headers.indexOf('Rol');
  const idxActivo = headers.indexOf('Activo');

  if (idxNombre === -1 || idxEmail === -1 || idxPass === -1 || idxRol === -1) {
    SpreadsheetApp.getUi().alert('La hoja Alta_Masiva debe tener las columnas: Nombre | Email | Contraseña | Rol');
    return;
  }

  const shUsuarios = ss.getSheetByName(HOJA_USUARIOS);
  const existentes = shUsuarios.getDataRange().getValues();
  const emailsExistentes = new Set(
    existentes.slice(1).map(r => (r[0] || '').toString().toLowerCase().trim())
  );

  let creados = 0, omitidos = 0, errores = [];

  for (let i = 1; i < datos.length; i++) {
    const row    = datos[i];
    const nombre = (row[idxNombre] || '').toString().trim();
    const email  = (row[idxEmail]  || '').toString().toLowerCase().trim();
    const pass   = (row[idxPass]   || '').toString();
    const rol    = (row[idxRol]    || '').toString().trim().toLowerCase();
    const activo = idxActivo !== -1 ? (row[idxActivo] !== false && row[idxActivo] !== 'FALSE' && row[idxActivo] !== 0) : true;

    if (!nombre || !email || !pass || !rol) { errores.push('Fila ' + (i + 1) + ': datos incompletos.'); continue; }
    if (!ROLES_DISPONIBLES.includes(rol))  { errores.push('Fila ' + (i + 1) + ': rol "' + rol + '" inválido.'); continue; }
    if (emailsExistentes.has(email))       { omitidos++; continue; }

    shUsuarios.appendRow([email, nombre, hashContrasena_(pass), rol, activo]);
    emailsExistentes.add(email);
    creados++;
  }

  // Borrar contraseñas de la hoja por seguridad
  if (idxPass !== -1 && datos.length > 1) {
    shAlta.getRange(2, idxPass + 1, datos.length - 1, 1).clearContent();
  }

  let resumen = 'Importación completada:\n• Creados: ' + creados + '\n• Omitidos (ya existían): ' + omitidos;
  if (errores.length > 0) resumen += '\n• Errores:\n  ' + errores.join('\n  ');
  resumen += '\n\nLas contraseñas fueron borradas de Alta_Masiva por seguridad.';

  SpreadsheetApp.getUi().alert('Importación de usuarios', resumen, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Crea el primer usuario admin si la hoja está vacía.
 * Llamar manualmente desde el editor la primera vez.
 */
function crearAdminInicial() {
  prepararEstructura();
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_USUARIOS);
  const datos = sh.getDataRange().getValues();

  if (datos.length > 1) {
    SpreadsheetApp.getUi().alert('Ya existen usuarios en el sistema. Usá "Gestionar usuarios" para agregar más.');
    return;
  }

  const ui = SpreadsheetApp.getUi();

  const respEmail = ui.prompt('Crear administrador', 'Ingresá el email del administrador:', ui.ButtonSet.OK_CANCEL);
  if (respEmail.getSelectedButton() !== ui.Button.OK) return;
  const email = respEmail.getResponseText().trim().toLowerCase();
  if (!email) { ui.alert('El email no puede estar vacío.'); return; }

  const respNombre = ui.prompt('Crear administrador', 'Ingresá el nombre completo:', ui.ButtonSet.OK_CANCEL);
  if (respNombre.getSelectedButton() !== ui.Button.OK) return;
  const nombre = respNombre.getResponseText().trim();
  if (!nombre) { ui.alert('El nombre no puede estar vacío.'); return; }

  const respPass = ui.prompt('Crear administrador', 'Ingresá la contraseña (mínimo 4 caracteres):', ui.ButtonSet.OK_CANCEL);
  if (respPass.getSelectedButton() !== ui.Button.OK) return;
  const pass = respPass.getResponseText();
  if (!pass || pass.length < 4) { ui.alert('La contraseña debe tener al menos 4 caracteres.'); return; }

  sh.appendRow([email, nombre, hashContrasena_(pass), 'admin', true]);

  ui.alert('Administrador creado', 'Email: ' + email + '\nYa podés ingresar al sistema con esas credenciales.', ui.ButtonSet.OK);
}
