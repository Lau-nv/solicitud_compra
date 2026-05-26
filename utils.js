/**
 * Funciones utilitarias generales
 */

/**
 * Verifica si un valor representa una marca positiva (checkbox, "x", "✓", etc.)
 */
function estaMarcado_(val) {
  if (val === true) return true;
  if (val === 1) return true;
  if (typeof val === "string") {
    const s = val.trim().toLowerCase();
    return s === "true" || s === "sí" || s === "si" || s === "x" || s === "✓" || s === "1";
  }
  return false;
}

/**
 * Obtiene el email del usuario que está ejecutando el script
 */
function getAuthorEmail_() {
  const active = Session.getActiveUser && Session.getActiveUser().getEmail ? Session.getActiveUser().getEmail() : "";
  if (active) return active;
  const effective = Session.getEffectiveUser && Session.getEffectiveUser().getEmail ? Session.getEffectiveUser().getEmail() : "";
  return effective || "";
}

/**
 * Normaliza un proveedor ingresado buscando coincidencias en la hoja "ListadoProveedores"
 * Retorna el proveedor normalizado en formato "Código — Razón Social"
 * Si no encuentra coincidencia exacta, busca por coincidencia parcial (fuzzy match)
 * Si no encuentra nada, retorna el valor original
 */
function normalizarProveedor_(textoIngresado) {
  if (!textoIngresado || typeof textoIngresado !== "string") {
    return textoIngresado;
  }

  const texto = textoIngresado.trim();
  if (!texto) return textoIngresado;

  try {
    const ss = SpreadsheetApp.getActive();
    const shProveedores = ss.getSheetByName("ListadoProveedores");
    
    if (!shProveedores) {
      Logger.log("⚠️ No existe la hoja 'ListadoProveedores'. Se retorna el texto original.");
      return textoIngresado;
    }

    const datos = shProveedores.getDataRange().getValues();
    if (datos.length < 2) {
      Logger.log("⚠️ La hoja 'ListadoProveedores' está vacía o solo tiene encabezados.");
      return textoIngresado;
    }

    const headers = datos[0];
    const idxCodigo = 0;      // Primera columna: Código
    const idxRazonSocial = 1; // Segunda columna: Razón Social

    const textoLower = texto.toLowerCase();
    
    // Paso 1: Buscar coincidencia exacta (código o razón social)
    for (let i = 1; i < datos.length; i++) {
      const row = datos[i];
      const codigo = (row[idxCodigo] || "").toString().trim().toLowerCase();
      const razonSocial = (row[idxRazonSocial] || "").toString().trim().toLowerCase();
      
      if (codigo === textoLower || razonSocial === textoLower) {
        // Retornar en formato normalizado: "Código — Razón Social"
        const codNormalizado = (row[idxCodigo] || "").toString().trim();
        const razonNormalizada = (row[idxRazonSocial] || "").toString().trim();
        return `${codNormalizado} — ${razonNormalizada}`;
      }
    }

    // Paso 2: Buscar coincidencia parcial (contiene el texto)
    for (let i = 1; i < datos.length; i++) {
      const row = datos[i];
      const codigo = (row[idxCodigo] || "").toString().trim().toLowerCase();
      const razonSocial = (row[idxRazonSocial] || "").toString().trim().toLowerCase();
      
      if (codigo.includes(textoLower) || razonSocial.includes(textoLower)) {
        const codNormalizado = (row[idxCodigo] || "").toString().trim();
        const razonNormalizada = (row[idxRazonSocial] || "").toString().trim();
        return `${codNormalizado} — ${razonNormalizada}`;
      }
    }

    // Si no encuentra coincidencia, retornar el valor original
    return textoIngresado;

  } catch (error) {
    Logger.log("❌ Error al normalizar proveedor: " + error.toString());
    return textoIngresado;
  }
}

/**
 * Convierte un valor de precio a número (por ejemplo "$446.250,00" -> 446250)
 * Retorna Number o null si no puede parsear.
 */
function parsePrecioNumeric_(val) {
  if (val == null) return null;
  if (typeof val === 'number') return val;
  
  let s = String(val).trim();
  if (s === '') return null;
  
  // Primero eliminar símbolos de moneda y espacios
  s = s.replace(/[$\s]/g, '');
  
  // Si contiene tanto '.' como ',', determinar cuál es el separador decimal
  // Regla: el último separador es el decimal
  if (s.indexOf('.') !== -1 && s.indexOf(',') !== -1) {
    const lastDot = s.lastIndexOf('.');
    const lastComma = s.lastIndexOf(',');
    if (lastComma > lastDot) {
      // La coma es el separador decimal, los puntos son de miles
      // Ejemplo: 446.250,00 -> 446250.00
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      // El punto es el separador decimal, las comas son de miles
      // Ejemplo: 1,234.56 -> 1234.56
      s = s.replace(/,/g, '');
    }
  } else if (s.indexOf(',') !== -1) {
    // Solo tiene comas
    const commas = (s.match(/,/g) || []).length;
    if (commas === 1 && s.lastIndexOf(',') > s.length - 4) {
      // Una sola coma cerca del final -> es decimal
      // Ejemplo: 1234,56 -> 1234.56
      s = s.replace(',', '.');
    } else {
      // Múltiples comas -> son de miles
      // Ejemplo: 1,234,567 -> 1234567
      s = s.replace(/,/g, '');
    }
  } else if (s.indexOf('.') !== -1) {
    // Solo tiene puntos
    const dots = (s.match(/\./g) || []).length;
    if (dots > 1) {
      // Múltiples puntos -> son de miles
      // Ejemplo: 1.234.567 -> 1234567
      s = s.replace(/\./g, '');
    } else {
      // Un solo punto: verificar si es de miles o decimal
      // Si el punto está seguido de exactamente 3 dígitos y no hay más dígitos después, es de miles
      // Ejemplo: 5.000 -> miles, 5.99 -> decimal
      const dotPos = s.indexOf('.');
      const afterDot = s.substring(dotPos + 1);
      if (afterDot.length === 3 && /^\d{3}$/.test(afterDot) && dotPos > 0) {
        // Parece ser separador de miles (3 dígitos exactos después del punto)
        s = s.replace('.', '');
      }
      // Si tiene 1 o 2 dígitos después del punto, lo tratamos como decimal
    }
  }
  
  // Eliminar cualquier caracter restante que no sea dígito, punto o signo menos
  s = s.replace(/[^0-9.-]/g, '');
  
  const n = Number(s);
  if (isNaN(n)) return null;
  return n;
}

/**
 * Formatea un número como moneda ARS: separador de miles '.', decimales ',' y prefijo '$ '
 * Ej: 446250 -> "$ 446.250,00"
 */
function formatPrecioARS_(num) {
  if (num == null) return '';
  const n = Number(num);
  if (isNaN(n)) return '';
  const sign = n < 0 ? '-' : '';
  const abs = Math.abs(n);
  const parts = abs.toFixed(2).split('.');
  const intPart = parts[0];
  const decPart = parts[1];
  const intWithSep = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  return sign + '$ ' + intWithSep + ',' + decPart;
}