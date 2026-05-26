# ERP Equimédica — Guía de desarrollo

Sistema de gestión interna construido sobre **Google Apps Script + Google Sheets**.  
El módulo de Compras es el primero; esta base está diseñada para sumar módulos de otros sectores.

---

## Stack

| Capa | Tecnología |
|------|-----------|
| Backend | Google Apps Script (runtime V8) |
| Frontend | HTML/CSS/JS vanilla en `app.html`, servido con `HtmlService` |
| Base de datos | Google Sheets (mismo spreadsheet del script) |
| Documentos | Google Docs (plantillas copiadas en Drive) |
| Deploy | `clasp push --force` desde la carpeta local |

No hay servidor, no hay base de datos externa, no hay framework de frontend.  
Todo vive en el ecosistema Google. Es gratis para la empresa y no requiere infraestructura.

---

## Estructura de archivos

```
├── app.html          ← Toda la UI: login, desktop (sidebar), mobile (bottom nav)
├── config.js         ← Constantes globales: nombres de hojas, headers, IDs
├── auth.js           ← Login, logout, validarSesion, gestión de usuarios
├── requerimientos.js ← Módulo Compras: requerimientos de empleados
├── solicitudes.js    ← Módulo Compras: solicitudes formales de compra
├── docs.js           ← Módulo Compras: generación de OC en Google Docs
├── sheets.js         ← Inicialización de hojas del spreadsheet
├── webapp.js         ← doGet() — entry point del web app
├── utils.js          ← Helpers generales (fechas, formatos, etc.)
├── ui.js             ← Menú de Google Sheets para funciones de admin
└── appsscript.json   ← Configuración del proyecto GAS
```

**Convención para módulos nuevos:** cada módulo suma su propio `.js` (ej: `rrhh.js`, `stock.js`).  
Los archivos del núcleo (`auth.js`, `config.js`, `utils.js`, `sheets.js`, `webapp.js`) son compartidos.

---

## Cómo hacer el setup local

### Requisitos
- Node.js instalado
- `clasp` instalado globalmente: `npm install -g @google/clasp`
- Acceso al Google Account que tiene el script

### Pasos
```bash
# 1. Clonar el repo
git clone <url-del-repo>
cd solicitud_compra

# 2. Autenticarse con clasp
clasp login

# 3. Crear el archivo .clasp.json (NO está en el repo por seguridad)
# Pedirlo a quien ya tenga acceso al proyecto GAS.
# Formato:
# { "scriptId": "<ID_DEL_PROYECTO_GAS>", "rootDir": "." }

# 4. Verificar que conecta
clasp status

# 5. Deploy
clasp push --force
```

### URL de prueba
Siempre usar la URL de tipo `/dev` del deployment — sirve la versión local sin necesidad de republicar.  
La URL de producción requiere republicar manualmente en el editor de GAS.

---

## Cómo agregar un módulo nuevo

### 1. Backend — nuevo archivo `.js`

```javascript
// rrhh.js

function getLiquidaciones(token) {
  const sesion = validarSesion(token);
  if (!sesion || !['rrhh', 'admin'].includes(sesion.rol))
    return { ok: false, mensaje: 'Sin permisos.' };
  // ...
}
```

### 2. Hojas del spreadsheet — `sheets.js`

Agregar la inicialización de las hojas nuevas en `prepararEstructura()`.  
Agregar los headers y nombre de hoja como constantes en `config.js`.

### 3. Roles — `config.js` y `app.html`

En `config.js`, agregar el rol nuevo a `ROLES_VALIDOS` si aplica.  
En `app.html`, agregar el módulo en `ROLE_CONFIG`:

```javascript
rrhh: {
  label: 'RRHH', color: '#2D6A4F',
  modules: [
    {
      id: 'liquidaciones', icon: '💰', label: 'Liquidaciones',
      items: [
        { id: 'ver-liquidaciones', icon: '📋', label: 'Ver liquidaciones', desc: '...' }
      ]
    }
  ]
}
```

### 4. Páginas HTML — `app.html`

Agregar el `<div id="page-ver-liquidaciones" class="page">` en la sección de páginas,  
y la función JS `cargarVerLiquidaciones()` que llama al backend con `google.script.run`.

### 5. Routing — `navigateTo()` en `app.html`

```javascript
if (pageId === 'ver-liquidaciones') cargarVerLiquidaciones();
```

---

## Arquitectura de autenticación

- Login con email + contraseña propia (no OAuth de Google)
- Contraseña hasheada con SHA-256, nunca en texto plano
- Token de sesión: UUID en `CacheService.getScriptCache()`, TTL 6 horas
- **Todas las funciones del backend reciben `token` como primer parámetro y llaman `validarSesion(token)` antes de cualquier operación**

### Roles actuales

| Rol | Interfaz | Descripción |
|-----|----------|-------------|
| `requirente` | Mobile | Empleado que genera necesidades de compra |
| `solicitante` | Desktop | Quien convierte requerimientos en solicitudes formales |
| `gerencia` | Desktop | Aprueba o rechaza solicitudes |
| `admin` | Desktop | Acceso total + gestión de usuarios |

Para módulos nuevos: agregar roles nuevos en `config.js → ROLES_VALIDOS` y darles vista en `ROLE_CONFIG`.

---

## Convenciones de código

### Nombres de funciones
- `camelCase` para todo
- Funciones privadas (solo uso interno del archivo) terminan en `_`: `generarIdSol_()`, `notificarGerencia_()`
- Funciones públicas (llamadas desde el frontend con `google.script.run`) sin underscore

### Manejo de errores en el backend
Todas las funciones públicas retornan `{ ok: true, ... }` o `{ ok: false, mensaje: '...' }`.  
Nunca tirar excepciones al frontend — siempre capturar con `try/catch` y retornar `ok: false`.

### Llamadas al backend desde el frontend
```javascript
google.script.run
  .withSuccessHandler(function(res) {
    if (!res.ok) { /* mostrar error */ return; }
    // usar res.datos
  })
  .withFailureHandler(function(e) {
    // error de red o timeout de GAS
  })
  .miFuncionBackend(SESSION.token, otrosParametros);
```

### Hojas del spreadsheet
- Cada hoja tiene sus headers definidos como constante en `config.js`
- La función de preparación de hoja crea headers y fila congelada si la hoja no existe
- Nunca hardcodear índices de columna — siempre usar `headers.indexOf('NombreColumna')`

---

## Estrategia de ramas

```
main              ← rama principal, siempre deployable
modulo-compras    ← snapshot estable del módulo de compras (no tocar)
feature/modulo-X  ← desarrollo de módulo nuevo
```

**Flujo recomendado:**
1. Crear rama `feature/modulo-rrhh` desde `main`
2. Desarrollar y probar con `clasp push --force` (URL `/dev`)
3. PR a `main` cuando esté listo
4. Nunca trabajar directo en `main` para módulos nuevos

**Conflictos comunes al mergear:**  
`app.html` es el archivo más conflictivo porque todos los módulos agregan páginas y JS ahí.  
Estrategia: acordar con el equipo qué sección del archivo toca cada uno (páginas HTML al principio, JS al final).

---

## Limitaciones conocidas del stack

| Limitación | Detalle |
|-----------|---------|
| Tiempo de ejecución | GAS corta a los 6 minutos. Operaciones masivas deben fragmentarse. |
| Concurrencia | Sheets no tiene transacciones. Evitar escrituras simultáneas al mismo rango. |
| Sesiones | Si se hace `clasp push` mientras hay usuarios logueados, las sesiones en caché se pierden. |
| Banner de Google | La app muestra un aviso "creada por..." antes de cargar. No se puede eliminar sin verificación de Google Cloud. |
| OC multi-ítem | Hoy cada solicitud genera una OC con un solo producto. Pendiente de implementar. |
| Usuarios | La gestión de usuarios hoy se hace desde la planilla. El panel web de admin está pendiente. |

---

## Módulos planificados / backlog

- [ ] **RRHH** — liquidaciones, legajos, ausencias
- [ ] **Stock** — inventario, movimientos, alertas de reposición
- [ ] **Facturación** — seguimiento de facturas y pagos a proveedores
- [ ] **Panel de admin web** — gestión de usuarios sin ir a la planilla
- [ ] **OC multi-ítem** — una orden con múltiples productos
- [ ] **Dashboard ejecutivo** — KPIs consolidados por módulo

---

## Contacto y accesos

- **Spreadsheet / GAS:** pedir `.clasp.json` a quien tenga el scriptId
- **Plantilla OC (Google Docs):** ID en `config.js → PLANTILLA_OC_ID`
- **Repo:** este mismo repositorio
