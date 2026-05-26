# Sistema de Gestión de Compras — Equimédica
## Documentación de proyecto para continuidad entre sesiones

---

## Stack técnico

- **Backend:** Google Apps Script (GAS) — runtime V8
- **Frontend:** HTML/CSS/JS embebido en `app.html`, servido con `HtmlService`
- **Base de datos:** Google Sheets (mismo spreadsheet donde vive el script)
- **Deploy:** `clasp push --force` desde `/Users/launv/Documents/Equimedica_proyectos/solicitud_compra/`
- **URL de acceso (siempre la última versión):** URL tipo `.../dev` en Google Apps Script

### Configuración de deploy (`appsscript.json`)
```json
{
  "executeAs": "USER_DEPLOYING",
  "access": "ANYONE"
}
```

---

## Estructura de archivos

| Archivo | Descripción |
|---------|-------------|
| `app.html` | Toda la UI: login, desktop app (sidebar + páginas), mobile app (requirente) |
| `config.js` | Constantes globales: nombres de hojas, headers, roles, urgencias, unidades |
| `auth.js` | Login, logout, validarSesion, crearUsuario, importarUsuariosDesdeListado |
| `requerimientos.js` | enviarRequerimiento, getMisRequerimientos, getRequerimientosPendientesSolicitante, actualizarEstadoReq |
| `solicitudes.js` | crearSolicitudDesdeReq, getSolicitudesPendientesGerencia, resolverSolicitud, getSolicitudesAprobadas, getMisSolicitudes |
| `docs.js` | verificarProveedor, crearProveedor, generarOCdesdeSolicitud + funciones legacy de OC antigua |
| `sheets.js` | prepararEstructura (crea hojas si no existen) |
| `webapp.js` | doGet — entry point del web app |
| `ui.js` | Menú de Google Sheets (funciones admin desde la planilla) |
| `emails.js` | Helpers de email si los hay |
| `utils.js` | Helpers generales |
| `form.html` | Formulario legacy (no se usa en el flujo nuevo) |

---

## Hojas del Spreadsheet

### `Usuarios`
| Email | Nombre | Password_Hash | Rol | Activo |
|-------|--------|---------------|-----|--------|
Roles disponibles: `requirente`, `solicitante`, `gerencia`, `admin`
- Password hasheado con SHA-256 via `Utilities.computeDigest()`
- Sesiones en `CacheService.getScriptCache()` con TTL 6 horas

### `Empleados`
| Nombre | Email | Sector |

### `Jerarquia`
| Email Empleado | Nombre Empleado | Email Supervisor | Nombre Supervisor | Email Gerente | Nombre Gerente |
- Vincula requirente → su supervisor (solicitante)
- Si el solicitante no tiene filas en Jerarquia, no verá requerimientos de nadie

### `Requerimientos`
| ID_REQ | Fecha | Email | Nombre | Sector | Producto | Descripción de necesidad | Cantidad | Unidad | Urgencia | Justificación | Estado | Observaciones |
- Estados posibles: `Enviado`, `En revisión`, `Aprobado`, `Rechazado`, `Convertido a solicitud`
- ID formato: `REQ-YYYYMMDD-NNNN`

### `Solicitudes`
| ID_SOL | ID_REQ | Fecha | Email_Solicitante | Nombre_Solicitante | Email_Requirente | Nombre_Requirente | Sector | Producto | Descripción | Cantidad | Unidad | Urgencia | Categoría | Proveedor | Precio_Estimado | Obs_Solicitante | Estado | Obs_Gerencia | Fecha_Resolucion |
- Se agrega `OC_URL` dinámicamente cuando se genera la primera OC
- Estados: `Pendiente gerencia`, `Aprobada`, `Rechazada`
- ID formato: `SOL-YYYYMMDD-NNNN`

### `ListadoProveedores`
| ID_Proveedor | Razón Social | Nombre Comercial | Dirección | Localidad | Provincia | País | Email | Teléfono | Contacto | Horario | Condición de pago | Rubro | Moneda | C.U.I.T. | Condición de IVA | CBU/Alias | Estado | Fecha de Alta |
- **Búsqueda por:** columna `ID_Proveedor` (código) o `Nombre Comercial` (nombre)
- El campo `Nombre Comercial` debe coincidir exactamente con lo escrito en la solicitud

### `Catalogo`
| Código | Descripción | Categoría |
- Se usa en el autocompletado del formulario de requerimiento (requirente mobile)

### `Para_Autorizar` / `Autorizadas`
- Hojas del flujo legacy (anterior al nuevo sistema). No se usan en el flujo nuevo.

---

## Flujo completo

```
REQUIRENTE (mobile)
  └─ Envía requerimiento → hoja Requerimientos (estado: Enviado)
       └─ Email automático al supervisor (Jerarquia)

SOLICITANTE (desktop)
  └─ Ve requerimientos pendientes de su equipo (estado Enviado / En revisión)
  └─ Abre modal → crea Solicitud formal → hoja Solicitudes (estado: Pendiente gerencia)
       └─ Email automático a todos los usuarios con rol gerencia (activos)
       └─ Requerimiento pasa a estado: Convertido a solicitud

GERENCIA (desktop)
  └─ Ve solicitudes en estado Pendiente gerencia
  └─ Abre modal → Aprueba o Rechaza + observaciones
       └─ Email automático al solicitante con la resolución

ADMIN / GERENCIA / SOLICITANTE (desktop)
  └─ Ve solicitudes Aprobadas
  └─ Clic en Generar OC:
       1. Verifica si el proveedor existe en ListadoProveedores
       2a. Si existe → genera OC directamente con datos del maestro
       2b. Si NO existe → modal para completar datos (con opción de guardar en maestro)
       3. Copia la plantilla Google Doc (PLANTILLA_OC_ID)
       4. Reemplaza placeholders y comparte con ANYONE_WITH_LINK VIEW
       5. Guarda URL en columna OC_URL de Solicitudes
```

---

## Roles y vistas

| Rol | Interfaz | Páginas disponibles |
|-----|----------|---------------------|
| `requirente` | Mobile (bottom nav) | Home, Nuevo requerimiento, Mis pedidos |
| `solicitante` | Desktop (sidebar) | Requerimientos pendientes, Mis solicitudes |
| `gerencia` | Desktop (sidebar) | Solicitudes para autorizar, Generar OC |
| `admin` | Desktop (sidebar) | Todo lo anterior + gestión de usuarios |

---

## Google Doc — Plantilla OC

**ID:** `1dQI3XAPaiB2aoEIgjZfPKklFhQGGqcO_i-hutrQJSpw` (en `config.js → PLANTILLA_OC_ID`)

Placeholders que reemplaza el sistema (formato `<NombreCampo>`):

| Placeholder | Valor |
|-------------|-------|
| `<Fecha de Autorización>` | Fecha de resolución de la solicitud |
| `<Razón Social>` | Del maestro o del override manual |
| `<Dirección>`, `<Localidad>`, `<Provincia>` | Del maestro |
| `<C.U.I.T.>`, `<Condición de IVA>` | Del maestro |
| `<Descripción1>` | Producto + descripción de la solicitud |
| `<Cantidad1>` | Cantidad + unidad |
| `<pcioU1>` | Precio estimado formateado ARS |
| `<subtotal1>` | precio × cantidad |
| `<Descripción2>` ... `<Descripción10>` | Vacíos (soporta hasta 10 items) |
| `<subtotalSuma>`, `<descuento>`, `<subtotal>`, `<IVA>`, `<Total>` | Calculados (IVA 21%) |

---

## Autenticación

- **Tipo:** Email + contraseña propia (NO Google OAuth)
- **El email puede ser cualquier dirección** (no requiere @gmail.com)
- Las notificaciones por email SÍ se envían a esas direcciones, así que deben ser válidas
- Password: hasheado SHA-256, nunca se guarda en texto plano
- Token de sesión: UUID en `CacheService`, dura 6 horas

### Carga masiva de usuarios
1. Crear hoja `Alta_Masiva` con columnas: `Nombre | Email | Contraseña | Rol | Activo`
2. Cargar los datos
3. Desde el menú de Google Sheets → ejecutar `importarUsuariosDesdeListado()`
4. Las contraseñas se borran automáticamente de la hoja por seguridad

---

## Deploy

```bash
cd /Users/launv/Documents/Equimedica_proyectos/solicitud_compra/
clasp push --force
```

Siempre usar `--force`. Usar la URL `/dev` para probar sin necesidad de republicar.

---

## Limitaciones conocidas

### Banner "Esta app fue creada por..."
Google Apps Script muestra obligatoriamente un aviso antes de cargar la app indicando quién la creó. **No se puede eliminar** sin pasar por un proceso de verificación de Google Cloud (orientado a apps públicas). Para uso interno de empresa es una limitación del entorno.

### OC con un solo ítem por solicitud
El flujo nuevo genera OC con un único producto por solicitud (el de la solicitud aprobada). El flujo legacy (`generarOrdenCompraConItems`) soporta hasta 10 ítems pero no está conectado al nuevo flujo de solicitudes.

### Cache de sesión
Las sesiones duran 6 horas. Si el script se vuelve a deployar mientras hay sesiones activas, las sesiones en cache se pierden y los usuarios deben volver a loguearse.

---

## Pendientes / próximos pasos

- [ ] **Mis solicitudes** — vista para que el solicitante vea el estado de las solicitudes que creó
- [ ] **Mis requerimientos** — mostrar estado actualizado (ej: "Convertido a solicitud")
- [ ] **Poblar Jerarquía** — cargar quién supervisa a quién para que el solicitante vea los requerimientos correctos
- [ ] **Catálogo** — cargar productos/insumos para autocompletado en el formulario mobile
- [ ] **OC multi-ítem** — conectar el flujo nuevo con soporte de múltiples productos
- [ ] **Panel de admin** — gestión de usuarios desde la web app (hoy se hace desde la planilla)
- [ ] **Numeración correlativa de OC** — reemplazar el ID basado en ID_SOL por un número de OC propio

---

## Estructura de carpeta local

```
/Users/launv/Documents/Equimedica_proyectos/solicitud_compra/
├── app.html
├── appsscript.json
├── auth.js
├── config.js
├── docs.js
├── emails.js
├── form.html
├── requerimientos.js
├── sheets.js
├── solicitudes.js
├── ui.js
├── utils.js
├── webapp.js
└── PROYECTO.md   ← este archivo
```
