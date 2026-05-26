/**
 * Configuración general y constantes del sistema
 */

// Nombres de las hojas
const HOJA_PARA_AUTORIZAR = "Para_Autorizar";
const HOJA_AUTORIZADAS    = "Autorizadas";
const HOJA_PROVEEDORES    = "ListadoProveedores";

// ID de la plantilla de Orden de Compra en Google Docs
const PLANTILLA_OC_ID = "1dQI3XAPaiB2aoEIgjZfPKklFhQGGqcO_i-hutrQJSpw";

// ScriptProperty key para el contador correlativo de OC
const PROP_ULTIMO_NUM_OC = 'ultimoNumOC';

const HEADERS_BASE = [
  "Marca temporal",
  "Dirección de correo electrónico del solicitante",
  "Apellido y Nombre",
  "Sector",
  "Categorías",
  "Descripción del material o servicio solicitado",
  "Código del material o servicio solicitado",
  "Cantidad",
  "Proveedores",
  "Observaciones",
  "Precio",
  "Adjuntar presupuesto"
];

// Nombres de columnas adicionales
const COL_ID             = "ID";                          // en Autorizadas
const COL_AUTORIZADO      = "Autorizado";                 // en Para_Autorizar
const COL_FECHA_AUT       = "Fecha de Autorización";      // en Autorizadas
const COL_AUTORIZADO_POR  = "Autorizado por (email)";     // en Autorizadas

// Nuevas hojas y columnas para el flujo de dos niveles
const HOJA_PENDIENTE_GERENCIA  = "Pendiente_Gerencia";
const HOJA_JERARQUIA           = "Jerarquia";

const COL_ID_SOLICITUD         = "ID_Solicitud";
const COL_APROBADO_SUPERVISOR  = "Aprobado por Supervisor";
const COL_FECHA_SUPERVISOR     = "Fecha aprobación supervisor";

// Encabezados extendidos
const HEADERS_PARA_AUTORIZAR = [...HEADERS_BASE, COL_ID_SOLICITUD];

const HEADERS_PENDIENTE_GERENCIA = [
  COL_ID_SOLICITUD, ...HEADERS_BASE,
  COL_APROBADO_SUPERVISOR, COL_FECHA_SUPERVISOR
];

const HEADERS_JERARQUIA = [
  "Email Empleado", "Nombre Empleado",
  "Email Supervisor", "Nombre Supervisor",
  "Email Gerente", "Nombre Gerente"
];

const HEADERS_PROVEEDORES = [
  "ID_Proveedor", "Razón Social", "Nombre Comercial", "Dirección",
  "Localidad", "Provincia", "País", "Email", "Teléfono", "Contacto",
  "Horario", "Condición de pago", "Rubro", "Moneda",
  "C.U.I.T.", "Condición de IVA", "CBU/Alias", "Estado", "Fecha de Alta"
];

const CATEGORIAS = [
  "Insumos médicos", "Medicamentos", "Equipamiento",
  "Mantenimiento", "Servicios", "Administrativo",
  "Informática", "Otros"
];

// Hojas auxiliares
const HOJA_EMPLEADOS = "Empleados";
const HOJA_CATALOGO  = "Catalogo";
const HOJA_USUARIOS  = "Usuarios";

const HEADERS_EMPLEADOS = ["Nombre", "Email", "Sector"];
const HEADERS_CATALOGO  = ["Código", "Descripción", "Categoría"];
const HEADERS_USUARIOS  = ["Email", "Nombre", "Password_Hash", "Rol", "Activo"];

const ROLES_DISPONIBLES = ["requirente", "solicitante", "gerencia", "admin"];

// Requerimientos
const HOJA_REQUERIMIENTOS = "Requerimientos";
const HEADERS_REQUERIMIENTOS = [
  "ID_REQ", "Fecha", "Email", "Nombre", "Sector",
  "Producto", "Descripción de necesidad", "Cantidad", "Unidad",
  "Urgencia", "Justificación", "Estado", "Observaciones"
];

const URGENCIAS       = ["Alta", "Media", "Baja"];
const UNIDADES        = ["Unidades", "Kg", "Litros", "Metros", "Cajas", "Pares", "Juegos", "Otro"];
const ESTADOS_REQ     = ["Enviado", "En revisión", "Aprobado", "Rechazado", "Convertido a solicitud"];

const HOJA_SOLICITUDES    = "Solicitudes";
const HEADERS_SOLICITUDES = [
  "ID_SOL", "ID_REQ", "Fecha",
  "Email_Solicitante", "Nombre_Solicitante",
  "Email_Requirente", "Nombre_Requirente", "Sector",
  "Producto", "Descripción", "Cantidad", "Unidad", "Urgencia",
  "Categoría", "Proveedor", "Precio_Estimado", "Obs_Solicitante",
  "Estado", "Obs_Gerencia", "Fecha_Resolucion"
];
const ESTADOS_SOL = ["Pendiente gerencia", "Aprobada", "Rechazada"];