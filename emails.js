/**
 * Notificaciones por email en cada etapa del flujo de aprobación
 */

function buscarJerarquia_(emailEmpleado) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(HOJA_JERARQUIA);
  if (!sh) return null;

  const datos = sh.getDataRange().getValues();
  if (datos.length < 2) return null;

  const headers = datos[0];
  const idxEmail    = headers.indexOf("Email Empleado");
  const idxEmailSup = headers.indexOf("Email Supervisor");
  const idxNomSup   = headers.indexOf("Nombre Supervisor");
  const idxEmailGer = headers.indexOf("Email Gerente");
  const idxNomGer   = headers.indexOf("Nombre Gerente");

  const emailLower = emailEmpleado.toString().toLowerCase().trim();

  for (let i = 1; i < datos.length; i++) {
    const row = datos[i];
    if ((row[idxEmail] || '').toString().toLowerCase().trim() === emailLower) {
      return {
        emailSupervisor:  (row[idxEmailSup] || '').toString().trim(),
        nombreSupervisor: (row[idxNomSup]   || '').toString().trim(),
        emailGerente:     (row[idxEmailGer] || '').toString().trim(),
        nombreGerente:    (row[idxNomGer]   || '').toString().trim()
      };
    }
  }
  return null;
}

function enviarEmailNuevaSolicitud_(emailSupervisor, nombreSolicitante, idSolicitud, items, proveedor) {
  if (!emailSupervisor) return;

  const itemsHtml = items.map((it, i) => `
    <tr>
      <td style="padding:4px 8px;border:1px solid #e0e0e0;">${i + 1}</td>
      <td style="padding:4px 8px;border:1px solid #e0e0e0;">${it.descripcion || ''}</td>
      <td style="padding:4px 8px;border:1px solid #e0e0e0;">${it.codigo || ''}</td>
      <td style="padding:4px 8px;border:1px solid #e0e0e0;text-align:right;">${it.cantidad || ''}</td>
      <td style="padding:4px 8px;border:1px solid #e0e0e0;text-align:right;">${it.precio ? formatPrecioARS_(parsePrecioNumeric_(String(it.precio)) || 0) : ''}</td>
    </tr>`).join('');

  const asunto = `[Solicitud de Compra] Nueva solicitud ${idSolicitud} — ${nombreSolicitante}`;
  const cuerpo = `
    <div style="font-family:Arial,sans-serif;max-width:640px;">
      <h2 style="color:#1a73e8;margin-bottom:8px;">Nueva Solicitud de Compra</h2>
      <p><strong>Solicitante:</strong> ${nombreSolicitante}</p>
      <p><strong>ID Solicitud:</strong> ${idSolicitud}</p>
      <p><strong>Proveedor:</strong> ${proveedor || '—'}</p>
      <table style="border-collapse:collapse;width:100%;margin-top:12px;font-size:13px;">
        <thead>
          <tr style="background:#f1f3f4;">
            <th style="padding:6px 8px;border:1px solid #e0e0e0;text-align:left;">#</th>
            <th style="padding:6px 8px;border:1px solid #e0e0e0;text-align:left;">Descripción</th>
            <th style="padding:6px 8px;border:1px solid #e0e0e0;text-align:left;">Código</th>
            <th style="padding:6px 8px;border:1px solid #e0e0e0;text-align:right;">Cantidad</th>
            <th style="padding:6px 8px;border:1px solid #e0e0e0;text-align:right;">Precio unit.</th>
          </tr>
        </thead>
        <tbody>${itemsHtml}</tbody>
      </table>
      <p style="margin-top:16px;color:#555;">Ingrese al sistema de compras para autorizar o rechazar esta solicitud.</p>
    </div>`;

  try {
    MailApp.sendEmail({ to: emailSupervisor, subject: asunto, htmlBody: cuerpo });
  } catch (e) {
    Logger.log('Error al enviar email a supervisor: ' + e.toString());
  }
}

function enviarEmailPendienteGerencia_(emailGerente, idSolicitud, cantItems, proveedor) {
  if (!emailGerente) return;

  const asunto = `[Solicitud de Compra] Aprobación gerencial requerida — ${idSolicitud}`;
  const cuerpo = `
    <div style="font-family:Arial,sans-serif;max-width:640px;">
      <h2 style="color:#1a73e8;margin-bottom:8px;">Solicitud Pendiente de Aprobación Gerencial</h2>
      <p>La solicitud <strong>${idSolicitud}</strong> fue aprobada por el supervisor y requiere su aprobación final.</p>
      <p><strong>Proveedor:</strong> ${proveedor || '—'}</p>
      <p><strong>Items aprobados:</strong> ${cantItems}</p>
      <p style="margin-top:16px;color:#555;">Ingrese al sistema de compras para dar la aprobación final.</p>
    </div>`;

  try {
    MailApp.sendEmail({ to: emailGerente, subject: asunto, htmlBody: cuerpo });
  } catch (e) {
    Logger.log('Error al enviar email a gerente: ' + e.toString());
  }
}
