/**
 * Funciones para manejar la interfaz de usuario (menús y modales)
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Compras")
    .addItem("Aprobar solicitudes (Supervisor)",  "procesarAutorizaciones")
    .addItem("Aprobar solicitudes (Gerencia)",     "aprobarGerencia")
    .addSeparator()
    .addItem("Generar Orden de Compra",            "generarOrdenCompra")
    .addSeparator()
    .addItem("Gestionar Proveedores",              "mostrarABMProveedores")
    .addSeparator()
    .addItem("Importar usuarios desde listado",    "importarUsuariosDesdeListado")
    .addItem("Crear admin inicial",                "crearAdminInicial")
    .addToUi();

  prepararEstructura();
}

// ─────────────────────────────────────────────
// Modal nivel 1: Supervisor
// ─────────────────────────────────────────────

function mostrarModalAutorizaciones_(seleccion) {
  const payload = JSON.stringify(seleccion || []);
  const html = HtmlService.createHtmlOutput(`
    <div style="font-family:Arial,sans-serif;padding:16px;max-width:760px;">
      <h2 style="margin:0 0 12px;font-size:18px;">Aprobar solicitudes — Supervisor</h2>
      <p style="margin:0 0 12px;color:#555;">Seleccione los items que desea aprobar y enviar a gerencia:</p>

      <div style="max-height:320px;overflow:auto;border:1px solid #e0e0e0;border-radius:6px;">
        <table style="width:100%;border-collapse:collapse;font-size:13px;">
          <thead>
            <tr style="background:#f8f9fa;">
              <th style="padding:8px;border-bottom:1px solid #eee;width:36px;"></th>
              <th style="text-align:left;padding:8px;border-bottom:1px solid #eee;">ID Solicitud</th>
              <th style="text-align:left;padding:8px;border-bottom:1px solid #eee;">Descripción</th>
              <th style="text-align:right;padding:8px;border-bottom:1px solid #eee;width:90px;">Cantidad</th>
              <th style="text-align:right;padding:8px;border-bottom:1px solid #eee;width:120px;">Precio</th>
            </tr>
          </thead>
          <tbody id="tbody-listado"></tbody>
        </table>
      </div>

      <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:16px;">
        <button onclick="cancelar()" style="padding:8px 14px;background:#eee;border:1px solid #ddd;border-radius:6px;cursor:pointer;">Cancelar</button>
        <button id="btnConfirmar" onclick="confirmar()" style="padding:8px 14px;background:#1a73e8;color:#fff;border:0;border-radius:6px;cursor:pointer;">Aprobar seleccionados</button>
      </div>
    </div>

    <script>
      const data = ${payload};

      function formatPrecio(raw) {
        if (raw == null || raw === '') return '';
        if (typeof raw === 'number') {
          try { return new Intl.NumberFormat('es-AR',{style:'currency',currency:'ARS',minimumFractionDigits:2}).format(raw); }
          catch(e) { return '$ ' + raw.toFixed(2); }
        }
        return String(raw);
      }

      (function renderListado() {
        const tbody = document.getElementById('tbody-listado');
        if (!Array.isArray(data) || data.length === 0) {
          tbody.innerHTML = '<tr><td colspan="5" style="padding:12px;color:#888;text-align:center;">Sin items.</td></tr>';
          return;
        }
        tbody.innerHTML = data.map((item, index) =>
          '<tr>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;">' +
            '<input type="checkbox" class="item-checkbox" data-index="' + index + '">' +
          '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;font-size:11px;color:#888;">' + (item.idSolicitud || '') + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;">' + (item.descripcion || '') + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;text-align:right;">' + (item.cantidad || '') + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;text-align:right;">' + formatPrecio(item.precio) + '</td>' +
          '</tr>'
        ).join('');
      })();

      function confirmar() {
        const checked = document.querySelectorAll('.item-checkbox:checked');
        if (checked.length === 0) { alert('Seleccione al menos un item.'); return; }
        const seleccionados = Array.from(checked).map(cb => data[parseInt(cb.getAttribute('data-index'))]);
        document.getElementById('btnConfirmar').disabled = true;
        document.getElementById('btnConfirmar').textContent = 'Procesando…';
        google.script.run
          .withSuccessHandler(() => google.script.host.close())
          .withFailureHandler(err => { alert('Error: ' + err.message); document.getElementById('btnConfirmar').disabled = false; document.getElementById('btnConfirmar').textContent = 'Aprobar seleccionados'; })
          .procesarAutorizacionesConfirmado(JSON.stringify(seleccionados));
      }

      function cancelar() { google.script.host.close(); }
    </script>
  `);

  html.setWidth(760).setHeight(500);
  SpreadsheetApp.getUi().showModalDialog(html, "Aprobación — Supervisor");
}

// ─────────────────────────────────────────────
// Modal nivel 2: Gerencia
// ─────────────────────────────────────────────

function mostrarModalGerencia_(seleccion) {
  const payload = JSON.stringify(seleccion || []);
  const html = HtmlService.createHtmlOutput(`
    <div style="font-family:Arial,sans-serif;padding:16px;max-width:760px;">
      <h2 style="margin:0 0 12px;font-size:18px;">Aprobar solicitudes — Gerencia</h2>
      <p style="margin:0 0 12px;color:#555;">Estos items fueron aprobados por el supervisor. Seleccione los que aprueba para generar OC:</p>

      <div style="max-height:320px;overflow:auto;border:1px solid #e0e0e0;border-radius:6px;">
        <table style="width:100%;border-collapse:collapse;font-size:13px;">
          <thead>
            <tr style="background:#f8f9fa;">
              <th style="padding:8px;border-bottom:1px solid #eee;width:36px;"></th>
              <th style="text-align:left;padding:8px;border-bottom:1px solid #eee;">ID Solicitud</th>
              <th style="text-align:left;padding:8px;border-bottom:1px solid #eee;">Descripción</th>
              <th style="text-align:left;padding:8px;border-bottom:1px solid #eee;">Proveedor</th>
              <th style="text-align:right;padding:8px;border-bottom:1px solid #eee;width:90px;">Cantidad</th>
              <th style="text-align:right;padding:8px;border-bottom:1px solid #eee;width:120px;">Precio</th>
            </tr>
          </thead>
          <tbody id="tbody-ger"></tbody>
        </table>
      </div>

      <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:16px;">
        <button onclick="cancelar()" style="padding:8px 14px;background:#eee;border:1px solid #ddd;border-radius:6px;cursor:pointer;">Cancelar</button>
        <button id="btnAprobar" onclick="aprobar()" style="padding:8px 14px;background:#1e8e3e;color:#fff;border:0;border-radius:6px;cursor:pointer;">Aprobar y autorizar</button>
      </div>
    </div>

    <script>
      const data = ${payload};

      function formatPrecio(raw) {
        if (raw == null || raw === '') return '';
        if (typeof raw === 'number') {
          try { return new Intl.NumberFormat('es-AR',{style:'currency',currency:'ARS',minimumFractionDigits:2}).format(raw); }
          catch(e) { return '$ ' + raw.toFixed(2); }
        }
        return String(raw);
      }

      (function renderListado() {
        const tbody = document.getElementById('tbody-ger');
        if (!Array.isArray(data) || data.length === 0) {
          tbody.innerHTML = '<tr><td colspan="6" style="padding:12px;color:#888;text-align:center;">Sin items.</td></tr>';
          return;
        }
        tbody.innerHTML = data.map((item, index) =>
          '<tr>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;">' +
            '<input type="checkbox" class="item-checkbox" data-index="' + index + '">' +
          '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;font-size:11px;color:#888;">' + (item.idSolicitud || '') + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;">' + (item.descripcion || '') + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;font-size:12px;">' + (item.proveedor || '') + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;text-align:right;">' + (item.cantidad || '') + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #f5f5f5;text-align:right;">' + formatPrecio(item.precio) + '</td>' +
          '</tr>'
        ).join('');
      })();

      function aprobar() {
        const checked = document.querySelectorAll('.item-checkbox:checked');
        if (checked.length === 0) { alert('Seleccione al menos un item.'); return; }
        const seleccionados = Array.from(checked).map(cb => data[parseInt(cb.getAttribute('data-index'))]);
        document.getElementById('btnAprobar').disabled = true;
        document.getElementById('btnAprobar').textContent = 'Procesando…';
        google.script.run
          .withSuccessHandler(() => google.script.host.close())
          .withFailureHandler(err => { alert('Error: ' + err.message); document.getElementById('btnAprobar').disabled = false; document.getElementById('btnAprobar').textContent = 'Aprobar y autorizar'; })
          .aprobarGerenciaConfirmado(JSON.stringify(seleccionados));
      }

      function cancelar() { google.script.host.close(); }
    </script>
  `);

  html.setWidth(800).setHeight(520);
  SpreadsheetApp.getUi().showModalDialog(html, "Aprobación — Gerencia");
}

// ─────────────────────────────────────────────
// Modal Generar OC (sin cambios funcionales)
// ─────────────────────────────────────────────

function mostrarDialogoSeleccionItems_(datos) {
  const headers     = datos[0];
  const idxId       = 0;
  const idxDesc     = headers.indexOf("Descripción del material o servicio solicitado");
  const idxCant     = headers.indexOf("Cantidad");
  const idxProveedor= headers.indexOf("Proveedores");

  const items = datos.slice(1).map(row => ({
    id:          row[idxId],
    descripcion: row[idxDesc],
    cantidad:    row[idxCant],
    proveedor:   row[idxProveedor] || ''
  }));

  const html = HtmlService.createHtmlOutput(`
    <div style="font-family:Arial,sans-serif;padding:16px;max-width:640px;">
      <h2 style="margin:0 0 12px;font-size:18px;">Seleccionar Items para Orden de Compra</h2>
      <p style="margin:0 0 12px;">Seleccione los items (máx. 10, mismo proveedor):</p>

      <div id="mensaje-error" style="margin-bottom:12px;padding:10px;border-radius:4px;background:#fce8e6;color:#c5221f;display:none;"></div>

      <div style="max-height:300px;overflow:auto;border:1px solid #e0e0e0;border-radius:6px;">
        <table style="width:100%;border-collapse:collapse;font-size:13px;">
          <thead>
            <tr>
              <th style="padding:8px;border-bottom:1px solid #eee;width:40px;"></th>
              <th style="text-align:left;padding:8px;border-bottom:1px solid #eee;width:60px;">ID</th>
              <th style="text-align:left;padding:8px;border-bottom:1px solid #eee;">Descripción</th>
              <th style="text-align:left;padding:8px;border-bottom:1px solid #eee;width:180px;">Proveedor</th>
              <th style="text-align:right;padding:8px;border-bottom:1px solid #eee;width:100px;">Cantidad</th>
            </tr>
          </thead>
          <tbody id="tbody-items">
            ${items.map(item => `
              <tr>
                <td style="padding:8px;border-bottom:1px solid #f5f5f5;">
                  <input type="checkbox" value="${item.id}" data-proveedor="${item.proveedor}" class="item-checkbox" style="margin:0;">
                </td>
                <td style="padding:8px;border-bottom:1px solid #f5f5f5;">${item.id}</td>
                <td style="padding:8px;border-bottom:1px solid #f5f5f5;">${item.descripcion || ''}</td>
                <td style="padding:8px;border-bottom:1px solid #f5f5f5;">${item.proveedor}</td>
                <td style="padding:8px;border-bottom:1px solid #f5f5f5;text-align:right;">${item.cantidad || ''}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>

      <div id="resultado" style="margin-top:12px;padding:10px;border-radius:4px;display:none;"></div>

      <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:16px;">
        <button onclick="cancelar()" style="padding:8px 12px;background:#eee;border:1px solid #ddd;border-radius:6px;cursor:pointer;">Cancelar</button>
        <button id="btnGenerar" onclick="generar()" style="padding:8px 12px;background:#1a73e8;color:#fff;border:0;border-radius:6px;cursor:pointer;">Generar Orden</button>
      </div>
    </div>

    <script>
      function mostrarError(msg) { const d=document.getElementById('mensaje-error'); d.textContent=msg; d.style.display='block'; }
      function ocultarError()    { document.getElementById('mensaje-error').style.display='none'; }

      function validarSeleccion() {
        const cbs = document.querySelectorAll('.item-checkbox:checked');
        if (cbs.length === 0) return { valido:false, mensaje:'Seleccione al menos un item.' };
        if (cbs.length > 10)  return { valido:false, mensaje:'No puede seleccionar más de 10 items.' };
        const proveedores = new Set(Array.from(cbs).map(cb => cb.getAttribute('data-proveedor')));
        if (proveedores.size > 1) return { valido:false, mensaje:'Solo puede seleccionar items del mismo proveedor.' };
        return { valido:true };
      }

      document.addEventListener('DOMContentLoaded', function() {
        document.querySelectorAll('.item-checkbox').forEach(cb => cb.addEventListener('change', function() {
          const v = validarSeleccion();
          if (!v.valido) { mostrarError(v.mensaje); document.getElementById('btnGenerar').disabled = true; }
          else           { ocultarError();           document.getElementById('btnGenerar').disabled = false; }
        }));
      });

      function mostrarResultado(result) {
        const div = document.getElementById('resultado');
        const btn = document.getElementById('btnGenerar');
        div.style.display = 'block';
        if (result.success) {
          div.style.cssText = 'display:block;background:#e6f4ea;color:#1e4620;padding:10px;border-radius:4px;margin-top:12px;';
          div.innerHTML = result.message + '<br><br><a href="' + result.url + '" target="_blank">Abrir documento</a>';
          btn.disabled = true; btn.textContent = 'Generada';
        } else {
          div.style.cssText = 'display:block;background:#fce8e6;color:#c5221f;padding:10px;border-radius:4px;margin-top:12px;';
          div.innerHTML = result.message;
          btn.disabled = false; btn.textContent = 'Generar Orden';
        }
      }

      function generar() {
        const v = validarSeleccion();
        if (!v.valido) { mostrarError(v.mensaje); return; }
        const items = Array.from(document.querySelectorAll('.item-checkbox:checked')).map(cb => cb.value);
        const btn = document.getElementById('btnGenerar');
        btn.disabled = true; btn.textContent = 'Generando…'; ocultarError();
        google.script.run
          .withSuccessHandler(mostrarResultado)
          .withFailureHandler(err => mostrarResultado({ success:false, message:'Error: ' + err.message }))
          .generarOrdenCompraConItems(JSON.stringify(items));
      }

      function cancelar() { google.script.host.close(); }
    </script>
  `);

  html.setWidth(720).setHeight(470);
  SpreadsheetApp.getUi().showModalDialog(html, "Generar Orden de Compra");
}

// ─────────────────────────────────────────────
// ABM Proveedores
// ─────────────────────────────────────────────

function mostrarABMProveedores() {
  const html = HtmlService.createHtmlOutput(`
    <div style="font-family:Arial,sans-serif;padding:16px;max-width:640px;">
      <h2 style="margin:0 0 16px;font-size:18px;">Alta de Proveedor</h2>

      <div id="msgOk"  style="display:none;padding:10px;border-radius:4px;background:#e6f4ea;color:#1e4620;margin-bottom:12px;"></div>
      <div id="msgErr" style="display:none;padding:10px;border-radius:4px;background:#fce8e6;color:#c5221f;margin-bottom:12px;"></div>

      <div style="display:grid;grid-template-columns:1fr 1fr;gap:12px;">
        <div>
          <label style="display:block;font-size:12px;font-weight:700;margin-bottom:4px;">Código *</label>
          <input id="f-codigo" type="text" style="width:100%;padding:7px 9px;border:1px solid #dadce0;border-radius:5px;font-size:13px;">
        </div>
        <div>
          <label style="display:block;font-size:12px;font-weight:700;margin-bottom:4px;">Nombre comercial</label>
          <input id="f-nombre" type="text" style="width:100%;padding:7px 9px;border:1px solid #dadce0;border-radius:5px;font-size:13px;">
        </div>
        <div>
          <label style="display:block;font-size:12px;font-weight:700;margin-bottom:4px;">Razón Social *</label>
          <input id="f-razon" type="text" style="width:100%;padding:7px 9px;border:1px solid #dadce0;border-radius:5px;font-size:13px;">
        </div>
        <div>
          <label style="display:block;font-size:12px;font-weight:700;margin-bottom:4px;">C.U.I.T.</label>
          <input id="f-cuit" type="text" placeholder="XX-XXXXXXXX-X" style="width:100%;padding:7px 9px;border:1px solid #dadce0;border-radius:5px;font-size:13px;">
        </div>
        <div>
          <label style="display:block;font-size:12px;font-weight:700;margin-bottom:4px;">Dirección</label>
          <input id="f-dir" type="text" style="width:100%;padding:7px 9px;border:1px solid #dadce0;border-radius:5px;font-size:13px;">
        </div>
        <div>
          <label style="display:block;font-size:12px;font-weight:700;margin-bottom:4px;">Localidad</label>
          <input id="f-loc" type="text" style="width:100%;padding:7px 9px;border:1px solid #dadce0;border-radius:5px;font-size:13px;">
        </div>
        <div>
          <label style="display:block;font-size:12px;font-weight:700;margin-bottom:4px;">Provincia</label>
          <input id="f-prov" type="text" style="width:100%;padding:7px 9px;border:1px solid #dadce0;border-radius:5px;font-size:13px;">
        </div>
        <div>
          <label style="display:block;font-size:12px;font-weight:700;margin-bottom:4px;">Condición de IVA</label>
          <select id="f-iva" style="width:100%;padding:7px 9px;border:1px solid #dadce0;border-radius:5px;font-size:13px;">
            <option value="">— Seleccionar —</option>
            <option>Responsable Inscripto</option>
            <option>Monotributista</option>
            <option>Exento</option>
            <option>No Responsable</option>
            <option>Consumidor Final</option>
          </select>
        </div>
      </div>

      <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:20px;">
        <button onclick="google.script.host.close()" style="padding:8px 14px;background:#eee;border:1px solid #ddd;border-radius:6px;cursor:pointer;">Cerrar</button>
        <button id="btnGuardar" onclick="guardar()" style="padding:8px 14px;background:#1a73e8;color:#fff;border:0;border-radius:6px;cursor:pointer;">Guardar proveedor</button>
      </div>
    </div>

    <script>
      function guardar() {
        const codigo = document.getElementById('f-codigo').value.trim();
        const razon  = document.getElementById('f-razon').value.trim();
        if (!codigo) { mostrarMsg('err', 'El código es obligatorio.'); return; }
        if (!razon)  { mostrarMsg('err', 'La razón social es obligatoria.'); return; }

        const payload = {
          codigo,
          nombre:       document.getElementById('f-nombre').value.trim(),
          razonSocial:  razon,
          direccion:    document.getElementById('f-dir').value.trim(),
          localidad:    document.getElementById('f-loc').value.trim(),
          provincia:    document.getElementById('f-prov').value.trim(),
          cuit:         document.getElementById('f-cuit').value.trim(),
          condicionIVA: document.getElementById('f-iva').value
        };

        document.getElementById('btnGuardar').disabled = true;
        document.getElementById('btnGuardar').textContent = 'Guardando…';

        google.script.run
          .withSuccessHandler(function(res) {
            document.getElementById('btnGuardar').disabled = false;
            document.getElementById('btnGuardar').textContent = 'Guardar proveedor';
            if (res.success) {
              mostrarMsg('ok', '¡Proveedor guardado correctamente!');
              limpiar();
            } else {
              mostrarMsg('err', 'Error: ' + res.message);
            }
          })
          .withFailureHandler(function(err) {
            document.getElementById('btnGuardar').disabled = false;
            document.getElementById('btnGuardar').textContent = 'Guardar proveedor';
            mostrarMsg('err', 'Error inesperado: ' + err.message);
          })
          .agregarProveedor(JSON.stringify(payload));
      }

      function limpiar() {
        ['f-codigo','f-nombre','f-razon','f-cuit','f-dir','f-loc','f-prov'].forEach(id => {
          document.getElementById(id).value = '';
        });
        document.getElementById('f-iva').selectedIndex = 0;
      }

      function mostrarMsg(tipo, msg) {
        document.getElementById('msgOk').style.display  = 'none';
        document.getElementById('msgErr').style.display = 'none';
        const el = document.getElementById(tipo === 'ok' ? 'msgOk' : 'msgErr');
        el.textContent = msg;
        el.style.display = 'block';
      }
    </script>
  `);

  html.setWidth(660).setHeight(480);
  SpreadsheetApp.getUi().showModalDialog(html, "Gestionar Proveedores");
}
