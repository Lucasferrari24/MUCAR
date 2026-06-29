// ============================================================
//  MUCAR — Apps Script completo
//  Flujo: n8n appends a PEDIDOS → trigger cada 1 min detecta
//         filas nuevas y maneja el flujo de pago en 2 pasos.
//
//  Columnas PEDIDOS:
//   1  NOMBRE Y APELLIDO  5  TELEFONO     9  PRODUCTO
//   2  DNI / PASAPORTE    6  PROVINCIA   10  CANTIDAD
//   3  DIRECCION          7  CIUDAD      11  COND IVA
//   4  CORREO ELECTRONICO 8  COD. POSTAL 12  ESTADO     13  NRO REF
//
//  Estados ESTADO (col 12):
//   (vacío)         → script envía notif de pago → "PENDIENTE PAGO"
//   "PENDIENTE PAGO"→ espera que encargado cambie a "PAGADO"
//   "PAGADO"        → script procesa venta → "PROCESADO"
//   "PROCESADO"     → se ignora
// ============================================================

const CONFIG = {
  HOJA_PEDIDOS:    "PEDIDOS",
  HOJA_PRECIOS:    "PRECIOS",
  HOJA_STOCK:      "STOCK",
  HOJA_VENTAS:     "VENTAS",
  MAIL_ENCARGADOS: ["ferrarig560@gmail.com"],
  PUNTO_VENTA:     "00002",
  HTML2PDF_KEY:    "a23C1tlI2P47wx8AgSQ0jLSkvPcxb1wSeUresLSgMRQUraY6FH2PaFfPQplHSk35",
  ALIAS_PAGO:      "MUCAR.ONG",   // reemplazar por el alias real antes de producción
  WEB_APP_URL:     "https://script.google.com/macros/s/AKfycbyzBdQPW4YqHyDndG6uwE5_OFPmoT5-afavRWp7FwEshUjSZMzRgjxdoFxrXZaM-AnW/exec",
};

// ── CONFIRMACIÓN DE PAGO VÍA LINK ────────────────────────────
// El encargado clickea el link del mail → llega acá → procesa la venta
function doGet(e) {
  try {
    if (!e || !e.parameter || e.parameter.accion !== "confirmar") {
      return ContentService
        .createTextOutput("Acceso no válido.")
        .setMimeType(ContentService.MimeType.TEXT);
    }

    const numFila = parseInt(e.parameter.fila);
    const refEsperada = e.parameter.ref || "";
    if (!numFila || numFila < 2) throw new Error("Fila no válida.");

    const ss   = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
    const numCols = Math.max(hoja.getLastColumn(), 13);
    const fila  = hoja.getRange(numFila, 1, 1, numCols).getValues()[0];
    const estado = String(fila[11] || "").trim();
    const nroRef = String(fila[12] || "").trim();

    if (estado === "PROCESADO") {
      return HtmlService.createHtmlOutput(paginaRespuesta(
        "Este pedido ya fue procesado.", false
      ));
    }
    if (estado !== "PENDIENTE PAGO") {
      return HtmlService.createHtmlOutput(paginaRespuesta(
        "Este pedido no está en estado PENDIENTE PAGO.", false
      ));
    }

    // Marcar y procesar
    hoja.getRange(numFila, 12).setValue("PAGADO");
    SpreadsheetApp.flush();
    procesarVenta(ss, hoja, numFila, fila);

    const nombre = String(fila[0] || "").trim();
    return HtmlService.createHtmlOutput(paginaRespuesta(
      "Pago confirmado. La factura fue enviada a " + nombre + ".", true
    ));

  } catch (err) {
    Logger.log("❌ Error en doGet confirmar: " + err.message);
    return HtmlService.createHtmlOutput(paginaRespuesta(
      "Error: " + err.message, false
    ));
  }
}

function paginaRespuesta(mensaje, ok) {
  const color = ok ? "#2E7D32" : "#C62828";
  return `<!DOCTYPE html><html><head><meta charset="UTF-8">
    <meta name="viewport" content="width=device-width,initial-scale=1">
    <title>MUCAR</title></head>
    <body style="font-family:Arial,sans-serif;text-align:center;padding:60px 20px;background:#f5f5f5;">
      <div style="max-width:400px;margin:0 auto;background:#fff;padding:40px;border-radius:8px;border-top:6px solid ${color};">
        <h2 style="color:${color};margin-top:0;">MUCAR</h2>
        <p style="font-size:18px;">${mensaje}</p>
      </div>
    </body></html>`;
}

// ── TRIGGER TIEMPO (cada 1 minuto) ───────────────────────────
// Solo detecta filas nuevas (vacías) y manda notificación de pago
// La confirmación se hace desde el link del mail, no desde acá
function procesarPedidosPendientes() {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
  const ultima = hoja.getLastRow();
  if (ultima < 2) return;

  const numCols = Math.max(hoja.getLastColumn(), 13);
  const datos   = hoja.getRange(2, 1, ultima - 1, numCols).getValues();

  for (let i = 0; i < datos.length; i++) {
    const fila    = datos[i];
    const numFila = i + 2;

    if (!fila[3] || !fila[8]) continue;  // sin mail o sin producto → saltar

    const estado = String(fila[11] || "").trim();

    // ── Fila nueva: enviar notificación de pago ──────────────
    if (estado === "") {
      try {
        enviarNotificacionPago(ss, hoja, numFila, fila);
      } catch (err) {
        Logger.log("❌ Error notificación pago fila " + numFila + ": " + err.message);
      }
      continue;
    }

    // PENDIENTE PAGO / PROCESADO / cualquier otro → ignorar
  }
}

// ── PASO 1: Notificación de pago al cliente ──────────────────
function enviarNotificacionPago(ss, hoja, numFila, fila) {
  const pedido = extraerPedido(fila);
  const precioUnitario = buscarPrecio(ss, pedido.producto);
  const total = precioUnitario * pedido.cantidad;
  const nroRef = "MUC-" + numFila + "-" + String(Date.now()).slice(-4);

  // Marcar primero para evitar doble procesamiento
  hoja.getRange(numFila, 12).setValue("PENDIENTE PAGO");
  hoja.getRange(numFila, 13).setValue(nroRef);
  SpreadsheetApp.flush();

  const fecha = Utilities.formatDate(new Date(), "America/Argentina/Buenos_Aires", "dd/MM/yyyy");

  // Mail al cliente: instrucciones de pago
  const asuntoCliente = "MUCAR - Pedido recibido - Referencia: " + nroRef;
  const cuerpoCliente = `
    <div style="font-family:Arial,sans-serif;font-size:14px;color:#333;max-width:600px;margin:0 auto;">
      <div style="background:#1B5E9B;padding:20px;text-align:center;">
        <h1 style="color:#fff;margin:0;font-size:22px;">MUCAR</h1>
        <p style="color:#cce4ff;margin:6px 0 0;">Movimiento de Unidad de Ciegos y Amblíopes de Rosario</p>
      </div>
      <div style="padding:24px;background:#fff;border:1px solid #e0e0e0;">
        <p>Hola <strong>${pedido.nombre}</strong>,</p>
        <p style="margin-top:12px;">Recibimos tu pedido. Para confirmarlo, realizá la transferencia al siguiente alias:</p>
        <div style="margin:20px 0;padding:16px;background:#f0f7ff;border:2px solid #1B5E9B;border-radius:6px;text-align:center;">
          <p style="font-size:13px;color:#555;margin-bottom:6px;">Alias de transferencia:</p>
          <p style="font-size:24px;font-weight:bold;color:#1B5E9B;letter-spacing:1px;">${CONFIG.ALIAS_PAGO}</p>
          <p style="font-size:13px;color:#555;margin-top:12px;">En el concepto/descripción de la transferencia incluí:</p>
          <p style="font-size:18px;font-weight:bold;color:#333;margin-top:4px;">${nroRef}</p>
        </div>
        <p style="margin-top:4px;font-size:13px;color:#666;">Este código nos permite identificar tu pedido automáticamente.</p>
        <table style="margin-top:20px;width:100%;border-collapse:collapse;font-size:13px;">
          <tr style="background:#f5f5f5;"><td style="padding:8px 12px;"><strong>Producto</strong></td><td style="padding:8px 12px;">${pedido.producto}</td></tr>
          <tr><td style="padding:8px 12px;"><strong>Cantidad</strong></td><td style="padding:8px 12px;">${pedido.cantidad}</td></tr>
          <tr style="background:#f5f5f5;"><td style="padding:8px 12px;"><strong>Precio unitario</strong></td><td style="padding:8px 12px;">$ ${formatARS(precioUnitario)}</td></tr>
          <tr><td style="padding:8px 12px;"><strong>Total a transferir</strong></td><td style="padding:8px 12px;font-weight:bold;font-size:15px;">$ ${formatARS(total)}</td></tr>
        </table>
        <p style="margin-top:20px;font-size:12px;color:#666;">Una vez confirmado el pago, recibirás tu factura por este correo.</p>
        <p style="margin-top:12px;">Ante cualquier consulta podés escribirnos a
          <a href="mailto:mucar.cd@gmail.com">mucar.cd@gmail.com</a>
          o llamarnos al (0341) 2419942.
        </p>
      </div>
      <div style="background:#f5f5f5;padding:14px;text-align:center;font-size:11px;color:#888;border-top:1px solid #e0e0e0;">
        Buenos Aires 1626, Rosario, Argentina · Lunes a Viernes 10 a 13 hs<br>
        <a href="https://mucar.org.ar/" style="color:#1B5E9B;text-decoration:none;">mucar.org.ar</a>
      </div>
    </div>`;
  GmailApp.sendEmail(pedido.mail, asuntoCliente, "", { htmlBody: cuerpoCliente, name: "MUCAR" });

  // Mail a encargados: nuevo pedido + botón para confirmar pago
  const linkConfirmar = CONFIG.WEB_APP_URL + "?accion=confirmar&fila=" + numFila + "&ref=" + encodeURIComponent(nroRef);
  const asuntoEnc = "MUCAR - Nuevo pedido - " + pedido.nombre + " - $ " + formatARS(total);
  const cuerpoEnc = `
    <div style="font-family:Arial,sans-serif;font-size:14px;color:#333;max-width:600px;margin:0 auto;">
      <div style="background:#1B5E9B;padding:16px;">
        <h2 style="color:#fff;margin:0;">Nuevo pedido pendiente de pago</h2>
      </div>
      <div style="padding:20px;background:#fff;border:1px solid #e0e0e0;">
        <table style="width:100%;border-collapse:collapse;font-size:13px;">
          <tr style="background:#f5f5f5;"><td style="padding:7px 10px;width:160px;"><strong>Nombre</strong></td><td style="padding:7px 10px;">${pedido.nombre}</td></tr>
          <tr><td style="padding:7px 10px;"><strong>Producto</strong></td><td style="padding:7px 10px;">${pedido.producto}</td></tr>
          <tr style="background:#f5f5f5;"><td style="padding:7px 10px;"><strong>Cantidad</strong></td><td style="padding:7px 10px;">${pedido.cantidad}</td></tr>
          <tr><td style="padding:7px 10px;"><strong>Total</strong></td><td style="padding:7px 10px;font-weight:bold;font-size:15px;">$ ${formatARS(total)}</td></tr>
          <tr style="background:#f5f5f5;"><td style="padding:7px 10px;"><strong>Mail cliente</strong></td><td style="padding:7px 10px;">${pedido.mail}</td></tr>
          <tr><td style="padding:7px 10px;"><strong>Teléfono</strong></td><td style="padding:7px 10px;">${pedido.telefono}</td></tr>
        </table>
        <div style="margin:28px 0;text-align:center;">
          <a href="${linkConfirmar}"
             style="background:#2E7D32;color:#fff;padding:16px 36px;font-size:16px;font-weight:bold;text-decoration:none;border-radius:6px;display:inline-block;">
            Confirmar pago recibido
          </a>
        </div>
        <p style="font-size:12px;color:#888;text-align:center;">
          Solo clickeá este botón cuando hayas verificado que la transferencia llegó.<br>
          El sistema manda la factura al cliente automáticamente.
        </p>
      </div>
    </div>`;
  const ccEnc = CONFIG.MAIL_ENCARGADOS.slice(1).join(",");
  GmailApp.sendEmail(CONFIG.MAIL_ENCARGADOS[0], asuntoEnc, "", {
    htmlBody: cuerpoEnc, name: "MUCAR - Sistema de Pedidos",
    cc: ccEnc || undefined
  });

  Logger.log("✅ Notificación de pago enviada: " + pedido.nombre + " | " + nroRef);
}

// ── PASO 2: Procesar venta (pago confirmado) ─────────────────
function procesarVenta(ss, hoja, numFila, fila) {
  const pedido = extraerPedido(fila);
  const nroRef = String(fila[12] || "").trim();
  const precioUnitario = buscarPrecio(ss, pedido.producto);
  const subtotal = precioUnitario * pedido.cantidad;
  const total    = subtotal;
  const fecha    = Utilities.formatDate(new Date(), "America/Argentina/Buenos_Aires", "dd/MM/yyyy");
  const nroFactura = String(Date.now()).slice(-8);

  // Marcar primero para no procesar dos veces
  hoja.getRange(numFila, 12).setValue("PROCESADO");
  SpreadsheetApp.flush();

  descontarStock(ss, pedido.producto, pedido.cantidad);
  copiarAVentas(ss, pedido, precioUnitario, total, nroRef, nroFactura, fecha);

  const htmlFactura = armarHTML(pedido, precioUnitario, subtotal, total, fecha, nroFactura);
  let pdfBlob = null;
  try {
    pdfBlob = htmlAPdf(htmlFactura, "Factura_MUCAR_" + nroFactura);
  } catch (pdfErr) {
    Logger.log("⚠️ PDF falló, se manda mail sin adjunto: " + pdfErr.message);
  }

  // Mail al cliente: factura + confirmación de pago
  const asuntoCliente = "MUCAR - Pago confirmado - Factura N° " + nroFactura;
  const cuerpoCliente = `
    <div style="font-family:Arial,sans-serif;font-size:14px;color:#333;max-width:600px;margin:0 auto;">
      <div style="background:#1B5E9B;padding:20px;text-align:center;">
        <h1 style="color:#fff;margin:0;font-size:22px;">MUCAR</h1>
        <p style="color:#cce4ff;margin:6px 0 0;">Movimiento de Unidad de Ciegos y Amblíopes de Rosario</p>
      </div>
      <div style="padding:24px;background:#fff;border:1px solid #e0e0e0;">
        <p>Hola <strong>${pedido.nombre}</strong>,</p>
        <p style="margin-top:12px;">Tu pago fue confirmado. Adjunto encontras tu factura.</p>
        <table style="margin-top:16px;width:100%;border-collapse:collapse;font-size:13px;">
          <tr style="background:#f5f5f5;"><td style="padding:8px 12px;"><strong>Referencia</strong></td><td style="padding:8px 12px;">${nroRef}</td></tr>
          <tr><td style="padding:8px 12px;"><strong>Producto</strong></td><td style="padding:8px 12px;">${pedido.producto}</td></tr>
          <tr style="background:#f5f5f5;"><td style="padding:8px 12px;"><strong>Cantidad</strong></td><td style="padding:8px 12px;">${pedido.cantidad}</td></tr>
          <tr><td style="padding:8px 12px;"><strong>Total abonado</strong></td><td style="padding:8px 12px;font-weight:bold;">$ ${formatARS(total)}</td></tr>
          <tr style="background:#f5f5f5;"><td style="padding:8px 12px;"><strong>N° Factura</strong></td><td style="padding:8px 12px;">${nroFactura}</td></tr>
          <tr><td style="padding:8px 12px;"><strong>Fecha</strong></td><td style="padding:8px 12px;">${fecha}</td></tr>
        </table>
        <p style="margin-top:20px;">Ante cualquier consulta podés escribirnos a
          <a href="mailto:mucar.cd@gmail.com">mucar.cd@gmail.com</a>
          o llamarnos al (0341) 2419942.
        </p>
      </div>
      <div style="background:#f5f5f5;padding:14px;text-align:center;font-size:11px;color:#888;border-top:1px solid #e0e0e0;">
        Buenos Aires 1626, Rosario, Argentina · Lunes a Viernes 10 a 13 hs<br>
        <a href="https://mucar.org.ar/" style="color:#1B5E9B;text-decoration:none;">mucar.org.ar</a>
      </div>
    </div>`;
  const optsCliente = { htmlBody: cuerpoCliente, name: "MUCAR" };
  if (pdfBlob) optsCliente.attachments = [pdfBlob];
  GmailApp.sendEmail(pedido.mail, asuntoCliente, "", optsCliente);

  // Mail a encargados: pago confirmado + factura
  const asuntoEnc = "MUCAR - Pago confirmado - " + pedido.nombre + " - " + fecha;
  const cuerpoEnc = `
    <div style="font-family:Arial,sans-serif;font-size:14px;color:#333;max-width:600px;margin:0 auto;">
      <div style="background:#2E7D32;padding:16px;">
        <h2 style="color:#fff;margin:0;">Pago confirmado — Venta procesada</h2>
      </div>
      <div style="padding:20px;background:#fff;border:1px solid #e0e0e0;">
        <table style="width:100%;border-collapse:collapse;font-size:13px;">
          <tr style="background:#f5f5f5;"><td style="padding:7px 10px;width:160px;"><strong>Referencia</strong></td><td style="padding:7px 10px;">${nroRef}</td></tr>
          <tr><td style="padding:7px 10px;"><strong>Nombre</strong></td><td style="padding:7px 10px;">${pedido.nombre}</td></tr>
          <tr style="background:#f5f5f5;"><td style="padding:7px 10px;"><strong>Mail</strong></td><td style="padding:7px 10px;">${pedido.mail}</td></tr>
          <tr><td style="padding:7px 10px;"><strong>Producto</strong></td><td style="padding:7px 10px;">${pedido.producto}</td></tr>
          <tr style="background:#f5f5f5;"><td style="padding:7px 10px;"><strong>Cantidad</strong></td><td style="padding:7px 10px;">${pedido.cantidad}</td></tr>
          <tr><td style="padding:7px 10px;"><strong>Total</strong></td><td style="padding:7px 10px;font-weight:bold;">$ ${formatARS(total)}</td></tr>
          <tr style="background:#f5f5f5;"><td style="padding:7px 10px;"><strong>N° Factura</strong></td><td style="padding:7px 10px;">${nroFactura}</td></tr>
        </table>
        <p style="margin-top:16px;font-size:12px;color:#666;">La factura fue enviada al cliente y el stock fue descontado.</p>
      </div>
    </div>`;
  const ccEnc = CONFIG.MAIL_ENCARGADOS.slice(1).join(",");
  const optsEnc = { htmlBody: cuerpoEnc, name: "MUCAR - Sistema de Pedidos", cc: ccEnc || undefined };
  if (pdfBlob) optsEnc.attachments = [pdfBlob];
  GmailApp.sendEmail(CONFIG.MAIL_ENCARGADOS[0], asuntoEnc, "", optsEnc);

  Logger.log("✅ Venta procesada: " + pedido.nombre + " | " + pedido.producto + " x" + pedido.cantidad + " | $" + total + " | Ref: " + nroRef);
}

// ── DESCUENTO DE STOCK ────────────────────────────────────────
function descontarStock(ss, nombreProducto, cantidad) {
  const hojaStock = ss.getSheetByName(CONFIG.HOJA_STOCK);
  if (!hojaStock) {
    Logger.log("⚠️ No se encontró la pestaña STOCK. No se descontó.");
    return;
  }

  const datos   = hojaStock.getDataRange().getValues();
  const buscado = normalizar(nombreProducto);

  for (let i = 1; i < datos.length; i++) {
    if (normalizar(datos[i][0]) === buscado) {
      const stockActual = Number(datos[i][1]) || 0;
      const nuevoStock  = stockActual - cantidad;
      hojaStock.getRange(i + 1, 2).setValue(nuevoStock);
      if (nuevoStock < 0) {
        Logger.log("⚠️ STOCK NEGATIVO para '" + datos[i][0] + "': " + nuevoStock);
      } else {
        Logger.log("📦 Stock actualizado '" + datos[i][0] + "': " + stockActual + " → " + nuevoStock);
      }
      return;
    }
  }
  Logger.log("⚠️ Producto no encontrado en STOCK: " + nombreProducto);
}

// ── COPIAR A VENTAS ───────────────────────────────────────────
// Estructura esperada en la hoja: VENTAS | CANTIDAD | PRECIO
function copiarAVentas(ss, pedido, precioUnitario, total, nroRef, nroFactura, fecha) {
  const hojaVentas = ss.getSheetByName(CONFIG.HOJA_VENTAS);
  if (!hojaVentas) {
    Logger.log("⚠️ No se encontró la hoja VENTAS. Creala con columnas: VENTAS | CANTIDAD | PRECIO");
    return;
  }
  hojaVentas.appendRow([pedido.producto, pedido.cantidad, total]);
  Logger.log("📋 Fila copiada a VENTAS: " + pedido.producto + " x" + pedido.cantidad + " = $" + total);
}

// ── EXTRAER DATOS DE PEDIDO DESDE FILA ───────────────────────
function extraerPedido(fila) {
  return {
    nombre:    String(fila[0]  || "").trim(),
    dni:       String(fila[1]  || "").trim(),
    direccion: String(fila[2]  || "").trim(),
    mail:      String(fila[3]  || "").trim(),
    telefono:  String(fila[4]  || "").trim(),
    provincia: String(fila[5]  || "").trim(),
    ciudad:    String(fila[6]  || "").trim(),
    cp:        String(fila[7]  || "").trim(),
    producto:  String(fila[8]  || "").trim(),
    cantidad:  Number(fila[9]) || 1,
    iva:       String(fila[10] || "Consumidor Final").trim(),
  };
}

// ── BUSCAR PRECIO ─────────────────────────────────────────────
function buscarPrecio(ss, nombreProducto) {
  const hojaPrecios = ss.getSheetByName(CONFIG.HOJA_PRECIOS);
  if (!hojaPrecios) {
    Logger.log("⚠️ No se encontró la pestaña PRECIOS.");
    return 0;
  }

  const datos   = hojaPrecios.getDataRange().getValues();
  const buscado = normalizar(nombreProducto);
  Logger.log("Buscando precio para: '" + buscado + "'");

  for (let i = 1; i < datos.length; i++) {
    if (normalizar(datos[i][0]) === buscado) {
      const precio = parsePrecio(datos[i][1]);
      Logger.log("✅ Precio exacto: $" + precio);
      return precio;
    }
  }

  // Búsqueda parcial como fallback
  for (let i = 1; i < datos.length; i++) {
    const fila = normalizar(datos[i][0]);
    if (fila.includes(buscado) || buscado.includes(fila)) {
      const precio = parsePrecio(datos[i][1]);
      Logger.log("⚠️ Precio parcial '" + datos[i][0] + "': $" + precio);
      return precio;
    }
  }

  Logger.log("❌ Precio no encontrado para: " + nombreProducto);
  return 0;
}

function parsePrecio(valor) {
  const str = String(valor).trim();
  if (str.includes(",")) {
    return parseFloat(str.replace(/\./g, "").replace(",", ".")) || 0;
  }
  return parseFloat(str) || 0;
}

function normalizar(str) {
  return String(str).trim().toLowerCase()
    .normalize("NFD").replace(/[̀-ͯ]/g, "")
    .replace(/\s+/g, " ");
}

// ── CONVERTIR HTML A PDF (html2pdf.app) ──────────────────────
function htmlAPdf(html, nombreArchivo) {
  const resp = UrlFetchApp.fetch("https://api.html2pdf.app/v1/generate", {
    method:             "POST",
    contentType:        "application/json",
    payload:            JSON.stringify({
      html:            html,
      apiKey:          CONFIG.HTML2PDF_KEY,
      landscape:       false,
      printBackground: true,
      format:          "A4",
      margin: { top: "10mm", bottom: "10mm", left: "10mm", right: "10mm" }
    }),
    muteHttpExceptions: true
  });

  Logger.log("html2pdf.app status: " + resp.getResponseCode());
  if (resp.getResponseCode() !== 200) {
    throw new Error("html2pdf.app error " + resp.getResponseCode() + ": " + resp.getContentText());
  }

  const blob = resp.getBlob();
  blob.setName(nombreArchivo + ".pdf");
  return blob;
}

// ── ARMAR HTML DE FACTURA ─────────────────────────────────────
function armarHTML(pedido, precioUnitario, subtotal, total, fecha, nro) {
  return `<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <title>Factura MUCAR</title>
  <style>
    *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
    body { font-family: Arial, Helvetica, sans-serif; font-size: 11px; color: #111; background: #fff; padding: 24px; }
    .factura { width: 740px; margin: 0 auto; border: 1.5px solid #222; }
    .header { display: grid; grid-template-columns: 1fr auto 1fr; border-bottom: 1.5px solid #222; }
    .header-emisor { padding: 10px 12px; border-right: 1.5px solid #222; }
    .header-emisor .razon-social { font-weight: bold; font-size: 11.5px; line-height: 1.4; text-transform: uppercase; }
    .header-emisor .domicilio-emisor { font-size: 10px; margin-top: 3px; color: #333; }
    .header-emisor .condicion-iva-emisor { margin-top: 6px; font-size: 10px; }
    .header-tipo { display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 8px 16px; border-right: 1.5px solid #222; min-width: 80px; }
    .letra-factura { font-size: 48px; font-weight: bold; line-height: 1; border: 2.5px solid #222; width: 60px; height: 60px; display: flex; align-items: center; justify-content: center; }
    .cod-factura { font-size: 9px; margin-top: 4px; text-align: center; }
    .header-comprobante { padding: 10px 12px; }
    .header-comprobante .titulo-factura { font-size: 22px; font-weight: bold; text-align: center; letter-spacing: 1px; margin-bottom: 8px; }
    .header-comprobante table { width: 100%; border-collapse: collapse; }
    .header-comprobante td { font-size: 10px; padding: 1.5px 0; vertical-align: top; }
    .header-comprobante td:first-child { font-weight: bold; white-space: nowrap; padding-right: 6px; }
    .banda-periodos { display: grid; grid-template-columns: 1fr 1fr 1fr; border-bottom: 1.5px solid #222; font-size: 10px; }
    .banda-periodos div { padding: 5px 10px; }
    .banda-periodos div:not(:last-child) { border-right: 1px solid #bbb; }
    .banda-periodos span { font-weight: bold; }
    .receptor { padding: 8px 12px; border-bottom: 1.5px solid #222; display: grid; grid-template-columns: 1fr 1fr; gap: 4px 16px; font-size: 10px; }
    .receptor .fila { display: flex; gap: 4px; }
    .receptor .fila strong { white-space: nowrap; font-size: 10px; }
    .tabla-productos { width: 100%; border-collapse: collapse; border-bottom: 1.5px solid #222; }
    .tabla-productos thead tr { background: #f0f0f0; border-bottom: 1px solid #aaa; }
    .tabla-productos th { padding: 5px 8px; font-size: 10px; font-weight: bold; text-align: left; border-right: 1px solid #ccc; }
    .tabla-productos th:last-child { border-right: none; }
    .tabla-productos th.num { text-align: right; }
    .tabla-productos tbody tr { border-bottom: 1px solid #e0e0e0; }
    .tabla-productos td { padding: 5px 8px; font-size: 10px; vertical-align: top; border-right: 1px solid #e8e8e8; }
    .tabla-productos td:last-child { border-right: none; }
    .tabla-productos td.num { text-align: right; }
    .fila-relleno td { height: 100px; vertical-align: top; }
    .pie { display: grid; grid-template-columns: 1fr auto; border-top: 1.5px solid #222; }
    .pie-izquierda { padding: 10px 12px; border-right: 1.5px solid #222; font-size: 9.5px; color: #444; display: flex; align-items: flex-end; }
    .pie-totales { padding: 8px 14px; min-width: 240px; }
    .pie-totales table { width: 100%; border-collapse: collapse; }
    .pie-totales td { padding: 3px 4px; font-size: 10.5px; vertical-align: middle; }
    .pie-totales td:first-child { font-weight: bold; text-align: left; }
    .pie-totales td:last-child { text-align: right; font-weight: bold; }
    .pie-totales tr.total-final td { font-size: 12px; border-top: 1.5px solid #222; padding-top: 5px; }
    .banda-cae { border-top: 1.5px solid #222; display: grid; grid-template-columns: auto 1fr auto; align-items: center; gap: 12px; padding: 8px 14px; }
    .banda-cae .logo-arca { display: flex; flex-direction: column; align-items: center; gap: 3px; }
    .arca-cuadro { font-size: 20px; font-weight: 900; border: 3px solid #111; padding: 2px 6px; letter-spacing: -1px; }
    .arca-texto { font-size: 7px; text-align: center; line-height: 1.2; }
    .comprobante-autorizado { font-style: italic; font-weight: bold; font-size: 9.5px; }
    .disclaimer { font-size: 8.5px; color: #555; font-style: italic; margin-top: 2px; }
    .cae-datos { font-size: 9.5px; line-height: 1.8; }
    .pagina { font-size: 9px; color: #666; text-align: right; }
    .banda-original { text-align: center; font-size: 13px; font-weight: bold; letter-spacing: 3px; padding: 4px; background: #f7f7f7; border-bottom: 1px solid #ddd; }
  </style>
</head>
<body>

<div class="factura">

  <div class="banda-original">ORIGINAL</div>

  <div class="header">
    <div class="header-emisor">
      <div class="razon-social">MOVIMIENTO UNIDAD DE CIEGOS Y<br>AMBLIOPES DE ROSARIO - M.U.C.A.R.</div>
      <div class="domicilio-emisor">Buenos Aires 1626 - Rosario Sud, Santa Fe</div>
      <br>
      <div class="condicion-iva-emisor"><strong>Condición frente al IVA:</strong> IVA Sujeto Exento</div>
    </div>
    <div class="header-tipo">
      <div class="letra-factura">C</div>
      <div class="cod-factura">COD. 011</div>
    </div>
    <div class="header-comprobante">
      <div class="titulo-factura">FACTURA</div>
      <table>
        <tr><td>Punto de Venta:</td><td>00002 &nbsp;&nbsp; Comp. Nro: <strong>${nro}</strong></td></tr>
        <tr><td>Fecha de Emisión:</td><td><strong>${fecha}</strong></td></tr>
        <tr><td colspan="2">&nbsp;</td></tr>
        <tr><td>CUIT:</td><td>30-67690378-6</td></tr>
        <tr><td>Ingresos Brutos:</td><td>EXENTO</td></tr>
        <tr><td>Fecha de Inicio de Actividades:</td><td>15/09/1984</td></tr>
        <tr><td>Razón Social:</td><td>MOVIMIENTO UNIDAD DE CIEGOS Y AMBLIOPES DE ROSARIO - M.U.C.A.R.</td></tr>
        <tr><td>Domicilio Comercial:</td><td>Buenos Aires 1626 - Rosario Sud, Santa Fe</td></tr>
      </table>
    </div>
  </div>

  <div class="banda-periodos">
    <div><span>Período Facturado Desde:</span> ${fecha}</div>
    <div><span>Hasta:</span> ${fecha}</div>
    <div><span>Fecha de Vto. para el pago:</span> ${fecha}</div>
  </div>

  <div class="receptor">
    <div class="fila"><strong>DNI / CUIT:</strong><span>${pedido.dni}</span></div>
    <div class="fila"><strong>Apellido y Nombre / Razón Social:</strong><span>${pedido.nombre}</span></div>
    <div class="fila"><strong>Condición frente al IVA:</strong><span>${pedido.iva}</span></div>
    <div class="fila"><strong>Domicilio:</strong><span>${pedido.direccion}, ${pedido.ciudad}, ${pedido.provincia} (${pedido.cp})</span></div>
    <div class="fila"><strong>Condición de venta:</strong><span>Contado</span></div>
  </div>

  <table class="tabla-productos">
    <thead>
      <tr>
        <th style="width:40px">Código</th>
        <th>Producto / Servicio</th>
        <th class="num" style="width:60px">Cantidad</th>
        <th style="width:60px">U. Medida</th>
        <th class="num" style="width:80px">Precio Unit.</th>
        <th class="num" style="width:50px">% Bonif</th>
        <th class="num" style="width:70px">Imp. Bonif.</th>
        <th class="num" style="width:80px">Subtotal</th>
      </tr>
    </thead>
    <tbody>
      <tr>
        <td></td>
        <td>${pedido.producto}</td>
        <td class="num">${pedido.cantidad.toFixed(2)}</td>
        <td>unidades</td>
        <td class="num">${formatARS(precioUnitario)}</td>
        <td class="num">0,00</td>
        <td class="num">0,00</td>
        <td class="num">${formatARS(subtotal)}</td>
      </tr>
      <tr class="fila-relleno"><td colspan="8"></td></tr>
    </tbody>
  </table>

  <div class="pie">
    <div class="pie-izquierda"></div>
    <div class="pie-totales">
      <table>
        <tr><td>Subtotal: $</td><td>${formatARS(subtotal)}</td></tr>
        <tr><td>Importe Otros Tributos: $</td><td>0,00</td></tr>
        <tr class="total-final"><td>Importe Total: $</td><td>${formatARS(total)}</td></tr>
      </table>
    </div>
  </div>

  <div class="banda-cae">
    <div style="width:50px;height:50px;border:1px solid #ccc;display:flex;align-items:center;justify-content:center;font-size:8px;color:#aaa;">QR</div>
    <div class="logo-arca">
      <div class="arca-cuadro">ARCA</div>
      <div class="arca-texto">AGENCIA DE RECAUDACIÓN<br>Y CONTROL ADUANERO</div>
      <div class="comprobante-autorizado" style="margin-top:4px">Comprobante Autorizado</div>
      <div class="disclaimer">Esta Agencia no se responsabiliza por los datos ingresados en el detalle de la operación</div>
    </div>
    <div>
      <div class="pagina" style="margin-bottom:8px">Pág. 1/1</div>
      <div class="cae-datos">
        <strong>CAE N°:</strong> PENDIENTE ARCA<br>
        <strong>Fecha de Vto. de CAE:</strong> PENDIENTE ARCA
      </div>
    </div>
  </div>

</div>
</body>
</html>`;
}

// ── UTILIDAD: formato número argentino ────────────────────────
function formatARS(num) {
  return num.toLocaleString("es-AR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

// ── DIAGNÓSTICO: probar solo la generación del PDF ────────────
function probarPDF() {
  const html = "<html><body><h1>Test MUCAR</h1><p>Si ves esto el PDF funciona.</p></body></html>";
  try {
    const blob = htmlAPdf(html, "test_mucar");
    const file = DriveApp.createFile(blob);
    Logger.log("✅ PDF generado OK: " + file.getUrl());
  } catch (err) {
    Logger.log("❌ Error PDF: " + err.message);
  }
}

// ── PRUEBA MANUAL PASO 1: notificación de pago ───────────────
// Simula una fila nueva en PEDIDOS (estado vacío)
function probarNotificacionPago() {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
  // Usar la última fila real como test (no modifica nada en PEDIDOS si se usa fila simulada)
  const filaSimulada = [
    "Lucas Prueba", "30123456", "Corrientes 123", "luddgoy93@gmail.com",
    "3411234567", "Santa Fe", "Rosario", "2000",
    "Baraja francesa (póker) adaptada", 2, "Consumidor Final",
    "", ""  // ESTADO y NRO REF vacíos = fila nueva
  ];
  // Llamar directamente con numFila ficticia (99) para no tocar el sheet
  const ss2 = SpreadsheetApp.getActiveSpreadsheet();
  const pedido = extraerPedido(filaSimulada);
  const precioUnitario = buscarPrecio(ss2, pedido.producto);
  const total = precioUnitario * pedido.cantidad;
  const nroRef = "MUC-TEST-9999";
  Logger.log("Simulando notificación de pago para: " + pedido.nombre + " | Total: $" + total + " | Ref: " + nroRef);
  // Para evitar escribir en el sheet, solo logueamos aquí. Descomentá las líneas de email para probar el envío.
  // enviarNotificacionPago(ss2, hoja, 99, filaSimulada);  // esto SÍ escribe en la fila 99
  Logger.log("✅ Prueba de datos OK. Descomentá la línea de arriba para probar el envío real.");
}

// ── PRUEBA MANUAL PASO 2: procesar venta (simula PAGADO) ─────
function probarProcesarVenta() {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
  const filaSimulada = [
    "Lucas Prueba", "30123456", "Corrientes 123", "luddgoy93@gmail.com",
    "3411234567", "Santa Fe", "Rosario", "2000",
    "Baraja francesa (póker) adaptada", 2, "Consumidor Final",
    "PAGADO", "MUC-TEST-9999"
  ];
  try {
    procesarVenta(ss, hoja, 99, filaSimulada);
    Logger.log("✅ Prueba procesarVenta completada.");
  } catch (err) {
    Logger.log("❌ Error: " + err.message + "\n" + err.stack);
  }
}
