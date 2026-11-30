function doGet() {
  const logoPng = 'https://raw.githubusercontent.com/piscinaexpert-creator/logotipo-pX/62e1d0e60ee289540d100cbffb7d318bc0a0ffbb/image_915b7128.png';
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Piscina Expert')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setFaviconUrl(logoPng)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .addMetaTag('mobile-web-app-capable', 'yes')
    .addMetaTag('apple-mobile-web-app-capable', 'yes');
}



function obtenerDatosInicialesApp() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cli = ss.getSheetByName('CLIENTES');
  const his = ss.getSheetByName('HISTORIAL');
  const cfg = ss.getSheetByName('CONFIGURACIÓN');

  const ultimaFilaCli = Math.max(cli.getLastRow(), 2);
  const clientes = [];
  for (let r = 2; r <= ultimaFilaCli; r++) {
    const id = cli.getRange(r, 1).getDisplayValue();
    const nombre = cli.getRange(r, 2).getDisplayValue();
    const telefono = cli.getRange(r, 3).getDisplayValue();
    const estado = cli.getRange(r, 14).getDisplayValue();
    const idNombre = cli.getRange(r, 15).getDisplayValue() || (id + ' - ' + nombre);
    if (id && nombre && estado.toUpperCase() === 'ACTIVO') {
      clientes.push({ id: id, nombre: nombre, telefono: telefono, label: idNombre });
    }
  }

  const pendientes = [];
  let totalPorCobrar = 0;
  let totalVencido = 0;

  for (let r = 4; r <= 500; r++) {
    const numFac = his.getRange(r, 1).getDisplayValue();
    if (!numFac) break;
    if (numFac.indexOf('aparecerán') >= 0) continue;

    const cliente = his.getRange(r, 3).getDisplayValue();
    const vencimiento = his.getRange(r, 7).getDisplayValue();
    const total = Number(his.getRange(r, 8).getValue()) || 0;
    const pagado = Number(his.getRange(r, 9).getValue()) || 0;
    const saldo = Number(his.getRange(r, 10).getValue()) || 0;
    const estado = his.getRange(r, 11).getDisplayValue();

    if (saldo > 0 && estado !== 'PAGADA') {
      pendientes.push({
        numFactura: numFac,
        cliente: cliente,
        vencimiento: vencimiento,
        total: total,
        pagado: pagado,
        saldo: saldo,
        estado: estado
      });
      totalPorCobrar += saldo;
      if (estado === 'VENCIDA') totalVencido += saldo;
    }
  }



  return {
    clientes: clientes,
    pendientes: pendientes,
    resumen: {
      totalPorCobrar: totalPorCobrar,
      totalVencido: totalVencido,
      cantidadPendientes: pendientes.length
    },
    empresa: {
      nombre: 'PISCINA EXPERT',
      telefono: cfg.getRange('C7').getDisplayValue(),
      correo: cfg.getRange('C8').getDisplayValue(),
      direccion: cfg.getRange('C9').getDisplayValue(),
      ciudad: cfg.getRange('C10').getDisplayValue(),
      notasDefecto: cfg.getRange('C15').getDisplayValue() || 'Favor enviar comprobante de pago por WhatsApp.'
    }
  };


}

function prepararVistaPreviaApp(idNombreCliente, fechaMesAnterior, reposiciones, notas) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fac = ss.getSheetByName('FACTURA');
  const cfg = ss.getSheetByName('CONFIGURACIÓN');

  fac.getRange('F8').setValue(idNombreCliente);

  if (fechaMesAnterior) {
    const partes = fechaMesAnterior.split('-');
    const anio = Number(partes.shift());
    const mes = Number(partes.shift()) - 1;
    const dia = Number(partes.shift());
    fac.getRange('J11').setValue(new Date(anio, mes, dia));
  } else {
    fac.getRange('J11').clearContent();
  }

  const montoRep = Number(reposiciones) || 0;
  fac.getRange('F20').setValue(montoRep);

  if (notas && notas.trim() !== '') {
    fac.getRange('B24').setValue(notas.trim());
  } else {
    fac.getRange('B24').setValue(cfg.getRange('C15').getDisplayValue() || 'Favor enviar comprobante de pago por WhatsApp.');
  }

  fac.getRange('J15').setValue(0);
  SpreadsheetApp.flush();

  return {
    numFactura: fac.getRange('F3').getDisplayValue(),
    fechaGenerada: fac.getRange('F4').getDisplayValue(),
    fechaVencimiento: fac.getRange('F5').getDisplayValue(),
    clienteNombre: fac.getRange('E9').getDisplayValue(),
    clienteDireccion: fac.getRange('E10').getDisplayValue(),
    clienteTelefono: fac.getRange('E11').getDisplayValue(),
    clientePiscina: fac.getRange('E12').getDisplayValue(),
    descripcion: fac.getRange('B15').getDisplayValue(),
    periodo: fac.getRange('C15').getDisplayValue(),
    cantidad: fac.getRange('D15').getDisplayValue(),
    precioUnitario: fac.getRange('E15').getDisplayValue(),
    subtotal: fac.getRange('F19').getDisplayValue(),
    reposiciones: fac.getRange('F20').getDisplayValue(),
    reposicionesNum: montoRep,
    total: fac.getRange('F21').getDisplayValue(),
    totalNum: Number(fac.getRange('F21').getValue()) || 0,
    notas: fac.getRange('B24').getDisplayValue()
  };
}
function emitirYGenerarArchivosApp() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fac = ss.getSheetByName('FACTURA');
  const his = ss.getSheetByName('HISTORIAL');
  const cfg = ss.getSheetByName('CONFIGURACIÓN');

  SpreadsheetApp.flush();

  const idNombreCliente = fac.getRange('F8').getDisplayValue();
  const numFactura = fac.getRange('F3').getDisplayValue();
  const clienteNombre = fac.getRange('E9').getDisplayValue();

  if (!idNombreCliente || !numFactura) {
    throw new Error('Seleccione un cliente válido antes de emitir.');
  }

  let yaGuardada = false;
  for (let r = 4; r <= 500; r++) {
    const val = his.getRange(r, 1).getDisplayValue();
    if (!val) break;
    if (val === numFactura) {
      yaGuardada = true;
      break;
    }
  }

  if (!yaGuardada) {
    const idCliente = idNombreCliente.indexOf(' - ') > -1 
      ? idNombreCliente.split(' - ').shift().trim() 
      : fac.getRange('J4').getDisplayValue();

    const fechaEmision = fac.getRange('F4').getValue() || new Date();
    const periodo = fac.getRange('C15').getDisplayValue();
    const fechaVenc = fac.getRange('F5').getValue();
    const total = Number(fac.getRange('F21').getValue()) || 0;
    const hoyCero = new Date().setHours(0, 0, 0, 0);
    const estado = (fechaVenc && new Date(fechaVenc) < hoyCero) ? 'VENCIDA' : 'PENDIENTE';

    let filaDestino = 4;
    for (let r = 4; r <= 1000; r++) {
      const valA = his.getRange(r, 1).getDisplayValue();
      if (valA === '' || valA.indexOf('aparecerán aquí') >= 0) {
        filaDestino = r;
        break;
      }
    }

    his.getRange(filaDestino, 1).setValue(numFactura);
    his.getRange(filaDestino, 2).setValue(idCliente);
    his.getRange(filaDestino, 3).setValue(idNombreCliente);
    his.getRange(filaDestino, 4).setValue(fechaEmision);
    his.getRange(filaDestino, 5).setValue(fechaEmision);
    his.getRange(filaDestino, 6).setValue(periodo);
    his.getRange(filaDestino, 7).setValue(fechaVenc);
    his.getRange(filaDestino, 8).setValue(total);
    his.getRange(filaDestino, 9).setValue(0);
    his.getRange(filaDestino, 10).setValue(total);
    his.getRange(filaDestino, 11).setValue(estado);

    his.getRange(filaDestino, 4).setNumberFormat('dd/mm/yyyy');
    his.getRange(filaDestino, 5).setNumberFormat('dd/mm/yyyy');
    his.getRange(filaDestino, 7).setNumberFormat('dd/mm/yyyy');
    his.getRange(filaDestino, 8).setNumberFormat('#,##0.00');
    his.getRange(filaDestino, 9).setNumberFormat('#,##0.00');
    his.getRange(filaDestino, 10).setNumberFormat('#,##0.00');

    const proximo = Number(cfg.getRange('C22').getValue()) || 1;
    cfg.getRange('C22').setValue(proximo + 1);
    cfg.getRange('C21').setValue(new Date().getFullYear());
  }

  const nombreLimpio = clienteNombre.replace(/[^a-zA-Z0-9áéíóúÁÉÍÓÚñÑ ]/g, '').trim().substring(0, 30);
  const nombreArchivo = 'Factura_' + numFactura + '_' + nombreLimpio + '.pdf';

  const anioMes = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
  const carpetasRaiz = DriveApp.getFoldersByName('Facturas Piscina Expert');
  const carpetaRaiz = carpetasRaiz.hasNext() ? carpetasRaiz.next() : DriveApp.createFolder('Facturas Piscina Expert');
  const carpetasMes = carpetaRaiz.getFoldersByName(anioMes);
  const carpetaMes = carpetasMes.hasNext() ? carpetasMes.next() : carpetaRaiz.createFolder(anioMes);

  const dominio = 'https://' + 'docs.' + 'google.' + 'com';
  const ruta = '/spreadsheets' + '/d/' + ss.getId() + '/export';
  const url = dominio + ruta + '?format=pdf&gid=' + fac.getSheetId() + '&range=B2:F28&portrait=true&size=A4&fitw=true&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false&top_margin=0.4&bottom_margin=0.4&left_margin=0.5&right_margin=0.5';


  const respuesta = UrlFetchApp.fetch(url, {
    headers: { 'Authorization': 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });


  if (respuesta.getResponseCode() !== 200) {
    throw new Error('Error al generar PDF: ' + respuesta.getResponseCode());
  }

  const blob = respuesta.getBlob().setName(nombreArchivo);
  const archivoDrive = carpetaMes.createFile(blob);
  const pdfBase64 = Utilities.base64Encode(blob.getBytes());

  return {
    numFactura: numFactura,
    nombreArchivoPDF: nombreArchivo,
    nombreArchivoPNG: 'Factura_' + numFactura + '_' + nombreLimpio + '.png',
    pdfBase64: pdfBase64,
    driveUrl: archivoDrive.getUrl()
  };
}
function registrarPagoApp(numFactura, importe, metodo, referencia, observaciones) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const his = ss.getSheetByName('HISTORIAL');
  const monto = parseFloat(importe);

  if (!numFactura || isNaN(monto) || monto <= 0) {
    throw new Error('Datos de pago inválidos.');
  }

  let filaFactura = -1;
  let nombreCliente = '';
  let totalFactura = 0;
  let totalPagadoActual = 0;

  for (let r = 4; r <= 500; r++) {
    const valFac = his.getRange(r, 1).getDisplayValue().trim();
    if (!valFac) break;
    if (valFac === String(numFactura).trim()) {
      filaFactura = r;
      nombreCliente = his.getRange(r, 3).getDisplayValue();
      totalFactura = Number(his.getRange(r, 8).getValue()) || 0;
      totalPagadoActual = Number(his.getRange(r, 9).getValue()) || 0;
      break;
    }
  }

  if (filaFactura === -1) {
    throw new Error('Factura ' + numFactura + ' no encontrada en el historial.');
  }

  const fechaPago = new Date();

  let filaPago = 21;
  for (let r = 21; r <= 1000; r++) {
    const valMov = his.getRange(r, 1).getDisplayValue();
    if (valMov === '' || valMov.indexOf('aparecerán') >= 0) {
      filaPago = r;
      break;
    }
  }

  const idMov = 'MOV-' + Utilities.formatDate(fechaPago, Session.getScriptTimeZone(), 'yyyyMMdd') + '-' + (filaPago - 20);

  his.getRange(filaPago, 1).setValue(idMov);
  his.getRange(filaPago, 2).setValue(numFactura);
  his.getRange(filaPago, 3).setValue(nombreCliente);
  his.getRange(filaPago, 4).setValue(fechaPago);
  his.getRange(filaPago, 5).setValue(monto);
  his.getRange(filaPago, 6).setValue(metodo || 'Transferencia');
  his.getRange(filaPago, 7).setValue(referencia || '');
  his.getRange(filaPago, 8).setValue(observaciones || '');
  his.getRange(filaPago, 4).setNumberFormat('dd/mm/yyyy');
  his.getRange(filaPago, 5).setNumberFormat('#,##0.00');

  const nuevoPagado = totalPagadoActual + monto;
  const nuevoSaldo = Math.max(0, totalFactura - nuevoPagado);
  let nuevoEstado = 'PENDIENTE';
  if (nuevoSaldo <= 0) {
    nuevoEstado = 'PAGADA';
  } else if (nuevoPagado > 0) {
    nuevoEstado = 'PARCIALMENTE PAGADA';
  }

  const fechaVenc = his.getRange(filaFactura, 7).getValue();
  const hoyCero = new Date().setHours(0, 0, 0, 0);
  if (nuevoSaldo > 0 && fechaVenc && new Date(fechaVenc) < hoyCero) {
    nuevoEstado = 'VENCIDA';
  }

  his.getRange(filaFactura, 9).setValue(nuevoPagado);
  his.getRange(filaFactura, 10).setValue(nuevoSaldo);
  his.getRange(filaFactura, 11).setValue(nuevoEstado);
  his.getRange(filaFactura, 12).setValue(metodo || 'Transferencia');
  his.getRange(filaFactura, 13).setValue(fechaPago);
  his.getRange(filaFactura, 13).setNumberFormat('dd/mm/yyyy');

  return {
    numFactura: numFactura,
    nuevoPagado: nuevoPagado,
    nuevoSaldo: nuevoSaldo,
    nuevoEstado: nuevoEstado
  };
}

function actualizarEstadosApp() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const his = ss.getSheetByName('HISTORIAL');
  const hoy = new Date();
  hoy.setHours(0, 0, 0, 0);

  let contador = 0;
  for (let r = 4; r <= 500; r++) {
    const numFac = his.getRange(r, 1).getDisplayValue();
    if (!numFac) break;
    if (numFac.indexOf('aparecerán') >= 0) continue;

    const saldo = Number(his.getRange(r, 10).getValue()) || 0;
    const fechaVenc = his.getRange(r, 7).getValue();
    const estadoActual = his.getRange(r, 11).getDisplayValue();

    if (saldo > 0 && fechaVenc && new Date(fechaVenc) < hoy && estadoActual !== 'VENCIDA' && estadoActual !== 'PAGADA') {
      his.getRange(r, 11).setValue('VENCIDA');
      contador++;
    }
  }
  return contador;
}

function ejecutarAlertasCalendarioApp() {
  if (typeof verificarFacturasYCrearEvento === 'function') {
    verificarFacturasYCrearEvento();
    return true;
  }
  return false;
}
