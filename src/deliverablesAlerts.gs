/**
 * Envía un resumen diario de entregables próximos a vencer o vencidos.
 */
function enviarAlertasEntregables() {
  let bloqueo;
  try {
    const libro = SpreadsheetApp.getActiveSpreadsheet();
    bloqueo = LockService.getDocumentLock();
    if (!libro || !bloqueo) {
      throw new Error('Ejecuta la función desde un proyecto vinculado a Google Sheets.');
    }
    bloqueo.waitLock(30000);

    const hoy = Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd');
    const propiedades = PropertiesService.getScriptProperties();
    const claveEnvio = 'ALERTAS_ENTREGABLES_ULTIMO_ENVIO';
    const ultimoEnvio = JSON.parse(propiedades.getProperty(claveEnvio) || 'null');
    if (ultimoEnvio?.fecha === hoy && !ultimoEnvio.filas) {
      Logger.log('El resumen de entregables de ' + hoy + ' ya se envió.');
      return;
    }

    const camposIdentidad = ['ID_Cliente', 'Nombre_Entregable', 'Responsable', 'Fecha_Limite'];
    const entregables = leerTablaAlertasEntregables_(libro, CONFIG.HOJAS.ENTREGABLES, [
      ...camposIdentidad, 'Estado', 'Ultima_Alerta_Enviada',
    ]);
    const { filas, columnas } = entregables;

    if (ultimoEnvio?.fecha === hoy) {
      if (firmaAlertasEntregables_(entregables, ultimoEnvio.filas, camposIdentidad) !== ultimoEnvio.firma) {
        throw new Error('El resumen ya se envió, pero cambiaron las filas pendientes de registrar.');
      }
      marcarAlertasEntregables_(entregables, ultimoEnvio.filas, hoy);
      propiedades.setProperty(claveEnvio, JSON.stringify({ fecha: hoy }));
      Logger.log('Se recuperó el registro del resumen de entregables de ' + hoy + '.');
      return;
    }

    const zonaHoja = libro.getSpreadsheetTimeZone();
    const hoyUtc = Date.parse(hoy + 'T00:00:00Z');
    const diasAlerta = new Set(CONFIG.DIAS_ANTICIPACION_ALERTAS);
    const alertas = [];
    filas.forEach((fila, indice) => {
      if (textoAlertasEntregables_(fila[columnas.Estado]).toLowerCase() === 'completado') {
        return;
      }

      const fecha = fechaAlertasEntregables_(fila[columnas.Fecha_Limite], zonaHoja);
      if (!fecha || fechaAlertasEntregables_(fila[columnas.Ultima_Alerta_Enviada], zonaHoja) === hoy) {
        return;
      }

      const dias = (Date.parse(fecha + 'T00:00:00Z') - hoyUtc) / 86400000;
      if (dias < 0 || diasAlerta.has(dias)) {
        alertas.push({
          fila: indice + 2,
          idCliente: textoAlertasEntregables_(fila[columnas.ID_Cliente]),
          nombre: textoAlertasEntregables_(fila[columnas.Nombre_Entregable]) || 'Sin nombre',
          responsable: textoAlertasEntregables_(fila[columnas.Responsable]) || 'Sin asignar',
          fecha,
          dias,
        });
      }
    });

    if (!alertas.length) {
      Logger.log('No hay alertas de entregables para ' + hoy + '.');
      return;
    }

    const destino = textoAlertasEntregables_(CONFIG.CORREO_DESTINO_ALERTAS);
    if (!destino) {
      throw new Error('Configura CORREO_DESTINO_ALERTAS en config.gs antes de enviar alertas.');
    }

    const clientes = leerTablaAlertasEntregables_(libro, CONFIG.HOJAS.CLIENTES, [
      'ID_Cliente', 'Nombre_Empresa',
    ]);
    const empresas = new Map(clientes.filas.map((fila) => [
      textoAlertasEntregables_(fila[clientes.columnas.ID_Cliente]),
      textoAlertasEntregables_(fila[clientes.columnas.Nombre_Empresa]),
    ]));
    alertas.sort((primera, segunda) => primera.dias - segunda.dias);
    const correo = prepararCorreoAlertasEntregables_(alertas, empresas, hoy);
    const filasEnviadas = alertas.map((alerta) => alerta.fila);
    const registro = {
      fecha: hoy,
      filas: filasEnviadas,
      firma: firmaAlertasEntregables_(entregables, filasEnviadas, camposIdentidad),
    };

    GmailApp.sendEmail(destino, correo.asunto, correo.texto, { htmlBody: correo.html });
    try {
      // Permite reintentar la escritura sin volver a enviar el correo.
      propiedades.setProperty(claveEnvio, JSON.stringify(registro));
    } catch (error) {
      Logger.log('Correo enviado, pero no se pudo guardar el registro provisional: ' + error.message);
    }
    marcarAlertasEntregables_(entregables, filasEnviadas, hoy);
    propiedades.setProperty(claveEnvio, JSON.stringify({ fecha: hoy }));
    Logger.log('Resumen de entregables enviado para ' + hoy + '. Alertas: ' + alertas.length + '.');
  } catch (error) {
    Logger.log('Error en enviarAlertasEntregables: ' + error.message);
    throw error;
  } finally {
    if (bloqueo) {
      bloqueo.releaseLock();
    }
  }
}

function leerTablaAlertasEntregables_(libro, nombre, campos) {
  const hoja = libro.getSheetByName(nombre);
  if (!hoja) {
    throw new Error('Falta la pestaña ' + nombre + '. Ejecuta inicializarHojas().');
  }

  const [encabezados, ...filas] = hoja.getDataRange().getValues();
  const columnas = {};
  for (const campo of campos) {
    const indice = encabezados.findIndex((valor) => textoAlertasEntregables_(valor) === campo);
    if (indice < 0) {
      throw new Error('Falta la columna ' + campo + ' en la pestaña ' + nombre + '.');
    }
    columnas[campo] = indice;
  }
  return { hoja, columnas, filas };
}

function fechaAlertasEntregables_(valor, zonaHoja) {
  if (valor instanceof Date && !Number.isNaN(valor.getTime())) {
    // Usa el día que muestra Sheets, incluso si su zona horaria difiere de Bogotá.
    return Utilities.formatDate(valor, zonaHoja, 'yyyy-MM-dd');
  }
  const fecha = textoAlertasEntregables_(valor);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) {
    return '';
  }
  const utc = Date.parse(fecha + 'T00:00:00Z');
  return Number.isFinite(utc) && new Date(utc).toISOString().slice(0, 10) === fecha ? fecha : '';
}

function firmaAlertasEntregables_(tabla, numerosFila, campos) {
  const valores = numerosFila.map((numero) =>
    campos.map((campo) => tabla.filas[numero - 2]?.[tabla.columnas[campo]])
  );
  const resumen = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(valores));
  return Utilities.base64EncodeWebSafe(resumen);
}

function marcarAlertasEntregables_(tabla, filas, fecha) {
  const encabezado = tabla.hoja.getRange(1, tabla.columnas.Ultima_Alerta_Enviada + 1);
  const columna = encabezado.getA1Notation().replace(/\d+$/, '');
  const celdas = tabla.hoja.getRangeList(filas.map((fila) => columna + fila));
  celdas.setNumberFormat('@').setValue(fecha);
  SpreadsheetApp.flush();
}

function prepararCorreoAlertasEntregables_(alertas, empresas, hoy) {
  const datos = alertas.map((alerta) => {
    const empresa = (alerta.idCliente && empresas.get(alerta.idCliente)) || alerta.idCliente || 'Sin cliente';
    const dias = Math.abs(alerta.dias);
    const plazo = dias + (dias === 1 ? ' día' : ' días');
    const estado = alerta.dias < 0
      ? { etiqueta: 'Vencido · ' + plazo, fondo: '#FEE2E2', color: '#991B1B' }
      : alerta.dias === 0
        ? { etiqueta: 'Vence hoy', fondo: '#FFEDD5', color: '#9A3412' }
        : { etiqueta: 'En ' + plazo, fondo: '#FEF3C7', color: '#854D0E' };
    return { estado, celdas: [empresa, alerta.nombre, alerta.responsable, alerta.fecha] };
  });

  const asunto = 'Dynamic | Alertas de entregables · ' + hoy;
  const texto = 'Resumen de entregables del ' + hoy + '\n\n' + datos.map(({ estado, celdas }) =>
    [estado.etiqueta, ...celdas].join(' | ')
  ).join('\n');
  const encabezados = ['Urgencia', 'Empresa', 'Entregable', 'Responsable', 'Fecha límite'];
  const estiloCelda = 'padding:10px 12px;border-bottom:1px solid #E2E8F0;text-align:left;vertical-align:top;';
  const filaEncabezados = encabezados.map((encabezado) =>
    '<th scope="col" style="' + estiloCelda + 'background:#1E293B;color:#FFFFFF;">' + encabezado + '</th>'
  ).join('');
  const filasHtml = datos.map(({ estado, celdas }) => {
    const urgencia = '<td style="' + estiloCelda + 'background:' + estado.fondo +
      ';color:' + estado.color + ';font-weight:bold;">' + estado.etiqueta + '</td>';
    const detalle = celdas.map((valor) =>
      '<td style="' + estiloCelda + '">' + escaparHtmlAlertasEntregables_(valor) + '</td>'
    ).join('');
    return '<tr>' + urgencia + detalle + '</tr>';
  }).join('');
  const html = '<div lang="es" style="font:14px Arial,sans-serif;color:#0F172A;max-width:760px;margin:auto;">' +
    '<h1 style="margin:0 0 8px;font-size:22px;">Alertas de entregables</h1>' +
    '<p style="margin:0 0 16px;color:#475569;">Resumen del ' + hoy + '</p>' +
    '<table style="width:100%;border-collapse:collapse;">' +
    '<thead><tr>' + filaEncabezados + '</tr></thead><tbody>' + filasHtml + '</tbody></table></div>';
  return { asunto, texto, html };
}

function escaparHtmlAlertasEntregables_(valor) {
  const entidades = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };
  return valor.replace(/[&<>"']/g, (caracter) => entidades[caracter]);
}

function textoAlertasEntregables_(valor) {
  return String(valor ?? '').trim();
}
