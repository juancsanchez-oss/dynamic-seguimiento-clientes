/**
 * Actualiza el checklist con archivos de las carpetas de los clientes activos.
 */
function actualizarPendientesDrive() {
  conLibroDriveSync_('actualizarPendientesDrive', (libro) => {
    const clientes = leerTablaDriveSync_(libro, CONFIG.HOJAS.CLIENTES, [
      'ID_Cliente', 'ID_Carpeta_Drive', 'Estado',
    ]);
    const checklist = leerTablaDriveSync_(libro, CONFIG.HOJAS.CHECKLIST_DOCUMENTOS, [
      'ID_Cliente', 'Palabra_Clave_Archivo', 'Estado', 'Fecha_Deteccion', 'Link_Archivo',
    ]);

    const camposSalida = ['Estado', 'Fecha_Deteccion', 'Link_Archivo'];
    const solicitudesPorCliente = new Map();
    checklist.filas.forEach((fila, indice) => {
      const id = textoDriveSync_(fila[checklist.columnas.ID_Cliente]);
      if (id) {
        if (!solicitudesPorCliente.has(id)) {
          solicitudesPorCliente.set(id, []);
        }
        solicitudesPorCliente.get(id).push(indice);
      }
    });

    const cambios = new Map();
    let carpetasOmitidas = 0;
    for (const fila of clientes.filas) {
      const id = textoDriveSync_(fila[clientes.columnas.ID_Cliente]);
      const solicitudes = solicitudesPorCliente.get(id);
      if (normalizarDriveSync_(fila[clientes.columnas.Estado]) !== 'activo' || !solicitudes) {
        continue;
      }

      const carpetaId = textoDriveSync_(fila[clientes.columnas.ID_Carpeta_Drive]);
      if (!carpetaId) {
        carpetasOmitidas++;
        Logger.log('Cliente ' + id + ' omitido por falta de ID_Carpeta_Drive.');
        continue;
      }

      const palabras = solicitudes.map((indice) =>
        normalizarDriveSync_(checklist.filas[indice][checklist.columnas.Palabra_Clave_Archivo])
      );
      let archivos;
      try {
        archivos = buscarArchivosDriveSync_(carpetaId, palabras);
      } catch (error) {
        carpetasOmitidas++;
        Logger.log('No se pudo revisar la carpeta del cliente ' + id + ': ' + error.message);
        continue;
      }

      solicitudes.forEach((indice, posicion) => {
        const archivo = archivos.get(palabras[posicion]);
        cambios.set(indice, archivo
          ? ['Recibido', archivo.fecha, archivo.url]
          : ['Pendiente', '', '']);
      });
    }

    escribirCambiosChecklistDriveSync_(checklist, camposSalida, cambios);
    Logger.log(
      'Documentos revisados: ' + cambios.size + '. Carpetas omitidas: ' + carpetasOmitidas + '.'
    );
  });
}

/**
 * Regenera el resumen de seguimiento de todos los clientes registrados.
 */
function actualizarDashboard() {
  conLibroDriveSync_('actualizarDashboard', (libro) => {
    const clientes = leerTablaDriveSync_(libro, CONFIG.HOJAS.CLIENTES, [
      'ID_Cliente', 'Nombre_Empresa',
    ]);
    const checklist = leerTablaDriveSync_(libro, CONFIG.HOJAS.CHECKLIST_DOCUMENTOS, [
      'ID_Cliente', 'Documento_Solicitado', 'Estado',
    ]);
    const entregables = leerTablaDriveSync_(libro, CONFIG.HOJAS.ENTREGABLES, [
      'ID_Cliente', 'Nombre_Entregable', 'Fecha_Limite', 'Estado',
    ]);
    const reuniones = leerTablaDriveSync_(libro, CONFIG.HOJAS.SEGUIMIENTO_REUNIONES, [
      'ID_Cliente', 'Fecha_Proxima_Reunion',
    ]);

    const pendientes = new Map();
    for (const fila of checklist.filas) {
      const id = textoDriveSync_(fila[checklist.columnas.ID_Cliente]);
      const documento = textoDriveSync_(fila[checklist.columnas.Documento_Solicitado]);
      const estado = normalizarDriveSync_(fila[checklist.columnas.Estado]);
      if (id && documento && (estado === 'pendiente' || !estado)) {
        if (!pendientes.has(id)) {
          pendientes.set(id, []);
        }
        pendientes.get(id).push(documento);
      }
    }

    const zona = Session.getScriptTimeZone();
    const fechaLocal = Utilities.formatDate(new Date(), zona, 'yyyy-MM-dd');
    const hoy = Utilities.parseDate(fechaLocal, zona, 'yyyy-MM-dd');
    const entregablesProximos = proximosPorClienteDriveSync_(entregables, 'Fecha_Limite', hoy, (fila) => {
      const estado = normalizarDriveSync_(fila[entregables.columnas.Estado]);
      const nombre = textoDriveSync_(fila[entregables.columnas.Nombre_Entregable]);
      return nombre && !/^(completad|entregad|finalizad|cancelad|cumplid|cerrad)[oa]$/.test(estado);
    });
    const reunionesProximas = proximosPorClienteDriveSync_(reuniones, 'Fecha_Proxima_Reunion', hoy);

    const encabezados = [
      'ID_Cliente', 'Nombre_Empresa', 'Total_Documentos_Pendientes',
      'Documentos_Faltantes', 'Proximo_Entregable', 'Fecha_Proxima_Reunion',
    ];
    const datos = [encabezados];
    for (const fila of clientes.filas) {
      const id = textoDriveSync_(fila[clientes.columnas.ID_Cliente]);
      if (!id) {
        continue;
      }
      const faltantes = pendientes.get(id) || [];
      const entregable = entregablesProximos.get(id);
      datos.push([
        id,
        fila[clientes.columnas.Nombre_Empresa],
        faltantes.length,
        faltantes.join(', '),
        entregable ? entregable[entregables.columnas.Nombre_Entregable] : '',
        reunionesProximas.get(id)?.[reuniones.columnas.Fecha_Proxima_Reunion] || '',
      ].map((valor) => typeof valor === 'string' && valor.startsWith('=') ? "'" + valor : valor));
    }

    const hoja = libro.getSheetByName('Dashboard') || libro.insertSheet('Dashboard');
    const filasDisponibles = hoja.getMaxRows();
    const columnasDisponibles = hoja.getMaxColumns();
    const ultimaFilaAnterior = hoja.getLastRow();
    if (filasDisponibles < datos.length) {
      hoja.insertRowsAfter(filasDisponibles, datos.length - filasDisponibles);
    }
    if (columnasDisponibles < encabezados.length) {
      hoja.insertColumnsAfter(columnasDisponibles, encabezados.length - columnasDisponibles);
    }

    hoja.getRange(1, 1, datos.length, encabezados.length).setValues(datos);
    if (ultimaFilaAnterior > datos.length) {
      hoja.getRange(datos.length + 1, 1, ultimaFilaAnterior - datos.length, encabezados.length).clearContent();
    }
    hoja.getRange(1, 1, 1, encabezados.length).setFontWeight('bold');
    if (datos.length > 1) {
      hoja.getRange(2, encabezados.length, datos.length - 1, 1).setNumberFormat('dd/mm/yyyy');
    }
    Logger.log('Dashboard actualizado para ' + (datos.length - 1) + ' clientes.');
  });
}

function escribirCambiosChecklistDriveSync_(checklist, camposSalida, cambios) {
  // Escribe bloques consecutivos sin modificar filas ajenas a la sincronización.
  camposSalida.forEach((campo, posicion) => {
    const columna = checklist.columnas[campo];
    let inicio = 0;
    let valores = [];
    const escribirBloque = () => {
      if (valores.length) {
        checklist.hoja.getRange(inicio + 2, columna + 1, valores.length, 1).setValues(valores);
        valores = [];
      }
    };
    checklist.filas.forEach((fila, indice) => {
      const cambio = cambios.get(indice);
      const anterior = fila[columna];
      const nuevo = cambio && cambio[posicion];
      const mismaFecha = anterior instanceof Date && nuevo instanceof Date
        && anterior.getTime() === nuevo.getTime();
      if (!cambio || anterior === nuevo || mismaFecha) {
        escribirBloque();
        return;
      }
      if (!valores.length) {
        inicio = indice;
      }
      valores.push([nuevo]);
    });
    escribirBloque();
  });
}

function buscarArchivosDriveSync_(carpetaId, palabras) {
  const claves = [...new Set(palabras.filter(Boolean))];
  const encontrados = new Map();
  if (!claves.length) {
    return encontrados;
  }

  const carpeta = DriveApp.getFolderById(carpetaId);
  const revisarCarpeta = (ubicacion) => {
    const archivos = ubicacion.getFiles();
    while (archivos.hasNext()) {
      const archivo = archivos.next();
      const nombre = normalizarDriveSync_(archivo.getName());
      const coincidencias = claves.filter((clave) => nombre.includes(clave));
      if (!coincidencias.length) {
        continue;
      }
      const fecha = archivo.getDateCreated();
      const url = archivo.getUrl();
      for (const clave of coincidencias) {
        const previo = encontrados.get(clave);
        if (!previo || fecha > previo.fecha || (fecha.getTime() === previo.fecha.getTime() && url < previo.url)) {
          encontrados.set(clave, { fecha, url });
        }
      }
    }
  };

  revisarCarpeta(carpeta);
  const subcarpetas = carpeta.getFolders();
  while (subcarpetas.hasNext()) {
    revisarCarpeta(subcarpetas.next());
  }
  return encontrados;
}

function proximosPorClienteDriveSync_(tabla, campoFecha, desde, aceptar = () => true) {
  const proximos = new Map();
  const columnaFecha = tabla.columnas[campoFecha];
  for (const fila of tabla.filas) {
    const id = textoDriveSync_(fila[tabla.columnas.ID_Cliente]);
    const fecha = fila[columnaFecha];
    if (!id || !(fecha instanceof Date) || !(fecha >= desde) || !aceptar(fila)) {
      continue;
    }
    const anterior = proximos.get(id);
    if (!anterior || fecha < anterior[columnaFecha]) {
      proximos.set(id, fila);
    }
  }
  return proximos;
}

function leerTablaDriveSync_(libro, nombre, requeridas) {
  const hoja = libro.getSheetByName(nombre);
  if (!hoja) {
    throw new Error('Falta la pestaña ' + nombre + '. Ejecuta inicializarHojas().');
  }

  const [encabezados, ...filas] = hoja.getDataRange().getValues();
  const columnas = {};
  for (const campo of requeridas) {
    const indice = encabezados.findIndex((valor) => textoDriveSync_(valor) === campo);
    if (indice < 0) {
      throw new Error('Falta la columna ' + campo + ' en la pestaña ' + nombre + '.');
    }
    columnas[campo] = indice;
  }
  return { hoja, columnas, filas };
}

function textoDriveSync_(valor) {
  return String(valor ?? '').trim();
}

function normalizarDriveSync_(valor) {
  return textoDriveSync_(valor).toLowerCase();
}

function conLibroDriveSync_(operacion, tarea) {
  let bloqueo;
  try {
    const libro = SpreadsheetApp.getActiveSpreadsheet();
    bloqueo = LockService.getDocumentLock();
    if (!libro || !bloqueo) {
      throw new Error('Ejecuta la función desde un proyecto vinculado a Google Sheets.');
    }
    bloqueo.waitLock(30000);
    try {
      tarea(libro);
    } finally {
      SpreadsheetApp.flush();
    }
  } catch (error) {
    Logger.log('Error en ' + operacion + ': ' + error.message);
    throw error;
  } finally {
    if (bloqueo) {
      bloqueo.releaseLock();
    }
  }
}
