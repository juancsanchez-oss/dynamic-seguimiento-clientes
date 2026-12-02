/**
 * Inicializa las pestañas de seguimiento en la hoja de cálculo vinculada.
 */
function inicializarHojas() {
  let bloqueo;
  try {
    const libro = SpreadsheetApp.getActiveSpreadsheet();
    if (!libro) {
      throw new Error('Ejecuta inicializarHojas desde un proyecto vinculado a Google Sheets.');
    }

    bloqueo = LockService.getDocumentLock();
    bloqueo.waitLock(30000);

    const hojas = [
      {
        nombre: CONFIG.HOJAS.CLIENTES,
        encabezados: [
          'ID_Cliente', 'Nombre_Empresa', 'Correo_Contacto', 'ID_Carpeta_Drive', 'Estado',
        ],
      },
      {
        nombre: CONFIG.HOJAS.CHECKLIST_DOCUMENTOS,
        encabezados: [
          'ID_Cliente', 'Documento_Solicitado', 'Palabra_Clave_Archivo', 'Estado',
          'Fecha_Deteccion', 'Link_Archivo',
        ],
      },
      {
        nombre: CONFIG.HOJAS.ENTREGABLES,
        encabezados: [
          'ID_Cliente', 'Nombre_Entregable', 'Responsable', 'Fecha_Limite', 'Estado',
          'Ultima_Alerta_Enviada',
        ],
      },
      {
        nombre: CONFIG.HOJAS.SEGUIMIENTO_REUNIONES,
        encabezados: [
          'ID_Cliente', 'Fecha_Ultima_Reunion', 'Resumen_Ultima_Reunion',
          'Compromisos_Cliente', 'Compromisos_Dynamic', 'Fecha_Proxima_Reunion',
          'ID_Evento_Procesado',
        ],
      },
    ];

    for (const { nombre, encabezados } of hojas) {
      const hoja = libro.getSheetByName(nombre) || libro.insertSheet(nombre);
      const columnas = encabezados.length;
      const columnasDisponibles = hoja.getMaxColumns();
      const vacia = hoja.getLastRow() === 0;

      if (vacia && columnasDisponibles < columnas) {
        hoja.insertColumnsAfter(columnasDisponibles, columnas - columnasDisponibles);
      }

      if (!vacia && columnasDisponibles < columnas) {
        Logger.log('Pestaña omitida por columnas insuficientes: ' + nombre);
        continue;
      }

      const filaEncabezados = hoja.getRange(1, 1, 1, columnas);
      if (vacia) {
        filaEncabezados.setValues([encabezados]);
      } else if (!filaEncabezados.getValues()[0].every(
        (valor, indice) => valor === encabezados[indice]
      )) {
        Logger.log('Pestaña omitida por encabezados distintos a los esperados: ' + nombre);
        continue;
      }

      filaEncabezados
        .setFontWeight('bold')
        .setBackground('#1F4E78')
        .setFontColor('#FFFFFF');
      if (!hoja.getFilter()) {
        hoja.getRange(1, 1, hoja.getMaxRows(), columnas).createFilter();
      }
      SpreadsheetApp.flush();
      Logger.log('Pestaña lista: ' + nombre);
    }
  } catch (error) {
    Logger.log('Error al inicializar las hojas: ' + error.message);
    throw error;
  } finally {
    if (bloqueo) {
      bloqueo.releaseLock();
    }
  }
}
