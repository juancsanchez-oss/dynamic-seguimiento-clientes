/**
 * Ejecuta los módulos en orden y registra los errores de cada uno.
 */
function ejecutarSeguimientoDiario() {
  const pasos = [
    ['actualizarPendientesDrive', () => actualizarPendientesDrive()],
    ['procesarReunionesClientes', () => procesarReunionesClientes()],
    ['enviarAlertasEntregables', () => enviarAlertasEntregables()],
    ['actualizarDashboard', () => actualizarDashboard()],
  ];

  for (const [nombre, ejecutar] of pasos) {
    try {
      ejecutar();
    } catch (error) {
      Logger.log('Error en ' + nombre + ': ' + error.message);
    }
  }
}

/**
 * Reemplaza los activadores del seguimiento diario de la cuenta actual.
 */
function crearTriggersDiarios() {
  const funcion = 'ejecutarSeguimientoDiario';
  const bloqueo = LockService.getScriptLock();
  try {
    bloqueo.waitLock(30000);
    const anteriores = ScriptApp.getProjectTriggers()
      .filter((trigger) => trigger.getHandlerFunction() === funcion);

    // Conserva el horario anterior si falla la creación del nuevo activador.
    const nuevo = ScriptApp.newTrigger(funcion)
      .timeBased()
      .inTimezone('America/Bogota')
      .atHour(7)
      .nearMinute(0)
      .everyDays(1)
      .create();
    try {
      anteriores.forEach((trigger) => ScriptApp.deleteTrigger(trigger));
    } catch (error) {
      ScriptApp.deleteTrigger(nuevo);
      throw error;
    }
    Logger.log('Seguimiento diario programado cerca de las 07:00 en America/Bogota.');
  } catch (error) {
    Logger.log('Error en crearTriggersDiarios: ' + error.message);
    throw error;
  } finally {
    bloqueo.releaseLock();
  }
}
