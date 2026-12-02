# Contexto del proyecto
Proyecto de Google Apps Script (JavaScript / V8 runtime) para automatizar el seguimiento diario de clientes de Dynamic usando Google Sheets, Drive, Gmail y Calendar.

# Reglas de código
- Usar sintaxis compatible con Google Apps Script (sin imports de Node.js en los archivos `.gs`).
- Separar la lógica en archivos modulares dentro de `/src`: `config.gs`, `driveSync.gs`, `deliverablesAlerts.gs`, `meetingsSummary.gs`, `main.gs`.
- Guardar claves sensibles (como OPENAI_API_KEY) en `PropertiesService.getScriptProperties()`, nunca escritas en el código.
- Incluir manejo de errores (`try/catch`) y logs claros con `Logger.log`.
