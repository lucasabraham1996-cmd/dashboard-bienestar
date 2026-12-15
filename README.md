# Dashboard - Bienestar

Interfaz web Glass V3 para el observatorio estudiantil. No contiene registros, matrículas, credenciales ni copias de Google Sheets. El archivo index.html se sirve dentro de Google Apps Script y consulta la función getDashboard() existente por google.script.run. No habilitar acceso anónimo a la aplicación institucional.

## Instalación única

Sustituir únicamente doGet() en el proyecto Apps Script por:

```js
function doGet() {
  const url = 'https://raw.githubusercontent.com/lucasabraham1996-cmd/dashboard-bienestar/main/index.html?v=' + Date.now();
  const response = UrlFetchApp.fetch(url, {muteHttpExceptions: true});
  if (response.getResponseCode() !== 200) throw new Error('No se pudo cargar la interfaz de GitHub.');
  return HtmlService.createHtmlOutput(response.getContentText()).setTitle('Dashboard - Bienestar').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
```

Mantener getDashboard() y las demás funciones. Guardar y actualizar la implementación existente con Nueva versión. Autorizar UrlFetchApp si se solicita. En adelante, al abrir o recargar la URL /exec se carga el HTML de main. Los datos se actualizan cada 60 segundos con la pestaña visible. El comparativo histórico permanece global. No se necesita GitHub Pages. Si se cambia el repositorio a privado, esta integración requerirá autenticación de servidor; no colocar tokens en el HTML ni en el repositorio.
