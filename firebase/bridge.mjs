// Compatible con las llamadas existentes a google.script.run. Sin tokens ni datos persistidos.
export const METHODS = Object.freeze([
  "bienestarAgendaSeguimiento",
  "bienestarBajaBuscarMatricula",
  "bienestarBajaCrearV2",
  "bienestarBajaEditarDatos",
  "bienestarBajaGuardarV2",
  "bienestarCasosEspeciales",
  "bienestarComparativoDiario",
  "bienestarCruceCompleto",
  "bienestarCruceMatricula",
  "bienestarCruceSelectivo",
  "bienestarExportarListado",
  "bienestarFichaAlumno",
  "bienestarFinalizarLegajoDBE",
  "bienestarGestionarLegajoRecurrente",
  "bienestarGestionarSeguimientoRecurrente",
  "bienestarGuardarMoraEstadoGestion",
  "bienestarGuardarMoraObservacion",
  "bienestarInformeSemanal",
  "bienestarIngresantes2027",
  "bienestarLegajosDBE",
  "bienestarLineaTiempoDiaria",
  "bienestarListarAlumnos",
  "bienestarMoraEstadoGestion",
  "bienestarMoraObservacion",
  "bienestarMorasEstadosGestion",
  "bienestarMorasObservaciones",
  "bienestarMorosos",
  "bienestarMoverIngresante",
  "bienestarNoInicios",
  "bienestarPostRetencion",
  "bienestarRecupero",
  "bienestarRecuperoMarzo2027",
  "bienestarSeguimiento",
  "bienestarSeguimientoV2",
  "getDashboard"
]);
const allowed = new Set(METHODS);

export function createRunner(invoke, available = METHODS, handlers = {}) {
  const enabled = new Set(available.filter(name => allowed.has(name)));
  const runner = Object.create(null);
  runner.withSuccessHandler = callback => createRunner(invoke, [...enabled], {...handlers, success: callback});
  runner.withFailureHandler = callback => createRunner(invoke, [...enabled], {...handlers, failure: callback});
  runner.withUserObject = userObject => createRunner(invoke, [...enabled], {...handlers, userObject});
  for (const method of enabled) {
    runner[method] = (...args) => {
      // No reintentar automáticamente: una escritura puede haberse procesado aunque falle la respuesta.
      Promise.resolve().then(() => invoke(method, args)).then(
        result => handlers.success?.(result, handlers.userObject),
        error => handlers.failure?.(error instanceof Error ? error : new Error(String(error)), handlers.userObject)
      );
    };
  }
  return Object.freeze(runner);
}

export async function runScript(deploymentId, token, method, parameters = [], fetcher = fetch) {
  if (!token || !deploymentId) throw new Error('Necesitás una sesión autorizada.');
  const response = await fetcher('https://script.googleapis.com/v1/scripts/' + encodeURIComponent(deploymentId) + ':run', {
    method: 'POST', headers: {Authorization: 'Bearer ' + token, 'Content-Type': 'application/json'},
    body: JSON.stringify({function: method, parameters, devMode: false}),
    cache: 'no-store', credentials: 'omit', redirect: 'error'
  });
  let result;
  try { result = await response.json(); } catch { throw new Error('Respuesta inesperada de Google.'); }
  if (!response.ok || result.error) {
    const error = new Error(result.error?.details?.[0]?.errorMessage || result.error?.message || 'No se pudo ejecutar la operación en Google.');
    error.status = response.status; error.code = result.error?.code;
    throw error;
  }
  if (result.done !== true || !result.response) throw new Error('La ejecución no devolvió una respuesta completa.');
  return result.response.result ?? null;
}
