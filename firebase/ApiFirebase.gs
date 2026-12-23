/**
 * Instalar SOLO en una COPIA independiente del proyecto Apps Script.
 * Implementar como ejecutable de API, acceso inicial Solo yo.
 * Configurar FIREBASE_ALLOWED_EMAILS en Propiedades del script.
 * No publicar esta copia como Web App anónima. No instalar disparadores duplicados.
 */
function firebaseUsuarioAutorizado_() {
  var active = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  var effective = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  var allowed = String(PropertiesService.getScriptProperties().getProperty('FIREBASE_ALLOWED_EMAILS') || '')
    .split(/[;,\s]+/).map(function(x){return x.trim().toLowerCase();}).filter(Boolean);
  if (!active || active !== effective || !allowed.includes(active)) throw new Error('Cuenta no autorizada para Bienestar.');
  return active;
}
function firebaseMetodos_() {
  return {
    bienestarAgendaSeguimiento: typeof bienestarAgendaSeguimiento === 'function' ? bienestarAgendaSeguimiento : null,
    bienestarBajaBuscarMatricula: typeof bienestarBajaBuscarMatricula === 'function' ? bienestarBajaBuscarMatricula : null,
    bienestarBajaCrearV2: typeof bienestarBajaCrearV2 === 'function' ? bienestarBajaCrearV2 : null,
    bienestarBajaEditarDatos: typeof bienestarBajaEditarDatos === 'function' ? bienestarBajaEditarDatos : null,
    bienestarBajaGuardarV2: typeof bienestarBajaGuardarV2 === 'function' ? bienestarBajaGuardarV2 : null,
    bienestarCasosEspeciales: typeof bienestarCasosEspeciales === 'function' ? bienestarCasosEspeciales : null,
    bienestarComparativoDiario: typeof bienestarComparativoDiario === 'function' ? bienestarComparativoDiario : null,
    bienestarCruceCompleto: typeof bienestarCruceCompleto === 'function' ? bienestarCruceCompleto : null,
    bienestarCruceMatricula: typeof bienestarCruceMatricula === 'function' ? bienestarCruceMatricula : null,
    bienestarCruceSelectivo: typeof bienestarCruceSelectivo === 'function' ? bienestarCruceSelectivo : null,
    bienestarExportarListado: typeof bienestarExportarListado === 'function' ? bienestarExportarListado : null,
    bienestarFichaAlumno: typeof bienestarFichaAlumno === 'function' ? bienestarFichaAlumno : null,
    bienestarFinalizarLegajoDBE: typeof bienestarFinalizarLegajoDBE === 'function' ? bienestarFinalizarLegajoDBE : null,
    bienestarGestionarLegajoRecurrente: typeof bienestarGestionarLegajoRecurrente === 'function' ? bienestarGestionarLegajoRecurrente : null,
    bienestarGestionarSeguimientoRecurrente: typeof bienestarGestionarSeguimientoRecurrente === 'function' ? bienestarGestionarSeguimientoRecurrente : null,
    bienestarGuardarMoraEstadoGestion: typeof bienestarGuardarMoraEstadoGestion === 'function' ? bienestarGuardarMoraEstadoGestion : null,
    bienestarGuardarMoraObservacion: typeof bienestarGuardarMoraObservacion === 'function' ? bienestarGuardarMoraObservacion : null,
    bienestarInformeSemanal: typeof bienestarInformeSemanal === 'function' ? bienestarInformeSemanal : null,
    bienestarIngresantes2027: typeof bienestarIngresantes2027 === 'function' ? bienestarIngresantes2027 : null,
    bienestarLegajosDBE: typeof bienestarLegajosDBE === 'function' ? bienestarLegajosDBE : null,
    bienestarLineaTiempoDiaria: typeof bienestarLineaTiempoDiaria === 'function' ? bienestarLineaTiempoDiaria : null,
    bienestarListarAlumnos: typeof bienestarListarAlumnos === 'function' ? bienestarListarAlumnos : null,
    bienestarMoraEstadoGestion: typeof bienestarMoraEstadoGestion === 'function' ? bienestarMoraEstadoGestion : null,
    bienestarMoraObservacion: typeof bienestarMoraObservacion === 'function' ? bienestarMoraObservacion : null,
    bienestarMorasEstadosGestion: typeof bienestarMorasEstadosGestion === 'function' ? bienestarMorasEstadosGestion : null,
    bienestarMorasObservaciones: typeof bienestarMorasObservaciones === 'function' ? bienestarMorasObservaciones : null,
    bienestarMorosos: typeof bienestarMorosos === 'function' ? bienestarMorosos : null,
    bienestarMoverIngresante: typeof bienestarMoverIngresante === 'function' ? bienestarMoverIngresante : null,
    bienestarNoInicios: typeof bienestarNoInicios === 'function' ? bienestarNoInicios : null,
    bienestarPostRetencion: typeof bienestarPostRetencion === 'function' ? bienestarPostRetencion : null,
    bienestarRecupero: typeof bienestarRecupero === 'function' ? bienestarRecupero : null,
    bienestarRecuperoMarzo2027: typeof bienestarRecuperoMarzo2027 === 'function' ? bienestarRecuperoMarzo2027 : null,
    bienestarSeguimiento: typeof bienestarSeguimiento === 'function' ? bienestarSeguimiento : null,
    bienestarSeguimientoV2: typeof bienestarSeguimientoV2 === 'function' ? bienestarSeguimientoV2 : null,
    getDashboard: typeof getDashboard === 'function' ? getDashboard : null
  };
}
function bienestarFirebaseConexion() {
  var email = firebaseUsuarioAutorizado_(), methods = firebaseMetodos_();
  return {email:email, methods:Object.keys(methods).filter(function(k){return typeof methods[k] === 'function';})};
}
function bienestarFirebaseRPC(method, args) {
  firebaseUsuarioAutorizado_();
  var methods = firebaseMetodos_();
  if (typeof method !== 'string' || !Object.prototype.hasOwnProperty.call(methods, method) ||
      typeof methods[method] !== 'function' || !Array.isArray(args) || args.length > 12) {
    throw new Error('Operación no habilitada.');
  }
  var result = methods[method].apply(null,args);
  return result === undefined ? null : result;
}
