import { initializeApp } from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-app.js';
import { getAuth, setPersistence, inMemoryPersistence, GoogleAuthProvider, signInWithPopup, signOut } from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-auth.js';
import { createRunner, METHODS, runScript } from './bridge.mjs';

const gate = document.getElementById('bienestarFirebaseGate');
const status = document.getElementById('bienestarFirebaseStatus');
const button = document.getElementById('bienestarFirebaseSignIn');
const logout = document.getElementById('bienestarFirebaseSignOut');
let config, auth, provider, token = '', email = '', expires = 0, started = false, busy = false, timer;
const say = text => status.textContent = text;
function lock(message) {
  token = ''; expires = 0; clearTimeout(timer);
  document.body.classList.add('bienestar-firebase-locked');
  gate.hidden = false; logout.hidden = true; say(message);
  button.disabled = !auth || busy;
}
async function invoke(method, args) {
  if (!token || Date.now() >= expires) {
    lock('Tu autorización venció. Volvé a ingresar con la misma cuenta.');
    throw new Error('Sesión vencida.');
  }
  try {
    return await runScript(config.deploymentId, token, 'bienestarFirebaseRPC', [method, args]);
  } catch(e) {
    if (e.status === 401 || e.code === 401) lock('Tu autorización venció. Volvé a ingresar con la misma cuenta.');
    throw e;
  }
}
async function loadDashboard() {
  for (const placeholder of document.querySelectorAll('script[data-bienestar-legacy]')) {
    await new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = placeholder.dataset.bienestarLegacy;
      script.onload = resolve; script.onerror = () => reject(new Error('No se pudo cargar el Dashboard.'));
      placeholder.replaceWith(script);
    });
  }
}
async function login() {
  if (busy || !auth) return;
  busy = true; button.disabled = true; say('Esperando autorización de Google…');
  try {
    const result = await signInWithPopup(auth, provider);
    const candidate = GoogleAuthProvider.credentialFromResult(result)?.accessToken;
    const candidateEmail = result.user.email?.trim().toLowerCase();
    if (!candidate || !candidateEmail || !result.user.emailVerified) throw new Error('No se pudo verificar la cuenta de Google.');
    if (email && email !== candidateEmail) throw new Error('Ingresá con la cuenta anterior o cerrá la sesión por completo.');
    say('Verificando permisos en el servidor…');
    const access = await runScript(config.deploymentId, candidate, 'bienestarFirebaseConexion');
    if (!access || access.email !== candidateEmail || !Array.isArray(access.methods) || !access.methods.includes('getDashboard')) {
      throw new Error('La cuenta no está habilitada o la copia del servidor está incompleta.');
    }
    email = candidateEmail; token = candidate; expires = Date.now() + 50 * 60 * 1000;
    // Cada llamada vuelve a validar la identidad Google en Apps Script.
    window.google ??= {}; window.google.script = {run: createRunner(invoke, access.methods.filter(m => METHODS.includes(m)))};
    if (!started) { await loadDashboard(); started = true; }
    clearTimeout(timer); timer = setTimeout(() => lock('Tu autorización venció. Volvé a ingresar con la misma cuenta.'), 50*60*1000);
    document.body.classList.remove('bienestar-firebase-locked'); gate.hidden = true; logout.hidden = false;
  } catch(e) {
    await signOut(auth).catch(() => {});
    lock(e?.message || 'No se pudo iniciar sesión. Verificá los permisos.');
  } finally { busy = false; button.disabled = !auth; }
}
button.addEventListener('click', login);
logout.addEventListener('click', async () => {
  if (!confirm('¿Cerrar la sesión de Bienestar? Los cambios sin guardar se perderán.')) return;
  token = ''; expires = 0;
  await signOut(auth).catch(() => {});
  location.reload();
});
window.addEventListener('pageshow', e => { if (e.persisted) location.reload(); });
try {
  const [settings, project] = await Promise.all([
    fetch('/config.json', {cache:'no-store'}).then(r => {if(!r.ok) throw Error('Falta la configuración.');return r.json();}),
    fetch('/__/firebase/init.json', {cache:'no-store'}).then(r => {if(!r.ok) throw Error('Firebase Hosting no está configurado.');return r.json();})
  ]);
  config = settings;
  if (config.projectId !== 'bienestar-cervantes' || project.projectId !== config.projectId ||
      !config.deploymentId || !Array.isArray(config.scopes) || !config.scopes.length) throw new Error('Proyecto o configuración incorrectos.');
  auth = getAuth(initializeApp(project));
  await setPersistence(auth, inMemoryPersistence);
  provider = new GoogleAuthProvider();
  config.scopes.forEach(scope => provider.addScope(scope));
  provider.setCustomParameters({prompt: 'select_account'});
  button.disabled = false;
  say('Ingresá con una cuenta de Google autorizada para Bienestar.');
} catch(e) { lock('Configuración pendiente: ' + (e?.message || 'Firebase todavía no está habilitado.')); }
