import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const dir = path.join(root, 'firebase');
const out = path.join(dir, 'public');
// El ID de implementación y los scopes se envían al navegador: no son credenciales.
// Una configuración local permite utilizar una copia distinta para pruebas, sin versionar secretos.
let rawConfig;
try { rawConfig = await fs.readFile(path.join(dir, 'config.json'), 'utf8'); }
catch (error) { if (error.code !== 'ENOENT') throw error; rawConfig = await fs.readFile(path.join(dir, 'config.pilot.json'), 'utf8'); }
const config = JSON.parse(rawConfig);
if (config.projectId !== 'bienestar-cervantes' || !/^[A-Za-z0-9_-]{20,}$/.test(config.deploymentId) ||
    !Array.isArray(config.scopes) || !config.scopes.length ||
    !config.scopes.every(scope=>/^https:\/\/www\.googleapis\.com\/auth\/[A-Za-z0-9._/-]+$/.test(scope))) {
  throw new Error('Configurá firebase/config.json con el ID de implementación API DE LA COPIA y todos los alcances OAuth reales.');
}
const html = await fs.readFile(path.join(root,'index.html'),'utf8');
let code = [];
let page = html.replace(/<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi, (all, attrs, source) => {
  if (attrs.trim()) throw new Error('El HTML incluyó un script externo o con atributos; revisar antes de publicar.');
  const file = 'legacy-' + code.length + '.js'; code.push([file,source]);
  return '<script type="application/x-bienestar-deferred" data-bienestar-legacy="/'+file+'"></script>';
});
if (!code.length || !page.includes('<body class="home-view">') || !page.includes('</head>') || !page.includes('</body>')) {
  throw new Error('Cambió la estructura del Dashboard; revisar la construcción antes de publicar.');
}
const style = `<style>
#bienestarFirebaseGate[hidden],#bienestarFirebaseSignOut[hidden]{display:none!important}
body.bienestar-firebase-locked{overflow:hidden!important}
body.bienestar-firebase-locked > :not(#bienestarFirebaseGate){visibility:hidden!important}
#bienestarFirebaseGate{visibility:visible!important;position:fixed;inset:0;z-index:100000;display:grid;place-items:center;padding:24px;background:radial-gradient(ellipse at 10% 10%,#225b76,#102c3e 50%,#0b1f2d);color:#173c4f;font:16px/1.5 system-ui}
#bienestarFirebaseGate .firebase-card{box-sizing:border-box;max-width:440px;width:100%;background:#f8fbff;border-radius:24px;padding:32px;box-shadow:0 22px 80px #0005;text-align:center}
#bienestarFirebaseGate img{width:150px;height:auto;object-fit:contain;margin:0 auto 18px}
#bienestarFirebaseGate h1{font-size:25px;margin:0 0 12px;color:#173c4f}
#bienestarFirebaseGate p{color:#40596b;margin:8px 0 18px}
#bienestarFirebaseGate button{width:100%;background:#21566a;color:white;border:0;border-radius:14px;padding:14px;font:600 15px system-ui;cursor:pointer}
#bienestarFirebaseGate button:disabled{opacity:.5;cursor:wait}
#bienestarFirebaseSignOut{position:fixed;right:20px;bottom:20px;z-index:5000;background:#22576a;color:white;padding:9px 15px;border:0;border-radius:20px;box-shadow:0 3px 12px #0003;font:600 12px system-ui;cursor:pointer}
</style>`;
const gate = `<section id="bienestarFirebaseGate" role="region" aria-label="Acceso institucional"><div class="firebase-card">
<img src="https://i.ibb.co/4nqvFQGM/logo.png" alt="Institución Cervantes"><h1>Bienestar Estudiantil</h1>
<p id="bienestarFirebaseStatus" role="status" aria-live="polite">Preparando acceso seguro…</p>
<button id="bienestarFirebaseSignIn" type="button" disabled>Ingresar con Google</button>
</div></section><button id="bienestarFirebaseSignOut" type="button" hidden>Cerrar sesión</button>`;
page = page.replace('</head>',style+'</head>').replace('<body class="home-view">','<body class="home-view bienestar-firebase-locked">'+gate)
  .replace('</body>','<script type="module" src="/session.mjs"></script></body>');
await fs.rm(out,{recursive:true,force:true});
await fs.mkdir(out,{recursive:true});
await Promise.all([
  fs.writeFile(path.join(out,'index.html'),page),
  fs.writeFile(path.join(out,'config.json'), JSON.stringify({projectId:config.projectId,deploymentId:config.deploymentId,scopes:config.scopes})),
  ...code.map(([name,source])=>fs.writeFile(path.join(out,name),source)),
  fs.copyFile(path.join(dir,'bridge.mjs'),path.join(out,'bridge.mjs')),
  fs.copyFile(path.join(dir,'session.mjs'),path.join(out,'session.mjs'))
]);
console.log('Firebase: Dashboard original preservado, '+code.length+' scripts diferidos hasta autenticar.');
