import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
let active='owner@example.test', effective=active, allowed='owner@example.test', calls=0;
const context=vm.createContext({
 Session:{getActiveUser:()=>({getEmail:()=>active}),getEffectiveUser:()=>({getEmail:()=>effective})},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>k==='FIREBASE_ALLOWED_EMAILS'?allowed:null})},
 getDashboard:()=>{calls++;return {ok:true};},
 bienestarGuardarMoraObservacion:(...args)=>args
});
vm.runInContext(fs.readFileSync(new URL('./ApiFirebase.gs',import.meta.url),'utf8'),context);
assert.equal(context.bienestarFirebaseConexion().email,active);
assert.ok(context.bienestarFirebaseConexion().methods.includes('getDashboard'));
assert.ok(!context.bienestarFirebaseConexion().methods.includes('bienestarMorosos'));
assert.equal(context.bienestarFirebaseRPC('getDashboard',[]).ok,true);
assert.throws(()=>context.bienestarFirebaseRPC('constructor',[]),/Operación no habilitada/);
assert.throws(()=>context.bienestarFirebaseRPC('bienestarMorosos',[]),/Operación no habilitada/);
active='otro@example.test';effective=active;
assert.throws(()=>context.bienestarFirebaseRPC('getDashboard',[]),/Cuenta no autorizada/);
active='owner@example.test';effective='otro@example.test';
assert.throws(()=>context.bienestarFirebaseConexion(),/Cuenta no autorizada/);
active=effective='owner@example.test';allowed='';
assert.throws(()=>context.bienestarFirebaseRPC('getDashboard',[]),/Cuenta no autorizada/);
assert.equal(calls,1);
console.log('OK: acceso denegado por defecto, identidad efectiva y operaciones permitidas.');
