# Migración de Bienestar a Firebase Hosting (proyecto bienestar-cervantes)
 
## Estado de esta rama

Preparación independiente. No se modifica `main`, ni la implementación actual de Apps Script, ni Google Sheets, ni los disparadores existentes. No se activó Blaze ni se desplegó Hosting. La copia privada del servidor ya está vinculada al proyecto y cuenta con un ejecutable API configurado por el propietario. El HTML original se usa para construir Hosting; sus scripts se ejecutan recién después de autenticación y autorización. Los datos no se guardan en Firebase ni en el repositorio.

## Arquitectura elegida

Firebase Hosting + Firebase Authentication (proveedor Google) + Apps Script API (`scripts.run`) con el token OAuth de la cuenta que accede. Esta opción conserva los controles existentes que requieren que usuario activo y efectivo coincidan, las autorizaciones de Sheets y la atribución de cada gestión. No necesita Cloud Functions ni una API pública que ejecute como propietario. Puede permanecer en Spark mientras el uso esté dentro de sus cuotas.

La interfaz utiliza una adaptación de `google.script.run`: las 35 operaciones identificadas en el HTML permanecen compatibles. La copia del servidor anuncia cuáles están instaladas. La llamada no se reintenta automáticamente si falla, para evitar duplicar escrituras. La sesión no almacena el token OAuth en localStorage, ni se publica ningún token. Cada llamada al puente vuelve a comprobar al usuario. Firebase Auth por sí sola no concede acceso a los datos.

## 1. Firebase (en el proyecto existente bienestar-cervantes)

- En Project Overview, registrar una aplicación **Web** si todavía no existe.
- Authentication → Sign-in method → habilitar Google, designar correo de soporte.
- Authentication → Settings → Authorized domains: confirmar `bienestar-cervantes.web.app` y `bienestar-cervantes.firebaseapp.com`.
- En Project Settings → General, copiar el **número del proyecto** (distinto al ID).
- En Google Cloud Console, seleccionar ese mismo proyecto y habilitar **Google Apps Script API**.
- OAuth consent screen / Google Auth Platform: configurar audiencia interna si la institución lo permite, o prueba con únicamente la cuenta autorizada mientras se verifica la aplicación. Configurar todos los alcances reales del script y test users según corresponda. No habilitar acceso externo o público para los datos.

Documentación:
- https://firebase.google.com/docs/auth/web/google-signin
- https://developers.google.com/apps-script/api/how-tos/execute
- https://firebase.google.com/docs/hosting/usage-quotas-pricing

## 2. Crear una copia de la aplicación Apps Script (no cambiar el original)

El repositorio no contiene el servidor completo; en particular faltan getDashboard y algunas funciones desplegadas. Por eso NO reconstruir el servidor desde GitHub. Abrir el proyecto original desde Apps Script, hacer una copia independiente (incluidos todos los archivos y manifest) y confirmar que las funciones están presentes. Copiar manualmente los valores de Propiedades del script necesarias, sin compartirlos ni publicarlos. No copiar/crear disparadores automáticos: las automatizaciones actuales siguen trabajando.

**Antes de probar escrituras, conectar una copia de las planillas de prueba**, incluyendo los IDs codificados en el servidor, o probar únicamente lecturas hasta autorizar la conexión real. No compartir ninguna planilla con "cualquiera con el enlace".

En la copia:

1. Project Settings → Google Cloud Platform (GCP) Project → Change project: ingresar el número del proyecto Firebase. NO hacerlo en el script actual.
2. Agregar `ApiFirebase.gs` de esta rama.
3. En Script Properties, crear `FIREBASE_ALLOWED_EMAILS` con el correo Google del propietario autorizado (solo una cuenta para el piloto; no usar una dirección de alumno).
4. Overview → Project OAuth scopes: copiar todos los alcances exactos.
5. Deploy → New deployment → **API Executable**, con acceso **Only myself / Solo yo**. NO elegir aplicación web ni permitir acceso anónimo. Copiar el ID de esa implementación.
6. Habilitar el acceso a Apps Script API en el panel de Apps Script si Google lo solicita. Autorizar los alcances únicamente para la cuenta del piloto.

El acceso "Solo yo" es el límite de seguridad inicial de Google para las funciones ejecutables. El puente añade una comprobación de cuentas exactas, de usuario activo/efectivo y de operaciones permitidas, pero no sustituye los permisos del ejecutable: una llamada directa a otra función pública de Apps Script puede quedar fuera del puente. Antes de habilitar compañeros, auditar **todas** las funciones públicas (incluidas las que faltan en GitHub), usar acceso restringido y comprobar los permisos individuales de Sheets. No ampliar a todo el dominio sin revisión y autorización.

## 3. Configurar y desplegar (solo tras la copia y permisos)

Desde la rama de migración, con Node.js y Firebase CLI oficiales:

```powershell
git clone -b firebase-migration https://github.com/lucasabraham1996-cmd/dashboard-bienestar.git
cd dashboard-bienestar
```

La configuración cliente del piloto (`firebase/config.pilot.json`) ya contiene el ID de la implementación API de la copia y los tres alcances OAuth informados. Estos valores son públicos por diseño en la interfaz y no son credenciales. No introducir claves privadas, secretos OAuth, credenciales o padrones. Para utilizar otro ejecutable, crear `firebase/config.json` local; no se versiona. La configuración Web de Firebase se obtiene del endpoint reservado del Hosting.

```powershell
node firebase/bridge.test.mjs
node firebase/ApiFirebase.test.mjs
node firebase/build.mjs
npx firebase-tools login
npx firebase-tools hosting:channel:deploy piloto --project bienestar-cervantes
```

**No publicar producción** hasta autenticar el piloto. Si se prueba una preview, verificar el dominio autorizado de Firebase generado para ese canal y las restricciones de OAuth. Después de validar todas las pruebas, publicar explícitamente con:

```powershell
npx firebase-tools deploy --only hosting --project bienestar-cervantes
```

La URL prevista es https://bienestar-cervantes.web.app/. No configurar implementación automática desde `main` ni fusionar esta rama mientras la migración esté en piloto.

## 4. Validación antes de uso real

- Usuario autorizado: login Google y lectura de Retención, Ingresantes, Morosos, Seguimiento, Recupero/Retoma, fichas cruzadas, Casos especiales e Informes. Comparar datos y conteos con el sistema actual.
- Cuenta no autorizada: App Script API debe denegar la consulta; no aparecen registros. Probar petición sin token y token de otra cuenta.
- Confirmar que se conserva la interfaz, filtros, orden, exportación Excel/PDF, copiar lotes, cuadros de diálogo y estados de conexión.
- Escrituras en planillas de prueba: observaciones, estados, casos y seguimientos; verificar usuario, historial, concurrencia y que no se dupliquen.
- Sesión: expiración, reautenticación, cierre y error al cancelar el popup; verificar que no quede información de la sesión anterior.
- Confirmar que la aplicación anterior sigue intacta y los disparadores siguen funcionando, sin doble ejecución.

Pruebas locales incluidas: sintaxis de scripts, generación exacta del HTML, shim, fallas HTTP y lista permitida del puente Apps Script con dobles de prueba. No prueban el OAuth real, los permisos ni las escrituras en Google Sheets; esos puntos requieren la copia desplegada y una cuenta autorizada.
