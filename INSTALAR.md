# Instalar Gastos e Ingresos en GitHub Pages

Gastos e Ingresos es una página estática: no se compila y no tiene servidor. GitHub solo sirve los archivos; tus movimientos se guardan cifrados en el móvil y, si quieres, en tu Google Drive.

> **Importante:** en una cuenta gratuita, la web de GitHub Pages es **pública** aunque el repositorio sea privado. Nunca subas `historico.json`, copias `.json`, Excel ni CSV con tus datos. El archivo `.gitignore` ya los bloquea, pero revisa antes de cada subida qué archivos van.

## Paso 1. Subir la app a GitHub

1. Entra en https://github.com/githubmio y crea un repositorio nuevo, por ejemplo `gastos_ingresos`.
2. Sube **solo** estos archivos (desde la web: *Add file → Upload files*):
   `index.html`, `sw.js`, `manifest.webmanifest`, `icon-192.png`, `icon-512.png`, `icon-maskable-512.png`, `apple-touch-icon.png`, `.nojekyll`, `.gitignore`, `INSTALAR.md`, `README.md` y la carpeta **`lib/`** (con `echarts.min.js` y `xlsx.full.min.js`: las librerías de gráficos y Excel van dentro de la app, ya no se descargan de internet).
3. En el repositorio: *Settings → Pages → Build and deployment → Source: Deploy from a branch*, rama `main`, carpeta `/ (root)` → *Save*.
4. A los pocos minutos la app estará en `https://githubmio.github.io/gastos_ingresos/`.

Activa la verificación en dos pasos de tu cuenta de GitHub: quien pueda cambiar el repositorio puede cambiar el código que recibe tu PIN.

## Paso 2. Activar la API de Google Drive

1. Entra en https://console.cloud.google.com y crea un proyecto (o usa el que ya tenías).
2. *APIs y servicios → Biblioteca* → busca **Google Drive API** → **Habilitar**.
3. Espera un par de minutos antes de probar.

## Paso 3. Autorizar la nueva dirección en Google

1. *APIs y servicios → Credenciales* → abre tu **ID de cliente de OAuth** (tipo *Aplicación web*). Si no tienes uno, créalo; si te lo pide, configura antes la *pantalla de consentimiento* y añádete como *usuario de prueba*.
2. En **Orígenes de JavaScript autorizados** añade exactamente:
   `https://githubmio.github.io`
   (sin `/gastos_ingresos` y sin barra final). Mantén también la dirección antigua mientras la sigas usando.
3. Guarda y copia el **ID de cliente** (termina en `.apps.googleusercontent.com`). No necesitas el «secreto de cliente».

Opcional: pega ese ID en `index.html`, en la línea `const CLIENT_ID_FIJO='';`, y así ningún dispositivo tendrá que escribirlo. No es un secreto: solo funciona desde los orígenes que autorizaste.

## Paso 4. Mudarse desde Netlify sin perder nada

Los datos del móvil están ligados a la dirección web: la app de GitHub empieza vacía y los recupera de Drive. Hazlo en este orden.

**En la app antigua (Netlify), en el mismo móvil donde anotas:**

1. Desbloquéala con conexión y pulsa la píldora de arriba o *Ajustes → Google Drive → Sincronizar*. Espera a que diga **«Al día»** y **0 cambios pendientes**. Si hay errores, no sigas hasta resolverlos.
2. Si anotas en más de un dispositivo, repite el paso 1 en cada uno.
3. Copia de seguridad extra: *Ajustes → Datos → Exportar copia*. Guarda ese JSON en tu Drive o en el ordenador, **nunca en GitHub** (va sin cifrar).
4. Apunta el número de movimientos que muestra *Ajustes → Datos* (p. ej. «8.013 movimientos»).

**En la app nueva (GitHub):**

5. Abre `https://githubmio.github.io/gastos_ingresos/`, crea un PIN y elige **Restaurar desde Google Drive**. Escribe el PIN de la app antigua (o el código de recuperación).
6. Comprueba en *Ajustes → Datos* que el número de movimientos coincide con el que apuntaste.
7. Pulsa **Sincronizar** una vez y elige tu cuenta de Gmail: a partir de ahí la app la recuerda.

**Después:**

8. Deja de anotar en Netlify. Si alguna vez anotas en las dos, no se pierde nada: al sincronizar, Drive las une movimiento a movimiento.
9. Cuando lleves unos días usando la de GitHub sin problemas, en la app de Netlify usa *Ajustes → Borrar todo en este móvil* y **borra el sitio de Netlify**. Si allí publicaste el `index.html` original, ese archivo contiene tu histórico sin cifrar y es accesible para cualquiera con la dirección.

## Paso 5. Otras formas de recuperar los datos

- **Importar archivo**: elige `historico.json`, la copia JSON exportada o un Excel de copia (`gastos e ingresos AAAA-MM-DD.xlsx` o los antiguos `Cuentas_AAAA-MM-DD.xlsx`). En el móvil, el selector de archivos permite elegirlos directamente desde Google Drive.
- Instala la app en la pantalla de inicio: en Android, menú ⋮ → *Instalar aplicación*; en iPhone (Safari), Compartir → *Añadir a pantalla de inicio*.

## Sincronización y copias

- **Sincroniza sola**: al abrir la app, al guardar, al volver a ella y cada 5 minutos mientras está abierta.
- **Cuenta de Google recordada**: la primera vez eliges tu Gmail; después no vuelve a preguntar (se cambia en *Ajustes → Cuenta de Google*).
- Google exige renovar el permiso **cada hora**. La app lo renueva al desbloquear o al guardar: verás una ventanita de Google que se abre y se cierra sola. Si el móvil la bloquea, la píldora dirá «Toca para sincronizar»; tus cambios siguen guardados en el móvil y suben en la siguiente sincronización.
- **Copia diaria en Excel (opcional)**: se activa en *Ajustes → Google Drive*. En instalaciones nuevas viene desactivada; si ya la usabas, sigue activada. El Excel **no va cifrado**. Se guarda en la carpeta **«Datos app Gastos Ingresos»** de tu Drive, con el nombre `gastos e ingresos AAAA-MM-DD.xlsx`. Si ya existía una carpeta antigua («DATOS de las APPs» o «Cuentas – copias de seguridad»), se renombra y conserva sus copias.

## Actualizar la app más adelante

Sustituye los archivos cambiados en el repositorio. El móvil recibe la versión nueva la próxima vez que abra la app con conexión. Tus datos no se tocan.

Cada vez que publiques cambios, sube el número de versión en `index.html` (`APP_VERSION` y `APP_DATE`) y en `sw.js` (`VERSION`). Así verás en *Ajustes → Acerca de* qué versión tiene el móvil, y se renuevan las librerías guardadas.

## Probar en el ordenador

```bash
cd gastos_ingresos
python3 -m http.server 8080
# abrir http://localhost:8080 (para usar Drive, autoriza también http://localhost:8080 en el paso 3)
```
