# Instalar Cuentas en GitHub Pages

Cuentas es una página estática: no se compila y no tiene servidor. GitHub solo sirve los archivos; tus movimientos se guardan cifrados en el móvil y, si quieres, en tu Google Drive.

> **Importante:** en una cuenta gratuita, la web de GitHub Pages es **pública** aunque el repositorio sea privado. Nunca subas `historico.json`, copias `.json`, Excel ni CSV con tus datos. El archivo `.gitignore` ya los bloquea, pero revisa antes de cada subida qué archivos van.

## Paso 1. Subir la app a GitHub

1. Entra en https://github.com/githubmio y crea un repositorio nuevo, por ejemplo `cuentas`.
2. Sube **solo** estos archivos (desde la web: *Add file → Upload files*):
   `index.html`, `sw.js`, `manifest.webmanifest`, `icon-192.png`, `icon-512.png`, `icon-maskable-512.png`, `apple-touch-icon.png`, `.nojekyll`, `.gitignore`, `INSTALAR.md`, `README.md`.
3. En el repositorio: *Settings → Pages → Build and deployment → Source: Deploy from a branch*, rama `main`, carpeta `/ (root)` → *Save*.
4. A los pocos minutos la app estará en `https://githubmio.github.io/cuentas/`.

Activa la verificación en dos pasos de tu cuenta de GitHub: quien pueda cambiar el repositorio puede cambiar el código que recibe tu PIN.

## Paso 2. Activar la API de Google Drive

1. Entra en https://console.cloud.google.com y crea un proyecto (o usa el que ya tenías).
2. *APIs y servicios → Biblioteca* → busca **Google Drive API** → **Habilitar**.
3. Espera un par de minutos antes de probar.

## Paso 3. Autorizar la nueva dirección en Google

1. *APIs y servicios → Credenciales* → abre tu **ID de cliente de OAuth** (tipo *Aplicación web*). Si no tienes uno, créalo; si te lo pide, configura antes la *pantalla de consentimiento* y añádete como *usuario de prueba*.
2. En **Orígenes de JavaScript autorizados** añade exactamente:
   `https://githubmio.github.io`
   (sin `/cuentas` y sin barra final). Mantén también la dirección antigua mientras la sigas usando.
3. Guarda y copia el **ID de cliente** (termina en `.apps.googleusercontent.com`). No necesitas el «secreto de cliente».

Opcional: pega ese ID en `index.html`, en la línea `const CLIENT_ID_FIJO='';`, y así ningún dispositivo tendrá que escribirlo. No es un secreto: solo funciona desde los orígenes que autorizaste.

## Paso 4. Antes de cambiar de dirección: asegura tus datos

Los datos del móvil están ligados a la dirección web donde abres la app. Al pasar a GitHub, el móvil empieza de cero, así que primero comprueba en la app **antigua**:

- *Ajustes → Google Drive → Sincronizar*: debe quedar «Al día». Así la copia cifrada `cuentas.vault.json` está en tu Drive.
- Recuerda tu **PIN** o ten a mano tu **código de recuperación**.

## Paso 5. Abrir la app nueva y recuperar los datos

1. Abre `https://githubmio.github.io/cuentas/` en el móvil y crea un PIN.
2. En «Carga tus datos», elige una opción:
   - **Restaurar desde Google Drive**: pega el Client ID si te lo pide, inicia sesión y escribe el PIN con el que se guardó la copia (o tu código de recuperación). Recupera todo: movimientos, configuración y saldos. Desde ese momento el PIN de este móvil pasa a ser el de la copia.
   - **Importar archivo**: elige `historico.json` o un Excel de copia (`Cuentas_AAAA-MM-DD.xlsx`). En el móvil, el selector de archivos permite elegirlos directamente desde Google Drive.
3. Instálala en la pantalla de inicio: en Android, menú ⋮ → *Instalar aplicación*; en iPhone (Safari), Compartir → *Añadir a pantalla de inicio*.

## Actualizar la app más adelante

Sustituye `index.html` en el repositorio. El móvil recibe la versión nueva la próxima vez que abra la app con conexión. Tus datos no se tocan.

## Probar en el ordenador

```bash
cd cuentas
python3 -m http.server 8080
# abrir http://localhost:8080 (para usar Drive, autoriza también http://localhost:8080 en el paso 3)
```
