# Salesianos Formosa Basquet · Sitio + Aportes + Administración
**Frontend:** páginas estáticas (GitHub Pages, gratis) · **Backend:** Google Apps Script · **Base de datos:** Google Sheets · **Comprobantes:** Google Drive (carpeta privada)

```
index.html          sitio público          aportes/   registro y aportes de jugadores
admin/              panel de administración (login)   config.js  ← única dirección a completar
apps-script/Code.gs backend (se pega en Apps Script)   CNAME     salesianosbasquetformosa.com
```

## Paso 1 · Crear el Google Sheet y pegar el backend
1. Entrá a `sheets.google.com` con la cuenta de Google **del club** y creá una hoja nueva: *Salesianos Formosa Basquet - Sistema*.
2. Menú **Extensiones → Apps Script**. Borrá el código que aparece y pegá todo el contenido de `apps-script/Code.gs`. Guardá (ícono del disquete) y poné un nombre al proyecto.
3. (Opcional) En ⚙ **Configuración del proyecto** activá *Mostrar el archivo appsscript.json* y reemplazá su contenido por el de `apps-script/appsscript.json` (zona horaria de Argentina).

## Paso 2 · Configurar el sistema (una sola vez)
1. Volvé a la hoja y **recargá la página**: aparece el menú **Salesianos**.
2. **Salesianos → 1) Configurar sistema**. Google pide permisos: *Revisar permisos* → elegí tu cuenta → si dice "Google no ha verificado esta app", tocá **Configuración avanzada → Ir a (nombre del proyecto)**. Es normal: el script es tuyo.
3. Se crean las hojas (Jugadores, Pagos, etc.), la carpeta privada de comprobantes en tu Drive y el recordatorio mensual.

## Paso 3 · Crear el administrador
**Salesianos → 2) Crear o cambiar administrador**: usuario (ej. `tesorero`), nombre y contraseña de **al menos 10 caracteres** (escribila en privado; usá una larga). Podés repetirlo para cambiar una contraseña.

## Paso 4 · Publicar el backend como aplicación web
1. En Apps Script: **Implementar → Nueva implementación → ⚙ Aplicación web**.
2. *Ejecutar como*: **Yo**. *Quién tiene acceso*: **Cualquier persona**. **Implementar**.
3. Copiá la **URL de la aplicación web** (termina en `/exec`).
> Cada vez que cambies `Code.gs`, hay que ir a **Implementar → Administrar implementaciones → ✏ → Versión: Nueva versión → Implementar**. La URL no cambia.

## Paso 5 · Conectar las páginas
Abrí `config.js` y pegá la URL entre las comillas: `window.GAS_URL = 'https://script.google.com/macros/s/.../exec';`

## Paso 6 · Publicar con GitHub Pages y tu dominio
1. En GitHub creá un repositorio (puede ser público: **no contiene datos**, solo código) y subí **todo el contenido de esta carpeta** a la raíz (con GitHub Desktop: *Add local repository → Publish*).
2. **Settings → Pages → Source: Deploy from a branch → `main` / `(root)`**. En *Custom domain* escribí `salesianosbasquetformosa.com` y activá **Enforce HTTPS** cuando aparezca.
3. En el panel DNS del dominio: cuatro registros **A** para `@` → `185.199.108.153`, `185.199.109.153`, `185.199.110.153`, `185.199.111.153` y un **CNAME** `www` → `TU-USUARIO.github.io` (confirmá estos valores en la documentación de GitHub Pages). Puede demorar un rato.

## Paso 7 · Primer ingreso
Entrá a `https://salesianosbasquetformosa.com/admin/` con tu usuario.
1. **Configuración:** cargá titular, alias y CBU (el sistema empieza vacío), el período de inicio y el importe máximo.
2. **Categorías:** revisá las categorías y subcategorías.
3. **Importar:** descargá la plantilla Excel, completala y subila para cargar jugadores y meses ya pagados.
4. Probá un aporte con un jugador de prueba desde `/aportes/` y confirmalo en **Comprobantes**. Después eliminá el jugador de prueba.

## Seguridad: lo que tenés que saber
- **El Google Sheet es la base de datos:** compartilo **solo** con quienes administran. Quien lo abra ve DNI, WhatsApp y emails. No lo publiques ni lo compartas con "cualquiera con el enlace".
- Los comprobantes quedan en una carpeta de Drive privada; solo se ven desde el panel con sesión iniciada.
- Las sesiones duran 8 horas. Tras 8 contraseñas incorrectas, ese usuario se bloquea 15 minutos. Al cambiar una contraseña se cierran las sesiones anteriores.
- Las contraseñas se guardan con hash SHA-256 salado e iterado. Es más débil que los sistemas especializados (bcrypt): usá **contraseñas largas y únicas**.
- Apps Script no ve la IP de quien consulta, por eso los límites de intentos son por DNI/usuario y no por IP. Tampoco se puede limitar el panel por IP: queda protegido solo por usuario y contraseña.
- El registro público no tiene CAPTCHA: revisá de vez en cuando la hoja *Jugadores* por registros falsos.
- **Copias de seguridad:** una vez por mes, en el Sheet: **Archivo → Hacer una copia**, y guardala en otro lugar. Google también guarda el historial de versiones (*Archivo → Historial de versiones*).
- Si vas a recibir datos de jugadores, tené un aviso de privacidad y pedí solo lo necesario.

## Límites de Google (gratis)
- Los emails de recordatorio usan tu cuenta de Google: hay un tope diario (en cuentas gratuitas, alrededor de 100 por día).
- Apps Script tiene cuotas diarias y cada consulta tarda uno o dos segundos. Para un club alcanza de sobra.

## Problemas frecuentes
| Síntoma | Qué hacer |
|---|---|
| No aparece el menú **Salesianos** en la hoja | 1) Recargá la hoja (F5) y esperá unos segundos: el menú queda **al final de la barra, después de "Ayuda"**. 2) El script debe haberse abierto desde **esa** hoja (Extensiones > Apps Script), no desde script.google.com. 3) Si sigue sin aparecer: en Apps Script elegí la función `onOpen` y tocá **Ejecutar** (con la hoja abierta en otra pestaña) y recargá la hoja. 4) Sin menú, igual podés seguir: editá usuario y clave dentro de la función `crearAdministradorManual`, ejecutala una vez y borrá la clave del código. |
| "Falta configurar la dirección de Apps Script" | Pegá la URL en `config.js` y volvé a subir el archivo. |
| "No se pudo conectar con el servidor" | La implementación debe estar en *Cualquier persona* y la URL debe terminar en `/exec`. |
| "Falta la hoja ..." | Ejecutá *Salesianos → 1) Configurar sistema*. |
| Cambié `Code.gs` y no se nota | Creá una **Nueva versión** de la implementación (Paso 4). |
| "Usuario o contraseña incorrectos" | Repetí *2) Crear o cambiar administrador* para fijar una contraseña nueva. |
| "Demasiados intentos" | Esperá 15 minutos. |
| No salen recordatorios | Verificá que los jugadores tengan email y que no hayas llegado al tope diario de Google. |
