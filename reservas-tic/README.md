# Reservas TIC — IES Murillo

Sistema de reserva de espacios tecnológicos (carros de portátiles, aulas TIC, salón de actos…) construido con Google Apps Script y Google Sheets.

---

## Guía de despliegue paso a paso

Esta guía asume que **no tienes experiencia previa** con Google Apps Script. Léela de principio a fin antes de empezar.

---

### Requisitos previos

- Una cuenta de Google Workspace institucional (la del IES, ej. `@murillosevilla.es`).
- Acceso a [Google Drive](https://drive.google.com) y [Google Apps Script](https://script.google.com) con esa cuenta.
- Tener instalado en tu ordenador [Node.js](https://nodejs.org) (versión 18 o superior). Compruébalo abriendo una terminal y escribiendo `node -v`.

---

### Paso 1 — Instalar clasp (la herramienta de despliegue)

`clasp` es la herramienta oficial de Google para subir código de Apps Script desde tu ordenador.

Abre una terminal y escribe:

```bash
npm install -g @google/clasp
```

Luego autentícate con tu cuenta corporativa:

```bash
clasp login
```

Se abrirá el navegador. Inicia sesión con tu cuenta del IES y acepta los permisos. Cuando vuelvas a la terminal verás `Authorization successful.`

---

### Paso 2 — Crear el proyecto de Apps Script

Ve a [script.google.com](https://script.google.com) → **Nuevo proyecto**. Dale un nombre, por ejemplo `Reservas TIC`. Copia la **ID del proyecto** que aparece en la URL:

```
https://script.google.com/home/projects/1BxXXXXXXXXXXXXX/edit
                                         ^^^^^^^^^^^^^^^^
                                         Esta es la ID
```

---

### Paso 3 — Vincular el código local con el proyecto

En la carpeta `reservas-tic` de este repositorio hay un fichero `.clasp.json`. Ábrelo con cualquier editor de texto y reemplaza el valor de `scriptId` con la ID que copiaste en el paso anterior:

```json
{
  "scriptId": "PEGA_AQUÍ_TU_ID",
  "rootDir": "."
}
```

Si el fichero `.clasp.json` no existe, créalo en la carpeta `reservas-tic` con ese contenido.

---

### Paso 4 — Subir el código a Apps Script

Desde la carpeta `reservas-tic`:

```bash
cd reservas-tic
clasp push
```

Verás una lista de ficheros subidos. Si te pide confirmar sobrescribir, escribe `y` y pulsa Enter.

---

### Paso 5 — Inicializar la hoja de cálculo

1. Abre el proyecto en [script.google.com](https://script.google.com).
2. En el menú desplegable de funciones (arriba a la izquierda, donde pone `seleccionar función`), elige **`inicializarSistema`**.
3. Pulsa el botón ▶ **Ejecutar**.
4. La primera vez te pedirá permisos. Pulsa **Revisar permisos** → selecciona tu cuenta → **Avanzado** → **Ir a Reservas TIC (no seguro)** → **Permitir**.
5. Cuando termine, ve a la pestaña **Registros de ejecución** (icono 📋 de la izquierda). Verás la URL de la hoja de cálculo creada y su ID.

> **Importante:** La función `inicializarSistema` debe ejecutarse **una sola vez**. Si la vuelves a ejecutar creará una hoja nueva duplicada.

---

### Paso 6 — Crear el calendario de Google (opcional pero recomendado)

1. En el mismo editor de Apps Script, selecciona la función **`crearCalendarioReservas`** y pulsa ▶.
2. Se creará un calendario llamado `Reservas TIC — IES Murillo` en tu Google Calendar.
3. Las reservas aprobadas aparecerán automáticamente en ese calendario.
4. Puedes compartirlo con el claustro desde Google Calendar → clic derecho sobre el calendario → **Configuración y uso compartido**.

---

### Paso 7 — Desplegar la aplicación web

1. En el editor de Apps Script, haz clic en **Implementar** (botón azul, arriba a la derecha) → **Nueva implementación**.
2. En **Tipo**, selecciona **Aplicación web**.
3. Configura:
   - **Descripción:** `Reservas TIC v1`
   - **Ejecutar como:** `Yo (tu-email@ies.es)` ← MUY IMPORTANTE
   - **Quién tiene acceso:** `Cualquier persona del dominio (tudominio.es)`
4. Pulsa **Implementar**.
5. Copia la **URL de la aplicación web** que aparece. Esa es la dirección que darás a los profesores.

> Si en el futuro modificas el código y vuelves a hacer `clasp push`, debes crear una **nueva implementación** (o actualizar la existente) para que los cambios sean visibles.

---

### Paso 8 — Configurar el sistema

Abre la aplicación web con la URL del paso anterior. Inicia sesión con tu cuenta corporativa.

1. Ve a la pestaña **Admin** → **Configuración**.
2. Rellena:
   - **Email del coordinador TIC:** tu email (recibirás notificaciones de nuevas reservas).
   - **Curso académico:** ej. `2025-2026`.
   - **Inicio y fin de curso.**
3. Pulsa **Guardar configuración**.

---

### Paso 9 — Añadir profesores autorizados

Ve a **Admin** → **Profesores**. Si esta lista está vacía, cualquier cuenta del dominio puede acceder. Para restringir el acceso:

1. Introduce el email y nombre de cada profesor.
2. Pulsa **Agregar**.
3. A partir de ese momento, solo los profesores de esa lista podrán usar la aplicación.

---

### Paso 10 — Verificar los festivos

Ve a **Admin** → **Festivos**. El sistema ya viene con los festivos de Andalucía para el curso 2025-2026. Revisa la lista y ajusta según el calendario de tu IES:

- Añade los días no lectivos del centro (ej. jornadas de formación, viajes de estudios…).
- Elimina los que no correspondan a tu provincia o localidad.

---

### Paso 11 — Compartir la URL con el claustro

Comparte la URL de la aplicación web con los profesores. Pueden añadirla como marcador o acceder directamente desde cualquier navegador con su cuenta corporativa.

---

## Estructura de ficheros

| Fichero | Descripción |
|---|---|
| `Codigo.gs` | Punto de entrada (`doGet`) |
| `Constantes.gs` | Nombres de hojas y estados |
| `Autenticacion.gs` | Login y whitelist de profesores |
| `GestionReservas.gs` | Lógica de reservas, períodos, festivos |
| `GestionEspacios.gs` | CRUD de espacios |
| `GestionCalendario.gs` | Integración con Google Calendar |
| `Administracion.gs` | Panel admin: aprobar, rechazar, festivos, profesores |
| `Notificaciones.gs` | Emails automáticos |
| `ConfiguracionInicial.gs` | Setup inicial (ejecutar una vez) |
| `Utilidades.gs` | Helpers de fecha e ID |
| `Index.html` | Estructura HTML |
| `Estilos.html` | CSS |
| `Aplicacion.html` | JavaScript del cliente |

---

## Actualizar el código tras cambios

```bash
cd reservas-tic
clasp push
```

Luego en el editor de Apps Script: **Implementar** → **Gestionar implementaciones** → edita la implementación existente → **Nueva versión** → **Implementar**.

---

## Solución de problemas frecuentes

**"No autenticado" al abrir la app**
- Asegúrate de que la implementación tiene `Ejecutar como: Yo` y acceso `Dominio`.
- Comprueba que accedes con la cuenta corporativa, no con una personal.

**"ACCESO_DENEGADO"**
- Tu email no está en la lista de profesores autorizados. Pide al administrador que te añada en Admin → Profesores.

**Los cambios en el código no se ven**
- Hay que crear una nueva versión en la implementación (ver sección "Actualizar el código").

**Los eventos no aparecen en Google Calendar**
- Ejecuta `crearCalendarioReservas()` desde el editor si no lo has hecho.
- Comprueba en Admin → Configuración que el estado del calendario muestra ✅.
