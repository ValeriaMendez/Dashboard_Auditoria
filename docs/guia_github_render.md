# Guía paso a paso: subir el bot a GitHub y hacerlo correr solo en Render

Esta guía asume que nunca usaste GitHub ni Render. Son dos cosas distintas:

- **GitHub**: donde vive el código (como un Google Drive para código, con historial de cambios).
- **Render**: el "servidor" que de verdad ejecuta el código todos los días, aunque tu laptop esté apagada.

No voy a poder crear las cuentas por ti (necesitan tu correo y verificación), pero apenas las tengas, seguimos juntos con la configuración.

## Parte 1 — Crear tu cuenta de GitHub

1. Entra a [github.com](https://github.com) y haz clic en **Sign up**.
2. Usa tu correo de Entel o uno personal (cualquiera sirve para esto).
3. Elige un plan gratuito (Free) — es más que suficiente para este proyecto.
4. Una vez dentro, haz clic en el botón verde **New** (o el ícono "+" arriba a la derecha → **New repository**).
5. Nombra el repositorio, por ejemplo `entel-audit-bot`.
6. Marca **Private** (para que nadie más lo vea — este código va a tener lógica interna de Entel).
7. No marques ninguna opción de "Add a README" (ya tenemos uno). Clic en **Create repository**.
8. GitHub te va a mostrar comandos para subir código — no te preocupes por escribirlos a mano, en el siguiente paso yo te doy el código ya listo para subir; me avisas y lo subimos juntos (o te paso instrucciones exactas con el nombre real de tu repositorio).

## Parte 2 — Crear tu cuenta de Render

1. Entra a [render.com](https://render.com) y haz clic en **Get Started**.
2. Te conviene registrarte con **"Sign up with GitHub"** (así Render y GitHub quedan conectados automáticamente, sin pasos extra).
3. Autoriza a Render a acceder a tus repositorios de GitHub (puedes limitarlo solo al repo `entel-audit-bot` si prefieres, en vez de "todos").

## Parte 3 — Conectar el repo con Render (Blueprint)

El proyecto ya incluye un archivo `render.yaml` que le dice a Render exactamente qué crear (un "cron job" que corre una vez al día). Esto se llama un **Blueprint**.

1. En Render, clic en **New** → **Blueprint**.
2. Elige el repositorio `entel-audit-bot`.
3. Render va a leer `render.yaml` y proponerte crear un servicio llamado `entel-audit-daily`. Clic en **Apply** / **Create**.
4. Render te va a pedir completar las variables de entorno marcadas como "secretas" en `render.yaml`:
   - `OFSC_URL` → `https://ejemplo.fs.ocs.oraclecloud.com/`
   - `OFSC_USERNAME` → tu usuario de la consola de despacho
   - `OFSC_PASSWORD` → tu contraseña
   
   **Importante**: estas quedan guardadas de forma segura y cifrada dentro de Render, nunca en el código ni en GitHub. Solo tú (con tu login de Render) puedes verlas o cambiarlas.
5. Guarda. Render va a instalar todo lo necesario (Python, librerías, el navegador para el scraper) automáticamente cada vez que se ejecute.

## Parte 4 — Cuándo corre

`render.yaml` ya trae el horario configurado: **18:00 hora de Lima, de lunes a viernes**. Si quieres otra hora, me dices y te doy la línea exacta para cambiar (es un solo número).

## Parte 5 — Antes de confiar en que corra solo

Antes de dejarlo en piloto automático, hay un paso pendiente importante:
**probar el login automático contra el sitio real de OFSC**, porque cada
sitio tiene sus propios botones y nombres de campos, y yo no puedo probarlo
sin tus credenciales ni sin tu autorización explícita en el momento.

Cuando quieras, lo hacemos juntos: yo te doy instrucciones exactas y vamos
ajustando `scraper/download_ofsc.py` hasta que funcione, corriéndolo en modo
visible (`--visible`) para ver qué pasa paso a paso. Recién después de que
funcione bien varias veces seguidas, lo activamos en Render para que corra
solo.

## Resumen de qué haces tú vs. qué hago yo

| Paso | Quién lo hace |
|---|---|
| Crear cuenta de GitHub | **Tú** (necesita tu verificación de correo) |
| Crear cuenta de Render | **Tú** (necesita tu verificación) |
| Subir el código al repo | Yo te lo dejo listo; el primer "subir" lo hacemos juntos paso a paso |
| Configurar el Blueprint en Render | **Tú** haces los clics, yo te digo exactamente cuáles |
| Escribir usuario/contraseña de OFSC en Render | **Tú** (nunca me las compartas por chat — se ponen directo en el panel de Render) |
| Ajustar el scraper con el sitio real | **Los dos**, en una sesión donde puedas ver el navegador de prueba |
| Mantenimiento futuro (cambiar horario, agregar auditor, etc.) | Yo te lo actualizo cuando quieras |
