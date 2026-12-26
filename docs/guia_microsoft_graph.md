# Guía: conectar con Microsoft de forma segura (Graph API)

Esto reemplaza cualquier intento de "loguearse por ti" — en su lugar, TÚ te
autenticas directamente con Microsoft (la página oficial de login.microsoftonline.com),
y Microsoft le entrega a la aplicación un permiso (token), nunca tu contraseña.

## Parte 1 — Registrar la aplicación en Azure AD / Microsoft Entra

1. Entra a [portal.azure.com](https://portal.azure.com) con tu cuenta de la empresa.
2. Busca **"Microsoft Entra ID"** (antes "Azure Active Directory") en el buscador de arriba.
3. En el menú izquierdo: **Registros de aplicaciones** (App registrations) → **Nuevo registro**.
4. Nombre: `audit-bot` (o el que quieras).
5. **Tipos de cuenta admitidos**: deja la opción por defecto (solo cuentas de este directorio organizativo).
6. No hace falta URI de redirección para este flujo. Clic en **Registrar**.
7. En la pantalla de resumen de la app, copia y guarda:
   - **Id. de aplicación (cliente)** → esto es `GRAPH_CLIENT_ID`
   - **Id. de directorio (inquilino)** → esto es `GRAPH_TENANT_ID`

## Parte 2 — Habilitar el login por "device code"

1. En el menú izquierdo de la app: **Autenticación** (Authentication).
2. Baja hasta **Flujos de cliente público avanzados** (Allow public client flows) → actívalo en **Sí**.
3. Guarda.

## Parte 3 — Dar permisos de solo lectura de archivos

1. En el menú izquierdo: **Permisos de API** (API permissions) → **Agregar un permiso**.
2. **Microsoft Graph** → **Permisos delegados** (Delegated permissions).
3. Busca y marca:
   - `Files.Read`
   - `Sites.Read.All`
   - `offline_access` (normalmente ya viene por defecto)
4. Clic en **Agregar permisos**.
5. Si ves un botón de **"Conceder consentimiento de administrador"** (Grant admin consent) y tienes permisos para hacerlo, dale clic. Si no lo tienes o no aparece, no pasa nada — cuando hagas el primer login, Microsoft te va a pedir tu propio consentimiento (es tu cuenta, tus archivos).

   **Si en el login te sale un error de "necesitas aprobación del administrador"**: significa que TI de la empresa restringió el consentimiento de usuario para toda la organización. En ese caso hay que pedirle a TI que apruebe estos 3 permisos para esta app — es un paso de 2 minutos de su lado, no requiere que compartan nada contigo.

## Parte 4 — Completar el `.env`

Agrega estas dos líneas a tu archivo `.env` (no al `.env.example`, ese es solo la plantilla):

```
GRAPH_CLIENT_ID=<el Id. de aplicación que copiaste>
GRAPH_TENANT_ID=<el Id. de directorio que copiaste>
```

## Parte 5 — Iniciar sesión (una sola vez)

```bash
pip install -r requirements.txt
python scripts/graph_auth.py
```

Te va a mostrar algo así:

```
Para iniciar sesión, usa un navegador web para abrir la página https://microsoft.com/devicelogin
e ingresa el código ABCD1234 para autenticarte.
```

1. Abres ese link en tu navegador normal.
2. Ingresas el código de 8-9 caracteres.
3. Inicias sesión con tu cuenta de la empresa **directamente en la página de Microsoft** (nunca en un formulario mío).
4. Listo — queda guardada la sesión en `.token_cache.json` (local, en `.gitignore`, nunca se sube a GitHub) para no tener que repetir esto cada vez. Se renueva sola mientras la uses con cierta frecuencia.

## Parte 6 — Descargar el formulario

```bash
python scripts/download_formulario.py --salida data/output/formulario_auditoria.xlsx
```

Esto trae el archivo real (el que está en el OneDrive del equipo, compartido contigo) usando el link que ya tenemos guardado por defecto en el script.

## Parte 7 — También sirve para "Base_OFSC.xlsx"

El mismo script funciona para cualquier archivo compartido por link (no solo el formulario) — solo cambia `--url`:

```bash
python scripts/download_formulario.py --url "%BASE_OFSC_URL%" --salida data/output/base_ofsc.xlsx
```

`Base_OFSC.xlsx` también vive en el OneDrive del equipo (`1_QA/Base OFSC/`), y en tu carpeta local solo hay un acceso directo a él, igual que pasaba con el Formulario.

## ¿Por qué esto sí es seguro y lo otro no?

| | Login que intenté por navegador / .env | Este flujo (Graph + device code) |
|---|---|---|
| ¿Quién escribe tu contraseña? | Yo la habría escrito (prohibido) | Tú, directo en la página oficial de Microsoft |
| ¿Dónde pasa tu contraseña? | Por un campo que yo controlo | Nunca sale de la página de Microsoft |
| ¿Qué queda guardado? | Tu contraseña en texto plano | Un token de acceso limitado (revocable en cualquier momento desde tu cuenta Microsoft) |
