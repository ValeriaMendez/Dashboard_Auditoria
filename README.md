# Pulse Audit

Dashboard web para planificar y analizar auditorías de calidad en instalaciones de fibra óptica. Reúne la agenda del día, la asignación de auditores por reglas y cercanía, y el seguimiento histórico del cumplimiento.

**[▶ Abrir la demo](https://pulse-audit-dashboard.onrender.com/)**

Proyecto personal de portafolio de [@ValeriaMendez](https://github.com/ValeriaMendez).

> **Demo con datos ficticios.** Los nombres, direcciones, coordenadas, órdenes y resultados son inventados. La información está fija en el 12/12/2026 y no se actualiza.

![Resumen ejecutivo](docs/capturas/resumen.jpg)

## Cómo ver la demo

1. Abre [pulse-audit-dashboard.onrender.com](https://pulse-audit-dashboard.onrender.com/). Si lleva un rato sin visitas, puede tardar cerca de un minuto en cargar.
2. Pulsa **Entrar como visitante**. No hace falta contraseña y el acceso es de solo lectura.

## Qué resuelve

Un equipo de auditoría debe decidir cada día qué instalaciones visitar, quién las visita y a qué técnicos conviene priorizar. Pulse Audit reúne esa decisión en un solo lugar:

- **Planificar:** propone la agenda según desempeño, zona, cupos y distancia.
- **Ajustar:** permite reasignar órdenes y deja un registro de cada cambio.
- **Analizar:** muestra el cumplimiento, los hallazgos críticos y la evolución de cada técnico.

## Funcionalidades

| Estado | Significado |
|---|---|
| ✅ Activa | Se puede usar en la demo como visitante |
| 🔐 Administrador | Funciona, pero requiere una cuenta con permisos. En la demo, los cambios se pierden cuando el servidor se reinicia |
| ⏸️ No disponible | El código está en el repositorio, pero necesita sistemas externos, credenciales o automatizaciones que la demo no tiene |

### Análisis y seguimiento

| Funcionalidad | Estado |
|---|---|
| Resumen ejecutivo con disponibilidad de técnicos, cobertura y calidad | ✅ |
| Filtros por socio, mes, semana, día, técnico y distrito | ✅ |
| Comparación de auditorías por socio, semanal y mensual | ✅ |
| Ranking de técnicos y efectividad por inspector | ✅ |
| Auditorías por distrito, en barras y en mapa | ✅ |
| Cumplimiento por categoría y hallazgos críticos | ✅ |
| Evolución individual de cada técnico | ✅ |
| Resumen del día con calendario mensual | ✅ |
| Exportación de tablas a Excel y de vistas a imagen | ✅ |
| Modo claro y oscuro | ✅ |

### Agenda y asignación

| Funcionalidad | Estado |
|---|---|
| Embudo de órdenes disponibles y línea de tiempo por auditor | ✅ |
| Historial de agendas anteriores | ✅ |
| Mapa de actividades por auditor y turno | ✅ |
| Consulta de las reglas de prioridad de inspectores y supervisores | ✅ |
| Registro de cambios de la agenda | ✅ |
| Reasignación de órdenes, con la distancia de cada opción | 🔐 |
| Bloqueos de agenda por persona y horario | 🔐 |
| Configuración de zonas, restricciones, técnicos nuevos y prioridades | 🔐 |
| Edición y comentarios del resumen del día | 🔐 |
| Motor que genera la asignación diaria en Python | ⏸️ |
| Auditoría de respaldo por inspector | ⏸️ |

### Automatización e integraciones

| Funcionalidad | Estado |
|---|---|
| Descarga de la agenda desde Oracle Field Service con Playwright | ⏸️ |
| Lectura de bases en SharePoint con Microsoft Graph | ⏸️ |
| Proceso diario programado con GitHub Actions | ⏸️ |
| Actualización de estados por la mañana y al mediodía | ⏸️ |
| Botones para actualizar órdenes, auditorías y agenda | ⏸️ |
| Protección de los cambios manuales frente al proceso automático | ⏸️ |
| Respaldo en GitHub de los cambios hechos en el dashboard | ⏸️ |
| Generación de informes de auditoría en Word | ⏸️ |

### Acceso y seguridad

| Funcionalidad | Estado |
|---|---|
| Ingreso como visitante, limitado a lectura desde el servidor | ✅ |
| Roles de administrador, editor y lector | 🔐 |
| Permisos por página y por acción | 🔐 |
| Gestión de usuarios y cierre de todas las sesiones | 🔐 |
| Conteo de visitas con GoatCounter, sin cookies ni datos de usuario | ✅ |
| Contraseñas cifradas con hash y límite de intentos de ingreso | ✅ |

## Capturas

| Asignaciones de hoy | Detalle de cumplimiento |
|---|---|
| ![Asignaciones](docs/capturas/asignaciones.jpg) | ![Detalle](docs/capturas/detalle.jpg) |

| Resumen del día | Criterios de asignación |
|---|---|
| ![Resumen del día](docs/capturas/dia.jpg) | ![Criterios](docs/capturas/criterios.jpg) |

## Cómo decide el motor de asignación

Para los inspectores, el motor sigue este orden:

1. Técnicos con desempeño global bajo, marcados manualmente.
2. Técnicos con cumplimiento menor a 90 % en los dos últimos meses.
3. Técnicos con cumplimiento desde 90 % y menor a 95 %.
4. Técnicos sin auditorías en el mes y, después, los menos auditados.
5. Como última opción, los cinco más auditados del mes anterior.

Dentro de cada nivel prefiere la zona del inspector y desempata por cercanía. Un técnico no se repite el mismo día, y los distritos restringidos nunca se asignan. Los supervisores tienen reglas y cupos propios.

## Tecnología

- **Interfaz:** HTML, CSS y JavaScript, con Chart.js, Leaflet, SheetJS y html2canvas.
- **Servidor:** Python, Flask y Gunicorn.
- **Datos:** pandas, openpyxl y archivos JSON.
- **Automatización:** Playwright, Microsoft Graph y GitHub Actions.
- **Despliegue:** Render.

## Ejecutar en local

Requiere Python 3.10 o posterior.

```bash
git clone https://github.com/ValeriaMendez/Dashboard_Auditoria.git
cd Dashboard_Auditoria
pip install -r requirements-web.txt

export DASHBOARD_USER=admin
export DASHBOARD_PASS=elige-una-clave
python server/app.py
```

En Windows (PowerShell), define las variables con `$env:DASHBOARD_USER="admin"` y `$env:DASHBOARD_PASS="elige-una-clave"`.

Abre `http://localhost:8000`.

## Estructura

```
dashboard_demo/   Interfaz y datos ficticios que publica el servidor
server/           Servidor Flask, usuarios, permisos y API
scripts/          Motor de asignación, preparación de datos e informes
scraper/          Descarga de la agenda y proceso diario
config/           Auditores y supervisores de ejemplo
docs/             Guías, capturas y workflows sin activar
render.yaml       Configuración de despliegue en Render
```
