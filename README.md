# Bot de asignación de auditorías — Entel (NAZCA HOGAR)

> **Versión de demostración para portafolio.** Todos los nombres, direcciones,
> coordenadas, documentos, órdenes y resultados son ficticios. La información no
> se actualiza automáticamente: el dashboard muestra una fecha fija (12/12/2026).

Automatiza la asignación diaria de auditorías de calidad a los 4 auditores,
por cercanía geográfica (turno AM + turno PM), y (fase 2) un dashboard para
visualizar todo.

## Cómo funciona (Fase 1 — ya construida y probada)

```
scraper/download_ofsc.py   ->  export completo del día (~550 columnas)
        |                      [ESQUELETO, falta probar con tus credenciales]
        v
scripts/reduce_export.py   ->  reducido a 8 columnas (igual a tu archivo "reducido")
        |
        v
scripts/assign_auditors.py ->  asigna AM (más cercana al auditor) y
                                PM (más cercana a esa AM) a cada auditor,
                                sin tocar filas que ya tengan auditor asignado
        |
        v
data/output/asignacion_<fecha>.xlsx   (hoja "Actividades" + hoja "Resumen_Asignacion")
```

`scraper/run_daily.py` encadena los 3 pasos — es lo que va a correr el cron
job en Render todos los días a la hora de corte.

## Validado con tus archivos de ejemplo

- `scripts/reduce_export.py` corrido sobre tu export completo (557 columnas,
  27 filas) produce exactamente las mismas 25 filas "pendiente" y las mismas
  8 columnas que tu archivo `..._reducido.xlsx`.
- `scripts/assign_auditors.py` corrido sobre el reducido real: **respeta**
  las filas que ya tenían auditor (Mateo, Bruno, Diego, Lucas — vi que en
  tu archivo cada uno ya tenía exactamente 1 AM + 1 PM asignado a mano, que
  es justo el patrón que pediste) y solo asigna las que quedaban libres.
- Corrí una prueba adicional "de punta a punta": tomé tu archivo, borré
  todos los auditores (para simular un día recién descargado) y usé
  coordenadas de EJEMPLO (no las reales) para Mateo/Bruno/Diego/Lucas.
  El resultado no coincide con tus asignaciones reales — como se espera,
  porque las coordenadas son inventadas. En cuanto me pases las 4
  coordenadas reales, actualizo `config/auditores.json` y el resultado
  debería acercarse mucho a como asignas tú manualmente.

## Qué falta para que corra solo (sin tu laptop)

1. **Coordenadas reales de los 4 auditores** → las pones en `config/auditores.json`.
2. **Probar `scraper/download_ofsc.py` en vivo** con tus credenciales, en modo
   visible primero (`--visible`), para ajustar los selectores del sitio real.
   Esto es lo único que no pude verificar yo mismo (no tengo tus credenciales
   ni debía intentar entrar al sistema sin ese paso contigo).
3. **Cuenta de GitHub + Render** (ver `docs/guia_github_render.md`) — te
   guío paso a paso, las cuentas las creas tú.

## Correr localmente (para probar)

```bash
pip install -r requirements.txt

# 1) reducir un export completo
python scripts/reduce_export.py --entrada export_completo.xlsx --salida reducido.xlsx

# 2) asignar
python scripts/assign_auditors.py --entrada reducido.xlsx --auditores config/auditores.json --salida asignacion.xlsx

# 3) (cuando el scraper esté probado) correr todo el flujo
python scraper/run_daily.py
```

## Estructura del repo

```
config/auditores.json       <- coordenadas de los 4 auditores (EDITAR con datos reales)
scripts/reduce_export.py    <- export completo -> 8 columnas
scripts/assign_auditors.py  <- el motor de asignación por cercanía
scraper/download_ofsc.py    <- login + descarga automática desde OFSC (esqueleto, falta probar)
scraper/run_daily.py        <- corre los 3 pasos, es lo que dispara el cron de Render
dashboard/                  <- (fase 2) dashboard Node.js — pendiente
render.yaml                 <- config de despliegue en Render (cron job)
.env.example                <- copiar a .env con tus credenciales (nunca se sube a GitHub)
docs/guia_github_render.md  <- guía paso a paso para publicar esto sin saber nada de GitHub/Render
```
