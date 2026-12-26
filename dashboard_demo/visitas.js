// Contador de visitas de la demo pública con GoatCounter (sin cookies).
// Envía solo la ruta fija, el título, el ancho de pantalla y el sitio de origen.
// Nunca envía usuarios, parámetros de la URL ni datos del dashboard.
// Para cambiar de cuenta o de dominio, edita solo estas dos líneas.
const VISITAS_CODIGO = 'pulse-audit';                        // <código>.goatcounter.com
const VISITAS_SITIO = 'pulse-audit-dashboard.onrender.com';  // las copias locales o de otros no cuentan

function contarVisita(ruta, titulo, esEvento) {
  try {
    if (location.hostname !== VISITAS_SITIO) return;
    const q = new URLSearchParams({p: ruta, t: titulo, s: screen.width, rnd: Math.random().toString(36).slice(2, 7)});
    if (esEvento) q.set('e', 'true');
    if (navigator.webdriver) q.set('b', '153');  // GoatCounter descarta los navegadores automatizados
    if (document.referrer) {
      const origen = new URL(document.referrer);
      if (origen.hostname !== location.hostname) q.set('r', origen.origin + origen.pathname);
    }
    navigator.sendBeacon('https://' + VISITAS_CODIGO + '.goatcounter.com/count?' + q);
  } catch (_) { /* el contador nunca debe afectar al dashboard */ }
}
