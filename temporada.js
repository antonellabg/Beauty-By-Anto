/* =========================================================
   Beauty By Anto — interruptores de temporada

   ✏️  Cambiá true / false y subí este archivo. Nada más.
   ========================================================= */

window.BBA_TEMPORADA = {
  navidad: true,        // logo navideño, guirnalda, nieve y calendario de adviento
  mostrarCombos: false, // false = oculta la sección "Combos" y el link del menú
};

/* ---------- de acá para abajo no hace falta tocar nada ---------- */
(function () {
  var T = window.BBA_TEMPORADA;
  var html = document.documentElement;
  if (T.navidad) html.classList.add('navidad');
  if (!T.mostrarCombos) html.classList.add('sin-combos');

  // Nieve suave en todo el sitio (no en la pantalla de pago, ni si la
  // persona pidió menos animaciones en su celu/compu).
  if (!T.navidad) return;
  document.addEventListener('DOMContentLoaded', function () {
    if (document.body.hasAttribute('data-sin-nieve')) return;
    if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    var capa = document.createElement('div');
    capa.className = 'bba-nieve';
    capa.setAttribute('aria-hidden', 'true');
    var n = window.innerWidth < 700 ? 14 : 24;
    for (var i = 0; i < n; i++) {
      var f = document.createElement('span');
      var dur = 12 + Math.random() * 14;
      var size = 3 + Math.random() * 4;
      f.style.left = (Math.random() * 100) + '%';
      f.style.width = f.style.height = size + 'px';
      f.style.opacity = (0.35 + Math.random() * 0.45).toFixed(2);
      f.style.animationDuration = dur + 's';
      f.style.animationDelay = (-Math.random() * dur) + 's';
      f.style.setProperty('--x', (Math.random() * 60 - 30).toFixed(0) + 'px');
      capa.appendChild(f);
    }
    document.body.appendChild(capa);
  });
})();
