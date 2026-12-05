/* =========================================================
   Beauty By Anto — Calendario de Adviento (casita de muñecas)

   ✏️  LO ÚNICO QUE NECESITÁS TOCAR ESTÁ EN ESTE BLOQUE  ✏️
   ========================================================= */

const ADVIENTO = {
  // true = se muestra la casita · false = desaparece del sitio
  activo: true,

  año: 2026,

  // Regalo de cada ventanita. Cada regalo vale SOLO en su día.
  // Campos posibles:
  //   titulo:    texto grande                                   (obligatorio)
  //   texto:     descripción                                    (obligatorio)
  //   imagen:    la placa que subís a Instagram                 (opcional)
  //   descuento: pesos que se descuentan en el carrito ese día  (opcional)
  //   codigo:    cupón para copiar                              (opcional)
  //   boton:     { texto: "...", link: "productos.html" }       (opcional)
  // Si un día no está cargado, se muestra el mensaje "sorpresa" de abajo.
  regalos: {
    3: {
      titulo: "Voucher de $5000",
      texto: "Con tu compra de hoy te regalamos $5000 para gastar en lo que más te guste de nuestra web. Sin mínimo de compra.",
      imagen: "adviento-dia3-v1.jpg",
      descuento: 5000,
      boton: { texto: "Ir a elegir mis productos", link: "productos.html?cat=todos" },
    },
    // El 5 se abre el beneficio que ganó la votación del 4 (se calcula solo)
    5: { votado: true, imagen: "adviento-dia5-v1.jpg", boton: { texto: "Ir a la tienda", link: "productos.html?cat=todos" } },
  },

  // Encuesta: ese día se vota tocando el buzón (o su ventanita).
  // Cada persona vota una sola vez, y solo ese día.
  encuesta: {
    dia: 4,
    titulo: "Vos elegís el próximo beneficio",
    texto: "El más votado se aplica el 5 de diciembre. Elegí tu favorito:",
    imagen: "adviento-dia4-v1.jpg",
    opciones: [
      { id: "2x1", texto: "2x1 en productos seleccionados" },
      { id: "20off", texto: "20% OFF en productos seleccionados" },
      { id: "envio", texto: "Envío gratis en tu compra" },
      { id: "sorpresa", texto: "Un regalo sorpresa con tu compra" },
    ],
    nota: "También podés votar por comentarios o por historias en Instagram ♡",
  },

  // Mensaje para los días que todavía no tienen regalo cargado
  sorpresa: {
    titulo: "Hoy hay sorpresa",
    texto: "Tu regalo de hoy ya está listo ✨ Seguinos en Instagram para descubrir qué trae esta ventanita.",
  },

  // La puerta del 25
  navidad: {
    titulo: "¡Feliz Navidad!",
    texto: "Gracias por abrir cada ventanita conmigo. Que esta Navidad venga llena de cosas lindas, para adentro y para afuera.",
  },
};

/* =========================================================
   De acá para abajo no hace falta tocar nada
   ========================================================= */
(function () {
  if (!ADVIENTO.activo) return;
  if (window.BBA_TEMPORADA && window.BBA_TEMPORADA.navidad === false) return;
  const root = document.getElementById('adviento');
  if (!root) return;

  const TZ = 'America/Argentina/Buenos_Aires';
  const FILAS = [
    [14, 6, 21, 9],
    [4, 17, 11, 23],
    [19, 3, 24, 12],
    [7, 8, 15, 20],
    [22, 10, 5, 18],
  ];
  const KEY = 'bba-adviento-' + ADVIENTO.año;
  const pad = (n) => String(n).padStart(2, '0');
  const ENC = ADVIENTO.encuesta && ADVIENTO.encuesta.dia ? ADVIENTO.encuesta : null;

  /* ---------- fecha (hora Argentina, tomada del servidor) ----------
     Se usa la hora del servidor de Firebase y no la de la compu/celu,
     así nadie desbloquea ventanas cambiando la fecha del dispositivo. */
  const fmt = (d) => new Intl.DateTimeFormat('en-CA', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit' }).format(d);
  async function horaServidor() {
    if (location.protocol === 'file:') return new Date();
    try {
      const ctrl = new AbortController();
      const t = setTimeout(() => ctrl.abort(), 3000);
      const r = await fetch(location.origin + '/?_t=' + Date.now(), { method: 'HEAD', cache: 'no-store', signal: ctrl.signal });
      clearTimeout(t);
      const h = r.headers.get('date');
      if (h && !isNaN(Date.parse(h))) return new Date(h);
    } catch (e) {}
    return new Date();
  }
  // Simular una fecha (?adviento=2026-12-10) solo se puede en la compu o
  // con la cuenta de Anto iniciada. Es solo para mirar: los votos y los
  // descuentos los vuelve a validar el servidor con la fecha real.
  const ADMINS = ['antobranda07@gmail.com', 'beauty.by.anto.makeup@gmail.com'];
  function esAdminLocal() {
    try { const s = JSON.parse(localStorage.getItem('bbaSession') || 'null'); return !!(s && ADMINS.includes(s.email)); } catch (e) { return false; }
  }
  function fechaDePrueba() {
    const local = location.protocol === 'file:' || /^(localhost|127\.0\.0\.1)$/.test(location.hostname);
    if (!local && !esAdminLocal()) return null;
    const q = new URLSearchParams(location.search).get('adviento');
    return q && /^\d{4}-\d{2}-\d{2}$/.test(q) ? q : null;
  }

  let HOY = fmt(new Date());
  let HOY_REAL = HOY;
  const fechaDe = (d) => `${ADVIENTO.año}-12-${pad(d)}`;
  const abierto = (d) => HOY >= fechaDe(d);
  const esHoy = (d) => HOY === fechaDe(d);

  /* ---------- ventanitas ya abiertas (por visitante) ---------- */
  let vistos = [];
  try { vistos = JSON.parse(localStorage.getItem(KEY) || '[]'); } catch (e) {}
  const guardar = () => { try { localStorage.setItem(KEY, JSON.stringify(vistos)); } catch (e) {} };

  /* ---------- regalo activado (para el carrito) ---------- */
  const KEY_REGALO = KEY + '-regalo';
  function activarRegalo(d) {
    const r = ADVIENTO.regalos[d];
    if (!r || !(r.descuento || r.votado) || HOY_REAL !== fechaDe(d)) return false;
    // La pantalla de pago vuelve a calcular el beneficio por su cuenta
    // (con la fecha del servidor); acá solo queda anotado que se abrió.
    try { localStorage.setItem(KEY_REGALO, JSON.stringify({ dia: d, fecha: fechaDe(d), monto: r.descuento || 0 })); } catch (e) {}
    window.dispatchEvent(new CustomEvent('bba-adviento-regalo'));
    return true;
  }
  // El carrito pregunta acá si hay un descuento válido HOY.
  window.BBA_ADVIENTO = {
    descuentoDeHoy() {
      try {
        const g = JSON.parse(localStorage.getItem(KEY_REGALO) || 'null');
        if (g && g.fecha === HOY_REAL && g.monto > 0) {
          return { dia: g.dia, monto: g.monto, etiqueta: `Calendario de adviento · ${g.dia}/12` };
        }
      } catch (e) {}
      return null;
    },
    listo: null, // promesa: se resuelve cuando ya se sabe la fecha real
  };

  window.BBA_ADVIENTO.listo = (async () => {
    const real = await horaServidor();
    HOY_REAL = fechaDePrueba() || fmt(real); // la fecha de prueba solo existe en la compu
    HOY = HOY_REAL;
    await cargarBeneficios();
    iniciar();
  })();

  function cargarBeneficios() {
    if (window.BBA_BENEFICIOS_ADVIENTO) return Promise.resolve();
    return new Promise((res) => {
      const sc = document.createElement('script');
      sc.src = 'adviento-beneficios.js?v=1';
      sc.onload = sc.onerror = () => res();
      document.head.appendChild(sc);
    });
  }

  function iniciar() {
  /* ---------- dibujos ---------- */
  const tulipan = (w = 40) => `
    <svg viewBox="0 0 40 62" width="${w}" aria-hidden="true">
      <path d="M20 30 C20 42 19 50 20 60" stroke="#7f9a63" stroke-width="2.2" fill="none" stroke-linecap="round"/>
      <path d="M20 52 C12 48 7 40 8 33 C15 37 19 44 20 52Z" fill="#9bb07a"/>
      <path d="M20 47 C27 43 32 36 31 30 C25 33 21 40 20 47Z" fill="#87a06a"/>
      <path d="M9 13 C9 26 13 32 20 32 C27 32 31 26 31 13 L25.5 19 L20 9 L14.5 19 Z" fill="#f26c92"/>
      <path d="M20 9 C15.5 15 15.5 26 20 32 C24.5 26 24.5 15 20 9Z" fill="#ff9dbc"/>
      <path d="M33 6 l1.2 3 3 1.2 -3 1.2 -1.2 3 -1.2 -3 -3 -1.2 3 -1.2z" fill="#c7a450"/>
    </svg>`;

  const jardinera = `
    <svg viewBox="0 0 130 34" preserveAspectRatio="none" aria-hidden="true">
      <g fill="#9bb07a">${[8,20,32,44,56,68,80,92,104,116,124].map((x,i)=>`<circle cx="${x}" cy="${10+(i%2)*2}" r="${7+(i%3)}"/>`).join('')}</g>
      <g fill="#7f9a63" opacity=".6">${[14,38,62,86,110].map(x=>`<circle cx="${x}" cy="13" r="4"/>`).join('')}</g>
      ${[[12,'#fff'],[30,'#ff9dbc'],[48,'#efd27e'],[66,'#fff'],[84,'#ff9dbc'],[102,'#fff'],[118,'#e3157f']].map(([x,c])=>`<circle cx="${x}" cy="8" r="4.2" fill="${c}" stroke="#fff" stroke-width="1"/>`).join('')}
      <rect x="2" y="15" width="126" height="17" rx="3" fill="#fffafb"/>
      <g fill="#f9a9c0">${[10,30,50,76,96,116].map(x=>`<path d="M${x} 21 h12 l-3 5 h-12z"/>`).join('')}</g>
      <path d="M65 22 l-9 -5 v10z M65 22 l9 -5 v10z" fill="#f26c92"/><circle cx="65" cy="22" r="2.4" fill="#e3157f"/>
      <path d="M63 23 l-3 8 M67 23 l3 8" stroke="#f26c92" stroke-width="2" stroke-linecap="round"/>
    </svg>`;

  const buhardilla = `
    <svg viewBox="0 0 140 44" aria-hidden="true">
      <defs><pattern id="adv-st" width="10" height="10" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="10" height="10" fill="#fff"/><rect width="5" height="10" fill="#f48cab"/></pattern></defs>
      <path d="M6 42 L70 4 L134 42" fill="none" stroke="url(#adv-st)" stroke-width="10" stroke-linejoin="round" stroke-linecap="round"/>
      <path d="M22 40 L70 12 L118 40Z" fill="#fff6ef"/>
      <path d="M40 9 Q70 -6 100 9 Q90 14 70 8 Q50 14 40 9Z" fill="#fff"/>
    </svg>`;

  function guirnalda(n = 2) {
    const W = 410 * n, swags = Array.from({ length: n }, (_, i) => [i * 410, (i + 1) * 410]);
    let baubles = '';
    const cols = ['#e3157f', '#fff', '#efd27e', '#ff9dbc', '#fff'];
    swags.forEach(([a, b], s) => {
      for (let i = 1; i < 10; i++) {
        const t = i / 10, x = a + (b - a) * t, y = 8 + 40 * 4 * t * (1 - t) * 0.92;
        baubles += `<circle cx="${x}" cy="${y + 5}" r="5.5" fill="${cols[(i + s) % cols.length]}" stroke="#fff" stroke-width="1.2"/>`;
      }
    });
    const bow = (x) => `<g transform="translate(${x} 9)"><path d="M0 0 l-12 -7 v14z M0 0 l12 -7 v14z" fill="#f26c92"/><circle r="3.4" fill="#e3157f"/><path d="M-2 2 l-5 12 M2 2 l5 12" stroke="#f26c92" stroke-width="3" stroke-linecap="round"/></g>`;
    return `
      <svg viewBox="0 0 ${W} 54" aria-hidden="true">
        <path d="${swags.map(([a, b], i) => (i ? '' : `M${a} 8 `) + `Q${a + 205} 82 ${b} 8`).join(' ')}" fill="none" stroke="#9bb07a" stroke-width="13" stroke-linecap="round"/>
        <path d="${swags.map(([a, b], i) => (i ? '' : `M${a} 8 `) + `Q${a + 205} 82 ${b} 8`).join(' ')}" fill="none" stroke="#7f9a63" stroke-width="6" stroke-dasharray="2 9" stroke-linecap="round"/>
        ${baubles}${swags.map(([a]) => bow(a === 0 ? 6 : a)).join('')}${bow(W - 6)}
      </svg>`;
  }

  const frontis = `
    <svg viewBox="0 0 260 90" aria-hidden="true">
      <defs><pattern id="adv-st2" width="12" height="12" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="12" height="12" fill="#fff"/><rect width="6" height="12" fill="#f48cab"/></pattern></defs>
      <path d="M8 88 L130 10 L252 88Z" fill="#fff8f4"/>
      <path d="M8 88 L130 10 L252 88" fill="none" stroke="url(#adv-st2)" stroke-width="11" stroke-linejoin="round" stroke-linecap="round"/>
      <circle cx="130" cy="58" r="27" fill="#f9b3c6" stroke="#c7a450" stroke-width="3.5"/>
      <circle cx="130" cy="58" r="21" fill="none" stroke="#fff" stroke-width="1.2" opacity=".8"/>
      <g transform="translate(117 37) scale(.66)">
        <path d="M20 30 C20 42 19 50 20 60" stroke="#fff" stroke-width="2.6" fill="none"/>
        <path d="M20 52 C12 48 7 40 8 33 C15 37 19 44 20 52Z M20 47 C27 43 32 36 31 30 C25 33 21 40 20 47Z" fill="#fff" opacity=".9"/>
        <path d="M9 13 C9 26 13 32 20 32 C27 32 31 26 31 13 L25.5 19 L20 9 L14.5 19 Z" fill="#fff"/>
      </g>
    </svg>`;

  const toldo = `
    <svg viewBox="0 0 200 50" preserveAspectRatio="none" aria-hidden="true">
      <rect x="0" y="6" width="200" height="26" fill="#fff"/>
      ${Array.from({ length: 10 }, (_, i) => `<rect x="${i * 20}" y="6" width="10" height="26" fill="#f48cab"/>`).join('')}
      ${Array.from({ length: 10 }, (_, i) => `<path d="M${i * 20} 32 a10 10 0 0 0 20 0z" fill="${i % 2 ? '#fff' : '#f48cab'}"/>`).join('')}
      <rect x="-2" y="0" width="204" height="8" rx="4" fill="#fff"/>
    </svg>`;

  const corona = `
    <svg viewBox="0 0 100 100" aria-hidden="true">
      <g fill="#9bb07a">${Array.from({ length: 18 }, (_, i) => { const a = i / 18 * Math.PI * 2; return `<circle cx="${50 + 32 * Math.cos(a)}" cy="${50 + 32 * Math.sin(a)}" r="11"/>`; }).join('')}</g>
      <g fill="#7f9a63">${Array.from({ length: 12 }, (_, i) => { const a = i / 12 * Math.PI * 2 + .2; return `<circle cx="${50 + 36 * Math.cos(a)}" cy="${50 + 36 * Math.sin(a)}" r="5"/>`; }).join('')}</g>
      ${Array.from({ length: 9 }, (_, i) => { const a = i / 9 * Math.PI * 2 + .4; const c = ['#e3157f', '#fff', '#efd27e'][i % 3]; return `<circle cx="${50 + 31 * Math.cos(a)}" cy="${50 + 31 * Math.sin(a)}" r="4.2" fill="${c}" stroke="#fff" stroke-width="1"/>`; }).join('')}
      <circle cx="50" cy="50" r="21" fill="#fffafb"/>
      <text x="50" y="58" text-anchor="middle" font-family="'DM Serif Display', Georgia, serif" font-style="italic" font-size="23" fill="#e3157f">25</text>
      <g transform="translate(50 84)"><path d="M0 0 l-13 -8 v16z M0 0 l13 -8 v16z" fill="#f26c92"/><circle r="4" fill="#e3157f"/></g>
    </svg>`;

  const baston = `
    <svg class="adv-cane-svg" viewBox="0 0 34 150" width="100%" height="100%" aria-hidden="true">
      <defs><pattern id="adv-cane" width="12" height="12" patternUnits="userSpaceOnUse" patternTransform="rotate(40)"><rect width="12" height="12" fill="#fff"/><rect width="5" height="12" fill="#ee3f7b"/></pattern></defs>
      <path d="M22 148 V26 a10 10 0 0 0 -20 0" fill="none" stroke="url(#adv-cane)" stroke-width="9" stroke-linecap="round"/>
    </svg>`;

  const arbol = (seed) => `
    <svg viewBox="0 0 120 170" aria-hidden="true">
      <rect x="54" y="146" width="12" height="18" rx="2" fill="#d99aa9"/>
      <path d="M60 18 L104 74 H16Z" fill="#fbb6c9"/>
      <path d="M60 52 L112 116 H8Z" fill="#f9a3bb"/>
      <path d="M60 88 L118 150 H2Z" fill="#f48cab"/>
      <path d="M16 74 q11 -7 22 0 q11 -7 22 0 q11 -7 22 0 q11 -7 22 0" fill="none" stroke="#fff" stroke-width="5" stroke-linecap="round"/>
      <path d="M8 116 q13 -8 26 0 q13 -8 26 0 q13 -8 26 0 q13 -8 26 0" fill="none" stroke="#fff" stroke-width="5" stroke-linecap="round"/>
      <path d="M2 150 q14.5 -9 29 0 q14.5 -9 29 0 q14.5 -9 29 0 q14.5 -9 29 0" fill="none" stroke="#fff" stroke-width="6" stroke-linecap="round"/>
      ${[[48, 62], [74, 66], [36, 104], [62, 96], [88, 108], [26, 140], [52, 132], [80, 138], [100, 142]].map(([x, y], i) => `<circle cx="${x + seed}" cy="${y}" r="3.6" fill="${['#e3157f', '#fff', '#efd27e'][(i + seed) % 3]}"/>`).join('')}
      <path d="M60 4 l3.2 7 7.6 .8 -5.7 5.1 1.6 7.5 -6.7 -3.9 -6.7 3.9 1.6 -7.5 -5.7 -5.1 7.6 -.8z" fill="#efc65a" stroke="#c7a450" stroke-width="1"/>
    </svg>`;

  const regalo = (a, b) => `
    <svg viewBox="0 0 60 52" aria-hidden="true">
      <rect x="4" y="18" width="52" height="32" rx="3" fill="${a}"/>
      <rect x="1" y="12" width="58" height="10" rx="3" fill="${a}"/>
      <rect x="26" y="12" width="8" height="38" fill="${b}"/>
      <path d="M30 12 C20 0 10 6 18 12Z M30 12 C40 0 50 6 42 12Z" fill="${b}"/>
    </svg>`;


  const arbolBase = (seed) => arbol(seed).replace(/^\s*<svg[^>]*>/, '').replace(/<\/svg>\s*$/, '');
  const tulipanG = tulipan().replace(/^\s*<svg[^>]*>/, '').replace(/<\/svg>\s*$/, '');
  const calle = `
    <svg viewBox="0 0 320 270" aria-hidden="true">
      <defs>
        <pattern id="adv-pole" width="14" height="14" patternUnits="userSpaceOnUse" patternTransform="rotate(40)"><rect width="14" height="14" fill="#fff"/><rect width="6" height="14" fill="#f26c92"/></pattern>
        <radialGradient id="adv-lampglow"><stop offset="0" stop-color="#fff3b0" stop-opacity=".95"/><stop offset=".45" stop-color="#ffe7a0" stop-opacity=".45"/><stop offset="1" stop-color="#ffe7a0" stop-opacity="0"/></radialGradient>
      </defs>
      <circle class="adv-lampglow" cx="262" cy="74" r="54" fill="url(#adv-lampglow)"/>
      <!-- farol -->
      <rect x="257" y="92" width="10" height="150" rx="3" fill="url(#adv-pole)"/>
      <path d="M248 96 h28 l-4 -34 h-20z" fill="#fff8e1" stroke="#f7c9d6" stroke-width="2"/>
      <rect x="252" y="66" width="20" height="26" rx="2" fill="#ffeaa0"/>
      <path d="M244 64 h36 l-6 -10 h-24z" fill="#f48cab"/>
      <path d="M242 62 q20 -10 40 0" stroke="#fff" stroke-width="5" fill="none" stroke-linecap="round"/>
      <!-- arbolitos -->
      <svg x="-6" y="120" width="96" height="136" viewBox="0 0 120 170">${arbolBase(1)}</svg>
      <svg x="270" y="168" width="58" height="84" viewBox="0 0 120 170">${arbolBase(0)}</svg>
      <!-- poste del buzón -->
      <rect x="152" y="140" width="13" height="104" rx="3" fill="url(#adv-pole)"/>
      <g transform="translate(158 156)"><path d="M0 0 l-11 -7 v14z M0 0 l11 -7 v14z" fill="#f26c92"/><circle r="3.4" fill="#e3157f"/><path d="M-2 2 l-5 12 M2 2 l5 12" stroke="#f26c92" stroke-width="3" stroke-linecap="round"/></g>
      <!-- buzón -->
      <path d="M104 142 V104 a28 22 0 0 1 28 -22 h52 a28 22 0 0 1 28 22 V142 Z" fill="#f48cab"/>
      <path d="M118 142 V106 a18 16 0 0 1 18 -16 h44 a18 16 0 0 1 18 16 V142 Z" fill="#f79bb6"/>
      <rect x="122" y="112" width="58" height="8" rx="4" fill="#d9577f"/>
      <g class="adv-peek">
        <g transform="rotate(-10 150 104)">
          <rect x="126" y="92" width="50" height="26" rx="2" fill="#fffaf6" stroke="#f26c92" stroke-width="1.6"/>
          <path d="M127 93 L151 108 L175 93" fill="none" stroke="#f26c92" stroke-width="1.4"/>
          <path d="M151 104 c-3 -4 -8 -1 -5 3 l5 5 l5 -5 c3 -4 -2 -7 -5 -3z" fill="#e3157f"/>
        </g>
      </g>
      <path d="M98 88 q10 -16 30 -14 q20 -8 40 -4 q22 -6 40 6 q10 4 8 12 q-30 -8 -60 -4 q-34 -6 -58 4z" fill="#fff"/>
      <!-- bandera -->
      <g class="adv-flag">
        <rect x="210" y="100" width="4" height="40" rx="2" fill="#c94672"/>
        <rect x="210" y="100" width="22" height="12" rx="2" fill="#e3157f"/>
      </g>
      <!-- nieve -->
      <path d="M0 236 C40 222 80 226 120 234 C160 242 200 226 240 230 C280 234 300 238 320 232 V270 H0Z" fill="#fff"/>
      <path d="M0 250 C60 244 120 250 180 246 C240 242 290 248 320 246" stroke="#ffe3ea" stroke-width="1.4" fill="none"/>
    </svg>`;

  const sobre = (sello) => `
    <svg viewBox="0 0 340 220" aria-hidden="true">
      <defs><pattern id="adv-air" width="16" height="16" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="16" height="16" fill="#fff"/><rect width="7" height="16" fill="#f26c92"/></pattern></defs>
      <rect x="0" y="0" width="340" height="220" rx="8" fill="url(#adv-air)"/>
      <rect x="11" y="11" width="318" height="198" rx="4" fill="#fffaf6"/>
      <path d="M11 11 L170 118 L329 11" fill="none" stroke="#f6d3dc" stroke-width="2"/>
      <g class="adv-ribbon">
        <rect x="160" y="11" width="20" height="198" fill="#ee3f7b"/>
        <rect x="11" y="100" width="318" height="20" fill="#ee3f7b"/>
        <g transform="translate(170 110)">
          <path d="M0 0 C-30 -40 -62 -14 -40 6 C-28 16 -12 8 0 0Z" fill="#f26c92" stroke="#e3157f" stroke-width="2"/>
          <path d="M0 0 C30 -40 62 -14 40 6 C28 16 12 8 0 0Z" fill="#f26c92" stroke="#e3157f" stroke-width="2"/>
          <path d="M-3 4 Q-12 24 -20 46 M3 4 Q12 24 20 46" stroke="#ee3f7b" stroke-width="9" stroke-linecap="round" fill="none"/>
          <path d="M0 -6 c-6 -8 -16 -2 -10 6 l10 10 l10 -10 c6 -8 -4 -14 -10 -6z" fill="#ff8fb2" stroke="#e3157f" stroke-width="1.5"/>
        </g>
      </g>
      <g transform="translate(26 136) scale(1.05)">${tulipanG}</g>
      <text x="300" y="192" text-anchor="end" font-family="'Great Vibes', cursive" font-size="26" fill="#e3157f">para vos ♡</text>
      <g transform="translate(296 44)" opacity=".75"><circle r="19" fill="none" stroke="#f26c92" stroke-width="1.4" stroke-dasharray="3 3"/><text y="4" text-anchor="middle" font-family="'Libre Baskerville', serif" font-size="9" fill="#e3157f">${sello}</text></g>
    </svg>`;

  /* ---------- armado ---------- */
  // v = casita vertical (celu) · h = casita horizontal (compu)
  const CASAS = {
    v: { techo: [14, 6, 21, 9], pisos: [[4, 17, 11, 23], [19, 3, 24, 12], [7, 8, 15, 20], [22, 10, 5, 18]], izq: [13], der: [16], swags: 2 },
    h: { techo: [14, 6, 21, 9, 4, 17, 11, 23], pisos: [[19, 3, 24, 12, 7, 8, 15, 20]], izq: [22, 10, 5], der: [18, 13, 16], swags: 4 },
  };

  const mano = `
    <span class="adv-hand" aria-hidden="true">
      <svg viewBox="0 0 36 44">
        <path d="M12 4.5c0-2 1.5-3.5 3.3-3.5s3.3 1.5 3.3 3.5v12.3c.6-1.7 2.1-2.7 3.7-2.5 1.5.2 2.6 1.4 2.8 2.8.7-1 1.9-1.5 3.1-1.3 1.7.3 2.8 1.8 2.8 3.5v.5c.7-.5 1.6-.7 2.4-.4 1.5.4 2.4 1.9 2.3 3.5l-.7 9c-.4 5.6-5 9.8-10.6 9.8h-3.7c-3.6 0-7-1.9-8.9-5L1.7 25.8c-1-1.5-.6-3.5.9-4.6 1.4-1 3.3-.7 4.4.6L12 27z" fill="#fff" stroke="#e3157f" stroke-width="2.2" stroke-linejoin="round"/>
        <path d="M18.6 17v7M25 18v6M31 20v5" stroke="#f7a8c2" stroke-width="1.8" stroke-linecap="round"/>
      </svg>
    </span>`;

  function ventana(d) {
    const est = [abierto(d) ? 'is-lit' : 'is-locked', esHoy(d) ? 'is-today' : '', vistos.includes(d) && abierto(d) ? 'is-open' : ''].join(' ');
    const label = abierto(d) ? `Ventanita ${d} de diciembre, abrir` : `Ventanita ${d} de diciembre, todavía cerrada`;
    return `
      <button type="button" class="adv-win ${est}" data-day="${d}" aria-label="${label}">
        <span class="adv-frame"><span class="adv-glass">
          <span class="adv-inside">${tulipan()}</span>
          <span class="adv-shutter l"></span><span class="adv-shutter r"></span>
        </span></span>
        <span class="adv-num">${d}</span>
        <span class="adv-box">${jardinera}</span>
        ${esHoy(d) ? mano : ''}
      </button>`;
  }

  const puertaHoy = HOY === fechaDe(25);
  function casa(modo) {
    const c = CASAS[modo];
    return `
      <div class="adv-house ${modo}">
        <div class="adv-crest">${frontis}</div>
        <div class="adv-roof">
          <div class="adv-row">${c.techo.map((d) => `<div class="adv-cell"><span class="adv-dormer">${buhardilla}</span>${ventana(d)}</div>`).join('')}</div>
        </div>
        <div class="adv-eave"></div>
        <div class="adv-body">
          ${c.pisos.map((f, i) => `
            ${i === 0 ? `<div class="adv-garland" style="top:-.6em">${guirnalda(c.swags)}</div>` : ''}
            <div class="adv-row">${f.map(ventana).join('')}</div>
            <div class="adv-ledge"></div>`).join('')}
          <div class="adv-ground">
            <div class="adv-garland" style="top:-.4em">${guirnalda(c.swags)}</div>
            <div class="adv-sign">${tulipan()}<span class="adv-sign-txt"><b>Beauty By Anto</b><small>LA BELLEZA DE ENCONTRARTE</small></span></div>
            ${c.izq.map(ventana).join('')}
            <div class="adv-shop">
              <div class="adv-awning">${toldo}</div>
              <span class="adv-cane l">${baston}</span><span class="adv-cane r">${baston}</span>
              <button type="button" class="adv-door ${abierto(25) ? '' : 'is-locked'} ${puertaHoy ? 'is-today' : ''}" data-day="25" aria-label="Puerta del 25 de diciembre">
                <span class="adv-door-inner"><span class="adv-wreath">${corona}</span></span>
                ${puertaHoy ? mano : ''}
              </button>
            </div>
            ${c.der.map(ventana).join('')}
          </div>
        </div>
      </div>`;
  }

  const nieveSuelo = `<div class="adv-snowbank"><svg viewBox="0 0 200 40" preserveAspectRatio="none" aria-hidden="true"><path d="M0 18 C20 6 40 8 62 14 C80 19 96 8 118 9 C140 10 156 19 176 13 C186 10 194 11 200 13 V40 H0Z" fill="#fff"/><path d="M0 26 C30 20 60 24 100 22 C140 20 170 24 200 22" fill="none" stroke="#ffe3ea" stroke-width="1.2"/></svg></div>`;

  const jardin = `
    <svg viewBox="0 0 200 230" aria-hidden="true">
      <svg x="18" y="40" width="120" height="170" viewBox="0 0 120 170">${arbolBase(2)}</svg>
      <svg x="120" y="110" width="70" height="100" viewBox="0 0 120 170">${arbolBase(1)}</svg>
      <svg x="0" y="176" width="44" height="38" viewBox="0 0 60 52">${regalo('#fff', '#f26c92').replace(/^\s*<svg[^>]*>/, '').replace(/<\/svg>\s*$/, '')}</svg>
      <svg x="92" y="184" width="36" height="31" viewBox="0 0 60 52">${regalo('#f9a9c0', '#fff').replace(/^\s*<svg[^>]*>/, '').replace(/<\/svg>\s*$/, '')}</svg>
      <path d="M0 206 C40 196 80 200 120 204 C160 208 180 200 200 202 V230 H0Z" fill="#fff"/>
    </svg>`;

  function pista() {
    const d = Number(HOY.slice(8, 10)), m = HOY.slice(0, 7);
    if (HOY < fechaDe(3)) {
      const ms = Date.parse(fechaDe(3) + 'T00:00:00-03:00') - Date.parse(HOY + 'T00:00:00-03:00');
      const n = Math.max(1, Math.round(ms / 864e5));
      return n === 1 ? 'La primera ventanita se abre <b>mañana</b> ♡ Mientras tanto, espiá el buzón 💌'
                     : `Faltan <b>${n} días</b> para la primera ventanita ♡ Mientras tanto, espiá el buzón 💌`;
    }
    if (ENC && HOY === fechaDe(ENC.dia + 1) && ADVIENTO.regalos[ENC.dia + 1] && ADVIENTO.regalos[ENC.dia + 1].votado) return `<span class="adv-hint-ico">👆</span> ¡Ya se contaron los votos! Tocá la ventanita <b>${ENC.dia + 1}</b> y mirá qué beneficio ganó 🎉`;
    if (ENC && HOY === fechaDe(ENC.dia)) return `<span class="adv-hint-ico">📮</span> ¡Hoy se vota! Tocá <b>el buzón</b> o la ventanita <b>${d}</b> y elegí el beneficio de mañana`;
    if (m === `${ADVIENTO.año}-12` && d <= 24) return `<span class="adv-hint-ico">👆</span> Tocá la ventanita <b>${d}</b> (la que dice “hoy”) y abrí tu sobre 💌`;
    if (HOY === fechaDe(25)) return '<span class="adv-hint-ico">👆</span> Tocá <b>la puerta</b> y abrí tu sobre 🎄';
    return 'Gracias por abrir cada ventanita conmigo ♡';
  }

  root.innerHTML = `
    <div class="adv-flakes" aria-hidden="true"></div>
    <div class="adv-wrap">
      <header class="adv-head">
        <p class="adv-kicker">Calendario de adviento</p>
        <h2 class="adv-fiestas">Felices fiestas</h2>
        <p class="adv-title">Cuenta regresiva para Navidad</p>
        <p class="adv-hint">${pista()}</p>
      </header>

      <div class="adv-town">
        <div class="adv-street">
          <p class="adv-bubble">${ENC && HOY === fechaDe(ENC.dia) ? '📮 ¡hoy se vota acá! ♡' : 'psst… hay algo en el buzón ♡'}</p>
          <button type="button" class="adv-mailbox" aria-label="Abrir el buzón">${calle}</button>
          ${ENC && HOY === fechaDe(ENC.dia) ? mano : ''}
        </div>
        <div class="adv-scene adv-scene-h">
          <div class="adv-stage">${casa('h')}${nieveSuelo}</div>
        </div>
        <div class="adv-yard">${jardin}</div>
      </div>

      <div class="adv-scene adv-scene-v">
        <div class="adv-stage">
          ${casa('v')}
          <span class="adv-tree l">${arbol(0)}</span>
          <span class="adv-tree r">${arbol(2)}</span>
          <span class="adv-gift a">${regalo('#fff', '#f26c92')}</span>
          <span class="adv-gift b">${regalo('#f9a9c0', '#fff')}</span>
          <span class="adv-gift c">${regalo('#fff', '#c7a450')}</span>
          ${nieveSuelo}
        </div>
      </div>

      <div class="adv-foot">
        <img class="adv-foot-logo" src="logo-navidad-regalo-v1.png" alt="Beauty By Anto" width="240" height="212" loading="lazy">
        <div>
          <p class="adv-kicker">A partir del 3 de diciembre</p>
          <p class="adv-script">Vení a buscar tu regalo de cada día ♡</p>
        </div>
      </div>
    </div>
    <div class="adv-toast" role="status" aria-live="polite"></div>`;

  /* ---------- nieve ---------- */
  const flakes = root.querySelector('.adv-flakes');
  for (let i = 0; i < 34; i++) {
    const f = document.createElement('span');
    const spark = i % 6 === 0;
    f.className = 'adv-flake' + (spark ? ' spark' : '');
    const sz = 0.4 + Math.random() * 0.9;
    f.style.left = Math.random() * 100 + '%';
    if (!spark) { f.style.width = f.style.height = 3 + sz * 5 + 'px'; f.style.opacity = 0.5 + Math.random() * 0.5; }
    f.style.setProperty('--drift', (Math.random() * 80 - 40).toFixed(0) + 'px');
    f.style.setProperty('--fall', root.offsetHeight + 40 + 'px');
    const dur = 10 + Math.random() * 12;
    f.style.animationDuration = dur + 's';
    f.style.animationDelay = -Math.random() * dur + 's';
    flakes.appendChild(f);
  }

  /* ---------- sobre + carta ---------- */
  const INTRO = {
    intro: true,
    titulo: '',
    parrafos: ['Te preparé una casita de adviento.', 'A partir del 3 de diciembre, cada día se abre una ventanita con un regalo.', 'Sin espiar antes de tiempo…'],
    script: 'Cuenta regresiva para Navidad',
  };
  const modal = document.createElement('div');
  modal.className = 'adv-modal';
  modal.setAttribute('aria-hidden', 'true');
  modal.innerHTML = `
    <div class="adv-mstage" role="dialog" aria-modal="true" aria-labelledby="adv-l-title">
      <button type="button" class="adv-menv" aria-label="Abrir el sobre"></button>
      <div class="adv-letter">
        <span class="tape l"></span><span class="tape r"></span>
        <span class="adv-letter-date"></span>
        <button type="button" class="adv-close" aria-label="Cerrar">×</button>
        <h3 id="adv-l-title">Para vos ♡</h3>
        <div class="adv-l-img"></div>
        <h4></h4>
        <div class="adv-l-text"></div>
        <div class="adv-l-extra"></div>
        <div class="adv-sign-off"><span class="who">con amor,<b>Anto</b></span>${tulipan(46)}</div>
      </div>
    </div>`;
  document.body.appendChild(modal);
  const menv = modal.querySelector('.adv-menv');
  let ultimoFoco = null, t1, t2;

  const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const reducido = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  function llenarCarta(d) {
    if (ENC && d === ENC.dia) return llenarEncuesta();
    if (ADVIENTO.regalos[d] && ADVIENTO.regalos[d].votado) return llenarGanador(d);
    const r = d === 'intro' ? INTRO : d === 25 ? ADVIENTO.navidad : (ADVIENTO.regalos[d] || ADVIENTO.sorpresa);
    modal.querySelector('.adv-letter-date').textContent = d === 'intro' ? `diciembre ${ADVIENTO.año}` : `${d} de diciembre`;
    modal.querySelector('h4').textContent = r.titulo || '';
    modal.querySelector('h4').style.display = r.titulo ? '' : 'none';
    const parrafos = r.parrafos || [r.texto || ''];
    modal.querySelector('.adv-l-text').innerHTML = parrafos.map((p) => `<p>${esc(p)}</p>`).join('') + (r.script ? `<p class="adv-l-script">${esc(r.script)}</p>` : '');
    modal.querySelector('.adv-l-img').innerHTML = r.imagen ? `<img src="${esc(r.imagen)}" alt="${esc(r.titulo || 'Regalo del día')}">` : '';
    const vigente = d === 'intro' || d === 25 || HOY_REAL === fechaDe(d);
    let extra = '';
    if (d !== 'intro' && d !== 25 && ADVIENTO.regalos[d]) {
      if (!vigente) {
        extra += `<p class="adv-note is-past">Este regalo era válido solo el ${d} de diciembre ♡</p>`;
      } else if (r.descuento) {
        extra += `<p class="adv-note is-ok">✓ ¡Listo! Tus <b>$${r.descuento.toLocaleString('es-AR')}</b> se descuentan solos cuando finalices tu compra (los vas a ver en la pantalla de pago). Valen solo hoy, ${d} de diciembre, hasta las 23:59, comprando desde este mismo celu o compu.</p>`;
      } else {
        extra += `<p class="adv-note">Válido solo hoy, ${d} de diciembre.</p>`;
      }
    }
    if (vigente && r.codigo) extra += `<div class="adv-code"><span>${esc(r.codigo)}</span><button type="button" class="adv-btn adv-copy">Copiar</button></div>`;
    if (vigente && r.boton && r.boton.link) extra += `<p class="adv-letter-cta"><a class="adv-btn" href="${esc(r.boton.link)}">${esc(r.boton.texto || 'Ver más')}</a></p>`;
    modal.querySelector('.adv-l-extra').innerHTML = extra;
    const copy = modal.querySelector('.adv-copy');
    if (copy) copy.addEventListener('click', () => {
      const ok = () => { copy.textContent = '¡Copiado!'; setTimeout(() => (copy.textContent = 'Copiar'), 1800); };
      try { navigator.clipboard.writeText(r.codigo).then(ok, ok); } catch (e) { ok(); }
    });
    menv.innerHTML = sobre(d === 'intro' ? '♡' : `${d} DIC`);
  }

  /* ---------- encuesta ---------- */
  const ICONOS = {
    '2x1': `<svg viewBox="0 0 60 60" aria-hidden="true"><circle cx="30" cy="30" r="22" fill="#ff7aa5"/><path d="M44 44 A22 22 0 0 1 38 50 L36 40Z" fill="#e3157f"/><text x="29" y="37" text-anchor="middle" font-family="'DM Serif Display', Georgia, serif" font-size="19" fill="#fff">2x1</text></svg>`,
    '20off': `<svg viewBox="0 0 60 60" aria-hidden="true"><g transform="rotate(40 30 30)"><path d="M16 20 h22 l10 10 -10 10 h-22z" fill="#ff7aa5"/><circle cx="42" cy="30" r="2.6" fill="#dc1537"/></g><text x="28" y="34" text-anchor="middle" font-family="'DM Serif Display', Georgia, serif" font-size="13" fill="#fff" transform="rotate(40 30 30)">20%</text></svg>`,
    'envio': `<svg viewBox="0 0 60 60" aria-hidden="true"><path d="M6 24 h8 M4 30 h10 M8 36 h6" stroke="#ff7aa5" stroke-width="3" stroke-linecap="round"/><rect x="17" y="18" width="20" height="20" rx="2" fill="#ff7aa5"/><path d="M37 25 h8 l6 7 v6 h-14z" fill="#ff7aa5"/><circle cx="24" cy="41" r="4" fill="#ff7aa5" stroke="#dc1537" stroke-width="2"/><circle cx="45" cy="41" r="4" fill="#ff7aa5" stroke="#dc1537" stroke-width="2"/></svg>`,
    'sorpresa': `<svg viewBox="0 0 60 60" aria-hidden="true" fill="none" stroke="#ff7aa5" stroke-width="2.4" stroke-linejoin="round"><rect x="15" y="26" width="30" height="22" rx="2"/><rect x="12" y="19" width="36" height="8" rx="2"/><path d="M30 19 v29"/><path d="M30 19 c-4 -8 -14 -8 -12 -2 c1 3 7 3 12 2z M30 19 c4 -8 14 -8 12 -2 c-1 3 -7 3 -12 2z"/></svg>`,
  };
  const KEY_VOTO = KEY + '-voto';
  const textoOpcion = (id) => ((ENC.opciones.find((o) => o.id === id) || {}).texto || id);

  function llenarEncuesta() {
    const d = ENC.dia;
    modal.querySelector('.adv-letter-date').textContent = `${d} de diciembre`;
    const h4 = modal.querySelector('h4');
    h4.textContent = ENC.titulo; h4.style.display = '';
    modal.querySelector('.adv-l-img').innerHTML = '';
    menv.innerHTML = sobre(`${d} DIC`);
    let ya = null;
    try { ya = localStorage.getItem(KEY_VOTO); } catch (e) {}
    const hoyEs = HOY_REAL === fechaDe(d);

    if (!hoyEs) {
      modal.querySelector('.adv-l-text').innerHTML = HOY_REAL < fechaDe(d)
        ? `<p>La votación abre el ${d} de diciembre ♡</p>`
        : `<p>La votación fue el ${d} de diciembre. ¡Gracias por participar! ♡</p>`;
      modal.querySelector('.adv-l-img').innerHTML = ENC.imagen ? `<img src="${esc(ENC.imagen)}" alt="${esc(ENC.titulo)}">` : '';
      modal.querySelector('.adv-l-extra').innerHTML = ya ? `<p class="adv-note">Tu voto: <b>${esc(textoOpcion(ya))}</b></p>` : '';
      return;
    }
    if (ya) { mostrarGracias(ya); return; }

    modal.querySelector('.adv-l-text').innerHTML = `<p>${esc(ENC.texto)}</p>`;
    modal.querySelector('.adv-l-extra').innerHTML = `
      <form class="adv-poll">
        <div class="adv-opts" role="radiogroup" aria-label="${esc(ENC.titulo)}">
          ${ENC.opciones.map((o) => `
            <label class="adv-opt">
              <input type="radio" name="adv-voto" value="${esc(o.id)}">
              <span class="adv-opt-ico">${ICONOS[o.id] || ''}</span>
              <span class="adv-opt-txt">${esc(o.texto)}</span>
            </label>`).join('')}
        </div>
        <button type="submit" class="adv-btn adv-votar" disabled>Votar ♡</button>
        <p class="adv-poll-msg" role="status" aria-live="polite"></p>
        ${ENC.nota ? `<p class="adv-poll-nota">${esc(ENC.nota)}</p>` : ''}
      </form>`;
    const form = modal.querySelector('.adv-poll');
    const btn = form.querySelector('.adv-votar');
    form.addEventListener('change', () => { btn.disabled = !form.querySelector('input:checked'); });
    form.addEventListener('submit', async (e) => {
      e.preventDefault();
      const sel = form.querySelector('input:checked');
      if (!sel) return;
      btn.disabled = true; btn.textContent = 'Enviando…';
      const msg = form.querySelector('.adv-poll-msg');
      const r = await enviarVoto(sel.value);
      if (r === 'ok' || r === 'ya') { mostrarGracias(sel.value, r === 'ya'); return; }
      msg.textContent = 'No se pudo guardar tu voto 😕 Probá de nuevo en un ratito, o votá por Instagram.';
      btn.disabled = false; btn.textContent = 'Votar ♡';
    });
  }

  async function llenarGanador(d) {
    const B = window.BBA_BENEFICIOS_ADVIENTO;
    const r = ADVIENTO.regalos[d];
    modal.querySelector('.adv-letter-date').textContent = `${d} de diciembre`;
    menv.innerHTML = sobre(`${d} DIC`);
    modal.querySelector('.adv-l-img').innerHTML = '';
    const h4 = modal.querySelector('h4');
    h4.textContent = 'Contando los votos…'; h4.style.display = '';
    modal.querySelector('.adv-l-text').innerHTML = '';
    modal.querySelector('.adv-l-extra').innerHTML = '';
    const fb = await esperarFirebase();
    const ganador = B ? await B.leerGanador(fb) : null;
    const op = ganador && B.opciones[ganador];
    const vigente = HOY_REAL === fechaDe(d);
    if (!op) {
      h4.textContent = '¡Hoy se abre el beneficio ganador!';
      modal.querySelector('.adv-l-text').innerHTML = `<p>Estamos terminando de contar los votos ♡ Volvé a abrir esta ventanita en un ratito.</p>`;
      return;
    }
    h4.textContent = `Ganó: ${op.titulo}`;
    if (r.imagen) modal.querySelector('.adv-l-img').innerHTML = `<img src="${esc(r.imagen)}" alt="${esc(op.titulo)}">`;
    const nombres = (op.productos || []).map((id) => {
      const p = (window.PRODUCTS || []).find((x) => String(x.id) === String(id));
      return p ? p.title : null;
    }).filter(Boolean);
    const lista = nombres.length ? `<ul class="adv-l-lista">${nombres.map((n) => `<li>${esc(n)}</li>`).join('')}</ul>` : '';
    const textos = {
      envio: `<p>¡Gracias por votar! Hoy tu envío es <b>gratis</b> 🚚 Se aplica solo cuando finalizás tu compra.</p>`,
      sorpresa: `<p>¡Gracias por votar! Hoy cada compra viene con un <b>regalo sorpresa</b> 🎁</p>`,
      porcentaje: `<p>¡Gracias por votar! Hoy tenés <b>${op.porcentaje}% OFF</b> en estos productos:</p>${lista}<p>El descuento se aplica solo cuando finalizás tu compra.</p>`,
      '2x1': `<p>¡Gracias por votar! Hoy llevás 2 y pagás 1 en estos productos (podés combinarlos; se paga el de mayor precio):</p>${lista}<p>Se aplica solo cuando finalizás tu compra.</p>`,
    };
    modal.querySelector('.adv-l-text').innerHTML = textos[op.tipo] || '';
    let extra = vigente
      ? `<p class="adv-note is-ok">✓ Válido solo hoy, ${d} de diciembre, hasta las 23:59, comprando desde este mismo celu o compu.</p>`
      : `<p class="adv-note is-past">Este beneficio era válido solo el ${d} de diciembre ♡</p>`;
    if (vigente && r.boton && r.boton.link) extra += `<p class="adv-letter-cta"><a class="adv-btn" href="${esc(r.boton.link)}">${esc(r.boton.texto || 'Ver más')}</a></p>`;
    modal.querySelector('.adv-l-extra').innerHTML = extra;
  }

  function esperarFirebase() {
    if (window.firebaseDb) return Promise.resolve(window.firebaseDb);
    return new Promise((res) => {
      const t = setTimeout(() => res(window.firebaseDb || null), 6000);
      window.addEventListener('firebaseReady', () => { clearTimeout(t); res(window.firebaseDb || null); }, { once: true });
    });
  }

  async function enviarVoto(opcion) {
    const fb = await esperarFirebase();
    if (!fb) return 'error';
    let uid = null;
    try { const s = JSON.parse(localStorage.getItem('bbaSession') || 'null'); uid = s && s.uid; } catch (e) {}
    let id = uid;
    if (!id) {
      try { id = localStorage.getItem('bba-votante'); } catch (e) {}
      if (!id) {
        id = 'v-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
        try { localStorage.setItem('bba-votante', id); } catch (e) {}
      }
    }
    const datos = { opcion, fecha: fb.serverTimestamp(), conCuenta: !!uid };
    try {
      // Voto + contador en un solo paso (así el 5 se sabe el ganador
      // leyendo un único documento).
      const { writeBatch } = await import('https://www.gstatic.com/firebasejs/11.10.0/firebase-firestore.js');
      const lote = writeBatch(fb.db);
      lote.set(fb.doc(fb.db, 'votosAdviento', id), datos);
      lote.update(fb.doc(fb.db, 'votosAdvientoTotales', 'conteo'), { [opcion]: fb.increment(1), ultimoVoto: id });
      await lote.commit();
      try { localStorage.setItem(KEY_VOTO, opcion); } catch (e) {}
      return 'ok';
    } catch (e1) {
      console.warn('Voto con contador no se pudo guardar, pruebo solo el voto:', e1);
    }
    try {
      await fb.setDoc(fb.doc(fb.db, 'votosAdviento', id), datos);
      try { localStorage.setItem(KEY_VOTO, opcion); } catch (e) {}
      return 'ok';
    } catch (err) {
      console.error('No se pudo guardar el voto:', err);
      // Si ya existe un voto con esta cuenta/dispositivo, Firestore no deja pisarlo
      if (err && err.code === 'permission-denied') {
        try { localStorage.setItem(KEY_VOTO, opcion); } catch (e) {}
        return 'ya';
      }
      return 'error';
    }
  }

  function mostrarGracias(opcion, yaHabia) {
    modal.querySelector('.adv-l-text').innerHTML = yaHabia
      ? `<p>¡Ya tenías un voto registrado! ♡ Cada persona vota una sola vez.</p>`
      : `<p>¡Gracias por votar! ♡</p>`;
    modal.querySelector('.adv-l-extra').innerHTML = `
      <p class="adv-note is-ok">Elegiste: <b>${esc(textoOpcion(opcion))}</b></p>
      <p class="adv-l-script">Mañana se abre la ventanita con el beneficio ganador</p>`;
  }

  function abrirSobre() {
    clearTimeout(t1); clearTimeout(t2);
    modal.classList.add('is-opening');
    t2 = setTimeout(() => {
      modal.classList.add('is-open');
      modal.querySelector('.adv-close').focus({ preventScroll: true });
    }, reducido ? 0 : 650);
  }

  function abrirCarta(d) {
    llenarCarta(d);
    ultimoFoco = document.activeElement;
    modal.classList.remove('is-opening', 'is-open');
    modal.classList.add('is-on');
    modal.setAttribute('aria-hidden', 'false');
    menv.focus({ preventScroll: true });
    t1 = setTimeout(abrirSobre, reducido ? 0 : 900);
  }
  function cerrarCarta() {
    clearTimeout(t1); clearTimeout(t2);
    modal.classList.remove('is-on', 'is-opening', 'is-open');
    modal.setAttribute('aria-hidden', 'true');
    if (ultimoFoco) ultimoFoco.focus({ preventScroll: true });
  }
  menv.addEventListener('click', abrirSobre);
  modal.addEventListener('click', (e) => { if (e.target === modal || e.target.closest('.adv-close')) cerrarCarta(); });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && modal.classList.contains('is-on')) cerrarCarta(); });

  /* ---------- clicks en la casita y el buzón ---------- */
  const toast = root.querySelector('.adv-toast');
  let tt;
  function aviso(html) {
    toast.innerHTML = html;
    toast.classList.add('is-on');
    clearTimeout(tt);
    tt = setTimeout(() => toast.classList.remove('is-on'), 2600);
  }

  root.querySelector('.adv-mailbox').addEventListener('click', () => {
    root.querySelector('.adv-street').classList.add('is-empty');
    abrirCarta(ENC && HOY === fechaDe(ENC.dia) ? ENC.dia : 'intro');
  });

  root.addEventListener('click', (e) => {
    const el = e.target.closest('.adv-win, .adv-door');
    if (!el) return;
    const d = Number(el.dataset.day);
    if (!abierto(d)) {
      el.classList.remove('is-shake'); void el.offsetWidth; el.classList.add('is-shake');
      aviso(`<em>Sin espiar antes de tiempo…</em> se abre el ${d} de diciembre`);
      return;
    }
    activarRegalo(d);
    if (el.classList.contains('is-open') || d === 25) { abrirCarta(d); return; }
    root.querySelectorAll(`.adv-win[data-day="${d}"]`).forEach((w) => {
      w.classList.add('is-open');
      w.setAttribute('aria-label', `Ventanita ${d} de diciembre, ver regalo`);
    });
    if (!vistos.includes(d)) { vistos.push(d); guardar(); }
    setTimeout(() => abrirCarta(d), reducido ? 0 : 750);
  });
  }
})();
