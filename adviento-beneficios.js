/* =========================================================
   Beauty By Anto — beneficios del calendario de adviento
   Lo usan la casita (adviento.js) y la pantalla de pago
   (metodos-pago.html), así los dos aplican exactamente lo mismo.

   ✏️  Para cambiar qué productos entran en el 2x1 o en el 20% OFF,
       poné sus números de producto (id) entre los corchetes.
   ========================================================= */

window.BBA_BENEFICIOS_ADVIENTO = {
  año: 2026,

  // Beneficios fijos por día
  fijos: {
    3: { tipo: "monto", monto: 5000, titulo: "Voucher de $5000" },
  },

  // La votación: se vota el día "votacion" y gana el día "aplica"
  votacion: { dia: 4, aplica: 5 },

  opciones: {
    "2x1":     { tipo: "2x1",        titulo: "2x1 en productos seleccionados",     productos: [] },
    "20off":   { tipo: "porcentaje", titulo: "20% OFF en productos seleccionados", porcentaje: 20, productos: [] },
    "envio":   { tipo: "envio",      titulo: "Envío gratis en tu compra" },
    "sorpresa":{ tipo: "sorpresa",   titulo: "Un regalo sorpresa con tu compra" },
  },

  // Si hay empate, gana la que esté primero en esta lista
  desempate: ["2x1", "20off", "envio", "sorpresa"],

  // Ganador decidido por Anto. Si está puesto, se usa este y no se
  // cuentan los votos. Dejalo en null para que gane el más votado.
  ganadorFijo: "envio",
};

/* ---------- de acá para abajo no hace falta tocar nada ---------- */
(function () {
  var B = window.BBA_BENEFICIOS_ADVIENTO;

  // Devuelve el id de la opción ganadora a partir del documento de conteo
  // (votos de la web + votos de Instagram que carga Anto). Si Anto eligió
  // un ganador a mano, manda ese.
  B.calcularGanador = function (conteo) {
    if (B.ganadorFijo && B.opciones[B.ganadorFijo]) return B.ganadorFijo;
    conteo = conteo || {};
    if (conteo.ganador && B.opciones[conteo.ganador]) return conteo.ganador;
    var mejor = null, max = -1;
    B.desempate.forEach(function (id) {
      var total = (Number(conteo[id]) || 0) + (Number(conteo["ig_" + id]) || 0);
      if (total > max) { max = total; mejor = id; }
    });
    return max > 0 ? mejor : null;
  };

  // Lee el ganador desde Firestore (un solo documento). Devuelve el id o null.
  B.leerGanador = async function (fb) {
    if (B.ganadorFijo && B.opciones[B.ganadorFijo]) return B.ganadorFijo;
    if (!fb) return null;
    try {
      var snap = await fb.getDoc(fb.doc(fb.db, "votosAdvientoTotales", "conteo"));
      return snap.exists() ? B.calcularGanador(snap.data()) : null;
    } catch (e) {
      console.error("No se pudo leer el ganador del calendario:", e);
      return null;
    }
  };

  // Cuánto se descuenta de un carrito ([{id, price, qty}]) según el beneficio.
  B.descuentoDe = function (beneficio, carrito) {
    if (!beneficio) return 0;
    if (beneficio.tipo === "monto") return beneficio.monto || 0;
    var ids = (beneficio.productos || []).map(String);
    var elegidos = (carrito || []).filter(function (i) { return ids.indexOf(String(i.id)) !== -1; });
    if (beneficio.tipo === "porcentaje") {
      return elegidos.reduce(function (s, i) { return s + i.price * i.qty; }, 0) * (beneficio.porcentaje || 0) / 100;
    }
    if (beneficio.tipo === "2x1") {
      // Se juntan todas las unidades de los productos elegidos, de la más
      // cara a la más barata: de cada par, la más barata sale gratis.
      var precios = [];
      elegidos.forEach(function (i) { for (var k = 0; k < i.qty; k++) precios.push(i.price); });
      precios.sort(function (a, b) { return b - a; });
      var gratis = 0;
      for (var n = 1; n < precios.length; n += 2) gratis += precios[n];
      return gratis;
    }
    return 0; // envío gratis y regalo sorpresa no descuentan plata del total
  };
})();
