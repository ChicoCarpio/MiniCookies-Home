/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Custos Phone V5 (2026-12-23; reemplaza a Custos Phone V4): red neuronal propia que encuentra el documento en una foto: las 4
// esquinas de cada hoja y, si hay varias, cada una por separado. También el área de objetos rectangulares: pizarras, pantallas,
// cuadros (el lienzo sin el marco), pósters, rótulos, proyecciones, portadas y hojas de libros y cuadernos.
//
//   Custos.cargar()                        -> Promise<boolean>  (descarga el modelo y onnxruntime-web una vez)
//   Custos.listo()                         -> boolean
//   Custos.esperar(ms)                     -> Promise<boolean>  (listo antes de ms milisegundos)
//   Custos.detectar(fuente, ancho, alto)   -> Promise<{ esquinas, duda, encontrado, documentos }>   (la hoja de mayor puntuación)
//   Custos.buscarHojas(fuente, ancho, alto, esfuerzo)   -> lo mismo, para una foto capturada: rescate de hojas dudosas y, con
//                       esfuerzo «alto», recortes del 80 % y de la mitad del lado (ver «búsqueda en la foto capturada»)
//   Custos.combinar(custos, clasico)       -> { esquinas, encontrado, origen }
//   Custos.hojasDe(resultado)              -> [{ esquinas, puntuacion, tipo }]  las hojas seguras de detectar(), sin repetidas, en orden de lectura (arriba a abajo, izquierda a derecha)
//   Custos.PUNTUACION_MIN                  puntuación desde la que una hoja es «segura»
//
// `fuente` es algo que se pueda dibujar en un canvas (canvas, video, imagen) y ancho/alto son sus
// medidas: las esquinas vuelven en píxeles de esa medida, en el orden arriba-izquierda, arriba-derecha,
// abajo-derecha, abajo-izquierda (el mismo que EscanerDocumento). `documentos` trae todas las hojas halladas
// ({ esquinas, puntuacion, tipo: 'suelta' | 'interior' }), de mayor a menor puntuación; `duda` es 1 - puntuación.
//
// Cómo funciona: la foto se pone sobre un margen gris del 25 % por lado (así una esquina cortada por el
// borde cae dentro del cuadro), se reduce a 224x224 y la red (MobileNetV3-Small entrenada con fotos reales de documentos y de
// objetos marcadas a mano, más escenas sintéticas de uno y de varios documentos; ~1 millón de parámetros) devuelve un mapa de
// centros de hoja, los desplazamientos del centro a sus 4 esquinas y un mapa de esquinas. Los centros son los picos del
// mapa; cada esquina sale del desplazamiento y se afina con el mapa de esquinas. Con puntuación baja no hay hoja a la vista.
// Corre con onnxruntime-web (WebAssembly, un hilo) dentro del navegador: la foto no sale del equipo.
// Si algo falla al cargar, listo() queda en false y la página sigue con el motor clásico.
//
// Combinación con el motor clásico (fotos ya capturadas): si los dos cuadriláteros coinciden (IoU >= 0,9) se promedian; si no, manda Custos.
// Si Custos no ve ninguna hoja, no hay hoja: el clásico no propone en su lugar (2026-12-23; en 250 imágenes sin papel, con él se marcaba
// una hoja que no existía en 1 de cada 4 y sin él en menos de 1 de cada 10, a cambio de 1 punto en SmartDoc).
// V5 contra V4 con la búsqueda de este archivo (fotos nunca usadas para entrenar; 2026-12-23): en 67 fotos con 159 hojas, esfuerzo normal 74 % de las
// hojas con 93 % de precisión (V4 62 % y 88 %), alto 77 % y 93 % (V4 69 % y 89 %). En 196 de una hoja, IoU 0,904-0,907, como V4. En 250 imágenes sin papel no
// inventa hojas en el 92-93 % (V4 93-94 %).
// ~62 ms con la CPU frenada x6; 4,0 MB.
// Investigación y mediciones: Investigaciones\investigacion-escaner-estado-y-como-retomar.md y 09-custos-multidocumento.md
// Necesita assets/js/vendor.js y ort-pagina.js antes.

const Custos = (() => {
  const S = 224, MARGEN = 0.25;
  // Puntuación mínima de un centro para contarlo como hoja. Con 0,9: rechaza cerca del 93 % de las imágenes sin papel (fotos, animales,
  // paisajes, edificios) y pierde 2 o 3 de 196 fotos de documentos de prueba.
  const PUNTUACION_MIN = 0.9, UMBRAL_PICO = 0.3, MAX_DOCUMENTOS = 16, GRILLA = 56, RADIO_AFINADO = 3;
  const ACUERDO = 0.9;
  const MEDIA = [0.485, 0.456, 0.406], DESV = [0.229, 0.224, 0.225];
  const MODELO = new URL('../modelos/custos-phone-v5.onnx', document.currentScript.src).href;

  let sesion = null, promesa = null, cola = Promise.resolve();
  let lienzo = null, ctx = null;
  const entrada = new Float32Array(3 * S * S);

  function cargar() {
    if (!promesa) promesa = (async () => {
      try {
        await cargarOrt();
        const datos = window.ModeloIntegridad ? await ModeloIntegridad.bytes(MODELO) : MODELO;   // los bytes, ya comprobados contra su huella
        sesion = await ort.InferenceSession.create(datos, { executionProviders: ['wasm'], graphOptimizationLevel: 'all' });
        return true;
      } catch (error) {
        console.warn('Custos no cargó; se usa el motor clásico.', error);
        sesion = null;
        return false;
      }
    })();
    return promesa;
  }

  const listo = () => !!sesion;

  function esperar(ms) {
    if (sesion) return Promise.resolve(true);
    return Promise.race([cargar(), new Promise((ok) => setTimeout(() => ok(false), ms))]).then(() => !!sesion);
  }

  // ---------- geometría ----------
  /** 4 puntos [x, y] en sentido horario (en pantalla) empezando por el más cercano a arriba-izquierda. */
  function ordenar(p) {
    const cx = (p[0][0] + p[1][0] + p[2][0] + p[3][0]) / 4, cy = (p[0][1] + p[1][1] + p[2][1] + p[3][1]) / 4;
    const r = p.slice().sort((a, b) => Math.atan2(a[1] - cy, a[0] - cx) - Math.atan2(b[1] - cy, b[0] - cx));
    let k = 0;
    r.forEach((q, i) => { if (q[0] + q[1] < r[k][0] + r[k][1]) k = i; });
    return r.slice(k).concat(r.slice(0, k));
  }

  const area = (q) => Math.abs(q.reduce((s, p, i) => { const n = q[(i + 1) % q.length]; return s + p[0] * n[1] - n[0] * p[1]; }, 0)) / 2;

  /** Sutherland-Hodgman: intersección de un polígono con otro convexo. */
  function recortar(sujeto, clip) {
    const dentro = (p, a, b) => (b[0] - a[0]) * (p[1] - a[1]) - (b[1] - a[1]) * (p[0] - a[0]) >= 0;
    const cruce = (p, q, a, b) => {
      const d = (p[0] - q[0]) * (a[1] - b[1]) - (p[1] - q[1]) * (a[0] - b[0]);
      if (Math.abs(d) < 1e-12) return q;
      const t = ((p[0] - a[0]) * (a[1] - b[1]) - (p[1] - a[1]) * (a[0] - b[0])) / d;
      return [p[0] + t * (q[0] - p[0]), p[1] + t * (q[1] - p[1])];
    };
    let salida = sujeto.slice();
    for (let i = 0; i < clip.length && salida.length; i++) {
      const a = clip[i], b = clip[(i + 1) % clip.length], ent = salida;
      salida = [];
      for (let j = 0; j < ent.length; j++) {
        const p = ent[j], q = ent[(j + 1) % ent.length];
        if (dentro(q, a, b)) { if (!dentro(p, a, b)) salida.push(cruce(p, q, a, b)); salida.push(q); }
        else if (dentro(p, a, b)) salida.push(cruce(p, q, a, b));
      }
    }
    return salida;
  }

  /** Intersección sobre unión de dos cuadriláteros convexos. */
  function iou(a, b) {
    const u = [b[1][0] - b[0][0], b[1][1] - b[0][1]], v = [b[2][0] - b[1][0], b[2][1] - b[1][1]];
    if (u[0] * v[1] - u[1] * v[0] < 0) b = b.slice().reverse();
    const inter = recortar(a, b), ia = inter.length >= 3 ? area(inter) : 0, union = area(a) + area(b) - ia;
    return union > 0 ? ia / union : 0;
  }

  const aPares = (esq) => esq.map((p) => [p.x, p.y]);
  const aPuntos = (q) => q.map(([x, y]) => ({ x, y }));

  // ---------- red ----------
  /** recorte: [x, y, ancho, alto] en píxeles de la propia fuente (sin él, la fuente entera). */
  function preparar(fuente, recorte) {
    if (!lienzo) {
      lienzo = document.createElement('canvas');
      lienzo.width = lienzo.height = S;
      ctx = lienzo.getContext('2d', { willReadFrequently: true });
    }
    ctx.fillStyle = 'rgb(114, 114, 114)';
    ctx.fillRect(0, 0, S, S);
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    const m = (S * MARGEN) / (1 + 2 * MARGEN);
    if (recorte) ctx.drawImage(fuente, recorte[0], recorte[1], recorte[2], recorte[3], m, m, S - 2 * m, S - 2 * m);
    else ctx.drawImage(fuente, m, m, S - 2 * m, S - 2 * m);
    const d = ctx.getImageData(0, 0, S, S).data, n = S * S;
    for (let i = 0; i < n; i++)
      for (let c = 0; c < 3; c++) entrada[c * n + i] = (d[i * 4 + c] / 255 - MEDIA[c]) / DESV[c];
    return new ort.Tensor('float32', entrada, [1, 3, S, S]);
  }

  /** salida (14 x 56 x 56): centros (0-1), desplazamientos (2-9) y mapas de esquinas (10-13) -> hojas, de mayor a menor puntuación. */
  function decodificar(o) {
    const G = GRILLA, n = G * G, hojas = [];
    for (let t = 0; t < 2; t++) {
      for (let y = 0; y < G; y++) for (let x = 0; x < G; x++) {
        const p = o[t * n + y * G + x];
        if (p < UMBRAL_PICO) continue;
        let pico = true;
        for (let dy = -1; dy <= 1 && pico; dy++) for (let dx = -1; dx <= 1; dx++) {
          const yy = y + dy, xx = x + dx;
          if ((dx || dy) && yy >= 0 && yy < G && xx >= 0 && xx < G && o[t * n + yy * G + xx] > p) { pico = false; break; }
        }
        if (!pico) continue;
        const cx = (x + 0.5) / G, cy = (y + 0.5) / G, q = [];
        for (let k = 0; k < 4; k++) q.push(afinar(o, k, cx + o[(2 + k * 2) * n + y * G + x], cy + o[(3 + k * 2) * n + y * G + x]));
        hojas.push({ q, score: p, tipo: t ? 'interior' : 'suelta' });
      }
    }
    return hojas.sort((a, b) => b.score - a.score).slice(0, MAX_DOCUMENTOS);
  }

  /** Lleva la esquina gruesa (fracción del lienzo) al centroide del mapa de esquinas k en una ventana de ±RADIO_AFINADO celdas. */
  function afinar(o, k, qx, qy) {
    const G = GRILLA, n = G * G, base = (10 + k) * n;
    const x0 = Math.max(0, Math.floor(qx * G - RADIO_AFINADO)), x1 = Math.min(G, Math.floor(qx * G + RADIO_AFINADO) + 1);
    const y0 = Math.max(0, Math.floor(qy * G - RADIO_AFINADO)), y1 = Math.min(G, Math.floor(qy * G + RADIO_AFINADO) + 1);
    let w = 0, sx = 0, sy = 0;
    for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) {
      const v = o[base + y * G + x];
      if (v > 0.2) { w += v; sx += v * (x + 0.5); sy += v * (y + 0.5); }
    }
    return w < 0.3 ? [qx, qy] : [sx / w / G, sy / w / G];
  }

  function detectar(fuente, ancho, alto) {
    // Una sola corrida a la vez: la sesión de WebAssembly no admite dos en paralelo.
    const tarea = cola.then(async () => {
      if (!sesion) throw new Error('Custos no está cargado');
      const r = await sesion.run({ imagen: preparar(fuente) });
      const docs = decodificar(r.salida.data).map((d) => ({
        esquinas: aPuntos(ordenar(d.q.map(([x, y]) => {
          const fx = Math.min(1, Math.max(0, x * (1 + 2 * MARGEN) - MARGEN)), fy = Math.min(1, Math.max(0, y * (1 + 2 * MARGEN) - MARGEN));
          return [Math.min(ancho - 1, fx * ancho), Math.min(alto - 1, fy * alto)];
        }))), puntuacion: d.score, tipo: d.tipo,
      }));
      const mejor = docs[0] || null;
      return { esquinas: mejor ? mejor.esquinas : null, duda: mejor ? 1 - mejor.puntuacion : 1, encontrado: !!mejor && mejor.puntuacion >= PUNTUACION_MIN, documentos: docs };
    });
    cola = tarea.catch(() => {});
    return tarea;
  }

  // ---------- búsqueda en la foto capturada (no en el video en vivo) ----------
  // Medido el 2026-12-20 con Investigaciones\investigacion-escaner\ia\velocidad\medir-mosaico.py (fotos de prueba que nunca entrenaron):
  // en 67 fotos con 159 hojas, la vista completa sola (detectar) encuentra 43 % de las hojas con 84 % de precisión. Muchas las ve con
  // menos de 0,9: «rescate» las mira de nuevo en un recorte centrado en ellas y las acepta si ahí pasan de 0,9 -> 62 % y 88 %.
  // Con esfuerzo alto, además, la foto se miraba en 9 recortes de la mitad del lado que se enciman (desde 0, 1/4 y 1/2) -> 65 % y 89 %.
  // Con una hoja no empeora (IoU 0,892 -> 0,904 y 0,898) y en 250 imágenes sin papel sigue sin inventar hojas en el 93 % (antes 94 %).
  // Validación (14 fotos con varias hojas, 270 de una): 38 % -> 65 % (normal) y 68 % (alto), precisión 96 %. Los recortes de 2/3 y de
  // 1/3 no sumaban hojas y agregaban falsas: quedaron fuera.
  // Una hoja que ocupa cerca del 70 % de la foto (un comprobante pegado en un cuaderno) sale cortada en todos esos recortes: por
  // eso, antes, 4 recortes del 80 % (desde 0 y 0,2). Medido (medir-mosaico-publicado.log): 65,4 % -> 68,6 % de las hojas, precisión
  // 88,9 -> 88,6 %, una hoja 0,898 -> 0,903, sin papel igual; validación 67,6 % -> 70,3 %.
  const RESCATE = 0.3, CONFIRMA = 0.8, REPETIDA = 0.6, BORDE = 0.02, LLENA = 0.85, AMPLIA = 1.6;
  const RECORTES = [{ lado: 0.8, desde: [0, 0.2] }, { lado: 0.5, desde: [0, 0.25, 0.5] }];

  function tamanoFuente(f) {
    return [f.naturalWidth || f.videoWidth || f.width, f.naturalHeight || f.videoHeight || f.height];
  }

  /** Corre la red en caja = [x, y, ancho, alto] (coordenadas de ancho x alto) -> hojas con q en esas coordenadas. */
  async function correrEn(fuente, ancho, alto, caja) {
    const [fw, fh] = tamanoFuente(fuente), ex = fw / ancho, ey = fh / alto;
    const [x0, y0, w, h] = caja;
    const r = await sesion.run({ imagen: preparar(fuente, [x0 * ex, y0 * ey, w * ex, h * ey]) });
    return decodificar(r.salida.data).map((d) => ({
      q: ordenar(d.q.map(([x, y]) => [x0 + Math.min(1, Math.max(0, x * (1 + 2 * MARGEN) - MARGEN)) * w, y0 + Math.min(1, Math.max(0, y * (1 + 2 * MARGEN) - MARGEN)) * h])),
      score: d.score, tipo: d.tipo, caja,
    }));
  }

  /** Una hoja de un recorte sirve si no toca un borde del recorte que esté dentro de la foto (estaría cortada) y no lo llena. */
  function sirveDelRecorte(d, ancho, alto) {
    const [x0, y0, w, h] = d.caja, tol = BORDE * Math.min(w, h);
    for (const [x, y] of d.q) {
      if ((x - x0 < tol && x0 > 1) || (x0 + w - x < tol && x0 + w < ancho - 1) || (y - y0 < tol && y0 > 1) || (y0 + h - y < tol && y0 + h < alto - 1)) return false;
    }
    return area(d.q) <= LLENA * w * h;
  }

  /** Mira de nuevo la hoja en un recorte centrado en ella; devuelve la hoja confirmada (con su forma y puntuación de cerca) o null. */
  async function confirmar(fuente, ancho, alto, d, mirar) {
    const xs = d.q.map((p) => p[0]), ys = d.q.map((p) => p[1]);
    const cx = (Math.min(...xs) + Math.max(...xs)) / 2, cy = (Math.min(...ys) + Math.max(...ys)) / 2;
    const mw = (Math.max(...xs) - Math.min(...xs)) * AMPLIA / 2, mh = (Math.max(...ys) - Math.min(...ys)) * AMPLIA / 2;
    const x0 = Math.max(0, cx - mw), y0 = Math.max(0, cy - mh), x1 = Math.min(ancho, cx + mw), y1 = Math.min(alto, cy + mh);
    if (x1 - x0 < 8 || y1 - y0 < 8) return null;
    for (const e of await mirar([x0, y0, x1 - x0, y1 - y0], 'confirmar')) {
      if (e.score >= PUNTUACION_MIN && iou(e.q, d.q) >= CONFIRMA) return { ...d, q: e.q, confirmada: e.score };
    }
    return null;
  }

  /**
   * Para una foto ya capturada (no para el video en vivo): la vista completa con rescate y, con esfuerzo 'alto', también los recortes.
   * Devuelve lo mismo que detectar(), pero `documentos` trae solo las hojas aceptadas (todas con puntuación >= PUNTUACION_MIN).
   * alMirar (opcional): se llama antes de cada mirada con { caja: [x, y, ancho, alto] | null al terminar, fase: 'completa' | 'recorte' |
   * 'confirmar' | 'listo', hojas: [[{x, y} x4], ...] las encontradas hasta ahora }; si devuelve una promesa, se espera (para animar).
   */
  function buscarHojas(fuente, ancho, alto, esfuerzo = 'normal', alMirar = null) {
    const tarea = cola.then(async () => {
      if (!sesion) throw new Error('Custos no está cargado');
      const halladas = [];
      const avisar = async (caja, fase) => { if (alMirar) { try { await alMirar({ caja, fase, hojas: halladas.map((q) => aPuntos(q)) }); } catch { /* la animación no frena la búsqueda */ } } };
      const mirar = async (caja, fase) => { await avisar(caja, fase); return correrEn(fuente, ancho, alto, caja); };
      let cand = (await mirar([0, 0, ancho, alto], 'completa')).filter((d) => d.score >= RESCATE).map((d) => ({ ...d, completa: true }));
      for (const d of cand) if (d.score >= PUNTUACION_MIN && !halladas.some((q) => iou(q, d.q) >= REPETIDA)) halladas.push(d.q);
      if (esfuerzo === 'alto') {
        for (const { lado, desde } of RECORTES) for (const fy of desde) for (const fx of desde) {
          for (const d of await mirar([fx * ancho, fy * alto, ancho * lado, alto * lado], 'recorte')) {
            if (d.score >= PUNTUACION_MIN && sirveDelRecorte(d, ancho, alto)) cand.push(d);
          }
        }
      }
      // Primero las que la vista completa ve con seguridad; después las dudosas y las de los recortes, de mayor a menor puntuación.
      const segura = (d) => d.completa && d.score >= PUNTUACION_MIN;
      cand = cand.sort((a, b) => (segura(b) - segura(a)) || (b.score - a.score));
      const unicas = [];
      const repetida = (d) => unicas.some((u) => iou(u.q, d.q) >= REPETIDA);
      for (let d of cand) {
        if (repetida(d)) continue;
        if (!segura(d)) {
          d = await confirmar(fuente, ancho, alto, d, mirar);
          if (!d || repetida(d)) continue;
          halladas.push(d.q);
        }
        unicas.push(d);
      }
      await avisar(null, 'listo');
      // El orden (la hoja «principal») sigue la puntuación de la primera mirada, como detectar().
      const docs = unicas.sort((a, b) => b.score - a.score).map((d) => ({
        esquinas: aPuntos(d.q.map(([x, y]) => [Math.min(ancho - 1, Math.max(0, x)), Math.min(alto - 1, Math.max(0, y))])),
        puntuacion: Math.max(d.score, d.confirmada || 0), tipo: d.tipo,
      }));
      const mejor = docs[0] || null;
      return { esquinas: mejor ? mejor.esquinas : null, duda: mejor ? 1 - mejor.puntuacion : 1, encontrado: !!mejor, documentos: docs };
    });
    cola = tarea.catch(() => {});
    return tarea;
  }

  /** Las hojas seguras de un resultado de detectar(), sin las repetidas (dos cajas sobre la misma hoja) y en orden de lectura. */
  function hojasDe(resultado) {
    const seguras = ((resultado && resultado.documentos) || []).filter((d) => d.puntuacion >= PUNTUACION_MIN).sort((a, b) => b.puntuacion - a.puntuacion);
    const unicas = [];
    for (const d of seguras) if (!unicas.some((u) => iou(aPares(u.esquinas), aPares(d.esquinas)) >= 0.6)) unicas.push(d);
    const caja = (d) => { const ys = d.esquinas.map((p) => p.y), xs = d.esquinas.map((p) => p.x); return { cx: (Math.min(...xs) + Math.max(...xs)) / 2, cy: (Math.min(...ys) + Math.max(...ys)) / 2, alto: Math.max(...ys) - Math.min(...ys) }; };
    const info = unicas.map((d) => ({ d, ...caja(d) })).sort((a, b) => a.cy - b.cy);
    const filas = [];   // una fila nueva cuando el centro baja más de la mitad del alto de la hoja más baja de esa fila
    for (const h of info) {
      const fila = filas[filas.length - 1];
      if (fila && h.cy - fila.cy < 0.5 * Math.min(fila.alto, h.alto)) { fila.items.push(h); fila.cy = (fila.cy * (fila.items.length - 1) + h.cy) / fila.items.length; fila.alto = Math.min(fila.alto, h.alto); }
      else filas.push({ items: [h], cy: h.cy, alto: h.alto });
    }
    return filas.flatMap((f) => f.items.sort((a, b) => a.cx - b.cx).map((h) => h.d));
  }

  /** custos: lo que devolvió detectar(); clasico: lo que devolvió EscanerDocumento.detectarEsquinas(). */
  function combinar(custos, clasico) {
    const c = custos && custos.encontrado ? ordenar(aPares(custos.esquinas)) : null;
    const v = clasico && clasico.encontrado ? ordenar(aPares(clasico.esquinas)) : null;
    if (c && v && iou(c, v) >= ACUERDO) return { esquinas: aPuntos(c.map((p, i) => [(p[0] + v[i][0]) / 2, (p[1] + v[i][1]) / 2])), encontrado: true, origen: 'ambos' };
    if (c) return { esquinas: aPuntos(c), encontrado: true, origen: 'custos' };
    return { esquinas: null, encontrado: false, origen: 'ninguno' };
  }

  return { cargar, listo, esperar, detectar, buscarHojas, combinar, iou, hojasDe, PUNTUACION_MIN };
})();
