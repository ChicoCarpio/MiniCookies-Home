/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Librarius: el lector de texto con IA propia de Mini Cookies (Librarius Phone V6, Phone E V4, Phone C V3 y Phone O V4, con Versus Phone V5),
// el motor de OCR del sitio (ocr.js). Corre en hilos de trabajo (Web Workers) con onnxruntime-web: el documento no sale del equipo.
//
//   OcrLibrarius.soportaIdiomas(['spa', 'rus'])   -> boolean (cualquier combinación de los 32 idiomas; una mezcla de grupos usa varios modelos)
//   const motor = await OcrLibrarius.crear(['spa', 'swe'], { estructura: true })   -> { leerPagina(canvas), cerrar() }   (rechaza si el navegador no puede)
//        `estructura: true` suma Dispositor Phone V1: el texto sale por párrafos y en orden de bloques, y leerPagina devuelve además `bloques: [{ clase, texto }]`.
//        Con chino, japonés o coreano usa Librarius Phone O V4; con cirílico, Librarius Phone C V3; con algún idioma de IDIOMAS_PHONE_E_V4,
//        Librarius Phone E V4 (23 idiomas); con solo los seis de Librarius Phone V6, ese. Cada modelo trae el alfabeto de los seis primeros;
//        todos leen además los signos nuevos (₡ y otras monedas, casillas, viñetas, flechas, fracciones).
//   const r = await motor.leerPagina(canvas)      -> { texto, palabras: [{ texto, x, y, ancho, alto, angulo }] }
//        x, y: esquina inferior izquierda de la palabra sobre la línea base, en píxeles del canvas (y hacia abajo);
//        ancho/alto en píxeles; angulo: grados antihorarios (para dibujar texto invisible inclinado en el PDF).
//        Las cajas por palabra se reparten dentro de cada línea según la cantidad de caracteres (aproximadas).
// Supone cargados vendor.js (rutaVendor) y los tres archivos librarius-*.js (esta pieza los carga si faltan).
(function () {
  'use strict';
  const IDIOMAS = new Set(['spa', 'eng', 'por', 'fra', 'deu', 'ita']);
  // Librarius Phone E V4 lee estos 17 además de los seis anteriores (códigos de idioma ISO 639-2, los de ocr-pdf.html).
  const IDIOMAS_PHONE_E_V4 = new Set(['nld', 'swe', 'dan', 'nor', 'fin', 'pol', 'ces', 'slk', 'hun', 'ron', 'tur', 'cat', 'hrv', 'slv', 'lit', 'lav', 'est']);
  // Librarius Phone O V4 lee chino simplificado, japonés y coreano, y también las letras latinas, cifras y signos que aparecen dentro de esos textos.
  // Entrada de 32 px de alto, como los demás lectores.
  const IDIOMAS_PHONE_O_V4 = new Set(['chi_sim', 'jpn', 'kor']);
  // Librarius Phone C V3 lee ruso (también con la ortografía anterior a 1918), ucraniano, bielorruso, búlgaro, serbio y macedonio.
  const IDIOMAS_PHONE_C_V3 = new Set(['rus', 'ukr', 'bel', 'bul', 'srp', 'mkd']);
  // Cada clave es el nombre público del modelo (los archivos de assets/modelos/ se llaman igual): nunca el código interno del entrenamiento.
  const FAMILIAS = [['phone-o-v4', IDIOMAS_PHONE_O_V4], ['phone-c-v3', IDIOMAS_PHONE_C_V3], ['phone-e-v4', IDIOMAS_PHONE_E_V4]];
  const familiasDe = (idiomas) => FAMILIAS.filter(([, s]) => (idiomas || []).some((i) => s.has(i))).map(([c]) => c);
  const MODELOS = {
    'phone-v6': { lector: 'librarius-phone-v6-int8.onnx', alfabeto: 'librarius-alfabeto-phone-v6.json', alto: 32 },
    'phone-e-v4': { lector: 'librarius-phone-e-v4-int8.onnx', alfabeto: 'librarius-alfabeto-phone-e-v4.json', alto: 32 },
    'phone-c-v3': { lector: 'librarius-phone-c-v3-int8.onnx', alfabeto: 'librarius-alfabeto-phone-c-v3.json', alto: 32 },
    'phone-o-v4': { lector: 'librarius-phone-o-v4-int8.onnx', alfabeto: 'librarius-alfabeto-phone-o-v4.json', alto: 32 },
  };
  const LADO_MAXIMO = 3200;   // lado largo máximo de la página que se le pasa a Librarius (más no aporta: las líneas se reescalan a 24 o 32 px)

  // Cualquier combinación de los 32 idiomas: los seis primeros van con cualquier modelo (todos traen su alfabeto) y una mezcla de
  // grupos (p. ej. ruso y polaco, o japonés y ruso) se lee con un modelo por grupo y se elige, línea por línea, la lectura más segura.
  // Si se pidió alguno de los seis primeros junto con otro grupo, también lee Phone V6: es el mejor en esos seis.
  const soportaIdiomas = (idiomas) => idiomas.length > 0 && idiomas.every((i) => IDIOMAS.has(i) || FAMILIAS.some(([, s]) => s.has(i)));
  const modelosPara = (idiomas) => {
    const f = familiasDe(idiomas);
    return !f.length ? ['phone-v6'] : (idiomas || []).some((i) => IDIOMAS.has(i)) ? ['phone-v6', ...f] : f;
  };
  const enIngles = () => /^en/i.test(document.documentElement.lang || '');

  // Color sobre color: el gris (77 R + 150 G + 29 B) junta una letra y un fondo de distinto color pero del mismo brillo (rojo sobre verde,
  // blanco sobre celeste…), y la letra desaparece. Por bloques de la página: donde el gris casi no separa nada pero los colores sí (el eje
  // principal de los colores del bloque tiene mucha más variación que el gris), se usa la proyección sobre ese eje, con el fondo (la mayoría)
  // claro. Los bloques lisos (márgenes) toman el eje de un vecino con color, hasta dos bloques, para que no quede un marco gris. Donde el gris
  // ya separa, queda idéntico: en 968 escaneos reales no se activó en ninguno. El peso se interpola entre bloques para que no haya saltos.
  // Medido (40 páginas por conjunto, 2026-12-07): página entera de color 99,99 % → 5,92 % de error; franja 41,43 → 8,93 %; poco contraste
  // 18,57 → 5,78 %; las mismas páginas sin color, 5,99 % antes y después. Prototipo: investigacion-ocr-ia, ia/versus/evaluacion/gris-color.py.
  function ejePrincipal(c) {                       // matriz 3×3 simétrica [a00,a01,a02,a11,a12,a22] → { valor, vector } mayores (Jacobi)
    const a = [[c[0], c[1], c[2]], [c[1], c[3], c[4]], [c[2], c[4], c[5]]], v = [[1, 0, 0], [0, 1, 0], [0, 0, 1]];
    for (let barrido = 0; barrido < 12; barrido++) {
      for (const [p, q] of [[0, 1], [0, 2], [1, 2]]) {
        if (Math.abs(a[p][q]) < 1e-9) continue;
        const th = (a[q][q] - a[p][p]) / (2 * a[p][q]);
        const t = Math.sign(th || 1) / (Math.abs(th) + Math.sqrt(th * th + 1)), co = 1 / Math.sqrt(t * t + 1), s = t * co;
        for (let k = 0; k < 3; k++) { const x = a[k][p], y = a[k][q]; a[k][p] = co * x - s * y; a[k][q] = s * x + co * y; }
        for (let k = 0; k < 3; k++) { const x = a[p][k], y = a[q][k]; a[p][k] = co * x - s * y; a[q][k] = s * x + co * y; }
        for (let k = 0; k < 3; k++) { const x = v[k][p], y = v[k][q]; v[k][p] = co * x - s * y; v[k][q] = s * x + co * y; }
      }
    }
    let m = 0; for (let k = 1; k < 3; k++) if (a[k][k] > a[m][m]) m = k;
    return { valor: a[m][m], vector: [v[0][m], v[1][m], v[2][m]] };
  }
  function percentiles(q, ps) {                    // como np.percentile (interpolación lineal)
    const s = Float32Array.from(q).sort();
    return ps.map((p) => { const pos = (p / 100) * (s.length - 1), lo = Math.floor(pos), hi = Math.ceil(pos); return s[lo] + (s[hi] - s[lo]) * (pos - lo); });
  }
  function grisConColor(d, g, w, h, bloques = 36, minimo = 12, umbral = 0.6, heredar = 2) {
    const W0 = 77 / 256, W1 = 150 / 256, W2 = 29 / 256;
    const lado = Math.max(48, Math.round(Math.max(w, h) / bloques)), ny = Math.ceil(h / lado), nx = Math.ceil(w / lado), n = nx * ny;
    let alfa = new Float32Array(n);
    const ejes = new Float32Array(n * 3), lo = new Float32Array(n), hi = new Float32Array(n).fill(1), liso = new Uint8Array(n);
    let alguno = false;
    for (let by = 0; by < ny; by++) {
      for (let bx = 0; bx < nx; bx++) {
        const y0 = by * lado, y1 = Math.min(h, y0 + lado), x0 = bx * lado, x1 = Math.min(w, x0 + lado), cnt = (y1 - y0) * (x1 - x0);
        if (cnt < 64) continue;
        let sr = 0, sg = 0, sb = 0, rr = 0, rg = 0, rb = 0, gg = 0, gb = 0, bb = 0;
        for (let y = y0; y < y1; y++) {
          for (let x = x0, i = (y * w + x0) * 4; x < x1; x++, i += 4) {
            const r = d[i], gr = d[i + 1], b = d[i + 2];
            sr += r; sg += gr; sb += b; rr += r * r; rg += r * gr; rb += r * b; gg += gr * gr; gb += gr * b; bb += b * b;
          }
        }
        const mr = sr / cnt, mg = sg / cnt, mb = sb / cnt, k = cnt / (cnt - 1);
        const c = [(rr / cnt - mr * mr) * k, (rg / cnt - mr * mg) * k, (rb / cnt - mr * mb) * k, (gg / cnt - mg * mg) * k, (gb / cnt - mg * mb) * k, (bb / cnt - mb * mb) * k];
        const { valor, vector } = ejePrincipal(c);
        const sEje = Math.sqrt(Math.max(valor, 0)) / Math.sqrt(3);
        const vGris = W0 * W0 * c[0] + W1 * W1 * c[3] + W2 * W2 * c[5] + 2 * (W0 * W1 * c[1] + W0 * W2 * c[2] + W1 * W2 * c[4]);
        const sGris = Math.sqrt(Math.max(vGris, 0)), b0 = by * nx + bx;
        if (sEje < minimo) { liso[b0] = 1; continue; }
        const a = Math.min(1, Math.max(0, (umbral - sGris / sEje) / 0.3));
        if (a <= 0) continue;
        let [v0, v1, v2] = vector;
        const q = new Float32Array(cnt);
        let j = 0;
        for (let y = y0; y < y1; y++) for (let x = x0, i = (y * w + x0) * 4; x < x1; x++, i += 4) q[j++] = d[i] * v0 + d[i + 1] * v1 + d[i + 2] * v2;
        let [q5, q50, q95] = percentiles(q, [3, 50, 97]);
        if (q50 - q5 < q95 - q50) { v0 = -v0; v1 = -v1; v2 = -v2; [q5, q95] = [-q95, -q5]; }   // la mayoría (el fondo) tiene que quedar clara
        alfa[b0] = a; ejes[b0 * 3] = v0; ejes[b0 * 3 + 1] = v1; ejes[b0 * 3 + 2] = v2; lo[b0] = q5; hi[b0] = q95; alguno = true;
      }
    }
    if (!alguno) return;                             // página sin color sobre color: el gris queda como estaba
    for (let it = 0; it < heredar; it++) {
      const nuevo = Float32Array.from(alfa);
      for (let by = 0; by < ny; by++) {
        for (let bx = 0; bx < nx; bx++) {
          const b0 = by * nx + bx;
          if (alfa[b0] > 0 || !liso[b0]) continue;
          let mejor = -1, mejorA = 0;
          for (const [y, x] of [[by - 1, bx], [by + 1, bx], [by, bx - 1], [by, bx + 1]]) {
            if (y < 0 || y >= ny || x < 0 || x >= nx) continue;
            const b1 = y * nx + x;
            if (alfa[b1] > mejorA) { mejorA = alfa[b1]; mejor = b1; }
          }
          if (mejor < 0) continue;
          nuevo[b0] = alfa[mejor]; lo[b0] = lo[mejor]; hi[b0] = hi[mejor];
          ejes[b0 * 3] = ejes[mejor * 3]; ejes[b0 * 3 + 1] = ejes[mejor * 3 + 1]; ejes[b0 * 3 + 2] = ejes[mejor * 3 + 2];
        }
      }
      alfa = nuevo;
    }
    // peso bilineal entre centros de bloque (como cv2.resize INTER_LINEAR); proyección con los parámetros del bloque del píxel
    const fy = ny / h, fx = nx / w;
    for (let y = 0; y < h; y++) {
      const sy = Math.min(Math.max((y + 0.5) * fy - 0.5, 0), ny - 1), ya = Math.floor(sy), yb = Math.min(ya + 1, ny - 1), ty = sy - ya;
      const by = Math.min(Math.floor(y / lado), ny - 1);
      for (let x = 0; x < w; x++) {
        const sx = Math.min(Math.max((x + 0.5) * fx - 0.5, 0), nx - 1), xa = Math.floor(sx), xb = Math.min(xa + 1, nx - 1), tx = sx - xa;
        const peso = (alfa[ya * nx + xa] * (1 - tx) + alfa[ya * nx + xb] * tx) * (1 - ty) + (alfa[yb * nx + xa] * (1 - tx) + alfa[yb * nx + xb] * tx) * ty;
        if (peso <= 0) continue;
        const b0 = by * nx + Math.min(Math.floor(x / lado), nx - 1), i = (y * w + x) * 4;
        const q = d[i] * ejes[b0 * 3] + d[i + 1] * ejes[b0 * 3 + 1] + d[i + 2] * ejes[b0 * 3 + 2];
        const proy = Math.min(255, Math.max(0, 20 + 215 * (q - lo[b0]) / Math.max(hi[b0] - lo[b0], 1)));
        const j = y * w + x;
        g[j] = Math.min(255, Math.max(0, Math.floor((1 - peso) * g[j] + peso * proy + 0.5)));
      }
    }
  }

  const BASE = document.currentScript ? new URL('.', document.currentScript.src).href : new URL('assets/js/', location.href).href;
  const absoluta = (ruta) => new URL(ruta, location.href).href;
  // Versión en la dirección de los scripts: el sitio deja que el navegador los guarde horas, y una copia vieja
  // mezclada con una nueva rompe la lectura. Subirla cuando cambie librarius-pagina.js o librarius-pagina-hilos.js,
  // y con ella la de este archivo en ocr-pdf.html y flujos-modulos.js (el mismo número; lo comprueba una prueba de probar-funciones.mjs).
  const V = '?v=26';

  function cargarScript(src) {
    return new Promise((ok, mal) => {
      if ([...document.scripts].some((s) => s.src === src)) return ok();
      const s = document.createElement('script');
      s.src = src; s.onload = ok; s.onerror = () => mal(errorMC('carga-no-cargo', { archivo: src }, 'No cargó {archivo}'));
      document.head.appendChild(s);
    });
  }

  const promesasCarga = {}, motores = {};      // carga por modelo ('phone-v6', 'phone-e-v4'…) y motor por combinación de modelos
  const alfabetos = {};                        // letras que conoce cada modelo (Set), para combinar lecturas
  // Las páginas pasan de a una por el único lector: su detector guarda la página que está leyendo, y Flujos pide varias a la vez.
  let fila = Promise.resolve();

  function cargarModelo(clave, estructura) {
    const llave = estructura ? clave + '+estructura' : clave;     // con «+estructura» el detector lleva además Dispositor
    if (!promesasCarga[llave]) promesasCarga[llave] = (async () => {
      if (!window.LibrariusPagina) await cargarScript(BASE + 'librarius-pagina.js' + V);
      if (!window.LibrariusPaginaHilos) await cargarScript(BASE + 'librarius-pagina-hilos.js' + V);
      const alfabeto = (await (await fetch(BASE + '../modelos/' + MODELOS[clave].alfabeto)).json()).alfabeto;
      alfabetos[clave] = new Set(alfabeto);
      return LibrariusPaginaHilos.crear({
        rutaOrt: absoluta(rutaVendor('onnxruntime-web/1.20.1/')),
        rutaPagina: BASE + 'librarius-pagina.js' + V,
        rutaHilo: BASE + 'librarius-hilo.js',
        modeloVersus: BASE + '../modelos/versus-phone-v5.onnx' + V,
        modeloLibrarius: BASE + '../modelos/' + MODELOS[clave].lector + V,
        alfabeto,
        opciones: { alto: MODELOS[clave].alto },
        hilos: Math.max(1, Math.min(4, (navigator.hardwareConcurrency || 4) - 1)),
        // Dispositor (solo con el esfuerzo alto): la estructura de la página; la lleva el detector, que ya tiene la página
        ...(estructura ? { modeloDispositor: BASE + '../modelos/dispositor-phone-v1.onnx' + V, modeloSeparador: BASE + '../modelos/dispositor-phone-v1-separador.onnx' + V, modeloClases: BASE + '../modelos/dispositor-phone-v1-clases.onnx' + V, rutaDispositor: BASE + 'dispositor.js' + V } : {}),
      });
    })().catch((e) => { promesasCarga[llave] = null; throw e; });
    return promesasCarga[llave];
  }

  // Con varios modelos: la página se lee con cada uno, la base es la lectura más segura en conjunto (su orientación y sus líneas) y
  // cada línea se queda con el texto del modelo que la leyó con más seguridad (la línea del otro modelo es la de centro más cercano).
  // Excepción: si una lectura difiere de la otra solo en letras que el otro modelo no conoce (p. ej. «₡12.500» contra «(12.500»),
  // gana esa aunque la otra parezca más segura: el otro modelo no podía leerlas y puso la letra suya más parecida.
  function distancia(a, b) {
    a = [...a]; b = [...b];
    let previa = Array.from({ length: b.length + 1 }, (_, j) => j);
    for (let i = 1; i <= a.length; i++) {
      const fila = [i];
      for (let j = 1; j <= b.length; j++) fila[j] = Math.min(previa[j] + 1, fila[j - 1] + 1, previa[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      previa = fila;
    }
    return previa[b.length];
  }
  function soloLetrasAjenas(a, b, alfabetoB) {
    if (!a || !b || !alfabetoB) return false;
    const ajenas = [...a].filter((c) => c !== ' ' && !alfabetoB.has(c)).length;
    return ajenas > 0 && distancia(a, b) <= ajenas;
  }
  function combinar(lecturas) {
    const media = (r) => r.lineas.length ? r.lineas.reduce((s, l) => s + (l.seguridad || 0) * l.largo, 0) / r.lineas.reduce((s, l) => s + l.largo, 0) : 0;
    const orden = [...lecturas].sort((a, b) => media(b) - media(a));
    const base = orden[0];
    const lineas = base.lineas.map((l) => {
      let mejor = l, deMejor = base;
      for (const otra of orden.slice(1)) {
        let cerca = null, d = Infinity;
        for (const m of otra.lineas) {
          const dd = Math.hypot(m.centro[0] - l.centro[0], m.centro[1] - l.centro[1]);
          if (dd < d) { d = dd; cerca = m; }
        }
        if (!cerca || d >= 0.5 * Math.max(l.alto, 1)) continue;
        const ajenaCerca = soloLetrasAjenas(cerca.texto, mejor.texto, deMejor.alfabeto);
        const ajenaMejor = soloLetrasAjenas(mejor.texto, cerca.texto, otra.alfabeto);
        if (ajenaCerca || (!ajenaMejor && (cerca.seguridad || 0) > (mejor.seguridad || 0))) {
          mejor = { ...l, texto: cerca.texto, seguridad: cerca.seguridad }; deMejor = otra;
        }
      }
      return mejor;
    });
    // Con Dispositor las líneas traen su bloque: el texto sale por párrafos, como lo armó la base
    const conBloques = window.Dispositor && lineas.some((l) => l.bloque !== undefined);
    return { ...base, lineas, texto: conBloques ? Dispositor.textoDeLineas(lineas) : lineas.map((l) => l.texto).filter((x) => x && x.trim()).join('\n') };
  }

  async function crear(idiomas, opciones) {
    const estructura = !!(opciones && opciones.estructura);
    if (typeof Worker !== 'function' || typeof WebAssembly !== 'object') {
      throw new Error(enIngles() ? 'This browser cannot run the text recognizer (it needs Web Workers and WebAssembly). Try an up-to-date Chrome, Edge, Firefox or Safari.'
        : 'Este navegador no puede correr el lector de texto (necesita Web Workers y WebAssembly). Probá con Chrome, Edge, Firefox o Safari actualizados.');
    }
    const claves = modelosPara(idiomas), clave = claves.join('+') + (estructura ? '+estructura' : '');
    if (motores[clave]) return motores[clave];
    let lectores;
    try {
      lectores = await Promise.all(claves.map((c) => cargarModelo(c, estructura)));
      if (estructura && !window.Dispositor) await cargarScript(BASE + 'dispositor.js' + V);
    } catch (e) {
      if (estructura) {                                // Dispositor no cargó: se lee igual, con el orden de líneas de siempre (sin párrafos ni .md/.docx)
        for (const c of claves) {                      // y se cierran los lectores con estructura que sí cargaron (no quedan hilos de más en memoria)
          const p = promesasCarga[c + '+estructura'];
          promesasCarga[c + '+estructura'] = null;
          if (p) p.then((l) => l.cerrar(), () => {});
        }
        return crear(idiomas, {});
      }
      throw e;
    }

    // Gris de la página (≤ LADO_MAXIMO) y factor para volver a los píxeles del canvas original.
    function aGris(canvas) {
      const f = Math.min(1, LADO_MAXIMO / Math.max(canvas.width, canvas.height));
      const w = Math.max(1, Math.round(canvas.width * f)), h = Math.max(1, Math.round(canvas.height * f));
      const c = document.createElement('canvas'); c.width = w; c.height = h;
      const x = c.getContext('2d', { willReadFrequently: true });
      x.fillStyle = '#fff'; x.fillRect(0, 0, w, h);
      x.imageSmoothingQuality = 'high';
      x.drawImage(canvas, 0, 0, w, h);
      const d = x.getImageData(0, 0, w, h).data, g = new Uint8Array(w * h);
      for (let i = 0, j = 0; j < g.length; i += 4, j++) g[j] = (d[i] * 77 + d[i + 1] * 150 + d[i + 2] * 29) >> 8;
      grisConColor(d, g, w, h);
      // Ya no se invierte la página entera cuando es oscura: Versus encuentra las líneas con cualquier polaridad y cada línea de letra clara
      // sobre fondo oscuro se invierte sola al recortarla (letraClaraLinea en librarius-pagina.js), así también se leen las páginas con fondos mezclados.
      return { gris: g, w, h, factor: f };
    }

    // Las líneas vienen en el marco de la página girada (si Librarius la enderezó k·90°): se pasan al marco original.
    function aMarcoOriginal(l, k, w, h) {
      let [cx, cy] = l.centro, [ux, uy] = l.u;
      if (k === 1) { [cx, cy, ux, uy] = [w - 1 - cy, cx, -uy, ux]; }
      else if (k === 2) { [cx, cy, ux, uy] = [w - 1 - cx, h - 1 - cy, -ux, -uy]; }
      else if (k === 3) { [cx, cy, ux, uy] = [cy, h - 1 - cx, uy, -ux]; }
      return { cx, cy, ux, uy };
    }

    function leerPagina(canvas) {
      const turno = fila.then(() => leerUna(canvas));
      fila = turno.catch(() => {});
      return turno;
    }

    async function leerUna(canvas) {
      const g = aGris(canvas);
      const lecturas = [];
      for (let i = 0; i < lectores.length; i++) {      // de a uno: comparten los núcleos
        lecturas.push({ ...(await lectores[i].leer(g.gris, g.w, g.h)), alfabeto: alfabetos[claves[i]] });
      }
      const r = lecturas.length > 1 ? combinar(lecturas) : lecturas[0];
      const k = r.giroPrimeraPasada !== undefined ? LibrariusPagina._nucleo.cuartosDeVuelta(r.giroPrimeraPasada) : 0;
      const palabras = [];
      for (const l of r.lineas) {
        const texto = (l.texto || '').trim();
        if (!texto) continue;
        const { cx, cy, ux, uy } = aMarcoOriginal(l, k, g.w, g.h);
        const vx = -uy, vy = ux;                              // perpendicular hacia "abajo" de la línea
        const largo = l.largo / g.factor, alto = l.alto / g.factor;
        const total = l.texto.length || 1;
        const angulo = Math.atan2(-uy, ux) * 180 / Math.PI;   // antihorario, con la y de la imagen hacia abajo
        const re = /\S+/g; let m;
        while ((m = re.exec(l.texto))) {
          const t0 = m.index / total * largo, t1 = (m.index + m[0].length) / total * largo;
          const ox = cx / g.factor + ux * (t0 - largo / 2) + vx * alto * 0.9, oy = cy / g.factor + uy * (t0 - largo / 2) + vy * alto * 0.9;
          palabras.push({ texto: m[0], x: ox, y: oy, ancho: t1 - t0, alto: alto * 1.8, angulo });
        }
      }
      // Con estructura, una página sin texto (en blanco) da una lista vacía, no null: null es «no hay estructura» y apaga el Markdown y el Word de todo el documento
      const bloques = !estructura ? null : r.lineas.some((l) => l.bloque !== undefined) ? Dispositor.bloquesDeLineas(r.lineas) : (r.texto || '').trim() ? [{ clase: 'parrafo', texto: r.texto }] : [];      // si Dispositor falló en esta página, su texto va como un solo párrafo: el .md y el .docx no se apagan para todo el documento
      return { texto: r.texto, palabras, bloques };
    }

    // Varios pedidos simultáneos esperan la misma carga: todos reciben el mismo motor (y la misma fila).
    if (motores[clave]) return motores[clave];
    motores[clave] = { leerPagina, cerrar() { claves.forEach((c, i) => { lectores[i].cerrar(); promesasCarga[estructura ? c + '+estructura' : c] = null; }); motores[clave] = null; } };
    return motores[clave];
  }

  window.OcrLibrarius = { soportaIdiomas, crear };
})();
