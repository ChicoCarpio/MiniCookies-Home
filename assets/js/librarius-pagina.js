/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
/*
 * Portado de ia/versus/leer_pagina.py (que es la referencia: este archivo tiene que dar lo mismo). Sin dependencias: recibe las dos sesiones de
 * onnxruntime-web (Versus, el detector de líneas, y Librarius, el lector) ya creadas.
 *
 *   const lector = LibrariusPagina.crear({ ort, versus, librarius, alfabeto });
 *   const r = await lector.leer(gris, ancho, alto);     // gris: Uint8Array de ancho*alto (0 negro, 255 blanco)
 *   r.texto, r.lineas[{ texto, seguridad, centro, largo, alto, u, curva }], r.giro (grados), r.tiempos (ms por etapa)
 *
 * Etapas: 1) reducir la página a 1.024 px de lado largo y correr Versus; 2) componentes conexos, eje (PCA) y largo de cada línea, unir trozos;
 * 3) recortar cada línea enderezada (siguiendo su curva) y leerla; 4) orientación: votan líneas leídas al derecho y al revés; si la página estaba girada 90/180/270°,
 * se endereza y se detecta de nuevo; 5) orden de lectura por corte recursivo X-Y.
 */
(function (global) {
  'use strict';

  // ------------------------------------------------------------------ utilidades numéricas
  function redondearPar(x) {                       // como round() de Python (mitades al par)
    const f = Math.floor(x), d = x - f;
    if (d > 0.5) return f + 1;
    if (d < 0.5) return f;
    return f % 2 === 0 ? f : f + 1;
  }

  function mediana(valores) {
    const a = Array.from(valores).sort((x, y) => x - y);
    const n = a.length;
    return n % 2 ? a[(n - 1) / 2] : (a[n / 2 - 1] + a[n / 2]) / 2;
  }

  function percentil(gris, p) {                    // como np.percentile (interpolación lineal), sobre bytes
    const hist = new Uint32Array(256);
    for (let i = 0; i < gris.length; i++) hist[gris[i]]++;
    const pos = (p / 100) * (gris.length - 1), lo = Math.floor(pos), hi = Math.ceil(pos);
    const valorK = (k) => { let acum = 0; for (let v = 0; v < 256; v++) { acum += hist[v]; if (k < acum) return v; } return 255; };
    return valorK(lo) + (valorK(hi) - valorK(lo)) * (pos - lo);
  }

  // ------------------------------------------------------------------ cambio de tamaño (área al reducir; bilineal o bicúbico al ampliar)
  function tablaEje(s, d, cubico) {
    const escala = s / d, encoge = escala > 1, maxN = encoge ? Math.ceil(escala) + 2 : 4;
    const idx = new Int32Array(d * maxN), pes = new Float32Array(d * maxN), cnt = new Int32Array(d);
    for (let i = 0; i < d; i++) {
      let n = 0;
      if (encoge) {
        const a = i * escala, b = (i + 1) * escala, k0 = Math.floor(a), k1 = Math.min(s - 1, Math.ceil(b) - 1);
        let total = 0;
        for (let k = k0; k <= k1; k++) {
          const w = Math.min(b, k + 1) - Math.max(a, k);
          if (w > 1e-9) { idx[i * maxN + n] = k; pes[i * maxN + n] = w; total += w; n++; }
        }
        for (let j = 0; j < n; j++) pes[i * maxN + j] /= total;
      } else {
        const x = (i + 0.5) * escala - 0.5, x0 = Math.floor(x), f = x - x0;
        const pesos = cubico
          ? (() => {
              const A = -0.75;
              const w0 = ((A * (f + 1) - 5 * A) * (f + 1) + 8 * A) * (f + 1) - 4 * A;
              const w1 = ((A + 2) * f - (A + 3)) * f * f + 1;
              const w2 = ((A + 2) * (1 - f) - (A + 3)) * (1 - f) * (1 - f) + 1;
              return [w0, w1, w2, 1 - w0 - w1 - w2];
            })()
          : [0, 1 - f, f, 0];
        for (let j = 0; j < 4; j++) {
          if (!cubico && (j === 0 || j === 3)) continue;
          idx[i * maxN + n] = Math.min(s - 1, Math.max(0, x0 - 1 + j)); pes[i * maxN + n] = pesos[j]; n++;
        }
      }
      cnt[i] = n;
    }
    return { idx, pes, cnt, maxN };
  }

  function redimensionar(src, sw, sh, dw, dh, cubico) {
    const tx = tablaEje(sw, dw, cubico), ty = tablaEje(sh, dh, cubico);
    const medio = new Float32Array(sh * dw);
    for (let y = 0; y < sh; y++) {
      const fila = y * sw;
      for (let x = 0; x < dw; x++) {
        let acum = 0; const base = x * tx.maxN;
        for (let j = 0; j < tx.cnt[x]; j++) acum += src[fila + tx.idx[base + j]] * tx.pes[base + j];
        medio[y * dw + x] = acum;
      }
    }
    const salida = new Uint8Array(dw * dh);
    for (let y = 0; y < dh; y++) {
      const base = y * ty.maxN;
      for (let x = 0; x < dw; x++) {
        let acum = 0;
        for (let j = 0; j < ty.cnt[y]; j++) acum += medio[ty.idx[base + j] * dw + x] * ty.pes[base + j];
        salida[y * dw + x] = Math.max(0, Math.min(255, redondearPar(acum)));
      }
    }
    return salida;
  }

  function girarPagina(gris, w, h, k) {            // k = 1: 90° antihorario, 2: 180°, 3: 90° horario (como cv2.rotate); devuelve {gris, w, h}
    if (k === 2) { const s = new Uint8Array(gris.length); for (let i = 0; i < gris.length; i++) s[i] = gris[gris.length - 1 - i]; return { gris: s, w, h }; }
    const s = new Uint8Array(gris.length), nw = h, nh = w;
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const v = gris[y * w + x];
        if (k === 1) s[(w - 1 - x) * nw + y] = v;               // antihorario: (x, y) -> (y, w-1-x)
        else s[x * nw + (h - 1 - y)] = v;                        // horario: (x, y) -> (h-1-y, x)
      }
    }
    return { gris: s, w: nw, h: nh };
  }

  // ------------------------------------------------------------------ componentes conexos (8 vecinos) y forma de cada línea
  function componentes(mascara, w, h, areaMinima) {
    const etiqueta = new Uint8Array(w * h), lista = [], pila = new Int32Array(w * h);
    for (let inicio = 0; inicio < w * h; inicio++) {
      if (!mascara[inicio] || etiqueta[inicio]) continue;
      let tope = 0; pila[tope++] = inicio; etiqueta[inicio] = 1;
      const xs = [], ys = [];
      while (tope) {
        const p = pila[--tope], x = p % w, y = (p - x) / w;
        xs.push(x); ys.push(y);
        for (let dy = -1; dy <= 1; dy++) {
          const yy = y + dy; if (yy < 0 || yy >= h) continue;
          for (let dx = -1; dx <= 1; dx++) {
            const xx = x + dx; if (xx < 0 || xx >= w) continue;
            const q = yy * w + xx;
            if (mascara[q] && !etiqueta[q]) { etiqueta[q] = 1; pila[tope++] = q; }
          }
        }
      }
      if (xs.length >= areaMinima) lista.push({ xs, ys });
    }
    return lista;
  }

  function forma(px, py, f) {                      // eje (PCA), centro, largo y alto de una nube de puntos
    const n = px.length;
    let mx = 0, my = 0;
    for (let i = 0; i < n; i++) { mx += px[i]; my += py[i]; }
    mx /= n; my /= n;
    let sxx = 0, sxy = 0, syy = 0;
    for (let i = 0; i < n; i++) { const a = px[i] - mx, b = py[i] - my; sxx += a * a; sxy += a * b; syy += b * b; }
    const theta = 0.5 * Math.atan2(2 * sxy, sxx - syy);
    let ux = Math.cos(theta), uy = Math.sin(theta);
    const vx = -uy, vy = ux;
    let tmin = Infinity, tmax = -Infinity, smin = Infinity, smax = -Infinity;
    for (let i = 0; i < n; i++) {
      const a = px[i] - mx, b = py[i] - my, t = a * ux + b * uy, s = a * vx + b * vy;
      if (t < tmin) tmin = t; if (t > tmax) tmax = t; if (s < smin) smin = s; if (s > smax) smax = s;
    }
    const cx = mx + ux * (tmax + tmin) / 2 + vx * (smax + smin) / 2, cy = my + uy * (tmax + tmin) / 2 + vy * (smax + smin) / 2;
    if (ux < 0 || (Math.abs(ux) < 1e-9 && uy < 0)) { ux = -ux; uy = -uy; }
    return { centro: [cx, cy], u: [ux, uy], largo: tmax - tmin + f, alto: smax - smin + f };
  }

  // Curva de una línea (como _curva de leer_pagina.py): en la foto de un libro abierto las líneas se doblan junto al lomo, y un recorte recto
  // corta letras. La franja que marca Versus ya sigue esa curva: se ajusta un polinomio (hasta grado 3) a sus puntos, en el marco de la línea,
  // y el recorte lo sigue. Solo cambia el recorte; el orden de lectura y lo demás usan centro, largo y alto. En una línea recta casi no hace nada.
  // Medido (240 páginas deformadas, 2026-12-29): con una flecha de dos altos de línea el error baja de 2,50 a 1,77 % (el de la página plana).
  function resolver(A, b) {                        // sistema chico por eliminación con pivote
    const n = b.length;
    for (let i = 0; i < n; i++) {
      let p = i; for (let k = i + 1; k < n; k++) if (Math.abs(A[k][i]) > Math.abs(A[p][i])) p = k;
      [A[i], A[p]] = [A[p], A[i]]; [b[i], b[p]] = [b[p], b[i]];
      if (Math.abs(A[i][i]) < 1e-12) return null;
      for (let k = i + 1; k < n; k++) {
        const f = A[k][i] / A[i][i];
        for (let j = i; j < n; j++) A[k][j] -= f * A[i][j];
        b[k] -= f * b[i];
      }
    }
    const x = new Array(n).fill(0);
    for (let i = n - 1; i >= 0; i--) { let s = b[i]; for (let j = i + 1; j < n; j++) s -= A[i][j] * x[j]; x[i] = s / A[i][i]; }
    return x;
  }
  const polinomio = (k, z) => k.reduceRight((s, c) => s * z + c, 0);
  const pendiente = (k, z) => k.reduceRight((s, c, i) => (i ? s * z + i * c : s), 0);
  function curvaDeLinea(px, py, l, f) {
    const [cx, cy] = l.centro, [ex, ey] = l.u, n = px.length;
    const t = new Float64Array(n), s = new Float64Array(n);
    let t0 = Infinity, t1 = -Infinity;
    for (let i = 0; i < n; i++) {
      const a = px[i] - cx, b = py[i] - cy;
      t[i] = a * ex + b * ey; s[i] = b * ex - a * ey;
      if (t[i] < t0) t0 = t[i]; if (t[i] > t1) t1 = t[i];
    }
    const tm = (t0 + t1) / 2, th = (t1 - t0) / 2;
    if (!(th > 0)) return null;
    const grado = Math.min(3, Math.max(1, Math.floor((Math.round((t1 - t0) / f) + 1) / 6))), m = grado + 1;
    const sumas = new Float64Array(2 * grado + 1), b = new Array(m).fill(0);
    for (let i = 0; i < n; i++) {
      const z = (t[i] - tm) / th;
      for (let j = 0, p = 1; j <= 2 * grado; j++, p *= z) { sumas[j] += p; if (j < m) b[j] += p * s[i]; }
    }
    const k = resolver(Array.from({ length: m }, (_, i) => Array.from({ length: m }, (_, j) => sumas[i + j])), b);
    if (!k) return null;
    let smin = Infinity, smax = -Infinity;
    for (let i = 0; i < n; i++) { const r = s[i] - polinomio(k, (t[i] - tm) / th); if (r < smin) smin = r; if (r > smax) smax = r; }
    return { c: [cx, cy], e: [ex, ey], tm, th, k, medio: (smin + smax) / 2, largo: t1 - t0 + f, alto: smax - smin + f };
  }

  // ------------------------------------------------------------------ orden de lectura (corte recursivo X-Y)
  // Espacios entre columnas que alguna línea cruza (el detector unió dos columnas en unas filas). Basta una línea que cruce para que ordenarLineas no separe las
  // columnas y se mezcle la página. Solo vale un espacio que se ve limpio en 8 filas o más, con el principio de la columna derecha alineado, y que cruza como mucho el
  // 35 % de ellas; las que solo se asoman al espacio se recortan. Igual que cortes_de_columnas de leer_pagina.py. -> { cortes: [[línea, x0, x1]], eje }
  function cortesDeColumnas(formas) {
    const n = formas.length, cortes = [];
    if (n < 16) return { cortes, eje: null };
    let txx = 0, txy = 0, tyy = 0;
    for (const l of formas) { txx += l.largo * l.u[0] * l.u[0]; txy += l.largo * l.u[0] * l.u[1]; tyy += l.largo * l.u[1] * l.u[1]; }
    const th = 0.5 * Math.atan2(2 * txy, txx - tyy);
    let eje = [Math.cos(th), Math.sin(th)];
    if (eje[0] < 0 || (Math.abs(eje[0]) < 1e-9 && eje[1] < 0)) eje = [-eje[0], -eje[1]];
    const cy = formas.map((l) => -eje[1] * l.centro[0] + eje[0] * l.centro[1]);
    const ini = formas.map((l) => eje[0] * l.centro[0] + eje[1] * l.centro[1] - l.largo / 2), fin = formas.map((l, i) => ini[i] + l.largo);
    const h = mediana(formas.map((l) => l.alto)), usadas = new Set();
    const cuantil = (v, q) => { const a = v.slice().sort((x, y) => x - y), k = q * (a.length - 1), i = Math.floor(k); return a[i] + ((a[i + 1] === undefined ? a[i] : a[i + 1]) - a[i]) * (k - i); };
    // la vecina de la izquierda de cada línea (en su fila, con un espacio limpio entre las dos); -1 si no hay. Una sola vez: una tabla densa tiene miles de cajas
    const vecina = ini.map((a, d) => {
      let m = -1;
      for (let i = 0; i < n; i++) if (Math.abs(cy[d] - cy[i]) <= 0.6 * h && fin[i] <= a - 0.6 * h && fin[i] >= a - 5 * h && (m < 0 || fin[i] > fin[m])) m = i;
      return m;
    });
    for (;;) {
      let mejor = null;
      for (const x of ini) {
        const der = [], izq = [];
        for (let d = 0; d < n; d++) if (vecina[d] >= 0 && Math.abs(ini[d] - x) <= 0.7 * h) { der.push(d); izq.push(vecina[d]); }
        if (der.length < 8 || (mejor && der.length <= mejor.limpias)) continue;
        const g1 = cuantil(der.map((d) => ini[d]), 0.1), g0 = cuantil(izq.map((i) => fin[i]), 0.9);
        if (g1 - g0 < 0.6 * h) continue;
        const filas = der.map((d) => cy[d]).sort((a, b) => a - b), paso = mediana(filas.slice(1).map((y, i) => y - filas[i]));
        const cruza = [];
        for (let i = 0; i < n; i++) if (ini[i] < g0 - h && fin[i] > g1 + h && !usadas.has(i)) cruza.push(i);
        cruza.sort((a, b) => cy[a] - cy[b]);
        // se alarga por las filas seguidas de la columna derecha o que cruzan; un encabezado separado queda fuera
        let arriba = filas[0], abajo = filas[filas.length - 1];
        const seguidas = cy.filter((_, i) => ini[i] >= g0 - h).concat(cruza.map((i) => cy[i])).sort((a, b) => a - b);
        for (const y of seguidas) if (abajo < y && y <= abajo + 1.5 * paso) abajo = y;
        for (const y of seguidas.slice().reverse()) if (arriba - 1.5 * paso <= y && y < arriba) arriba = y;
        const dentro = (i) => arriba <= cy[i] && cy[i] <= abajo, cruzan = cruza.filter(dentro);
        const asoman = [];
        for (let i = 0; i < n; i++) if (dentro(i) && !cruza.includes(i) && !usadas.has(i) && ((ini[i] < g0 && g0 < fin[i]) || (ini[i] < g1 && g1 < fin[i]))) asoman.push(i);
        // lo que queda del espacio con lo que se asoma: si ya no alcanza para que ordenarLineas separe las columnas, se corta aunque ninguna línea cruce entera
        const queda = Math.min(g1, ...asoman.filter((i) => ini[i] > g0).map((i) => ini[i])) - Math.max(g0, ...asoman.filter((i) => fin[i] < g1).map((i) => fin[i]));
        if (!(cruzan.length || queda < 0.6 * h || asoman.some((i) => ini[i] < g0 && fin[i] > g1)) || cruzan.length > 0.35 * der.length) continue;
        mejor = { limpias: der.length, g0, g1, cruzan, asoman };
      }
      if (!mejor) return { cortes, eje };
      for (const i of mejor.cruzan.concat(mejor.asoman)) cortes.push([i, mejor.g0, mejor.g1]);
      mejor.cruzan.concat(mejor.asoman).forEach((i) => usadas.add(i));
    }
  }

  // ¿La línea tiene letras dentro del espacio x0..x1 (en `eje`)? Entonces es una línea que de verdad ocupa las dos columnas y partirla le borraría texto. Cuenta las columnas
  // de píxeles con tinta: un filete vertical o una mancha ocupan poco; las letras, más del 35 %. Una columna
  // pintada de arriba abajo es fondo oscuro o la sombra del lomo. Los 0,6 altos junto a cada borde no cuentan: el margen del recorte ya los cubre. Igual que letras_en_el_espacio
  // de leer_pagina.py.
  function letrasEnElEspacio(gris, w, h, l, x0, x1, eje) {
    const signo = l.u[0] * eje[0] + l.u[1] * eje[1] >= 0 ? 1 : -1, ux = signo * l.u[0], uy = signo * l.u[1], vx = -eje[1], vy = eje[0];
    const [cx, cy] = l.centro, tc = cx * eje[0] + cy * eje[1];
    const pixel = (t, j) => {
      const s = (j / 12 - 0.5) * 1.8 * l.alto, x = Math.floor(cx + (t - tc) * ux + s * vx + 0.5), y = Math.floor(cy + (t - tc) * uy + s * vy + 0.5);
      return gris[Math.min(h - 1, Math.max(0, y)) * w + Math.min(w - 1, Math.max(0, x))];
    };
    const ini = tc - l.largo / 2, fin = tc + l.largo / 2, a = Math.max(x0 + 0.6 * l.alto, ini), b = Math.min(x1 - 0.6 * l.alto, fin);
    if (b - a < 3) return false;
    const todo = [];
    for (let k = 0, n = Math.ceil((fin - ini) / 2); k < n; k++) for (let j = 0; j < 13; j++) todo.push(pixel(ini + 2 * k, j));
    todo.sort((x, y) => x - y);
    const bajo = todo[Math.trunc(0.05 * (todo.length - 1))], medio = todo[todo.length >> 1], alta = todo[Math.trunc(0.95 * (todo.length - 1))], corte = (bajo + alta) / 2;
    const n = Math.ceil(b - a);
    let conTinta = 0;
    for (let k = 0; k < n; k++) {
      let m = 0;
      for (let j = 0; j < 13; j++) { const g = pixel(a + k, j); if (medio >= corte ? g < corte : g > corte) m++; }
      if (m >= 2 && m <= 11) conTinta++;
    }
    return conTinta / n > 0.35;
  }

  function ordenarLineas(lineas, giro) {
    const c = Math.cos(-giro), s = Math.sin(-giro);
    const centros = lineas.map((l) => [c * l.centro[0] - s * l.centro[1], s * l.centro[0] + c * l.centro[1]]);
    const cajas = lineas.map((l, i) => [centros[i][0] - l.largo / 2, centros[i][1] - l.alto / 2, centros[i][0] + l.largo / 2, centros[i][1] + l.alto / 2]);
    const hMed = mediana(lineas.map((l) => l.alto));

    function hueco(ini, fin, minimo) {              // posición de un hueco >= minimo que ninguna línea cruza, o null
      const o = ini.map((_, i) => i).sort((a, b) => ini[a] - ini[b]);
      let borde = fin[o[0]], mejor = null;
      for (let j = 1; j < o.length; j++) {
        const k = o[j], g = ini[k] - borde;
        if (g >= minimo && (mejor === null || g > mejor[0])) mejor = [g, (ini[k] + borde) / 2];
        borde = Math.max(borde, fin[k]);
      }
      return mejor === null ? null : mejor[1];
    }

    function recursivo(ids) {
      if (ids.length <= 1) return ids.slice();
      let corte = hueco(ids.map((i) => cajas[i][0]), ids.map((i) => cajas[i][2]), 0.6 * hMed);          // columnas
      if (corte !== null) {
        const izq = ids.filter((i) => (cajas[i][0] + cajas[i][2]) / 2 < corte), der = ids.filter((i) => !izq.includes(i));
        if (izq.length && der.length) return recursivo(izq).concat(recursivo(der));
      }
      corte = hueco(ids.map((i) => cajas[i][1]), ids.map((i) => cajas[i][3]), 2.0 * hMed);                // bloques
      if (corte !== null) {
        const arriba = ids.filter((i) => (cajas[i][1] + cajas[i][3]) / 2 < corte), abajo = ids.filter((i) => !arriba.includes(i));
        if (arriba.length && abajo.length) return recursivo(arriba).concat(recursivo(abajo));
      }
      const porY = ids.slice().sort((a, b) => centros[a][1] - centros[b][1]);                            // filas
      const filas = []; let actual = [porY[0]];
      for (let j = 1; j < porY.length; j++) {
        const i = porY[j], media = actual.reduce((a, k) => a + centros[k][1], 0) / actual.length;
        if (Math.abs(centros[i][1] - media) <= 0.6 * hMed) actual.push(i); else { filas.push(actual); actual = [i]; }
      }
      filas.push(actual);
      return filas.flatMap((fila) => fila.slice().sort((a, b) => centros[a][0] - centros[b][0]));
    }
    return recursivo(lineas.map((_, i) => i));
  }

  // ------------------------------------------------------------------ piezas de la tubería (las usa `crear` y también los trabajadores)
  // `tiempos` es opcional: un objeto donde se suman los milisegundos de cada etapa.
  const marca = (tiempos, nombre, t0) => { if (tiempos) tiempos[nombre] = (tiempos[nombre] || 0) + performance.now() - t0; };

  // ctx: { ort, versus, ladoDet, umbralLogit, unir }  ->  líneas [{ centro, u, largo, alto }]
  // `lado`: lado largo al que se reduce la página (por defecto ctx.ladoDet; más chico para los títulos y letras grandes)
  async function detectarLineas(ctx, gris, w, h, tiempos, lado) {
    const { ort, versus, ladoDet, umbralLogit, unir } = ctx;
    let t0 = performance.now();
    const e = (lado || ladoDet) / Math.max(h, w);
    const pw = Math.max(32, redondearPar(w * e)), ph = Math.max(32, redondearPar(h * e));
    const pequena = redimensionar(gris, w, h, pw, ph, false);
    const aw = pw + ((32 - (pw % 32)) % 32), ah = ph + ((32 - (ph % 32)) % 32);
    const entrada = new Float32Array(aw * ah).fill(1);
    for (let y = 0; y < ph; y++) for (let x = 0; x < pw; x++) entrada[y * aw + x] = pequena[y * pw + x] / 255;
    marca(tiempos, 'preparar_versus', t0);
    t0 = performance.now();
    const salida = await versus.run({ pagina: new ort.Tensor('float32', entrada, [1, 1, ah, aw]) });
    marca(tiempos, 'versus', t0);
    t0 = performance.now();
    const mapa = salida.mapa.data, mw = aw / 2, mh = (ph + 1) >> 1, mcw = (pw + 1) >> 1;
    const mascara = new Uint8Array(mcw * mh);
    for (let y = 0; y < mh; y++) for (let x = 0; x < mcw; x++) mascara[y * mcw + x] = mapa[y * mw + x] >= umbralLogit ? 1 : 0;
    const f = 2.0 / e;
    const nubes = componentes(mascara, mcw, mh, 12).map((c) => ({ px: c.xs.map((x) => x * f + f / 2), py: c.ys.map((y) => y * f + f / 2) }));
    const formas = nubes.map((n) => forma(n.px, n.py, f));
    // unir trozos de una misma línea (mismo eje, mismo renglón y hueco pequeño)
    const padre = formas.map((_, i) => i);
    const raiz = (i) => { while (padre[i] !== i) { padre[i] = padre[padre[i]]; i = padre[i]; } return i; };
    for (let i = 0; i < formas.length; i++) {
      for (let j = i + 1; j < formas.length; j++) {
        const a = formas[i], b = formas[j];
        if (Math.abs(a.u[0] * b.u[0] + a.u[1] * b.u[1]) < 0.985) continue;
        const dx = b.centro[0] - a.centro[0], dy = b.centro[1] - a.centro[1];
        const longitudinal = Math.abs(dx * a.u[0] + dy * a.u[1]), lateral = Math.abs(dx * -a.u[1] + dy * a.u[0]);
        const caja = a.alto + b.alto, hueco = longitudinal - (a.largo + b.largo) / 2;
        if (lateral <= 0.3 * caja && hueco <= unir * caja) padre[raiz(j)] = raiz(i);
      }
    }
    const grupos = new Map();
    nubes.forEach((n, i) => { const r = raiz(i); if (!grupos.has(r)) grupos.set(r, []); grupos.get(r).push(n); });
    const lineas = [], puntos = [], sirve = (l) => !(l.largo < 2.0 * l.alto || l.alto < 3);
    for (const lista of grupos.values()) {
      const px = [].concat(...lista.map((n) => n.px)), py = [].concat(...lista.map((n) => n.py)), fm = forma(px, py, f);
      if (sirve(fm)) { lineas.push(fm); puntos.push([px, py]); }
    }
    if (!lado) {                                       // líneas que unen dos columnas: se parten en el espacio que las separa (lo que cae en él se descarta)
      const enteras = new Set();                       // líneas con letras en el espacio: no se parten
      for (let vuelta = 0, hubo = true; hubo && vuelta < 4; vuelta++) {      // otra vuelta sobre los trozos nuevos: con tres columnas o más hay más de un espacio
        hubo = false;
        const { cortes, eje } = cortesDeColumnas(lineas);
        for (const [i, x0, x1] of cortes) {
          if (enteras.has(i)) continue;
          if (letrasEnElEspacio(gris, w, h, lineas[i], x0, x1, eje)) { enteras.add(i); continue; }
          const [px, py] = puntos[i], partes = [[[], []], [[], []]];
          for (let k = 0; k < px.length; k++) {
            const t = px[k] * eje[0] + py[k] * eje[1], q = t <= x0 ? partes[0] : t >= x1 ? partes[1] : null;
            if (q) { q[0].push(px[k]); q[1].push(py[k]); }
          }
          const buenas = partes.filter((q) => q[0].length >= 12), formasNuevas = buenas.map((q) => forma(q[0], q[1], f));
          if (!buenas.length || !formasNuevas.every(sirve)) continue;
          lineas[i] = formasNuevas[0]; puntos[i] = buenas[0];
          if (buenas.length > 1) { lineas.push(formasNuevas[1]); puntos.push(buenas[1]); hubo = true; }
        }
      }
    }
    lineas.forEach((fm, i) => { const curva = curvaDeLinea(puntos[i][0], puntos[i][1], fm, f); if (curva) fm.curva = curva; });
    marca(tiempos, 'componentes', t0);
    return lineas;
  }

  // Sentido común del eje: en líneas verticales el signo de cada eje sale al azar; se alinea con el eje dominante de la página (o con `eje` si se da).
  function ejeDominante(lineas, eje) {
    if (eje) return eje;
    let txx = 0, txy = 0, tyy = 0;
    for (const l of lineas) { txx += l.largo * l.u[0] * l.u[0]; txy += l.largo * l.u[0] * l.u[1]; tyy += l.largo * l.u[1] * l.u[1]; }
    const th = 0.5 * Math.atan2(2 * txy, txx - tyy);
    return [Math.cos(th), Math.sin(th)];
  }
  function alinearEje(lineas, eje) {
    const dominante = ejeDominante(lineas, eje);
    for (const l of lineas) if (l.u[0] * dominante[0] + l.u[1] * dominante[1] < 0) l.u = [-l.u[0], -l.u[1]];
    return lineas;
  }

  // Líneas que votan la orientación: las más largas y otras repartidas por la página. Devuelve índices de `lineas`.
  function muestraOrientacion(lineas, k) {
    const orden = lineas.map((_, i) => i).sort((a, b) => lineas[b].largo - lineas[a].largo).slice(0, 4 * k);
    const mitad = k >> 1, paso = Math.max(1, Math.floor((orden.length - mitad) / (mitad + 1)));
    const otras = []; for (let i = mitad; i < orden.length; i += paso) otras.push(orden[i]);
    return orden.slice(0, mitad).concat(otras.slice(0, mitad));
  }

  // ¿Esta línea tiene letra CLARA sobre fondo oscuro? (un cartel, una franja o un recuadro oscuro dentro de una página clara). El reconocedor
  // aprendió con letra oscura sobre fondo claro: estas líneas se invierten una por una, y así una página con fondos mezclados se lee bien
  // aunque la página entera no sea oscura. El fondo es la mediana del borde del recorte (siempre es margen) y la letra, lo que se aparta
  // de él: si hay más píxeles claros que oscuros alrededor de ese fondo, la letra es clara. Con la mediana de TODO el recorte una
  // línea de letra muy negra (un título) se tomaría por fondo.
  function letraClaraLinea(px, ancho, alto) {
    const borde = [];
    for (let x = 0; x < ancho; x++) borde.push(px[x], px[ancho + x], px[(alto - 2) * ancho + x], px[(alto - 1) * ancho + x]);
    for (let y = 2; y < alto - 2; y++) borde.push(px[y * ancho], px[y * ancho + 1], px[y * ancho + ancho - 2], px[y * ancho + ancho - 1]);
    const fondo = mediana(borde);
    let claros = 0, oscuros = 0;
    for (let i = 0; i < px.length; i++) { if (px[i] > fondo + 30) claros++; else if (px[i] < fondo - 30) oscuros++; }
    return claros > oscuros;
  }

  // ctx: { alto, alturaRel, rellenoRel }  ->  { px: Uint8Array(alto * ancho), ancho }
  function recortarLinea(ctx, gris, w, h, linea, invertir, relleno) {
    const { alto, alturaRel, rellenoRel } = ctx;
    let ux = linea.u[0], uy = linea.u[1], vx = -uy, vy = ux;
    if (invertir) { ux = -ux; uy = -uy; vx = -vx; vy = -vy; }
    const curva = linea.curva, medida = curva || linea;
    const altoReal = Math.max(medida.alto * alturaRel, 8), ancho = medida.largo + 2 * rellenoRel * altoReal;
    const W = Math.max(16, redondearPar(ancho)), H = Math.max(8, redondearPar(altoReal));
    const ox = new Float64Array(W), oy = new Float64Array(W);               // dónde empieza (fila 0) cada columna del recorte
    if (curva) {
      const [ex, ey] = curva.e, { tm, th, k, medio } = curva, sentido = ux * ex + uy * ey < 0 ? -1 : 1;
      for (let X = 0; X < W; X++) {
        const t = tm + sentido * (X - W / 2), dentro = Math.min(tm + th, Math.max(tm - th, t)), z = (dentro - tm) / th;
        const s = polinomio(k, z) + pendiente(k, z) / th * (t - dentro) + medio;      // fuera de la franja sigue recto
        ox[X] = curva.c[0] + ex * t - ey * s - vx * H / 2; oy[X] = curva.c[1] + ey * t + ex * s - vy * H / 2;
      }
    } else {
      for (let X = 0; X < W; X++) { ox[X] = linea.centro[0] + ux * (X - W / 2) - vx * H / 2; oy[X] = linea.centro[1] + uy * (X - W / 2) - vy * H / 2; }
    }
    const a = new Uint8Array(W * H), wm = w - 1, hm = h - 1;
    for (let Y = 0; Y < H; Y++) {
      for (let X = 0; X < W; X++) {
        const x = ox[X] + vx * Y, y = oy[X] + vy * Y;
        const x0 = Math.floor(x), y0 = Math.floor(y), fx = x - x0, fy = y - y0;
        let p00, p10, p01, p11;
        if (x0 >= 0 && y0 >= 0 && x0 < wm && y0 < hm) {                      // caso común: los 4 vecinos están dentro de la página
          const k = y0 * w + x0; p00 = gris[k]; p10 = gris[k + 1]; p01 = gris[k + w]; p11 = gris[k + w + 1];
        } else {                                                             // borde: lo de afuera vale `relleno`
          p00 = (x0 < 0 || y0 < 0 || x0 > wm || y0 > hm) ? relleno : gris[y0 * w + x0];
          p10 = (x0 + 1 < 0 || y0 < 0 || x0 + 1 > wm || y0 > hm) ? relleno : gris[y0 * w + x0 + 1];
          p01 = (x0 < 0 || y0 + 1 < 0 || x0 > wm || y0 + 1 > hm) ? relleno : gris[(y0 + 1) * w + x0];
          p11 = (x0 + 1 < 0 || y0 + 1 < 0 || x0 + 1 > wm || y0 + 1 > hm) ? relleno : gris[(y0 + 1) * w + x0 + 1];
        }
        a[Y * W + X] = Math.floor(p00 * (1 - fx) * (1 - fy) + p10 * fx * (1 - fy) + p01 * (1 - fx) * fy + p11 * fx * fy + 0.5);
      }
    }
    const nw = Math.max(8, redondearPar(W * alto / H));
    const px = redimensionar(a, W, H, nw, alto, H <= alto);
    if (letraClaraLinea(px, nw, alto)) for (let i = 0; i < px.length; i++) px[i] = 255 - px[i];
    return { px, ancho: nw };
  }

  // Chino y japonés: un signo occidental pegado a un hanzi o kana se escribe en su forma de ancho completo («,» → «，»). En la imagen casi no se distinguen y decide
  // el contexto. Una línea sin hanzi ni kana queda igual («(ver abajo):», «f(x);»), y también una con hangul (el coreano usa los signos occidentales). No cambia el largo del texto: las posiciones de las palabras valen igual.
  // Misma regla que Investigaciones/investigacion-ocr-ia/ia/versus/evaluacion/regla-puntuacion-cjk.py (leer_pagina.py da el texto sin ella).
  const CJK = '\\u3005\\u3040-\\u30ff\\u3400-\\u4dbf\\u4e00-\\u9fff\\uf900-\\ufaff', CIERRE = '”’」』》〉）)】〕';
  const ANCHOS = { ',': '，', ';': '；', ':': '：', '!': '！', '?': '？' };
  const CON_CJK = new RegExp(`[${CJK}]`);
  const SIGNO_CJK = new RegExp(`([${CJK}${CIERRE}])([,;:!?])(?=\\s*(?:[${CJK}“‘「『《〈（(【〔${CIERRE}]|$))`, 'g');
  const PAREN_CJK = new RegExp(`\\(([^()]*[${CJK}][^()]*)\\)`, 'g');
  function puntuacionAncha(t) {
    if (!CON_CJK.test(t) || /[\uac00-\ud7a3]/.test(t)) return t;
    return t.replace(SIGNO_CJK, (_, antes, s) => antes + ANCHOS[s]).replace(PAREN_CJK, '（$1）');
  }

  // ctx: { ort, librarius, alfabeto, alto }; r = { px, ancho }  ->  { texto, seguridad }
  async function leerRecorte(ctx, r, tiempos) {
    const { ort, librarius, alfabeto, alto } = ctx;
    const t0 = performance.now();
    const ancho4 = r.ancho + ((4 - (r.ancho % 4)) % 4);
    const borde = [];
    for (let y = 0; y < alto; y++) { borde.push(r.px[y * r.ancho], r.px[y * r.ancho + 1], r.px[y * r.ancho + r.ancho - 2], r.px[y * r.ancho + r.ancho - 1]); }
    const relleno = Math.trunc(mediana(borde));
    const x = new Float32Array(alto * ancho4).fill(relleno / 255);
    for (let y = 0; y < alto; y++) for (let c = 0; c < r.ancho; c++) x[y * ancho4 + c] = r.px[y * r.ancho + c] / 255;
    const t1 = performance.now();
    const salida = (await librarius.run({ imagen: new ort.Tensor('float32', x, [1, 1, alto, ancho4]) })).logits;
    const t2 = performance.now();
    const T = salida.dims[1], C = salida.dims[2], datos = salida.data, tValido = Math.min(T, (r.ancho >> 2) + 1);
    let texto = '', previo = 0, suma = 0, nNoBlanco = 0;
    for (let t = 0; t < tValido; t++) {
      let mejor = 0, valor = -Infinity;
      for (let k = 0; k < C; k++) { const v = datos[t * C + k]; if (v > valor) { valor = v; mejor = k; } }
      if (mejor !== 0) {
        let denom = 0; for (let k = 0; k < C; k++) denom += Math.exp(datos[t * C + k] - valor);
        suma += 1 / denom; nNoBlanco++;
      }
      if (mejor !== previo && mejor !== 0) texto += alfabeto[mejor - 1];
      previo = mejor;
    }
    if (tiempos) {
      tiempos.preparar_lector = (tiempos.preparar_lector || 0) + (t1 - t0);
      tiempos.lector = (tiempos.lector || 0) + (t2 - t1);
      tiempos.decodificar = (tiempos.decodificar || 0) + (performance.now() - t2);
    }
    return { texto: puntuacionAncha(texto), seguridad: nNoBlanco ? suma / nNoBlanco : 0 };
  }

  // ------------------------------------------------------------------ títulos y letras grandes (como _letras_grandes de leer_pagina.py)
  // Versus solo ve bien letras de hasta ~7 % del ancho de la página; para las más grandes se detecta de nuevo con la página más chica y, donde esa
  // lectura sea más segura que lo detectado a la escala normal (o no hubiera nada), se usa en lugar de ello.
  function altoTipico(lineas) {                    // percentil 30 del alto ponderado por el largo (una línea normal; los pedacitos de una letra grande pesan poco)
    const orden = lineas.slice().sort((a, b) => a.alto - b.alto);
    let total = 0; for (const l of orden) total += l.largo;
    let acum = 0;
    for (const l of orden) { acum += l.largo; if (acum >= 0.3 * total) return l.alto; }
    return orden[orden.length - 1].alto;
  }
  const altoNormal = (lineas, w, h) => (lineas.length ? altoTipico(lineas) : 0.02 * Math.max(w, h));

  // Prepara las candidatas de una escala: eje alineado con el de la página. Devuelve { candidatas, normalChico }.
  function prepararCandidatas(candidatas, dominante) {
    for (const c of candidatas) {
      if (c.u[0] * dominante[0] + c.u[1] * dominante[1] < 0) c.u = [-c.u[0], -c.u[1]];
    }
    return { candidatas, normalChico: candidatas.length ? altoTipico(candidatas) : 0 };
  }

  // Candidatas que pasan las reglas de forma (no hace falta leer las demás, lo que ahorra casi todo el trabajo): bastante más altas que una línea normal a su
  // escala y sin chocar con una línea normal bien leída. `dentro` = las líneas ya detectadas que la caja cubre.
  function candidatasPosibles(lineas, candidatas, normal, normalChico, w, h, lado) {
    const buena = (l) => l.alto >= 0.5 * normal && l.seguridad >= 0.7;     // línea normal bien leída (los pedazos de un título salen chicos o con lectura al azar)
    const posibles = [];
    for (const c of candidatas) {
      const cv = [-c.u[1], c.u[0]];
      const dentro = [];
      lineas.forEach((l, i) => {
        const dx = l.centro[0] - c.centro[0], dy = l.centro[1] - c.centro[1];
        if (Math.abs(dx * c.u[0] + dy * c.u[1]) <= c.largo / 2 + 0.25 * c.alto && Math.abs(dx * cv[0] + dy * cv[1]) <= 0.75 * c.alto) dentro.push(i);
      });
      if (c.alto < 1.25 * normalChico || dentro.some((i) => buena(lineas[i]))) continue;
      const semialto = Math.max(0, c.alto - 2.0 * Math.max(w, h) / lado) / 2;
      const choca = lineas.some((l) => {
        if (!buena(l)) return false;
        const dx = l.centro[0] - c.centro[0], dy = l.centro[1] - c.centro[1];
        return Math.abs(dx * cv[0] + dy * cv[1]) < semialto + l.alto / 2 && Math.abs(dx * c.u[0] + dy * c.u[1]) < (c.largo + l.largo) / 2;
      });
      if (!choca) posibles.push({ c, dentro });
    }
    return posibles;
  }

  // posibles: lo que devolvió candidatasPosibles; lecturas[k] = {texto, seguridad} de posibles[k].c. Devuelve las líneas con los títulos puestos en su lugar.
  function elegirGrandes(lineas, posibles, lecturas, invertir) {
    const nuevas = [], quitar = new Set();
    posibles.forEach(({ c, dentro }, k) => {
      const { texto, seguridad } = lecturas[k];
      if (!texto.trim() || seguridad < (dentro.length ? 0.6 : 0.75)) return;
      nuevas.push({ centro: c.centro, u: invertir ? [-c.u[0], -c.u[1]] : c.u, largo: c.largo, alto: c.alto, texto, seguridad });
      dentro.forEach((i) => quitar.add(i));
    });
    return lineas.filter((_, i) => !quitar.has(i)).concat(nuevas);
  }

  const DEFECTOS = { ladoDet: 1024, alto: 24, alturaRel: 1.8, rellenoRel: 0.35, unir: 0.3, kOrientacion: 8, umbral: 0.5, escalas: [512, 256] };   // kOrientacion: 4, 8, 12 y 24 dieron lo mismo en 570 páginas

  function contextos(opciones) {
    const o = Object.assign({}, DEFECTOS, opciones);
    return {
      det: { ort: o.ort, versus: o.versus, ladoDet: o.ladoDet, umbralLogit: Math.log(o.umbral / (1 - o.umbral)), unir: o.unir },
      rec: { alto: o.alto, alturaRel: o.alturaRel, rellenoRel: o.rellenoRel },
      lec: { ort: o.ort, librarius: o.librarius, alfabeto: o.alfabeto, alto: o.alto },
      dis: o.dispositor ? { ort: o.ort, sesion: o.dispositor, separador: o.separador, clases: o.clases } : null,          // Dispositor (opcional): la estructura de la página
      kOrientacion: o.kOrientacion,
      escalas: o.escalas || [],
    };
  }

  // Dirección media de lectura de las líneas (radianes), ponderada por el largo.
  function giroDeLineas(lineas) {
    let sx = 0, sy = 0; for (const l of lineas) { sx += l.largo * l.u[0]; sy += l.largo * l.u[1]; }
    return Math.atan2(sy, sx);
  }
  function votoInvertir(s0, s1, pesos) {           // s0, s1: seguridades de leer al derecho y al revés las mismas líneas; pesos: el largo de cada una
    let suma = 0;
    for (let i = 0; i < s0.length; i++) suma += pesos[i] * (s1[i] - s0[i]);       // los pedazos cortos de una letra grande no pueden dar vuelta la página
    return suma > 0;
  }
  const cuartosDeVuelta = (giroGrados) => ((Math.round(giroGrados / 90) % 4) + 4) % 4;

  // ------------------------------------------------------------------ la tubería en un solo hilo
  function crear(opciones) {
    const ctx = contextos(opciones);
    let tiempos = {};

    async function letrasGrandes(gris, w, h, lineas, dominante, invertir, relleno) {
      const normal = altoNormal(lineas, w, h);
      for (const lado of ctx.escalas) {
        const { candidatas, normalChico } = prepararCandidatas(await detectarLineas(ctx.det, gris, w, h, tiempos, lado), dominante);
        const posibles = candidatasPosibles(lineas, candidatas, normal, normalChico, w, h, lado);
        if (!posibles.length) continue;
        const lecturas = [];
        for (const { c } of posibles) {
          const t0 = performance.now();
          const r = recortarLinea(ctx.rec, gris, w, h, c, invertir, relleno);
          marca(tiempos, 'recortar', t0);
          lecturas.push(await leerRecorte(ctx.lec, r, tiempos));
        }
        lineas = elegirGrandes(lineas, posibles, lecturas, invertir);
      }
      return lineas;
    }

    async function pasada(gris, w, h, orientar, eje) {
      const relleno = Math.trunc(percentil(gris, 80));
      let lineas = await detectarLineas(ctx.det, gris, w, h, tiempos);
      if (!lineas.length) return { texto: '', lineas: [], giro: 0, invertida: false };
      alinearEje(lineas, eje);
      const dominante = ejeDominante(lineas, eje);
      let invertir = false;
      if (orientar) {
        const s0 = [], s1 = [], muestra = muestraOrientacion(lineas, ctx.kOrientacion);
        for (const i of muestra) {
          const t0 = performance.now();
          const n0 = recortarLinea(ctx.rec, gris, w, h, lineas[i], false, relleno), n1 = recortarLinea(ctx.rec, gris, w, h, lineas[i], true, relleno);
          marca(tiempos, 'recortar', t0);
          s0.push((await leerRecorte(ctx.lec, n0, tiempos)).seguridad); s1.push((await leerRecorte(ctx.lec, n1, tiempos)).seguridad);
        }
        invertir = votoInvertir(s0, s1, muestra.map((i) => lineas[i].largo));
        tiempos.orientacion_lecturas = s0.length * 2;
      }
      for (const l of lineas) {
        const t0 = performance.now();
        const r = recortarLinea(ctx.rec, gris, w, h, l, invertir, relleno);
        marca(tiempos, 'recortar', t0);
        const lec = await leerRecorte(ctx.lec, r, tiempos);
        l.texto = lec.texto; l.seguridad = lec.seguridad;
        if (invertir) l.u = [-l.u[0], -l.u[1]];
      }
      lineas = await letrasGrandes(gris, w, h, lineas, dominante, invertir, relleno);
      const giro = giroDeLineas(lineas);
      const t0 = performance.now();
      const orden = ordenarLineas(lineas, giro);
      marca(tiempos, 'orden', t0);
      let ordenadas = orden.map((i) => lineas[i]);
      let texto = ordenadas.map((l) => l.texto).filter((t) => t.trim()).join('\n'), bloques = null;
      if (ctx.dis && global.Dispositor) {                                        // zonas de la página -> párrafos y orden por bloques; si falla, queda el orden de siempre
        try {
          const D = global.Dispositor, zonas = await D.zonasDePagina(ctx.dis.ort, ctx.dis.sesion, redimensionar, gris, w, h);
          D.tintaDeLineas(gris, w, h, ordenadas);
          const o = await D.organizar(zonas, ordenadas, D.modelosDeSesiones(ctx.dis.ort, ctx.dis.separador, ctx.dis.clases, w, h));
          if (o.lineas.length) { ordenadas = o.lineas; texto = o.texto; bloques = o.bloques; }
        } catch (e) { tiempos.estructuraError = String(e && e.message || e); }
      }
      return { texto, lineas: ordenadas, bloques, giro: giro * 180 / Math.PI, invertida: invertir };
    }

    async function leer(gris, w, h, o) {
      tiempos = {};
      const orientar = !o || o.orientar !== false;
      const r = await pasada(gris, w, h, orientar, null);
      let resultado = r;
      if (orientar && r.lineas.length) {
        const k = cuartosDeVuelta(r.giro);
        if (k) {
          const t0 = performance.now();
          const g = girarPagina(gris, w, h, k);
          marca(tiempos, 'girar', t0);
          const r2 = await pasada(g.gris, g.w, g.h, false, [1, 0]);
          if (r2.lineas.length) { r2.giroPrimeraPasada = r.giro; resultado = r2; }
        }
      }
      resultado.tiempos = tiempos;
      return resultado;
    }

    return { leer, ordenarLineas };
  }

  global.LibrariusPagina = {
    crear,
    _nucleo: { puntuacionAncha, cortesDeColumnas, letrasEnElEspacio, contextos, detectarLineas, alinearEje, ejeDominante, altoNormal, prepararCandidatas, candidatasPosibles, elegirGrandes, muestraOrientacion, recortarLinea, leerRecorte, giroDeLineas, votoInvertir, cuartosDeVuelta, girarPagina, ordenarLineas, percentil, DEFECTOS },
    _interno: { redimensionar, componentes, forma, curvaDeLinea, ordenarLineas, girarPagina, percentil, redondearPar },
  };
})(typeof window !== 'undefined' ? window : globalThis);
