/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Dispositor: la estructura de una página con IA propia de Mini Cookies (Dispositor Phone V1, tres modelos chicos en ONNX con onnxruntime-web): el modelo de zonas marca las ZONAS de la
// página (título, párrafo, lista, tabla, imagen, pie de foto, encabezado o pie de página); el separador de párrafos decide, para cada par de líneas seguidas de una columna, si la
// segunda abre un bloque nuevo; y el clasificador de bloques corrige la clase de cada bloque (título, párrafo, lista, pie de foto) cuando está seguro. Con eso las líneas que lee
// Librarius quedan agrupadas en bloques y en orden de lectura. Si los modelos no están o fallan, quien llama sigue con el orden de líneas de siempre.
//
//   const zonas = await Dispositor.zonasDePagina(ort, sesion, LibrariusPagina._interno.redimensionar, gris, w, h)   -> [{ clase, caja: [x0, y0, x1, y1] }]  (píxeles de la página)
//   const modelos = Dispositor.modelosDeSesiones(ort, sesionSeparador, sesionClases, w, h)   -> { cortes, clases, ancho, alto } (las sesiones se pueden omitir)
//   const r = await Dispositor.estructurar(zonas, lineas, modelos)   (lineas: [{ caja, texto? }] en píxeles de la página) -> { bloques: [{ clase, caja, lineas: [índices en orden] }], fuera: [índices] }
//        `bloques` viene en orden de lectura; `fuera` son las líneas de encabezado y pie de página (no entran en el orden). Sin `modelos`, cada zona queda como un solo bloque.
//   Dispositor.organizar(zonas, lineasDeLibrarius, modelos)   -> { lineas (en orden), bloques, texto }: lo anterior sobre las líneas que lee Librarius (las marca con `bloque` y `claseBloque`)
//   Dispositor.organizarPlano / Dispositor.aplicar: lo mismo en dos pasos (datos simples entre hilos: el detector calcula el plano y la página lo aplica)
//   Dispositor.aMarkdown(paginas) / Dispositor.aDocx(paginas)   (paginas: una lista de bloques { clase, texto } por página) -> texto Markdown / documento para EscritorDocx
//   Dispositor.cajaDeLinea({ centro, u, largo, alto })   -> [x0, y0, x1, y1] de una línea de Librarius (orientada)
// Medido en páginas reales anotadas a mano (investigacion-estructura-ia), con las líneas que dan Versus y Librarius y validación cruzada: ver 08 de esa carpeta.
(function (global) {
  'use strict';
  const CLASES = ['titulo', 'parrafo', 'lista', 'tabla', 'imagen', 'pie_de_foto', 'encabezado_pie'];
  const LADO = 768;                                 // lado largo de la página que ve el modelo
  const SIN_PARTIR = new Set(['titulo', 'imagen', 'tabla', 'pie_de_foto']);

  const mediana = (v) => { const s = Array.from(v).sort((a, b) => a - b), n = s.length; return n ? (n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2) : 0; };
  const centro = (c) => [(c[0] + c[2]) / 2, (c[1] + c[3]) / 2];
  const dentro = (p, c) => p[0] >= c[0] && p[0] <= c[2] && p[1] >= c[1] && p[1] <= c[3];
  const area = (c) => (c[2] - c[0]) * (c[3] - c[1]);
  const union = (a, b) => [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])];

  function cajaDeLinea(l) {
    const ux = Math.abs(l.u[0]), uy = Math.abs(l.u[1]);
    const mx = (l.largo * ux + l.alto * uy) / 2, my = (l.largo * uy + l.alto * ux) / 2;
    return [l.centro[0] - mx, l.centro[1] - my, l.centro[0] + mx, l.centro[1] + my];
  }

  // ------------------------------------------------------------------ el modelo
  // Los mapas salen a la mitad de resolución: 7 canales de logits (uno por clase, independientes). Cada clase se separa en componentes de 4 vecinos.
  function decodificar(mapa, mw, mhTotal, mcw, mh, e) {
    const zonas = [], pila = new Int32Array(mcw * mh);
    for (let c = 0; c < CLASES.length; c++) {
      const base = c * mw * mhTotal;
      const visto = new Uint8Array(mcw * mh);
      for (let inicio = 0; inicio < mcw * mh; inicio++) {
        const x0 = inicio % mcw, y0 = (inicio - x0) / mcw;
        if (visto[inicio] || !(mapa[base + y0 * mw + x0] >= 0)) continue;
        let tope = 0, n = 0, minx = x0, maxx = x0, miny = y0, maxy = y0;
        pila[tope++] = inicio; visto[inicio] = 1;
        while (tope) {
          const p = pila[--tope], x = p % mcw, y = (p - x) / mcw;
          n++; if (x < minx) minx = x; if (x > maxx) maxx = x; if (y < miny) miny = y; if (y > maxy) maxy = y;
          if (x > 0 && !visto[p - 1] && mapa[base + y * mw + x - 1] >= 0) { visto[p - 1] = 1; pila[tope++] = p - 1; }
          if (x < mcw - 1 && !visto[p + 1] && mapa[base + y * mw + x + 1] >= 0) { visto[p + 1] = 1; pila[tope++] = p + 1; }
          if (y > 0 && !visto[p - mcw] && mapa[base + (y - 1) * mw + x] >= 0) { visto[p - mcw] = 1; pila[tope++] = p - mcw; }
          if (y < mh - 1 && !visto[p + mcw] && mapa[base + (y + 1) * mw + x] >= 0) { visto[p + mcw] = 1; pila[tope++] = p + mcw; }
        }
        if (n < 6) continue;
        // +1 píxel del mapa por lado: se deshace el encogido con que se entrenó cada caja
        zonas.push({ clase: CLASES[c], caja: [(minx - 1) * 2 / e, (miny - 1) * 2 / e, (maxx + 2) * 2 / e, (maxy + 2) * 2 / e] });
      }
    }
    return zonas;
  }

  async function zonasDePagina(ort, sesion, redimensionar, gris, w, h) {
    const e = LADO / Math.max(w, h);
    const pw = Math.max(32, Math.round(w * e)), ph = Math.max(32, Math.round(h * e));
    const pequena = redimensionar(gris, w, h, pw, ph, false);
    const aw = pw + ((32 - (pw % 32)) % 32), ah = ph + ((32 - (ph % 32)) % 32);
    const entrada = new Float32Array(aw * ah).fill(1);
    for (let y = 0; y < ph; y++) for (let x = 0; x < pw; x++) entrada[y * aw + x] = pequena[y * pw + x] / 255;
    const salida = await sesion.run({ pagina: new ort.Tensor('float32', entrada, [1, 1, ah, aw]) });
    return decodificar(salida.mapa.data, aw / 2, ah / 2, (pw + 1) >> 1, (ph + 1) >> 1, e);
  }

  // ------------------------------------------------------------------ reglas de párrafo (solo geometría)
  // Trozos de una misma fila (fórmulas, exponentes, huecos chicos) se funden en una línea. Devuelve { cajas: Map(id -> caja), mapa: Map(índice original -> id) }.
  // Texto corto que es un número o una etiqueta (548, 1., (A.16), [3], «Fig. 44», «Tableau 3»): hasta 12 caracteres, al menos un dígito, a lo sumo 8 letras y un espacio (igual que hibrido.etiqueta).
  // Texto con aspecto de fórmula: signos de operación, letras griegas o símbolos matemáticos (igual que hibrido.mate).
  const mate = (t) => Array.from(t || '').some((c) => '=+±√∑∫∂∇'.includes(c) || (c >= 'Ͱ' && c <= 'Ͽ') || (c >= '∀' && c <= '⋿'));
  function etiqueta(t) {
    const cs = Array.from((t || '').trim());
    if (cs.length < 1 || cs.length > 12 || cs.filter((c) => c === ' ').length > 1) return false;
    let d = 0, l = 0;
    for (const c of cs) { if (/\p{Nd}/u.test(c)) d++; else if (/\p{L}/u.test(c)) l++; else if (!'.-()[]: '.includes(c)) return false; }
    return d >= 1 && l <= 8;
  }
  // Etiquetas que forman una columna: otras dos o más etiquetas (de `ids`) se solapan con ella en horizontal (números de página a la derecha de un índice).
  function etiquetasEnColumna(cajas, textos, ids) {
    const es = ids.filter((i) => etiqueta(textos[i])), sale = new Set();
    for (const i of es) {
      let n = 0;
      for (const j of es) {
        if (j === i) continue;
        const ov = Math.min(cajas[i][2], cajas[j][2]) - Math.max(cajas[i][0], cajas[j][0]);
        if (ov >= 0.5 * Math.min(cajas[i][2] - cajas[i][0], cajas[j][2] - cajas[j][0])) n++;
      }
      if (n >= 2) sale.add(i);
    }
    return sale;
  }
  // Grupos de líneas que son partes de una misma fórmula aunque el modelo de zonas las haya puesto en zonas distintas (igual que hibrido.pegar_formulas).
  function pegarFormulas(cajas, textos, ids) {
    const padre = new Map(ids.map((i) => [i, i]));
    const raiz = (i) => { while (padre.get(i) !== i) { padre.set(i, padre.get(padre.get(i))); i = padre.get(i); } return i; };
    const corto = (i) => (textos[i] || '').trim().length <= 3;
    for (let a = 0; a < ids.length; a++) for (let b = a + 1; b < ids.length; b++) {
      const i = ids[a], j = ids[b], A = cajas[i], B = cajas[j], ha = A[3] - A[1], hb = B[3] - B[1], hh = Math.max(ha, hb), ti = textos[i] || '', tj = textos[j] || '';
      if (!(corto(i) || corto(j) || mate(ti) || mate(tj))) continue;
      if (etiqueta(ti) || etiqueta(tj)) continue;
      const yo = Math.min(A[3], B[3]) - Math.max(A[1], B[1]), dx = Math.max(B[0] - A[2], A[0] - B[2]);
      const ov = Math.min(A[2], B[2]) - Math.max(A[0], B[0]), gv = Math.max(B[1] - A[3], A[1] - B[3]);
      const solape = Math.max(0, ov) * Math.max(0, yo);
      let ok = (yo >= 0.3 * Math.min(ha, hb) && dx >= -0.3 * hh && dx < 0.6 * hh) || solape >= 0.5 * Math.min((A[2] - A[0]) * ha, (B[2] - B[0]) * hb);
      if (!ok && ov >= 0.5 * Math.min(A[2] - A[0], B[2] - B[0]) && gv >= -0.3 * Math.min(ha, hb) && gv < 0.5 * hh && (A[2] - A[0] <= 12 * hh || B[2] - B[0] <= 12 * hh)) ok = true;
      if (ok) padre.set(raiz(i), raiz(j));
    }
    const g = new Map();
    for (const i of ids) { const r = raiz(i); if (!g.has(r)) g.set(r, []); g.get(r).push(i); }
    return Array.from(g.values()).filter((v) => v.length > 1);
  }
  // Glosarios y listas de definiciones: una columna de siglas (palabra corta con mayúscula, al menos 5 alineadas a la izquierda) y, en la misma fila de cada una, una definición
  // cuyo borde izquierdo es siempre el mismo. Solo si TODAS las siglas de la columna tienen definición. Devuelve pares [sigla, definición] (igual que hibrido.glosarios).
  const SIGLA = /^[A-ZÁÉÍÓÚÑ][\p{L}\p{N}_&./-]{1,9}$/u;
  function glosarios(cajas, textos, ids) {
    const S = ids.filter((i) => SIGLA.test((textos[i] || '').trim()) && !etiqueta(textos[i]));
    if (S.length < 5) return [];
    const hm = mediana(ids.map((i) => cajas[i][3] - cajas[i][1])), x0 = mediana(S.map((i) => cajas[i][0]));
    const col = S.filter((i) => Math.abs(cajas[i][0] - x0) <= 0.5 * hm);
    if (col.length < 5) return [];
    const pares = [];
    for (const i of col) {
      const A = cajas[i], ha = A[3] - A[1];
      let mejor = null;
      for (const j of ids) {
        if (j === i || col.includes(j)) continue;
        const Bc = cajas[j], hb = Bc[3] - Bc[1];
        if (Math.min(A[3], Bc[3]) - Math.max(A[1], Bc[1]) < 0.5 * Math.min(ha, hb)) continue;
        const g = Bc[0] - A[2];
        if (g < 0 || g >= 8.0 * Math.max(ha, hb)) continue;
        if (mejor === null || g < mejor[0]) mejor = [g, j];
      }
      pares.push([i, mejor ? mejor[1] : null]);
    }
    const xs = pares.filter((q) => q[1] !== null).map((q) => cajas[q[1]][0]);
    if (pares.some((q) => q[1] === null) || Math.max(...xs) - Math.min(...xs) > 0.5 * hm) return [];
    return pares;
  }
  // Una zona «tabla» sin celdas: al menos 6 líneas dentro y menos del 20 % comparte fila con otra (bibliografías que el modelo de zonas toma por tablas; igual que hibrido.tabla_falsa).
  function tablaFalsa(caja, cajas) {
    const d = cajas.filter((l) => caja[0] <= (l[0] + l[2]) / 2 && (l[0] + l[2]) / 2 <= caja[2] && caja[1] <= (l[1] + l[3]) / 2 && (l[1] + l[3]) / 2 <= caja[3]);
    if (d.length < 6) return false;
    let comparten = 0;
    for (let a = 0; a < d.length; a++) {
      const A = d[a], ha = A[3] - A[1];
      for (let b = 0; b < d.length; b++) {
        if (a === b) continue;
        const B = d[b], hb = B[3] - B[1];
        if (Math.min(A[3], B[3]) - Math.max(A[1], B[1]) >= 0.5 * Math.min(ha, hb) && (B[0] >= A[2] || A[0] >= B[2])) { comparten++; break; }
      }
    }
    return comparten < 0.2 * d.length;
  }
  // Ecuaciones numeradas: el número «(A.4)» a la derecha de una fila de fórmula y todas las partes de esa fórmula (numerador, denominador, «k =») que cabalgan sobre su fila.
  // Devuelve grupos de índices para que `fundir` los junte en un solo bloque (igual que hibrido.ecuaciones).
  const NUM_ECUACION = /^\(\s*[A-Za-z]{0,3}\.?\d+(?:[.\-]\d+)*\s*[a-z]?\s*\)$/;
  function ecuaciones(cajas, textos, ids) {
    const grupos = [], usados = new Set();
    const parte = (j) => { const t = textos[j] || ''; return (mate(t) || t.trim().length <= 3) && !etiqueta(t); };
    for (const a of ids) {
      if (!NUM_ECUACION.test((textos[a] || '').trim())) continue;
      const A = cajas[a], ha = A[3] - A[1];
      const sem = [];
      for (const j of ids) {
        if (j === a || usados.has(j)) continue;
        const B = cajas[j], hb = B[3] - B[1], hh = Math.max(ha, hb);
        if (B[2] > A[0] + 0.3 * ha || B[2] - B[0] > 30 * hh || A[0] - B[2] > 40 * hh) continue;
        if (Math.min(A[3], B[3]) - Math.max(A[1], B[1]) < 0.3 * Math.min(ha, hb)) continue;
        if (parte(j)) sem.push(j);
      }
      if (!sem.some((j) => mate(textos[j] || ''))) continue;
      const g = new Set(sem);
      const caja = () => { const v = Array.from(g).map((j) => cajas[j]); return [Math.min(...v.map((c) => c[0])), Math.min(...v.map((c) => c[1])), Math.max(...v.map((c) => c[2])), Math.max(...v.map((c) => c[3]))]; };
      const hm = sem.map((j) => cajas[j][3] - cajas[j][1]).sort((x, y) => x - y)[Math.floor(sem.length / 2)];
      for (let crecio = true; crecio;) {
        crecio = false;
        const C = caja();
        for (const j of ids) {
          if (g.has(j) || j === a || usados.has(j)) continue;
          const B = cajas[j], hb = B[3] - B[1];
          if (B[2] - B[0] > 30 * Math.max(hm, hb) || !parte(j)) continue;
          const hx = Math.max(B[0] - C[2], C[0] - B[2]), gv = Math.max(B[1] - C[3], C[1] - B[3]);
          if (hx < 2.5 * hm && gv < 0.8 * hm) { g.add(j); crecio = true; }
        }
      }
      const C = caja();
      if (C[3] - C[1] > 8 * hm) continue;
      g.add(a);
      for (const j of g) usados.add(j);
      grupos.push(Array.from(g).sort((x, y) => x - y));
    }
    return grupos;
  }
  // La línea vecina de la misma fila a la que se pega la etiqueta `i` (la más cercana, hasta 14 alturas), o null (igual que hibrido.socio_de_etiqueta).
  function conTextoVecino(cajas, textos, i, candidatos) {
    const A = cajas[i], ha = A[3] - A[1];
    for (const q of candidatos) {
      if (q === i || etiqueta(textos[q])) continue;
      const B = cajas[q];
      if (Math.min(A[2], B[2]) - Math.max(A[0], B[0]) < 0.5 * (A[2] - A[0])) continue;
      const gv = Math.max(B[1] - A[3], A[1] - B[3]);
      if (gv >= -0.2 * ha && gv < 1.7 * ha) return true;
    }
    return false;
  }
  function socioDeEtiqueta(cajas, textos, i, candidatos, tope) {
    const A = cajas[i], ha = A[3] - A[1];
    let mejor = null;
    if (conTextoVecino(cajas, textos, i, candidatos)) return null;
    for (const j of candidatos) {
      if (j === i || etiqueta(textos[j])) continue;
      const B = cajas[j], hb = B[3] - B[1];
      if (Math.min(A[3], B[3]) - Math.max(A[1], B[1]) < 0.2 * Math.min(ha, hb)) continue;
      const g = B[0] >= A[2] ? B[0] - A[2] : A[0] - B[2];
      if (g < -0.3 * ha || g >= (tope || 14.0) * Math.max(ha, hb)) continue;
      if (mejor === null || g < mejor[0]) mejor = [g, j];
    }
    return mejor === null ? null : mejor[1];
  }
  function fundir(cajasLineas, ids, textos, uniones, enColPagina) {
    const cajas = new Map(ids.map((i) => [i, cajasLineas[i].slice()])), miembros = new Map(ids.map((i) => [i, [i]]));
    for (const g0 of (uniones || [])) {                 // ecuaciones numeradas: se juntan de antemano, con su número
      const g = g0.filter((q) => cajas.has(q));
      for (const q of g.slice(1)) { cajas.set(g[0], union(cajas.get(g[0]), cajas.get(q))); miembros.get(g[0]).push(...miembros.get(q)); miembros.delete(q); cajas.delete(q); }
    }
    let cambio = true;
    while (cambio) {
      cambio = false;
      for (const i of Array.from(cajas.keys())) {
        for (const j of Array.from(cajas.keys())) {
          if (i === j || !cajas.has(i) || !cajas.has(j)) continue;
          const A = cajas.get(i), B = cajas.get(j), ha = A[3] - A[1], hb = B[3] - B[1];
          const yo = Math.min(A[3], B[3]) - Math.max(A[1], B[1]), dx = B[0] - A[2];
          const solape = Math.max(0, Math.min(A[2], B[2]) - Math.max(A[0], B[0])) * Math.max(0, yo);
          if ((yo >= 0.6 * Math.min(ha, hb) && dx >= -0.3 * ha && dx < 2.0 * Math.max(ha, hb)) || (yo >= 0.3 * Math.min(ha, hb) && dx >= -0.3 * ha && dx < 0.6 * Math.max(ha, hb) && textos && (mate(miembros.get(i).map((o) => textos[o] || '').join('')) || mate(miembros.get(j).map((o) => textos[o] || '').join('')))) || solape >= 0.5 * Math.min((A[2] - A[0]) * ha, (B[2] - B[0]) * hb)) {
            cajas.set(i, union(A, B)); miembros.get(i).push(...miembros.get(j)); miembros.delete(j); cajas.delete(j); cambio = true;
          }
        }
      }
    }
    // Fórmulas: numerador y denominador, subíndices y exponentes llegan como trozos cortos apilados (menos de 12 alturas de ancho, casi pegados y encima uno del otro): se juntan.
    const textoDe = (i) => miembros.get(i).map((o) => ((textos && textos[o]) || '').trim()).join('');
    const corto = (i) => miembros.get(i).map((o) => ((textos && textos[o]) || '').trim()).join('').length <= 8;
    for (let seguir = !!textos; seguir;) {
      seguir = false;
      for (const i of Array.from(cajas.keys())) for (const j of Array.from(cajas.keys())) {
        if (i === j || !cajas.has(i) || !cajas.has(j)) continue;
        const A = cajas.get(i), B = cajas.get(j), ha = A[3] - A[1], hb = B[3] - B[1], hh = Math.max(ha, hb);
        if (A[2] - A[0] > 12 * hh && B[2] - B[0] > 12 * hh) continue;
        const ambas = corto(i) && corto(j);
        if (!((corto(i) || corto(j)) && (ambas || mate(textoDe(i)) || mate(textoDe(j))))) continue;
        const ov = Math.min(A[2], B[2]) - Math.max(A[0], B[0]), gv = B[1] - A[3];
        if (ov >= 0.5 * Math.min(A[2] - A[0], B[2] - B[0]) && gv >= -0.3 * Math.min(ha, hb) && gv < (ambas ? 0.8 : 0.5) * hh) {
          cajas.set(i, union(A, B)); miembros.get(i).push(...miembros.get(j)); miembros.delete(j); cajas.delete(j); seguir = true;
        }
      }
    }
    // Texto justificado con huecos grandes entre palabras: Versus lo parte en trozos que no se juntan por la distancia. Un hueco entre trozos de una fila que NO se
    // repite alineado en otras filas es un espacio entre palabras, no el canal entre dos columnas: se juntan (igual que hibrido.fundir del entrenamiento).
    const pares = [], claves = Array.from(cajas.keys());
    for (const i of claves) for (const j of claves) {
      if (i === j) continue;
      const A = cajas.get(i), B = cajas.get(j), ha = A[3] - A[1], hb = B[3] - B[1];
      const yo = Math.min(A[3], B[3]) - Math.max(A[1], B[1]), dx = B[0] - A[2], hh = Math.max(ha, hb);
      if (yo >= 0.6 * Math.min(ha, hb) && dx >= 2.0 * hh && dx < 8.0 * hh) {
        const entre = claves.some((k) => { if (k === i || k === j) return false; const C = cajas.get(k); return C[0] >= A[2] - 1e-6 && C[2] <= B[0] + 1e-6 && Math.min(A[3], B[3], C[3]) - Math.max(A[1], B[1], C[1]) > 0; });
        if (!entre) pares.push([i, j, A[2], B[0]]);
      }
    }
    const rep = new Map(claves.map((k) => [k, k]));
    const raiz = (i) => { while (rep.get(i) !== i) i = rep.get(i); return i; };
    for (const [i, j, a2, b0] of pares) {
      let alineados = 0;
      for (const [, , x2, y0] of pares) if ((x2 !== a2 || y0 !== b0) && Math.min(b0, y0) - Math.max(a2, x2) >= 0.5 * Math.min(b0 - a2, y0 - x2)) alineados++;
      if (alineados < 2) {
        const ri = raiz(i), rj = raiz(j);
        if (ri === rj) continue;
        const A = cajas.get(ri), B = cajas.get(rj);
        cajas.set(ri, union(A, B)); miembros.get(ri).push(...miembros.get(rj)); miembros.delete(rj); cajas.delete(rj); rep.set(rj, ri);
      }
    }
    // Una columna de números o etiquetas pegada a un texto en la misma fila (índices con el número a la izquierda, ecuaciones con su «(A.16)» a la derecha) no es otra columna
    // de texto: se junta con el trozo vecino de su fila (igual que hibrido.fundir).
    const etq = new Set();
    if (textos) {
      const textoDe = {}; for (const [i, ms] of miembros) textoDe[i] = ms.length === 1 ? textos[ms[0]] : null;
      const cajasF = {}; for (const [i, c] of cajas) cajasF[i] = c;
      const enCol = etiquetasEnColumna(cajasF, textoDe, Array.from(cajas.keys()));
      for (const i of Array.from(cajas.keys())) {
        if (!cajas.has(i) || miembros.get(i).length !== 1 || !etiqueta(textos[miembros.get(i)[0]])) continue;
        const cajasAhora = {}, textoAhora = {}; for (const [k, c] of cajas) { cajasAhora[k] = c; textoAhora[k] = miembros.get(k).length === 1 ? textos[miembros.get(k)[0]] : 'x'; }
        if (conTextoVecino(cajasAhora, textoAhora, i, Array.from(cajas.keys()))) continue;
        const A = cajas.get(i), ha = A[3] - A[1];
        let mejor = null;
        for (const j of cajas.keys()) {
          if (j === i) continue;
          const B = cajas.get(j), hb = B[3] - B[1];
          if (Math.min(A[3], B[3]) - Math.max(A[1], B[1]) < 0.2 * Math.min(ha, hb)) continue;
          const g = B[0] >= A[2] ? B[0] - A[2] : A[0] - B[2];
          if (g < -0.3 * ha || g >= (enCol.has(i) || (enColPagina && enColPagina.has(i)) ? 80.0 : 14.0) * Math.max(ha, hb)) continue;
          if (miembros.get(j).length === 1 && etiqueta(textos[miembros.get(j)[0]])) continue;
          if (mejor === null || g < mejor[0]) mejor = [g, j];
        }
        if (mejor !== null) {
          const j = mejor[1];
          cajas.set(j, union(cajas.get(j), A)); miembros.get(j).push(...miembros.get(i)); miembros.delete(i); cajas.delete(i); etq.add(j);
        }
      }
    }
    const mapa = new Map();
    for (const [i, ms] of miembros) for (const o of ms) mapa.set(o, i);
    return { cajas, mapa, etq };
  }

  // ------------------------------------------------------------------ separador de párrafos aprendido
  // Para cada par de líneas seguidas de una columna, un clasificador chico (Dispositor Phone V1, archivo `dispositor-phone-v1-separador.onnx`) dice si la segunda abre
  // un bloque nuevo. Los rasgos son de geometría (en alturas de línea y relativos a la columna) y del texto que lee Librarius; los mismos que usa el entrenamiento
  // (investigacion-estructura-ia/ia/dispositor/separador.py): si cambia uno, cambia el modelo.
  // Las expresiones de Python son Unicode: \d es cualquier dígito decimal (también los de ancho completo «１» que lee Librarius Phone O), \b mira letras y números de
  // cualquier escritura y re.I junta «i» con «İ» y «ı». Aquí van escritas para dar lo mismo: \p{Nd}, (?![\p{L}\p{N}_]) en lugar de \b (y «fig.» sale de «fig» + [\s.:]*)
  // y [iİı]. Lo mismo con str.isdigit (DIGITO: también ² ₂ ①…) y str.isupper (\p{Uppercase}).
  const MARCA = /^\s*(?:[•·▪‣○●■◦*–—-]\s|\(?\p{Nd}{1,3}[.)]\s|\(?[a-zA-Z][.)]\s|\(?[ivxIVX]{1,5}[.)]\s)/u;
  const PIE = /^\s*(?:f[iİı]g(?:ura|ure)?|tabla|table(?:au|lle)?|tabela|tabelle|cuadro|quadro|gr[aá]f[iİı]co|abb(?:[iİı]ldung)?|chart)(?![\p{L}\p{N}_])[\s.:]*\p{Nd}/iu;
  const FIN = /[.!?:;»”"')\]]\s*$/;
  const NUM_FIN = /\p{Nd}+(?:\s*[-–,]\s*\p{Nd}+)*\s*$/u;
  const DIGITO = /[\p{Nd}\u{B2}-\u{B3}\u{B9}\u{1369}-\u{1371}\u{19DA}\u{2070}\u{2074}-\u{2079}\u{2080}-\u{2089}\u{2460}-\u{2468}\u{2474}-\u{247C}\u{2488}-\u{2490}\u{24EA}\u{24F5}-\u{24FD}\u{24FF}\u{2776}-\u{277E}\u{2780}-\u{2788}\u{278A}-\u{2792}\u{10A40}-\u{10A43}\u{10E60}-\u{10E68}\u{11052}-\u{1105A}\u{1F100}-\u{1F10A}]/u;
  const MAYUSCULA = /^\p{Uppercase}$/u;
  const NUM_PAGINA = /^[\p{Nd}IVXLCivxlc.\-–—\s]{1,8}$/u;           // un número de página suelto (arábigo o romano)
  const N_RASGOS = 31, ZONAS_SEPARADOR = ['titulo', 'parrafo', 'lista', 'tabla', 'imagen', 'pie_de_foto', 'sin'];
  const largoTexto = (t) => Array.from(t).length;

  // Apila las líneas `ids` por columna: cada una se une con la de abajo más cercana (misma columna, altura parecida). Devuelve listas de índices, de arriba hacia abajo.
  function pilas(cajas, ids, hm) {
    ids = ids.slice().sort((a, b) => cajas[a][1] - cajas[b][1] || cajas[a][0] - cajas[b][0]);
    const padre = new Map(ids.map((i) => [i, i]));
    const raiz = (i) => { while (padre.get(i) !== i) { padre.set(i, padre.get(padre.get(i))); i = padre.get(i); } return i; };
    for (const a of ids) {
      const A = cajas[a], ha = A[3] - A[1];
      let mejor = null, dmin = null;
      for (const b of ids) {
        const B = cajas[b];
        if (b === a || B[1] < A[3] - 0.5 * ha) continue;
        const hb = B[3] - B[1], ov = Math.min(A[2], B[2]) - Math.max(A[0], B[0]);
        if (ov < 0.4 * Math.min(A[2] - A[0], B[2] - B[0]) && Math.abs(A[0] - B[0]) >= 2.5 * hm) continue;
        const r = hb / Math.max(ha, 1e-6);
        if (r < 0.5 || r > 2.0) continue;
        const d = B[1] - A[3];
        if (d > 1.7 * ha) continue;
        if (dmin === null || d < dmin) { mejor = b; dmin = d; }
      }
      if (mejor !== null) padre.set(raiz(mejor), raiz(a));
    }
    const out = new Map();
    for (const i of ids) { const r = raiz(i); if (!out.has(r)) out.set(r, []); out.get(r).push(i); }
    return Array.from(out.values()).map((v) => v.sort((a, b) => cajas[a][1] - cajas[b][1]));
  }

  // Rasgos de los pares (ls[k-1], ls[k]) de una pila: una lista de N_RASGOS números por par.
  function rasgosPila(cajas, textos, ls, claseZona, hm, etq) {
    const izq = Math.min(...ls.map((i) => cajas[i][0])), der = Math.max(...ls.map((i) => cajas[i][2])), ancho = Math.max(der - izq, 1.0);
    const just = ls.filter((i) => cajas[i][2] >= der - 1.2 * hm).length / ls.length;
    const huecos = []; for (let k = 0; k < ls.length - 1; k++) huecos.push(cajas[ls[k + 1]][1] - cajas[ls[k]][3]);
    const tip = huecos.length ? mediana(huecos) : 0;
    const zc = ZONAS_SEPARADOR.map((c) => (claseZona === c ? 1 : 0));
    const E = etq || new Set(), fracEtq = ls.filter((i) => E.has(i)).length / ls.length;
    const pieEn = ls.map((i) => PIE.test((textos[i] || '').trim()));
    const filas = [];
    for (let k = 1; k < ls.length; k++) {
      let kp = -1; for (let q = k - 1; q >= 0; q--) if (pieEn[q]) { kp = q; break; }
      const p = cajas[ls[k - 1]], l = cajas[ls[k]], tp = (textos[ls[k - 1]] || '').trim(), tl = (textos[ls[k]] || '').trim();
      const hp = Math.max(p[3] - p[1], 1.0), hl = Math.max(l[3] - l[1], 1.0), primera = Array.from(tl)[0] || '';
      filas.push([
        (l[0] - izq) / hm, (p[0] - izq) / hm, (der - p[2]) / hm, (der - l[2]) / hm,
        (l[1] - p[3]) / hl, ((l[1] - p[3]) - tip) / hl, hl / hp, just, (p[2] - p[0]) / ancho, (l[2] - l[0]) / ancho,
        FIN.test(tp) ? 1 : 0, tp.endsWith('-') ? 1 : 0, MAYUSCULA.test(primera) ? 1 : 0, primera && DIGITO.test(primera) ? 1 : 0, MARCA.test(tl) ? 1 : 0, PIE.test(tl) ? 1 : 0,
        NUM_FIN.test(tp) ? 1 : 0, Math.min(largoTexto(tp), 120) / 120, Math.min(largoTexto(tl), 120) / 120, k / ls.length, ls.length / 40, ...zc, E.has(ls[k]) ? 1 : 0, fracEtq, kp < 0 ? 0 : 1 / (k - kp)]);
    }
    return filas;
  }

  // ------------------------------------------------------------------ clase de cada bloque aprendida
  // Un segundo clasificador chico (`dispositor-phone-v1-clases.onnx`) decide si un bloque es párrafo, título, elemento de lista o pie de foto a partir de su texto, su geometría y
  // la zona que marcó el modelo; solo cambia la clase de la zona con confianza (0,8; un título de la zona, 0,95). Mismos rasgos que clases_bloque.py del entrenamiento.
  // El separador corta cuando su probabilidad pasa de 0,8 (en la validación cruzada, con 0,5 partía de más: bloques de una línea)
  const LOGIT_CORTE = Math.log(0.8 / 0.2);
  const CLASES_BLOQUE = ['parrafo', 'titulo', 'lista', 'pie_de_foto'], N_RASGOS_BLOQUE = 43, UMBRAL_CLASE = 0.8, UMBRAL_TITULO = 0.95;
  // Un pie de foto va pegado a una figura o tabla: (debajo, encima, cercanía 0..1) respecto de las zonas de imagen o tabla que comparten columna con el bloque.
  function vecindadFigura(x0, y0, x1, y1, figs, hm) {
    let debajo = 0, encima = 0, cerca = 0;
    for (const [fx0, fy0, fx1, fy1] of figs) {
      if (Math.min(x1, fx1) - Math.max(x0, fx0) < 0.3 * Math.min(x1 - x0, fx1 - fx0)) continue;
      for (const [d, abajo] of [[y0 - fy1, true], [fy0 - y1, false]]) {
        if (d >= -0.5 * hm && d <= 4.0 * hm) {
          const c = 1.0 - Math.max(d, 0) / (4.0 * hm);
          if (c > cerca) cerca = c;
          if (abajo) debajo = 1; else encima = 1;
        }
      }
    }
    return [debajo, encima, cerca];
  }
  // Espacio en blanco hasta el bloque más cercano que comparte columna, arriba y abajo (en alturas de línea, tope 6), si hay alguno, y cuánto más altas son sus líneas y cuántas
  // tiene. Un título tiene más aire alrededor que un párrafo. `otras`: [x0, y0, x1, y1, altoMedioDeLínea, númeroDeLíneas] de los demás bloques de la página.
  function contextoBloque(x0, y0, x1, y1, otras, hm, alto) {
    let arriba = 6 * hm, abajo = 6 * hm, hayA = 0, hayB = 0, ra = 1, rb = 1, na = 0, nb = 0;
    for (const [ox0, oy0, ox1, oy1, oal, onl] of otras) {
      if (Math.min(x1, ox1) - Math.max(x0, ox0) < 0.3 * Math.min(x1 - x0, ox1 - ox0)) continue;
      if (oy1 <= y0 + 0.2 * hm) {
        const d = Math.max(y0 - oy1, 0); hayA = 1;
        if (d < arriba) { arriba = d; ra = Math.min(alto / Math.max(oal, 1e-6), 4) / 4; na = Math.min(onl, 10) / 10; }
      } else if (oy0 >= y1 - 0.2 * hm) {
        const d = Math.max(oy0 - y1, 0); hayB = 1;
        if (d < abajo) { abajo = d; rb = Math.min(alto / Math.max(oal, 1e-6), 4) / 4; nb = Math.min(onl, 10) / 10; }
      }
    }
    return [Math.min(arriba, 6 * hm) / (6 * hm), Math.min(abajo, 6 * hm) / (6 * hm), hayA, hayB, ra, rb, na, nb];
  }
  // Tinta por línea: media de (fondo - gris) / fondo dentro de la caja de la línea, con el fondo = percentil 90 de la caja (como `tinta_de_lineas` del entrenamiento).
  // Una letra en negrita o de trazo grueso da más tinta que una normal. `gris`: Uint8 de la página (w x h); `lineas`: las de Librarius. Pone `tinta` en cada una.
  const redondeaPar = (v) => { const f = Math.floor(v), d = v - f; return d < 0.5 ? f : d > 0.5 ? f + 1 : (f % 2 === 0 ? f : f + 1); };
  function tintaDeLineas(gris, w, h, lineas) {
    for (const l of lineas) {
      const c = cajaDeLinea(l), x0 = redondeaPar(c[0]), y0 = redondeaPar(c[1]), x1 = redondeaPar(c[2]), y1 = redondeaPar(c[3]);
      const xa = Math.max(x0, 0), xb = Math.min(Math.max(x1, x0 + 1), w), ya = Math.max(y0, 0), yb = Math.min(Math.max(y1, y0 + 1), h);
      const n = (xb - xa) * (yb - ya);
      if (!(n > 0)) { l.tinta = 0; continue; }
      const hist = new Uint32Array(256);
      for (let y = ya; y < yb; y++) for (let x = xa; x < xb; x++) hist[gris[y * w + x]]++;
      const pos = 0.9 * (n - 1), lo = Math.floor(pos), hi = Math.ceil(pos);
      const valorEn = (r) => { let acc = 0; for (let v = 0; v < 256; v++) { acc += hist[v]; if (acc > r) return v; } return 255; };
      const bg = Math.max(valorEn(lo) + (pos - lo) * (valorEn(hi) - valorEn(lo)), 1);
      let suma = 0; for (let v = 0; v < 256; v++) if (hist[v] && v < bg) suma += hist[v] * (bg - v);
      l.tinta = suma / n / bg;
    }
  }
  // Tinta del bloque respecto de la de toda la página: mediana y máximo de sus líneas entre la mediana de la página (mismos números que clases_bloque._tinta). Sin tinta: neutro.
  function tintaDeBloque(tinta, ids) {
    if (!tinta) return [1, 1];
    const mp = mediana(tinta) || 1e-6, b = ids.map((i) => tinta[i]);
    return [Math.min(mediana(b) / mp, 3.0), Math.min(Math.max(...b) / mp, 3.0)];
  }
  function rasgosBloque(cajas, textos, ids, claseZona, hm, W, H, figs, otras, tinta) {
    ids = ids.slice().sort((a, b) => cajas[a][1] - cajas[b][1] || cajas[a][0] - cajas[b][0]);
    const ts = ids.map((i) => (textos[i] || '').trim());
    const x0 = Math.min(...ids.map((i) => cajas[i][0])), y0 = Math.min(...ids.map((i) => cajas[i][1])), x1 = Math.max(...ids.map((i) => cajas[i][2])), y1 = Math.max(...ids.map((i) => cajas[i][3]));
    const t0 = ts[0], tl = ts[ts.length - 1], todo = ts.join(' '), cs = Array.from(todo);
    const alto = ids.reduce((a, i) => a + (cajas[i][3] - cajas[i][1]), 0) / ids.length;
    const letras = cs.filter((c) => /\p{L}/u.test(c));
    const primera = Array.from(t0)[0] || '';
    return [
      ids.length / 10, Math.min(cs.length, 400) / 400, (x1 - x0) / W, (y1 - y0) / H, x0 / W, y0 / H, (W - x1) / W, alto / hm,
      MARCA.test(t0) ? 1 : 0, PIE.test(t0) ? 1 : 0, MAYUSCULA.test(primera) ? 1 : 0, FIN.test(tl) ? 1 : 0, NUM_FIN.test(tl) ? 1 : 0,
      ts.filter((t) => NUM_FIN.test(t)).length / ts.length, letras.filter((c) => MAYUSCULA.test(c)).length / Math.max(letras.length, 1), cs.filter((c) => DIGITO.test(c)).length / Math.max(cs.length, 1),
      Math.abs((x0 + x1) / 2 - W / 2) < 0.04 * W ? 1 : 0, ids.length === 1 ? 1 : 0, Math.min(largoTexto(t0), 100) / 100, t0.endsWith(':') ? 1 : 0,
      ids.filter((i) => cajas[i][0] - x0 > 0.8 * hm).length / ids.length, ...ZONAS_SEPARADOR.map((c) => (claseZona === c ? 1 : 0)),
      t0.startsWith('(') ? 1 : 0, /^\s*\p{Nd}+(\.\p{Nd}+)*\.?\s+\S/u.test(t0) ? 1 : 0, ...vecindadFigura(x0, y0, x1, y1, figs || [], hm), ...contextoBloque(x0, y0, x1, y1, otras || [], hm, alto), ...tintaDeBloque(tinta, ids)];
  }

  // ------------------------------------------------------------------ orden de lectura: corte recursivo X-Y sobre cajas
  // `hs`: altura de una línea de texto (los huecos se miden en líneas: con la mediana de los bloques, que son altos, un hueco entre columnas parecía chico)
  function xycut(items, hs0) {
    if (items.length <= 1) return items.map((it) => it.id);
    const hs = hs0 || mediana(items.map((it) => it.caja[3] - it.caja[1])) || 1;
    const mejor = (a, b) => {
      const s = items.slice().sort((p, q) => p.caja[a] - q.caja[a]);
      let fin = s[0].caja[b], hueco = 0, corte = null;
      for (let k = 1; k < s.length; k++) { const g = s[k].caja[a] - fin; if (g > hueco) { hueco = g; corte = k; } fin = Math.max(fin, s[k].caja[b]); }
      return { hueco, corte, s };
    };
    const y = mejor(1, 3), x = mejor(0, 2);
    if (Math.max(y.hueco, x.hueco) < 0.3 * hs) {
      return items.slice().sort((p, q) => Math.round(p.caja[1] / hs) - Math.round(q.caja[1] / hs) || p.caja[0] - q.caja[0]).map((it) => it.id);
    }
    // Un hueco vertical solo gana si es mucho mayor que el canal entre columnas (si no, se leía por franjas y las columnas salían mezcladas)
    const c = (y.hueco >= 0.3 * hs && (y.hueco >= 3.0 * x.hueco || x.hueco < 0.3 * hs)) ? y : x;
    return xycut(c.s.slice(0, c.corte), hs0).concat(xycut(c.s.slice(c.corte), hs0));
  }

  // Líneas de un bloque en orden de lectura: por filas (centros a la misma altura en el marco de la página enderezado) y, dentro de cada fila, de izquierda a derecha.
  // Una página que sale algo inclinada parte una línea en trozos con alturas distintas: ordenar solo por la altura los mezcla.
  function ordenarFilas(ids, rots, alto) {
    const s = ids.slice().sort((a, b) => rots[a][1] - rots[b][1]), filas = [];
    for (const i of s) {
      const f = filas[filas.length - 1];
      if (f && Math.abs(rots[i][1] - f.cy / f.ids.length) < 0.5 * alto(i)) { f.ids.push(i); f.cy += rots[i][1]; } else filas.push({ ids: [i], cy: rots[i][1] });
    }
    return [].concat(...filas.map((f) => f.ids.sort((a, b) => rots[a][0] - rots[b][0])));
  }

  // ------------------------------------------------------------------ juntar zonas y líneas
  // `lineas[i].rot` (opcional): el centro de la línea en el marco enderezado, para ordenar dentro de un bloque.
  // `modelos` (opcional): { cortes, clases, ancho, alto }. `cortes(filas)` recibe los rasgos de los pares (lista de listas de N_RASGOS) y devuelve un logit por par (> 0 = la segunda
  // línea abre un bloque); sin ella no se parte nada dentro de una zona (queda lo que dice el modelo). `clases(filas)` recibe los rasgos de los bloques (N_RASGOS_BLOQUE) y devuelve
  // 4 probabilidades por bloque (parrafo, titulo, lista, pie_de_foto); necesita `ancho` y `alto` de la página.
  // Un párrafo que el modelo de zonas (o el separador, con interlineado amplio) partió en varios bloques: el de arriba no termina en puntuación y el de abajo empieza en minúscula,
  // en la misma columna y casi pegados. Solo bloques de zona «parrafo»; igual que hibrido.unir_continuaciones.
  const FIN_BLOQUE = /[.!?:;»”"')\]]\s*$/;
  function unirContinuaciones(grupos, cajas, textos) {
    let cambio = true;
    while (cambio) {
      cambio = false;
      for (let a = 0; a < grupos.length && !cambio; a++) for (let b = 0; b < grupos.length && !cambio; b++) {
        if (a === b || grupos[a].clase !== 'parrafo' || grupos[b].clase !== 'parrafo') continue;
        const ia = grupos[a].ids[grupos[a].ids.length - 1], ib = grupos[b].ids[0], ta = (textos[ia] || '').trim(), tb = (textos[ib] || '').trim();
        if (!ta || !tb) continue;
        const A = cajas[ia], B = cajas[ib], h = Math.max(A[3] - A[1], B[3] - B[1]), gv = B[1] - A[3], ov = Math.min(A[2], B[2]) - Math.max(A[0], B[0]);
        if (!(gv >= -0.3 * h && gv < 3.0 * h && ov >= 0.6 * Math.min(A[2] - A[0], B[2] - B[0]))) continue;
        // sin puntuación al final y minúscula: la frase sigue; si no, solo si la última línea llega al margen derecho y la siguiente no tiene sangría (interlineado doble)
        const todas = grupos[a].ids.concat(grupos[b].ids), izq = Math.min(...todas.map((i) => cajas[i][0])), der = Math.max(...todas.map((i) => cajas[i][2]));
        if (!((!FIN_BLOQUE.test(ta) && /^\p{Ll}/u.test(tb)) || (A[2] >= der - 1.0 * h && B[0] <= izq + 0.5 * h && gv < 2.2 * h))) continue;
        { grupos[a].ids = grupos[a].ids.concat(grupos[b].ids); grupos.splice(b, 1); cambio = true; }
      }
    }
  }
  async function estructurar(zonas, lineas, modelos) {
    const cortes = modelos && modelos.cortes, clases = modelos && modelos.clases;
    const cajas = lineas.map((l) => l.caja);
    const tintas = lineas.some((l) => l.tinta === undefined) ? null : lineas.map((l) => l.tinta);
    const rots = lineas.map((l, i) => l.rot || centro(cajas[i]));
    const hm = mediana(cajas.map((c) => c[3] - c[1]));
    // Una figura o tabla minúscula (menos del 0,25 % de la página) es casi siempre una fórmula o un adorno que el modelo de zonas tomó por figura: no cuenta
    const chica = (z) => (z.clase === 'imagen' || z.clase === 'tabla') && modelos && modelos.ancho > 0 && (z.caja[2] - z.caja[0]) * (z.caja[3] - z.caja[1]) < 0.0025 * modelos.ancho * modelos.alto;
    const cuerpo = zonas.filter((z) => z.clase !== 'encabezado_pie' && !chica(z) && !(z.clase === 'tabla' && tablaFalsa(z.caja, cajas))), encabezados = zonas.filter((z) => z.clase === 'encabezado_pie');
    const menor = (p, lista) => lista.map((z, k) => [z, k]).filter(([z]) => dentro(p, z.caja)).sort((a, b) => area(a[0].caja) - area(b[0].caja))[0];
    const porZona = new Map(), fuera = [], asig = new Map();
    lineas.forEach((l, i) => {
      const p = centro(cajas[i]), z = menor(p, cuerpo);
      if (z) { asig.set(i, z[1]); return; }
      if (menor(p, encabezados)) { fuera.push(i); return; }
      asig.set(i, -1);                                                              // sin zona: se tratan como un párrafo
    });
    // una etiqueta (número, «[27]», «(A.16)») que el modelo de zonas dejó en otra zona que su texto va con su texto: así `fundir` las junta
    const textosL = lineas.map((l) => l.texto || ''), claseDe = (k) => (k >= 0 ? cuerpo[k].clase : 'parrafo'), sinFigura = (k) => claseDe(k) !== 'imagen' && claseDe(k) !== 'tabla';
    for (const grupo of pegarFormulas(cajas, textosL, Array.from(asig.keys()).filter((q) => sinFigura(asig.get(q))))) {
      const mayor = grupo.reduce((m, q) => ((cajas[q][2] - cajas[q][0]) * (cajas[q][3] - cajas[q][1]) > (cajas[m][2] - cajas[m][0]) * (cajas[m][3] - cajas[m][1]) ? q : m));
      for (const q of grupo) asig.set(q, asig.get(mayor));
    }
    const enCol = etiquetasEnColumna(cajas, textosL, Array.from(asig.keys()).filter((q) => sinFigura(asig.get(q))));
    for (const i of Array.from(asig.keys())) {
      if (!etiqueta(textosL[i])) continue;
      const j = socioDeEtiqueta(cajas, textosL, i, Array.from(asig.keys()).filter((q) => sinFigura(asig.get(q))), enCol.has(i) ? 80.0 : 14.0);
      if (j !== null) asig.set(i, asig.get(j));
    }
    const idsSinFigura = Array.from(asig.keys()).filter((q) => sinFigura(asig.get(q))), ecs = ecuaciones(cajas, textosL, idsSinFigura).concat(glosarios(cajas, textosL, idsSinFigura));
    for (const grupo of ecs) {
      const mayor = grupo.reduce((m, q) => ((cajas[q][2] - cajas[q][0]) * (cajas[q][3] - cajas[q][1]) > (cajas[m][2] - cajas[m][0]) * (cajas[m][3] - cajas[m][1]) ? q : m));
      for (const q of grupo) asig.set(q, asig.get(mayor));
    }
    for (const [i, k] of asig) { if (!porZona.has(k)) porZona.set(k, []); porZona.get(k).push(i); }
    // pilas de cada zona (con los trozos de una fila fundidos) y rasgos de todos los pares de la página, para una sola llamada al clasificador
    const zonasArmadas = [], filas = [];
    for (const [k, ids] of porZona) {
      const clase = k < 0 ? 'parrafo' : cuerpo[k].clase;
      if (SIN_PARTIR.has(clase)) { zonasArmadas.push({ clase, pilas: [[ids]] }); continue; }
      const { cajas: fund, mapa, etq } = fundir(cajas, ids, lineas.map((l) => l.texto || ''), ecs, enCol);
      const miem = new Map();
      for (const [o, f] of mapa) { if (!miem.has(f)) miem.set(f, []); miem.get(f).push(o); }
      const cf = {}, tf = {};
      for (const [f, c] of fund) { cf[f] = c; tf[f] = miem.get(f).slice().sort((a, b) => cajas[a][0] - cajas[b][0]).map((o) => lineas[o].texto || '').join(' '); }
      const armadas = [];
      for (const pila of pilas(cf, Array.from(fund.keys()), hm)) {
        const grupos = pila.map((f) => miem.get(f));
        if (pila.length > 1) for (const fila of rasgosPila(cf, tf, pila, clase, hm, etq)) filas.push(fila);
        armadas.push(grupos);
      }
      zonasArmadas.push({ clase, pilas: armadas });
    }
    const logits = filas.length && cortes ? await cortes(filas) : null;
    let n = 0;
    const grupos = [];
    for (const z of zonasArmadas) {
      for (const pila of z.pilas) {
        let actual = [];
        pila.forEach((g, t) => {
          if (t > 0) { const corte = logits ? logits[n] > LOGIT_CORTE : false; n++; if (corte) { grupos.push({ clase: z.clase, ids: actual }); actual = []; } }
          actual = actual.concat(g);
        });
        grupos.push({ clase: z.clase, ids: actual });
      }
    }
    // un número de página suelto arriba o abajo es encabezado o pie aunque el modelo no lo haya marcado
    if (modelos && modelos.alto > 0) {
      for (let k = grupos.length - 1; k >= 0; k--) {
        const ids = grupos[k].ids;
        if (ids.length !== 1) continue;
        const cy = (cajas[ids[0]][1] + cajas[ids[0]][3]) / 2;
        if (NUM_PAGINA.test((lineas[ids[0]].texto || '').trim()) && (cy < 0.08 * modelos.alto || cy > 0.92 * modelos.alto)) { fuera.push(ids[0]); grupos.splice(k, 1); }
      }
    }
    unirContinuaciones(grupos, cajas, textosL);
    // clase de cada bloque: la de la zona, salvo que el clasificador de bloques esté seguro de otra
    if (clases && modelos.ancho > 0 && modelos.alto > 0) {
      const textos = lineas.map((l) => l.texto), idx = [], figuras = cuerpo.filter((z) => z.clase === 'imagen' || z.clase === 'tabla').map((z) => z.caja);
      grupos.forEach((g, k) => { if (g.clase !== 'imagen' && g.clase !== 'tabla') idx.push(k); });
      if (idx.length) {
        const cajasG = grupos.map((g) => { let c = cajas[g.ids[0]]; for (const i of g.ids.slice(1)) c = union(c, cajas[i]); return [c[0], c[1], c[2], c[3], g.ids.reduce((a, i) => a + (cajas[i][3] - cajas[i][1]), 0) / g.ids.length, g.ids.length]; });
        let filasR = idx.map((k) => rasgosBloque(cajas, textos, grupos[k].ids, grupos[k].clase, hm, modelos.ancho, modelos.alto, figuras, cajasG.filter((_, j) => j !== k), tintas));
        // PDF digital (modelos.rasgosPdf): los rasgos del PDF van después de los 43 de siempre
        if (modelos.rasgosPdf) { const pg = rasgosPdfDePagina(lineas); filasR = filasR.map((f, j) => Array.from(f).concat(rasgosPdfDeBloque(pg, lineas, grupos[idx[j]].ids))); }
        // solo para la investigación (generar datos de entrenamiento con este mismo código): las líneas, la clase de la zona y los rasgos de cada bloque
        if (modelos.alRasgos) modelos.alRasgos(idx.map((k) => ({ ids: grupos[k].ids.slice(), zona: grupos[k].clase })), filasR);
        const pr = await clases(filasR);
        idx.forEach((k, j) => {
          let m = 0; for (let c = 1; c < 4; c++) if (pr[j * 4 + c] > pr[j * 4 + m]) m = c;
          if (pr[j * 4 + m] >= (grupos[k].clase === 'titulo' ? UMBRAL_TITULO : UMBRAL_CLASE)) grupos[k].clase = CLASES_BLOQUE[m];
          // un pie de foto de más de 8 líneas es un párrafo que empieza con «Figura 1…», no un pie
          if (grupos[k].clase === 'pie_de_foto' && grupos[k].ids.length > 8) grupos[k].clase = 'parrafo';
        });
      }
    }
    const armados = grupos.map(({ clase, ids }) => {
      const o = ordenarFilas(ids, rots, (i) => cajas[i][3] - cajas[i][1]);
      let caja = cajas[ids[0]]; for (const i of ids.slice(1)) caja = union(caja, cajas[i]);
      return { clase, caja, lineas: o };
    });
    // Página de una sola columna (ningún par de bloques lado a lado): el orden de siempre de las líneas ya es bueno y en la prueba independiente no lo superó el de Dispositor
    // (99,9 % contra 99,8 %): se conserva, y Dispositor solo agrupa. Con columnas, el corte X-Y de los bloques.
    const ladoALado = (A, B) => Math.min(A[3], B[3]) - Math.max(A[1], B[1]) > 0.3 * Math.min(A[3] - A[1], B[3] - B[1]) && (B[0] >= A[2] || A[0] >= B[2]);
    let unaColumna = true;
    for (let i = 0; i < armados.length && unaColumna; i++) for (let j = i + 1; j < armados.length; j++) if (ladoALado(armados[i].caja, armados[j].caja)) { unaColumna = false; break; }
    if (unaColumna) {
      for (const g of armados) g.lineas.sort((x, y) => x - y);
      armados.sort((x, y) => x.lineas[0] - y.lineas[0]);
      return { bloques: armados, fuera };
    }
    const orden = xycut(armados.map((g, id) => ({ id, caja: g.caja })), hm);
    return { bloques: orden.map((id) => armados[id]), fuera };
  }

  // Une las líneas de un párrafo en una sola: si una línea acaba en guion y la siguiente empieza en minúscula es una palabra partida.
  function unir(textos) {
    let s = '';
    for (const t0 of textos) {
      const t = (t0 || '').trim();
      if (!t) continue;
      if (!s) s = t;
      else if (/\p{L}[-‐‑]$/u.test(s) && /^\p{Ll}/u.test(t)) s = s.slice(0, -1) + t;
      else s += ' ' + t;
    }
    return s;
  }
  function textoDe(clase, textos) {
    return (clase === 'tabla' || clase === 'imagen') ? textos.map((x) => (x || '').trim()).filter(Boolean).join('\n') : unir(textos);
  }
  const textoDeBloque = (b, lineas) => textoDe(b.clase, b.lineas.map((i) => lineas[i].texto));
  const texto = (bloques, lineas) => bloques.map((b) => textoDeBloque(b, lineas)).filter(Boolean).join('\n\n');

  // Estructura de las líneas de Librarius ({ centro, u, largo, alto, texto }) sin tocarlas: { bloques: [{ clase, lineas: [índices de `lineas`] }], ... } en orden de lectura,
  // con las líneas de encabezado y pie de página al final (una por bloque). Solo cuentan las líneas con texto. Todo son datos simples: el detector lo devuelve entre hilos.
  async function organizarPlano(zonas, lineas, modelos) {
    const utiles = []; lineas.forEach((l, i) => { if ((l.texto || '').trim()) utiles.push(i); });
    const us = utiles.map((i) => lineas[i]);
    let sx = 0, sy = 0; for (const l of us) { sx += l.largo * l.u[0]; sy += l.largo * l.u[1]; }
    const giro = Math.atan2(sy, sx), co = Math.cos(-giro), si = Math.sin(-giro);
    // el gancho de investigación recibe los índices de `lineas` (no los de las líneas con texto)
    if (modelos && modelos.alRasgos) { const f = modelos.alRasgos; modelos = { ...modelos, alRasgos: (bs, filas) => f(bs.map((b) => ({ ...b, ids: b.ids.map((i) => utiles[i]) })), filas) }; }
    const r = await estructurar(zonas, us.map((l) => ({ caja: cajaDeLinea(l), texto: l.texto, tinta: l.tinta, pdf: l.pdf, rot: [co * l.centro[0] - si * l.centro[1], si * l.centro[0] + co * l.centro[1]] })), modelos);
    const bloques = r.bloques.map((b) => ({ clase: b.clase, lineas: b.lineas.map((i) => utiles[i]) }));
    for (const i of r.fuera) bloques.push({ clase: 'encabezado_pie', lineas: [utiles[i]] });
    return { bloques };
  }
  // Aplica la estructura a las líneas: las marca con `bloque` (número en orden de lectura) y `claseBloque`. Devuelve { lineas (en orden), bloques: [{ clase, lineas }], texto }.
  function aplicar(lineas, plano) {
    const ordenadas = [], bloques = [];
    for (const b of plano.bloques) {
      const ls = b.lineas.map((i) => lineas[i]);
      ls.forEach((l) => { l.bloque = bloques.length; l.claseBloque = b.clase; });
      bloques.push({ clase: b.clase, lineas: ls }); ordenadas.push(...ls);
    }
    return { lineas: ordenadas, bloques, texto: textoDeLineas(ordenadas) };
  }
  async function organizar(zonas, lineas, modelos) { return aplicar(lineas, await organizarPlano(zonas, lineas, modelos)); }
  // Los dos clasificadores como funciones `cortes` y `clases` a partir de sus sesiones de onnxruntime (la de clases es opcional).
  // anchoClases: cuántos rasgos espera el clasificador (43 el de siempre; el de PDF digital, 43 + los de rasgosPdf); a cada fila se le pasan esos primeros.
  function modelosDeSesiones(ort, separador, clases, ancho, alto, anchoClases = N_RASGOS_BLOQUE) {
    return {
      cortes: separador ? cortesDeSesion(ort, separador) : null, ancho, alto,
      clases: clases ? async (filas) => {
        const x = new Float32Array(filas.length * anchoClases); filas.forEach((f, i) => x.set(f.slice(0, anchoClases), i * anchoClases));
        return (await clases.run({ rasgos: new ort.Tensor('float32', x, [filas.length, anchoClases]) })).clase.data;
      } : null,
    };
  }
  // Rasgos que solo da un PDF digital (cada línea con `pdf: { tam, negrita, cursiva, familia }`, de pdf-dispositor.js), para el clasificador de PDF digital:
  // [tamaño / tamaño normal de la página, tamaño / el mayor de la página, fracción en negrita, fracción en cursiva, fracción en otra familia de letra, fracción de mayúsculas].
  // Sin datos del PDF, valores neutros. El OCR no los usa.
  const N_RASGOS_PDF = 6;
  function rasgosPdfDePagina(lineas) {
    const conPdf = lineas.filter((l) => l.pdf);
    if (!conPdf.length) return null;
    const tams = conPdf.map((l) => l.pdf.tam), porFamilia = new Map();
    for (const l of conPdf) porFamilia.set(l.pdf.familia, (porFamilia.get(l.pdf.familia) || 0) + (l.texto || '').length);
    return { normal: mediana(tams) || 1, mayor: Math.max(...tams) || 1, familia: [...porFamilia.entries()].sort((a, b) => b[1] - a[1])[0][0] };
  }
  function rasgosPdfDeBloque(pagina, lineas, ids) {
    const ls = ids.map((i) => lineas[i]).filter((l) => l.pdf), letras = ids.map((i) => lineas[i].texto || '').join('').replace(/[^\p{L}]/gu, '');
    const mayus = letras.length ? letras.replace(/[^\p{Lu}]/gu, '').length / letras.length : 0;
    if (!pagina || !ls.length) return [1, 1, 0, 0, 0, mayus];
    const t = mediana(ls.map((l) => l.pdf.tam)), prom = (f) => ls.reduce((a, l) => a + f(l), 0) / ls.length;
    return [t / pagina.normal, t / pagina.mayor, prom((l) => l.pdf.negrita), prom((l) => l.pdf.cursiva), prom((l) => (l.pdf.familia !== pagina.familia ? 1 : 0)), mayus];
  }
  // El separador como función `cortes` a partir de una sesión de onnxruntime: la entrada «rasgos» (N, 28) y la salida «corte» (N, 1) con logits.
  function cortesDeSesion(ort, sesion) {
    return async (filas) => {
      const x = new Float32Array(filas.length * N_RASGOS); filas.forEach((f, i) => x.set(f, i * N_RASGOS));
      return (await sesion.run({ rasgos: new ort.Tensor('float32', x, [filas.length, N_RASGOS]) })).corte.data;
    };
  }
  // Celdas de una tabla a partir de las cajas de sus líneas: filas = líneas que cabalgan en vertical; columnas = franjas verticales sin texto entre ellas.
  // Prudente: si no sale una rejilla clara (menos de 2 columnas o 3 filas, o menos del 70 % de las filas con 2 celdas o más) devuelve null y la tabla se queda como texto
  // línea por línea. Mejor no armar una tabla que armarla con filas y columnas cambiadas.
  function celdasDeTabla(lineas, todas) {
    const it = lineas.map((l) => ({ t: (l.texto || '').trim(), c: cajaDeLinea(l) })).filter((x) => x.t);
    if (it.length < 6) return null;
    // Una línea de otro bloque dentro de la caja de la tabla (p. ej. un «10» que quedó como etiqueta de otro texto): la tabla saldría con celdas vacías o con texto repetido
    const caja = it.map((x) => x.c).reduce((u, c) => [Math.min(u[0], c[0]), Math.min(u[1], c[1]), Math.max(u[2], c[2]), Math.max(u[3], c[3])]);
    if ((todas || []).some((l) => !lineas.includes(l) && (l.texto || '').trim() && l.claseBloque !== 'encabezado_pie' && dentro(centro(cajaDeLinea(l)), caja))) return null;
    const hm = mediana(it.map((x) => x.c[3] - x.c[1]));
    const orden = it.slice().sort((a, b) => (a.c[1] + a.c[3]) - (b.c[1] + b.c[3]));
    const filas = [];
    for (const x of orden) {
      const f = filas[filas.length - 1], h = x.c[3] - x.c[1];
      if (f && Math.min(f.y1, x.c[3]) - Math.max(f.y0, x.c[1]) >= 0.5 * Math.min(h, f.y1 - f.y0)) { f.items.push(x); f.y0 = Math.min(f.y0, x.c[1]); f.y1 = Math.max(f.y1, x.c[3]); }
      else filas.push({ items: [x], y0: x.c[1], y1: x.c[3] });
    }
    if (filas.length < 3) return null;
    // Columnas: franjas verticales sin texto. Una línea muy ancha (más del 40 % de la tabla: un encabezado «Contaminantes» sobre varias columnas) uniría todas las columnas en una
    // sola; si la mayoría de las líneas son angostas, las franjas salen solo de ellas y las anchas son celdas combinadas.
    const ancho = caja[2] - caja[0], angostas = it.filter((x) => x.c[2] - x.c[0] <= 0.4 * ancho), modo = angostas.length >= 0.6 * it.length && angostas.length < it.length;
    const franjas = [];
    for (const x of (modo ? angostas : it).slice().sort((a, b) => a.c[0] - b.c[0])) {
      const u = franjas[franjas.length - 1];
      if (u && x.c[0] <= u[1] + 0.5 * hm) u[1] = Math.max(u[1], x.c[2]); else franjas.push([x.c[0], x.c[2]]);
    }
    if (franjas.length < 2 || franjas.length > 12) return null;
    const col = (x) => franjas.findIndex((f) => (x.c[0] + x.c[2]) / 2 >= f[0] && (x.c[0] + x.c[2]) / 2 <= f[1]);
    const cubre = (x) => franjas.map((f, k) => [k, Math.min(f[1], x.c[2]) - Math.max(f[0], x.c[0]) > 0.3 * (f[1] - f[0])]).filter((v) => v[1]).map((v) => v[0]);
    const celdas = [], spans = [];
    let hayCombinadas = false;
    for (const f of filas) {
      const fila = franjas.map(() => []), sp = franjas.map(() => 1);
      for (const x of f.items.slice().sort((a, b) => a.c[0] - b.c[0])) {
        const ancha = modo && x.c[2] - x.c[0] > 0.4 * ancho, ks = ancha ? cubre(x) : [col(x)];
        if (!ks.length || ks[0] < 0) return null;
        fila[ks[0]].push(x.t);
        if (ks.length > 1) { sp[ks[0]] = ks.length; for (const k of ks.slice(1)) sp[k] = 0; hayCombinadas = true; }
      }
      celdas.push(fila.map((v) => v.join(' '))); spans.push(sp);
    }
    if (celdas.filter((f) => f.filter(Boolean).length >= 2).length < 0.7 * celdas.length) return null;
    return { celdas, spans: hayCombinadas ? spans : null };
  }
  // Tabla de Markdown (GFM): la primera fila hace de encabezado.
  const tablaMd = (celdas) => {
    const fila = (f) => '| ' + f.map((c) => literal(c).replace(/\n/g, ' ')).join(' | ') + ' |';
    return [fila(celdas[0]), '| ' + celdas[0].map(() => '---').join(' | ') + ' |', ...celdas.slice(1).map(fila)].join('\n');
  };
  // El texto de líneas ya marcadas con `bloque` y `claseBloque` (seguidas): párrafos separados por una línea en blanco.
  function bloquesDeLineas(lineas) {
    const bloques = [];
    for (const l of lineas) {
      const u = bloques[bloques.length - 1];
      if (u && u.id === l.bloque) { u.textos.push(l.texto); u.ls.push(l); } else bloques.push({ id: l.bloque, clase: l.claseBloque, textos: [l.texto], ls: [l] });
    }
    return bloques.map((b) => { const r = { clase: b.clase, texto: textoDe(b.clase, b.textos) }; const c = b.clase === 'tabla' ? celdasDeTabla(b.ls, lineas) : null; if (c) { r.celdas = c.celdas; if (c.spans) r.spans = c.spans; } return r; }).filter((b) => b.texto);
  }
  const textoDeLineas = (lineas) => bloquesDeLineas(lineas).map((b) => b.texto).join('\n\n');

  // ------------------------------------------------------------------ salidas con estructura
  // `paginas`: una lista por página de bloques { clase, texto } (los que devuelve OcrLibrarius.leerPagina con estructura). Los encabezados y pies de página no entran.
  const util = (b) => b.clase !== 'encabezado_pie' && b.texto;
  // La viñeta que leyó el OCR sobra: la pone la lista del Markdown o del Word.
  const sinVineta = (t) => t.replace(/^\s*[•·▪◦‣∙●○■□–—*+-]\s+/u, '');
  // Texto literal en Markdown: los signos de formato y, al principio de cada renglón, lo que abriría una lista («- », «+ », «1. »).
  const literal = (t) => t.replace(/([\\*_`#>~|[\]<])/g, '\\$1').replace(/^([-+])(?=\s)/gm, '\\$1').replace(/^(\d+)([.)])(?=\s)/gm, '$1\\$2');
  function aMarkdown(paginas) {
    const salida = [];
    for (const bloques of paginas) {
      const trozos = [];
      for (const b of (bloques || []).filter(util)) {
        const t = literal(b.clase === 'lista' ? sinVineta(b.texto) : b.texto);
        if (b.clase === 'titulo') trozos.push('## ' + t.replace(/\n/g, ' '));
        else if (b.clase === 'lista') trozos.push('- ' + t.replace(/\n/g, ' '));
        else if (b.clase === 'pie_de_foto') trozos.push('*' + t.replace(/\n/g, ' ') + '*');
        else if (b.celdas) trozos.push(tablaMd(b.celdas));
        else if (b.clase === 'imagen' || b.clase === 'tabla') trozos.push(t.split('\n').map((x) => '> ' + x).join('\n'));
        else trozos.push(t);
      }
      // los elementos de una lista seguidos van juntos, sin línea en blanco entre ellos
      let md = '';
      trozos.forEach((t, i) => { md += (i ? (t.startsWith('- ') && trozos[i - 1].startsWith('- ') ? '\n' : '\n\n') : '') + t; });
      if (md) salida.push(md);
    }
    return salida.join('\n\n---\n\n') + '\n';
  }
  // Documento para EscritorDocx.aBlob: títulos con estilo de título, listas con viñeta, pies de foto en cursiva y un salto de página entre páginas.
  function aDocx(paginas) {
    const hijos = [];
    const parrafo = (texto, extra) => ({ tipo: 'parrafo', ...extra, hijos: texto.split('\n').flatMap((t, i) => (i ? [{ texto: '\n' }] : []).concat([{ texto: t, ...(extra && extra.run) }])) });
    paginas.forEach((bloques, p) => {
      if (p && hijos.length) hijos.push({ tipo: 'parrafo', hijos: [{ salto: 'pagina' }] });
      for (const b of (bloques || []).filter(util)) {
        if (b.clase === 'titulo') hijos.push({ tipo: 'parrafo', titulo: 2, hijos: [{ texto: b.texto.replace(/\n/g, ' ') }] });
        else if (b.clase === 'lista') hijos.push({ tipo: 'parrafo', lista: { vineta: true, nivel: 0 }, hijos: [{ texto: sinVineta(b.texto).replace(/\n/g, ' ') }] });
        else if (b.celdas) hijos.push({ tipo: 'tabla', anchoPct: 100, filas: b.celdas.map((f, r) => ({ celdas: f.map((c, k) => ({ c, k })).filter(({ k }) => !b.spans || b.spans[r][k] !== 0).map(({ c, k }) => ({ ...(b.spans && b.spans[r][k] > 1 ? { span: b.spans[r][k] } : {}), hijos: [{ tipo: 'parrafo', hijos: [{ texto: c }] }] })) })) });
        else if (b.clase === 'pie_de_foto') hijos.push({ tipo: 'parrafo', hijos: [{ texto: b.texto.replace(/\n/g, ' '), cursiva: true }] });
        else hijos.push(parrafo(b.texto));
      }
    });
    return { hijos: hijos.length ? hijos : [{ tipo: 'parrafo', hijos: [{ texto: '' }] }] };
  }

  global.Dispositor = { CLASES, tintaDeLineas, zonasDePagina, estructurar, organizar, organizarPlano, aplicar, cortesDeSesion, modelosDeSesiones, texto, textoDeLineas, bloquesDeLineas, textoDeBloque, cajaDeLinea, aMarkdown, aDocx, _interno: { etiqueta, glosarios, celdasDeTabla, tintaDeBloque, ecuaciones, decodificar, fundir, pilas, rasgosPila, rasgosBloque, xycut, unir, N_RASGOS, N_RASGOS_BLOQUE, NUM_PAGINA } };
})(typeof window !== 'undefined' ? window : globalThis);
