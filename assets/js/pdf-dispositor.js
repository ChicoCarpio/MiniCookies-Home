/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Estructura de un PDF con texto digital con Dispositor (IA propia de Mini Cookies, la misma del OCR de Esfuerzo «Alto»): en vez de adivinar los títulos por el tamaño de
// la letra, el modelo mira la página dibujada y la geometría de los renglones que ya trae el PDF (nada de OCR) y dice qué es cada bloque: título, párrafo, lista,
// pie de foto, tabla o encabezado y pie de página. Las tablas siguen siendo las de pdf-texto.js (con celdas medidas en el PDF).
//
//   const motor = await PdfDispositor.crear();                 // descarga los tres modelos (~5 MB) y arranca su hilo
//   const bloques = await motor.pagina(paginaPdfjs);           // -> [{ clase, texto, celdas? }] en orden de lectura, o null si la página no se puede (girada, sin texto)
//   motor.cerrar();
//   PdfDispositor.aMarkdown(listaDePaginas)                    // lista de listas de bloques -> Markdown (el de Dispositor.aMarkdown)
// Necesita: vendor.js (rutaVendor), pdfjs.js, pdf-texto.js (leerPaginaPdfConGeometria) y, desde aquí, dispositor.js y librarius-pagina.js.
(function (global) {
  'use strict';
  const BASE = document.currentScript ? new URL('.', document.currentScript.src).href : new URL('assets/js/', location.href).href;
  const V = '?v=1';
  const LADO = 1536;                                            // lado largo de la página dibujada (el modelo la baja a 768)
  const absoluta = (ruta) => new URL(ruta, location.href).href;
  const cargarScript = (src) => new Promise((ok, mal) => {
    if ([...document.scripts].some((s) => s.src === src)) return ok();
    const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => mal(new Error('No cargó ' + src)); document.head.appendChild(s);
  });

  // opciones: { rasgosPdf: true } suma a cada bloque los rasgos que solo da un PDF digital (tamaño, negrita, cursiva, familia; dispositor.js, rasgosPdfDeBloque),
  // para un clasificador entrenado con ellos ({ rutaClases, anchoClases }: su archivo y cuántos rasgos espera; sin eso, el de siempre con sus 43).
  // { rutaSeparador }, { rutaZonas }: otro separador de párrafos u otro modelo de zonas (para probar uno nuevo antes de publicarlo).
  // Solo para la investigación: { rasgos: true } pagina() devuelve además, en `bloques.rasgos`,
  // los rasgos de cada bloque que ve el clasificador con las líneas del PDF que lo forman, y en `bloques.geo` la caja relativa (0–1) de cada línea usada.
  async function crear(opciones = {}) {
    if (!global.Dispositor) await cargarScript(BASE + 'dispositor.js' + V);
    const rutaOrt = absoluta(rutaVendor('onnxruntime-web/1.20.1/'));
    const hilo = new Worker(BASE + 'dispositor-hilo.js?ort=' + encodeURIComponent(rutaOrt) + '&pag=' + encodeURIComponent(BASE + 'librarius-pagina.js' + V) + '&dis=' + encodeURIComponent(BASE + 'dispositor.js' + V));
    let n = 0; const pendientes = new Map();
    hilo.onmessage = (e) => { const p = pendientes.get(e.data.id); if (!p) return; pendientes.delete(e.data.id); e.data.error ? p.mal(new Error(e.data.error)) : p.ok(e.data); };
    hilo.onerror = (e) => { for (const p of pendientes.values()) p.mal(new Error(e.message || 'Falló el hilo de Dispositor')); pendientes.clear(); };
    const pedir = (m, transfer) => new Promise((ok, mal) => { const id = ++n; pendientes.set(id, { ok, mal }); hilo.postMessage({ ...m, id }, transfer || []); });
    const modelos = BASE + '../modelos/';
    await pedir({ tipo: 'cargar', ruta: opciones.rutaZonas ? absoluta(opciones.rutaZonas) : absoluta(modelos + 'dispositor-phone-v1.onnx' + V), rutaSeparador: opciones.rutaSeparador ? absoluta(opciones.rutaSeparador) : absoluta(modelos + 'dispositor-phone-v1-separador.onnx' + V), rutaClases: opciones.rutaClases ? absoluta(opciones.rutaClases) : absoluta(modelos + 'dispositor-phone-v1-clases.onnx' + V), anchoClases: opciones.anchoClases });
    const D = global.Dispositor;

    // opcionesPagina.apartar(texto): true si ese renglón del borde se repite en el documento (repetidosDelDocumento): se aparta como encabezado antes del modelo
    async function pagina(pag, opcionesPagina = {}) {
      const vp0 = pag.getViewport({ scale: 1 });
      if (vp0.rotation % 360 !== 0) return null;                  // página girada: se queda con las reglas de siempre
      const { lineas, tablas } = await leerPaginaPdfConGeometria(pag);
      // un índice (entradas que terminan en números de página, a menudo en dos columnas): sin modelo, una entrada por elemento de lista
      if (!opciones.rasgos && esPaginaDeIndice(lineas)) return bloquesDeIndice(lineas, pag.getViewport({ scale: 1 }), opcionesPagina.apartar);
      const enTabla = new Uint8Array(lineas.length);
      for (const t of tablas) for (let i = t.primero; i < t.ultimo; i++) enTabla[i] = 1;
      const escala = LADO / Math.max(vp0.width, vp0.height), vp = pag.getViewport({ scale: escala });
      const w = Math.round(vp.width), h = Math.round(vp.height);
      // las líneas con su caja en píxeles de la página dibujada (el PDF mide desde abajo, la página desde arriba)
      const util = [], mapa = [], numeros = [];
      lineas.forEach((l, i) => {
        if (enTabla[i] || l.soloVecinas) return;
        const cs = l.celdasConVecinas; if (!cs.length) return;
        const x0 = Math.min(...cs.map((c) => c.x0)), x1 = Math.max(...cs.map((c) => c.x1));
        const [px0, pyArriba] = vp.convertToViewportPoint(x0, l.y + l.alto * 0.8), [px1, pyAbajo] = vp.convertToViewportPoint(x1, l.y - l.alto * 0.2);
        if (!(px1 > px0) || !(pyAbajo > pyArriba)) return;
        // un número de página solo en su renglón, en el borde: se aparta antes del modelo (si no, a veces lo pega al primer párrafo: «222 El 10 de enero…»)
        // (y lo mismo con un renglón del borde que se repite en el documento: el título corrido no se pega al título de la página)
        if ((pyAbajo < 0.08 * h || pyArriba > 0.92 * h) && (NUMERO_SUELTO.test(l.texto.trim()) || (opcionesPagina.apartar && opcionesPagina.apartar(l.texto)))) { numeros.push({ clase: 'encabezado_pie', texto: l.texto.trim(), primera: i, arriba: pyArriba / h, abajo: pyAbajo / h, cajas: [[px0 / w, pyArriba / h, px1 / w, pyAbajo / h]] }); return; }
        util.push({ centro: [(px0 + px1) / 2, (pyArriba + pyAbajo) / 2], u: [1, 0], largo: px1 - px0, alto: pyAbajo - pyArriba, texto: l.texto });
        mapa.push(i);
      });
      if (!util.length && !tablas.length) return null;
      let bloques = [];
      const extra = {};
      if (util.length) {
        const lienzo = document.createElement('canvas'); lienzo.width = w; lienzo.height = h;
        const ctx = lienzo.getContext('2d', { willReadFrequently: true });
        ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, w, h);
        await pag.render({ canvasContext: ctx, viewport: vp }).promise;
        const px = ctx.getImageData(0, 0, w, h).data, gris = new Uint8Array(w * h);
        for (let i = 0, j = 0; i < gris.length; i++, j += 4) gris[i] = (px[j] * 299 + px[j + 1] * 587 + px[j + 2] * 114) / 1000;
        lienzo.width = lienzo.height = 0;
        // tamaño, negrita, cursiva y familia de cada renglón (las fuentes ya están cargadas por el dibujo de la página): los usa partirPorEstilo y,
        // con rasgosPdf, el clasificador de PDF digital (sin rasgosPdf el hilo no los mira)
        {
          const estilos = {};
          const estiloDe = (fn) => {
            if (!(fn in estilos)) { let f = null; try { if (pag.commonObjs.has(fn)) f = pag.commonObjs.get(fn); } catch {} estilos[fn] = estiloDeFuentePdf(f && f.name, f); }
            return estilos[fn];
          };
          util.forEach((u, k) => {
            const l = lineas[mapa[k]], familias = {};
            let n = 0, neg = 0, cur = 0;
            for (const [fn, c] of Object.entries(l.porFuente || {})) {
              const e = estiloDe(fn); n += c; if (e.negrita) neg += c; if (e.cursiva) cur += c;
              familias[e.familia || fn] = (familias[e.familia || fn] || 0) + c;
            }
            if (n) u.pdf = { tam: l.alto, negrita: neg / n, cursiva: cur / n, familia: Object.entries(familias).sort((a, b) => b[1] - a[1])[0][0] };
          });
        }
        const r = await pedir({ tipo: 'estructura', gris, w, h, lineas: util, rasgos: !!opciones.rasgos, rasgosPdf: !!opciones.rasgosPdf }, [gris.buffer]);
        if (opciones.rasgos) {
          extra.rasgos = (r.rasgos || []).map((b) => ({ lineas: b.ids.map((k) => mapa[k]), zona: b.zona, fila: b.fila }));
          extra.geo = util.map((l, k) => ({ linea: mapa[k], texto: l.texto, caja: [(l.centro[0] - l.largo / 2) / w, (l.centro[1] - l.alto / 2) / h, (l.centro[0] + l.largo / 2) / w, (l.centro[1] + l.alto / 2) / h] }));
        }
        const aplicado = D.aplicar(util, r.plano);
        const usados = new Map(util.map((l, k) => [l, mapa[k]]));
        // bloques con el índice (en el orden del PDF) de su primera línea, para meter las tablas donde van
        // y dónde está cada bloque (de 0 = arriba a 1 = abajo), para reconocer los encabezados y pies que se repiten en el documento (marcarRepetidos)
        bloques = D.bloquesDeLineas(aplicado.lineas).map((b, k) => {
          const ls = aplicado.bloques[k].lineas;
          // `cajas`: la de cada renglón, relativa a la página (0–1), para quien arma sus propios párrafos (pdf-estructura.js: PDF → EPUB y Word)
          const cajas = ls.map((l) => [(l.centro[0] - l.largo / 2) / w, (l.centro[1] - l.alto / 2) / h, (l.centro[0] + l.largo / 2) / w, (l.centro[1] + l.alto / 2) / h]);
          return { ...b, cajas, primera: Math.min(...ls.map((l) => usados.get(l))), arriba: Math.min(...cajas.map((c) => c[1])), abajo: Math.max(...cajas.map((c) => c[3])) };
        });
        // un título pegado a su párrafo se separa por el cambio de letra (negrita o más grande → normal), que el PDF dice y el modelo no ve
        const cuerpo = estiloDelCuerpo(util);
        if (cuerpo && opciones.partirEstilo !== false) bloques = bloques.flatMap((b, k) => partirPorEstilo(b, aplicado.bloques[k].lineas, cuerpo, (l) => usados.get(l), w, h));
      }
      const extremos = (t) => { const ys = lineas.slice(t.primero, t.ultimo).map((l) => vp.convertToViewportPoint(0, l.y)[1] / h); return { arriba: Math.min(...ys), abajo: Math.max(...ys) }; };
      for (const t of tablas) {
        const delante = bloques.findIndex((b) => b.primera > t.primero);
        // `texto` no vacío: Dispositor.aMarkdown descarta los bloques sin texto; las celdas son las que se escriben
        const bloque = { clase: 'tabla', texto: t.filas.map((f) => f.join(' ')).join('\n'), celdas: t.filas, primera: t.primero, ...extremos(t) };
        if (delante < 0) bloques.push(bloque); else bloques.splice(delante, 0, bloque);
      }
      // un «título» que es una frase larga (más de 90 letras empezando con un número, o más de 200) es un párrafo: «172 Nell'estate del 1043 Grimaldo…»
      for (const b of bloques) if (b.clase === 'titulo' && (b.texto.length > 200 || (b.texto.length > 90 && /^\d+\s+\S/.test(b.texto)))) b.clase = 'parrafo';
      // un bloque que empieza como leyenda («Figure 6.6: …», «Tabla 2. …», «Fig. 3 — …») es pie de foto aunque sea largo (el modelo pasa a párrafo los de más de 8 líneas)
      for (const b of bloques) if (b.clase === 'parrafo' && b.texto.length < 900 && LEYENDA.test(b.texto)) b.clase = 'pie_de_foto';
      return Object.assign(bloques.concat(numeros).map(({ primera, ...b }) => b), extra);
    }
    return { pagina, cerrar() { hilo.terminate(); pendientes.clear(); } };
  }

  // Encabezados y pies que el modelo no vio como tales, con lo que da el documento entero: un texto del borde de arriba o de abajo (12 %) que se repite en
  // 3 páginas o más (los números cuentan como iguales: «Capítulo 2 · 45» y «Capítulo 2 · 46»), un número de página suelto en el borde, o la marca de imprenta
  // de un archivo de maquetación («… .indd 76 18-07-18»). `paginas`: listas de bloques de pagina() (null = página sin IA); cambia la clase en el lugar.
  const BORDE = 0.12;
  // Comienzo de una leyenda: la palabra (en varios idiomas), un número (1, 6.6, IV, 3a) y un signo que la separa del texto («:», «.», «—», «)»)
  const LEYENDA = /^\s*(fig(ure|ura|\.)?|tab(le|la|leau|ella|\.)|tav(ola|\.)?|abb(ildung|\.)?|gráfico|grafico|graphique|chart|imagen|image|immagine|foto|photo|mapa?|carte|lámina|planche|plate|cuadro)\s*[\dIVXivx]+([.,]\d+)*[a-z]?\s*[:.—–\-)]\s*\S/iu;
  const claveRepetida = (t) => t.toLowerCase().replace(/[0-9]+/g, '#').replace(/\s+/g, ' ').trim();
  const NUMERO_SUELTO = /^[([-]?\s*([0-9]{1,4}|[ivxlcdm]{1,7})\s*[)\]-]?$/i;
  const IMPRENTA = /\.(indd|qxd|qxp)\b/i;
  function marcarRepetidos(paginas) {
    const enBorde = (b) => b.arriba < BORDE || b.abajo > 1 - BORDE;
    const veces = new Map();
    for (const bloques of paginas) {
      if (!bloques) continue;
      for (const k of new Set(bloques.filter((b) => enBorde(b) && b.clase !== 'tabla' && b.texto).map((b) => claveRepetida(b.texto)))) veces.set(k, (veces.get(k) || 0) + 1);
    }
    for (const bloques of paginas) {
      if (!bloques) continue;
      for (const b of bloques) {
        if (b.clase === 'encabezado_pie' || b.clase === 'tabla' || !b.texto || !enBorde(b)) continue;
        const t = b.texto.trim();
        if (NUMERO_SUELTO.test(t) || IMPRENTA.test(t) || (veces.get(claveRepetida(t)) || 0) >= 3) b.clase = 'encabezado_pie';
      }
    }
    return paginas;
  }

  // La letra del texto normal de la página: el tamaño y la negrita que llevan más letras (null si los renglones no traen datos del PDF).
  function estiloDelCuerpo(util) {
    const ls = util.filter((l) => l.pdf);
    if (ls.length < 3) return null;
    const porTam = new Map();
    for (const l of ls) { const k = Math.round(l.pdf.tam * 2) / 2; porTam.set(k, (porTam.get(k) || 0) + l.texto.length); }
    const tam = [...porTam.entries()].sort((a, b) => b[1] - a[1])[0][0];
    const total = ls.reduce((a, l) => a + l.texto.length, 0);
    return { tam, negrita: ls.reduce((a, l) => a + l.pdf.negrita * l.texto.length, 0) / total };
  }
  // Parte un bloque de párrafo donde hay un tramo corto de renglones destacados (negrita, o letra un 15 % más grande que la del texto) entre renglones
  // de letra normal, o al principio del bloque seguido de letra normal: ese tramo es un título («Direzione scientifica» + los nombres de abajo).
  // Un tramo de más de 3 renglones o de renglones largos no se toca (un párrafo entero en negrita no es un título).
  const unirTextos = (ts) => ts.reduce((s, t0) => { const t = (t0 || '').trim(); if (!t) return s; if (!s) return t; return /\p{L}[-‐‑]$/u.test(s) && /^\p{Ll}/u.test(t) ? s.slice(0, -1) + t : s + ' ' + t; }, '');
  function partirPorEstilo(b, ls, cuerpo, indice, w, h) {
    if (b.clase !== 'parrafo' || ls.length < 2) return [b];
    const destacado = (l) => l.pdf && ((cuerpo.negrita < 0.5 && l.pdf.negrita >= 0.8) || l.pdf.tam >= cuerpo.tam * 1.15) && l.texto.trim().length <= 150;
    const normal = (l) => l.pdf && l.pdf.negrita <= 0.2 && Math.abs(l.pdf.tam - cuerpo.tam) <= cuerpo.tam * 0.06;
    const tramos = [];   // [desde, hasta) de cada tramo destacado que se separa
    for (let i = 0; i < ls.length;) {
      if (!destacado(ls[i])) { i++; continue; }
      let j = i; while (j < ls.length && destacado(ls[j])) j++;
      if (j - i <= 3 && j < ls.length && normal(ls[j]) && (i === 0 || normal(ls[i - 1]))) tramos.push([i, j]);
      i = j;
    }
    if (!tramos.length) return [b];
    const parte = (desde, hasta, clase) => {
      const xs = ls.slice(desde, hasta), cajas = xs.map((l) => [(l.centro[0] - l.largo / 2) / w, (l.centro[1] - l.alto / 2) / h, (l.centro[0] + l.largo / 2) / w, (l.centro[1] + l.alto / 2) / h]);
      return { clase, texto: unirTextos(xs.map((l) => l.texto)), cajas, primera: Math.min(...xs.map(indice)), arriba: Math.min(...cajas.map((c) => c[1])), abajo: Math.max(...cajas.map((c) => c[3])) };
    };
    const partes = []; let k = 0;
    for (const [i, j] of tramos) { if (i > k) partes.push(parte(k, i, 'parrafo')); partes.push(parte(i, j, 'titulo')); k = j; }
    if (k < ls.length) partes.push(parte(k, ls.length, 'parrafo'));
    return partes;
  }

  // Una pasada rápida por el texto del documento (sin dibujar): los renglones del borde (8 %) que se repiten en 3 páginas o más, con los números
  // igualados. Devuelve apartar(texto) para pagina(pag, { apartar }).
  async function repetidosDelDocumento(pdf) {
    const veces = new Map();
    for (let n = 1; n <= pdf.numPages; n++) {
      const pag = await pdf.getPage(n), vp = pag.getViewport({ scale: 1 }), claves = new Set();
      for (const l of await leerLineasPaginaPdf(pag)) {
        const y = vp.convertToViewportPoint(0, l.y)[1] / vp.height;
        if ((y < 0.08 || y > 0.92) && l.texto.trim().length <= 120) claves.add(claveRepetida(l.texto));
      }
      for (const k of claves) veces.set(k, (veces.get(k) || 0) + 1);
    }
    const repetidos = new Set([...veces].filter(([k, v]) => v >= 3 && k.replace(/[#\s]/g, '').length >= 3).map(([k]) => k));
    return (texto) => repetidos.has(claveRepetida(texto));
  }

  // Página de índice: al menos 15 renglones y más de la mitad empiezan con letra y terminan en un número de página («Sant'Andrea a Ripalta, chiesa, 110n»),
  // con pocos números por renglón (una tabla de cifras no es un índice).
  const REFERENCIA = /\p{L}.*?[\s,.:;…]\s*(\d{1,4}n?|[ivxlc]{1,6})(\s*[-–]\s*\d{1,4})?[.,;]?\s*$/iu;
  function esPaginaDeIndice(lineas) {
    const ls = lineas.filter((l) => l.texto.trim().length >= 2);
    if (ls.length < 15) return false;
    const entradas = ls.filter((l) => /^\s*[\p{L}"'«“(]/u.test(l.texto) && REFERENCIA.test(l.texto.trim()) && (l.texto.match(/\d+/g) || []).length <= 8);
    return entradas.length > 0.5 * ls.length;
  }
  // Las entradas en orden de columnas (la división es el hueco más grande entre los comienzos de renglón, si pasa del 20 % del ancho):
  // un renglón que empieza con minúscula, número o un signo de continuación sigue la entrada de arriba; lo del borde (8 %) es encabezado o pie.
  // Un renglón sin número de página antes de la primera entrada («Indice dei nomi») es el título del índice.
  function bloquesDeIndice(lineas, vp, apartar) {
    const W = vp.width, H = vp.height;
    const ls = lineas.filter((l) => l.texto.trim() && l.celdasConVecinas.length).map((l) => {
      const x0 = Math.min(...l.celdasConVecinas.map((c) => c.x0)), x1 = Math.max(...l.celdasConVecinas.map((c) => c.x1));
      const [a, b] = [vp.convertToViewportPoint(x0, l.y + l.alto * 0.8), vp.convertToViewportPoint(x1, l.y - l.alto * 0.2)];
      return { texto: l.texto.trim(), x0, alto: l.alto, caja: [a[0] / W, a[1] / H, b[0] / W, b[1] / H] };
    });
    const xs = ls.map((l) => l.x0).sort((a, b) => a - b);
    let corte = Infinity, hueco = 0.2 * W;
    for (let i = 1; i < xs.length; i++) if (xs[i] - xs[i - 1] > hueco) { hueco = xs[i] - xs[i - 1]; corte = (xs[i] + xs[i - 1]) / 2; }
    // (un renglón del borde con letra bastante mayor que la de las entradas es el título del índice, no un encabezado)
    const altos = ls.map((l) => l.alto).sort((a, b) => a - b), comun = altos[altos.length >> 1] || 0;
    const borde = (l) => ((l.caja[3] < 0.1 || l.caja[1] > 0.9) && l.alto <= comun * 1.15 && (NUMERO_SUELTO.test(l.texto) || !REFERENCIA.test(l.texto))) || (apartar && apartar(l.texto));
    const orden = (a, b) => (a.x0 >= corte) - (b.x0 >= corte) || a.caja[1] - b.caja[1];
    const bloques = ls.filter(borde).map((l) => ({ clase: 'encabezado_pie', texto: l.texto, cajas: [l.caja], arriba: l.caja[1], abajo: l.caja[3] }));
    let actual = null;
    for (const l of ls.filter((l) => !borde(l)).sort(orden)) {
      if (actual && /^[\p{Ll}\d(,;–-]/u.test(l.texto)) { actual.texto = (/\p{L}-$/u.test(actual.texto) ? actual.texto.slice(0, -1) : actual.texto + ' ') + l.texto; actual.cajas.push(l.caja); actual.abajo = Math.max(actual.abajo, l.caja[3]); continue; }
      if (!bloques.some((b) => b.clase === 'lista') && !REFERENCIA.test(l.texto) && !/\d/.test(l.texto)) { bloques.push({ clase: 'titulo', texto: l.texto, cajas: [l.caja], arriba: l.caja[1], abajo: l.caja[3] }); continue; }
      actual = { clase: 'lista', texto: l.texto, cajas: [l.caja], arriba: l.caja[1], abajo: l.caja[3] };
      bloques.push(actual);
    }
    return bloques;
  }

  global.PdfDispositor = { crear, marcarRepetidos, repetidosDelDocumento, aMarkdown: (paginas) => global.Dispositor.aMarkdown(paginas) };
})(window);
