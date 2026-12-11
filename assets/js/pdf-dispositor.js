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

  // opciones (solo para la investigación): { rutaClases } otro clasificador de bloques; { rasgos: true } pagina() devuelve además, en `bloques.rasgos`,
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
    await pedir({ tipo: 'cargar', ruta: absoluta(modelos + 'dispositor-phone-v1.onnx' + V), rutaSeparador: absoluta(modelos + 'dispositor-phone-v1-separador.onnx' + V), rutaClases: opciones.rutaClases ? absoluta(opciones.rutaClases) : absoluta(modelos + 'dispositor-phone-v1-clases.onnx' + V) });
    const D = global.Dispositor;

    async function pagina(pag) {
      const vp0 = pag.getViewport({ scale: 1 });
      if (vp0.rotation % 360 !== 0) return null;                  // página girada: se queda con las reglas de siempre
      const { lineas, tablas } = await leerPaginaPdfConGeometria(pag);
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
        if ((pyAbajo < 0.08 * h || pyArriba > 0.92 * h) && NUMERO_SUELTO.test(l.texto.trim())) { numeros.push({ clase: 'encabezado_pie', texto: l.texto.trim(), primera: i, arriba: pyArriba / h, abajo: pyAbajo / h, cajas: [[px0 / w, pyArriba / h, px1 / w, pyAbajo / h]] }); return; }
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
        const r = await pedir({ tipo: 'estructura', gris, w, h, lineas: util, rasgos: !!opciones.rasgos }, [gris.buffer]);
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
      return Object.assign(bloques.concat(numeros).map(({ primera, ...b }) => b), extra);
    }
    return { pagina, cerrar() { hilo.terminate(); pendientes.clear(); } };
  }

  // Encabezados y pies que el modelo no vio como tales, con lo que da el documento entero: un texto del borde de arriba o de abajo (12 %) que se repite en
  // 3 páginas o más (los números cuentan como iguales: «Capítulo 2 · 45» y «Capítulo 2 · 46»), un número de página suelto en el borde, o la marca de imprenta
  // de un archivo de maquetación («… .indd 76 18-07-18»). `paginas`: listas de bloques de pagina() (null = página sin IA); cambia la clase en el lugar.
  const BORDE = 0.12;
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

  global.PdfDispositor = { crear, marcarRepetidos, aMarkdown: (paginas) => global.Dispositor.aMarkdown(paginas) };
})(window);
