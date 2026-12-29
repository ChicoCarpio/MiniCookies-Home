/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// HTML ya dibujado por el navegador → PDF vectorial (pdf-lib), sin imprimir.
//
// Por qué: la impresión del navegador no deja guardar varios archivos ni
// armar un .zip, y con libros grandes guardaba PDF vacíos. Acá el navegador
// solo calcula el diseño (posición de cada palabra, imagen y borde) y el PDF
// se escribe a mano: el texto queda seleccionable y cada documento es su
// propio archivo.
//
// Cómo:
//  - Se recogen piezas con su rectángulo: palabras (Range.getClientRects),
//    imágenes, fondos y bordes.
//  - El documento se mide con su propia fuente. En el PDF se escribe con las
//    fuentes estándar (Helvetica, Times, Courier: 0 bytes, con negrita y
//    cursiva reales) y cada palabra se estira o encoge (operador Tz) al ancho
//    exacto que midió el navegador, así nada se pisa.
//  - Lo que esas fuentes no tienen (griego, cirílico...) va con Noto Sans
//    completa. No con subset: fontkit no sabe recortar una fuente variable y
//    las letras salían como cuadrados vacíos.
//  - Chino, japonés y coreano (2026-11-19) van con Noto Sans CJK (SC, JP o KR; recortada a las letras usadas, se
//    baja solo si el documento las trae): kana → japonés, hangul → coreano, y los caracteres Han sueltos con el
//    idioma que muestre el resto del documento (japonés o coreano si hay kana o hangul; si no, chino simplificado).
//  - El contenido puede ser más alto que una página (el maquetador de Word no corta
//    páginas; un EPUB es un solo rollo): se pagina buscando cortes que no
//    partan ninguna línea ni imagen.
//
// Encabezados y pies (solo Word): dentro del elemento, nodos con data-repetido="encabezado|pie", data-cual="default|first|even"
// y data-dist (pt desde el borde de la hoja); con `repetidos: true` en la hoja se dibujan en cada hoja del grupo, con los
// <span data-campo="PAGE|NUMPAGES"> puestos al número. También `paginaPortada` (hay encabezado de primera página),
// `parImpar` (encabezados distintos en pares) y `numeroInicial`.
// Uso: const bytes = await HtmlAPdf.convertir([{ elemento, anchoPx, altoPx,
//        margenArribaPx, margenAbajoPx }], { titulo, alAvanzar(hoja, total) });
// Un break-before: page dentro del elemento fuerza una hoja nueva.
// El elemento tiene que estar en el documento y visible (puede estar fuera de
// pantalla) para que el navegador lo mida.
// La hoja para eso: const lienzo = HtmlAPdf.crearLienzo('libro'), y al final
// lienzo.remove().

(function () {
  const PX_A_PT = 0.75; // 96 px = 72 pt
  const URL_FUENTE = rutaVendor('noto-sans/2.015/NotoSans-VF.ttf');
  const URL_FONTKIT = rutaVendor('@pdf-lib/fontkit/1.1.1/dist/fontkit.umd.min.js?v=2');

  let fontkitListo = null;
  let bytesNoto = null;
  const bytesCjk = new Map(); // 'SC-Regular' → bytes
  const SIMBOLOS = /[\u25a0-\u25cf\u25e6]/; // viñetas geométricas: las tiene la fuente CJK
  const KANA = /[\u3040-\u30ff\u31f0-\u31ff\uff66-\uff9f]/, HANGUL = /[\u1100-\u11ff\u3130-\u318f\uac00-\ud7af]/;
  const HAN = /[\u2e80-\u2fdf\u3000-\u303f\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\uff00-\uffef]|[\ud840-\ud87f][\udc00-\udfff]/;

  function cargarScript(src) {
    return new Promise((resolver, rechazar) => {
      const s = document.createElement('script');
      s.src = src;
      s.onload = resolver;
      s.onerror = () => rechazar(errorMC('carga-no-se-pudo', { archivo: src }, 'No se pudo cargar {archivo}'));
      document.head.appendChild(s);
    });
  }

  // Solo hace falta si aparece un carácter que las fuentes estándar no tienen.
  async function cargarNoto() {
    if (!window.fontkit) await (fontkitListo ||= cargarScript(URL_FONTKIT));
    if (!bytesNoto) bytesNoto = new Uint8Array(await (await fetch(URL_FUENTE)).arrayBuffer());
    return bytesNoto;
  }

  async function cargarCjk(region, peso) {
    if (!window.fontkit) await (fontkitListo ||= cargarScript(URL_FONTKIT));
    const clave = `${region}-${peso}`;
    if (!bytesCjk.has(clave)) bytesCjk.set(clave, new Uint8Array(await (await fetch(rutaVendor(`noto-sans-cjk/2.004/NotoSans${clave}.ttf`))).arrayBuffer()));
    return bytesCjk.get(clave);
  }

  // Dónde cae la línea base dentro del rectángulo de una palabra: depende de la
  // fuente que usó el navegador, y lo dice el propio canvas.
  const lienzoMedida = document.createElement('canvas').getContext('2d');
  const proporcionAscenso = new Map();
  function ascensoDe(fuenteCss) {
    if (!proporcionAscenso.has(fuenteCss)) {
      lienzoMedida.font = fuenteCss;
      const m = lienzoMedida.measureText('Hg');
      const total = m.fontBoundingBoxAscent + m.fontBoundingBoxDescent;
      proporcionAscenso.set(fuenteCss, total > 0 ? m.fontBoundingBoxAscent / total : 0.8);
    }
    return proporcionAscenso.get(fuenteCss);
  }

  // Familia estándar del PDF más parecida a la que pidió el documento.
  function familiaEstandar(familiaCss) {
    const primera = familiaCss.split(',')[0].toLowerCase();
    if (/mono|courier|consolas|menlo/.test(primera)) return 'Courier';
    if (/times|georgia|cambria|garamond|book|palatino|serif/.test(primera) && !/sans/.test(primera)) return 'Times';
    return 'Helvetica';
  }

  function color(css) {
    const m = /rgba?\(([^)]+)\)/.exec(css || '');
    if (!m) return null;
    const p = m[1].split(/[ ,/]+/).filter(Boolean).map(Number);
    if (p.length > 3 && p[3] === 0) return null;
    return PDFLib.rgb(p[0] / 255, p[1] / 255, p[2] / 255);
  }

  function visible(elemento) {
    const e = getComputedStyle(elemento);
    return e.visibility !== 'hidden' && e.display !== 'none' && Number(e.opacity) !== 0;
  }

  // Piezas de una página lógica, en px relativos al borde superior izquierdo del contenido.
  function recogerPiezas(raiz, origen) {
    const piezas = [];
    const saltos = [];
    const relativo = (r) => ({ x: r.left - origen.x, y: r.top - origen.y, ancho: r.width, alto: r.height });

    // Fondos y bordes.
    for (const el of raiz.querySelectorAll('*')) {
      if (el.tagName === 'IMG' || !visible(el)) continue;
      const r = el.getBoundingClientRect();
      if (!r.width || !r.height) continue;
      const e = getComputedStyle(el);
      const caja = relativo(r);
      // break-before: page (un capítulo nuevo) → corte de página forzado.
      if (/^(page|always|left|right)$/.test(e.breakBefore) || e.pageBreakBefore === 'always') saltos.push(caja.y);
      const fondo = color(e.backgroundColor);
      if (fondo) piezas.push({ tipo: 'fondo', ...caja, color: fondo });
      for (const lado of ['Top', 'Right', 'Bottom', 'Left']) {
        const grosor = parseFloat(e[`border${lado}Width`]);
        if (!grosor || e[`border${lado}Style`] === 'none' || e[`border${lado}Style`] === 'hidden') continue;
        const c = color(e[`border${lado}Color`]);
        if (!c) continue;
        const b = { tipo: 'fondo', color: c };
        if (lado === 'Top') Object.assign(b, { x: caja.x, y: caja.y, ancho: caja.ancho, alto: grosor });
        if (lado === 'Bottom') Object.assign(b, { x: caja.x, y: caja.y + caja.alto - grosor, ancho: caja.ancho, alto: grosor });
        if (lado === 'Left') Object.assign(b, { x: caja.x, y: caja.y, ancho: grosor, alto: caja.alto });
        if (lado === 'Right') Object.assign(b, { x: caja.x + caja.ancho - grosor, y: caja.y, ancho: grosor, alto: caja.alto });
        piezas.push(b);
      }
    }

    // Imágenes.
    for (const img of raiz.querySelectorAll('img')) {
      if (!visible(img) || !img.complete || !img.naturalWidth) continue;
      const r = img.getBoundingClientRect();
      if (r.width && r.height) piezas.push({ tipo: 'imagen', ...relativo(r), img });
    }

    // Palabras: un rectángulo por palabra, medido por el propio navegador.
    const recorrido = document.createTreeWalker(raiz, NodeFilter.SHOW_TEXT);
    const rango = document.createRange();
    for (let nodo = recorrido.nextNode(); nodo; nodo = recorrido.nextNode()) {
      const padre = nodo.parentElement;
      if (!padre || !nodo.data.trim() || !visible(padre) || padre.closest('style, script')) continue;
      const e = getComputedStyle(padre);
      // Número de página o total (PAGE/NUMPAGES): su valor se sabe al repartir las hojas.
      const campo = padre.closest('[data-campo="PAGE"], [data-campo="NUMPAGES"]'); // otro HTML puede usar data-campo para lo suyo
      const llamada = padre.closest('[data-nota]');
      const estilo = {
        color: color(e.color) || PDFLib.rgb(0, 0, 0),
        tamano: parseFloat(e.fontSize),
        familia: familiaEstandar(e.fontFamily),
        ascenso: ascensoDe(`${e.fontStyle} ${e.fontWeight} ${e.fontSize} ${e.fontFamily}`),
        negrita: parseInt(e.fontWeight, 10) >= 600,
        cursiva: e.fontStyle === 'italic' || e.fontStyle === 'oblique',
        subrayado: (e.textDecorationLine || '').includes('underline'),
      };
      for (const m of nodo.data.matchAll(/\S+/g)) {
        rango.setStart(nodo, m.index);
        rango.setEnd(nodo, m.index + m[0].length);
        const rects = rango.getClientRects();
        if (!rects.length) continue;
        if (rects.length > 1) {
          // Una palabra partida en dos o más renglones (después de un guion, o cortada a la fuerza): cada trozo se
          // escribe en su renglón, midiendo letra por letra. Antes se usaba solo el primer rectángulo y toda la
          // palabra quedaba apretada en el primer renglón.
          let trozo = null;
          const cerrar = () => { if (trozo && trozo.ancho > 0) piezas.push({ tipo: 'texto', x: trozo.x, y: trozo.y, ancho: trozo.ancho, alto: trozo.alto, texto: trozo.texto, e: estilo }); trozo = null; };
          for (let k = 0; k < m[0].length; k++) {
            rango.setStart(nodo, m.index + k);
            rango.setEnd(nodo, m.index + k + 1);
            const c = rango.getClientRects()[0];
            if (!c || !c.width) { if (trozo) trozo.texto += m[0][k]; continue; }
            if (trozo && Math.abs(c.top - trozo.arriba) > c.height * 0.5) cerrar();
            if (!trozo) trozo = { x: c.left - origen.x, y: c.top - origen.y, arriba: c.top, alto: c.height, ancho: 0, texto: '' };
            trozo.texto += m[0][k];
            trozo.ancho = c.right - origen.x - trozo.x;
          }
          cerrar();
          continue;
        }
        const r = rects[0];
        if (!r.width) continue;
        // `e`: el estilo del texto, compartido por todas las palabras del mismo nodo (con millones de palabras, copiarlo en cada una gasta cientos de MB).
        const pieza = { tipo: 'texto', x: r.left - origen.x, y: r.top - origen.y, ancho: r.width, alto: r.height, texto: m[0], e: estilo };
        if (campo) { pieza.campo = campo.dataset.campo; pieza.alinea = e.textAlign; }
        if (llamada) pieza.nota = llamada.dataset.nota;
        piezas.push(pieza);
      }
    }
    return { piezas, saltos };
  }

  // llamadas: [{ y, alto (el de la llamada), nota (el de su texto) }] en orden de y; separador: lo que ocupa la raya.
  function repartoDeNotas(llamadas, separador) {
    const suma = [0];
    for (const l of llamadas) suma.push(suma.at(-1) + l.nota);
    let k = 0; // las hojas se piden en orden
    const avanzar = (inicio) => { while (k < llamadas.length && llamadas[k].y < inicio) k++; };
    return {
      // Alto de todas las notas que faltan.
      desde(inicio) { avanzar(inicio); return k < llamadas.length ? suma.at(-1) - suma[k] + separador : 0; },
      // Hasta dónde llega el texto de una hoja que iría de inicio a lleno: cada nota lo sube, y una llamada que no entra con su
      // nota pasa a la hoja siguiente con su renglón.
      limite(inicio, lleno) {
        avanzar(inicio);
        let limite = lleno;
        for (let i = k; i < llamadas.length && llamadas[i].y < limite; i++) {
          const conNota = lleno - separador - (suma[i + 1] - suma[k]);
          if (llamadas[i].y + llamadas[i].alto > conNota) return Math.min(limite, llamadas[i].y);
          limite = conNota;
        }
        return limite;
      },
    };
  }

  // Cortes de página en el eje vertical: cada corte cae donde ninguna pieza
  // queda partida (si una pieza es más alta que la página, se la corta igual),
  // o en un salto forzado. Las piezas van ordenadas por y: un libro tiene
  // cientos de miles de palabras y recorrerlas todas por cada corte no termina.
  // `notas` (repartoDeNotas): lo que ocupan al pie las notas citadas en cada hoja.
  function calcularCortes(ordenadas, altoContenido, altoTotal, saltos, notas = null) {
    // Márgenes más altos que la hoja (un archivo armado a propósito) dejaban el alto en 0 o negativo y el
    // bucle de abajo no avanzaba nunca: cada hoja tiene al menos 1 px de contenido.
    if (!(altoContenido >= 1)) altoContenido = Math.max(altoTotal, 1);
    const altoMaximo = ordenadas.reduce((m, p) => Math.max(m, p.alto), 0);
    const forzados = [...new Set(saltos)].sort((a, b) => a - b);
    const cortes = [0];
    let inicio = 0;
    // 1 px de tolerancia: el alto calculado de una hoja A4 (1122,53) y el medido
    // (1122,53125) difieren en milésimas y agregaban una hoja en blanco.
    while (inicio + altoContenido - (notas ? notas.desde(inicio) : 0) < altoTotal - 1 || forzados.some((f) => f > inicio + 1)) {
      // Las notas de la hoja le quitan alto: el texto llega hasta donde entra junto con sus notas.
      let limite = notas ? notas.limite(inicio, inicio + altoContenido) : inicio + altoContenido;
      if (limite < inicio + 8) limite = inicio + altoContenido * 0.2; // siempre se avanza
      const forzado = forzados.find((f) => f > inicio + 1 && f <= limite);
      let corte = forzado ?? limite;
      if (forzado === undefined) {
        for (let vuelta = 0; vuelta < 50; vuelta++) {
          // Piezas que empiezan antes del corte y terminan después: se busca la de más arriba.
          let partida = null;
          for (let k = indiceAntesDe(ordenadas, corte); k >= 0 && ordenadas[k].y > corte - altoMaximo; k--) {
            const p = ordenadas[k];
            if (p.y > inicio && p.y + p.alto > corte && (!partida || p.y < partida.y)) partida = p;
          }
          if (!partida) break;
          corte = partida.y;
        }
        // Si respetar la pieza deja la hoja casi vacía (una imagen casi tan alta
        // como la hoja), se corta en el lugar normal.
        if (corte - inicio < Math.min(altoContenido * 0.15, (limite - inicio) / 2)) corte = limite;
      }
      if (corte >= altoTotal - 1 && forzado === undefined) break;
      // Un salto forzado sobre una hoja que todavía no tiene nada (un capítulo
      // vacío seguido de otro) no deja una hoja en blanco: la hoja empieza ahí.
      const ultima = indiceAntesDe(ordenadas, corte);
      const hayContenido = ultima >= 0 && ordenadas[ultima].y >= inicio;
      if (forzado !== undefined && !hayContenido && cortes.length > 1) cortes[cortes.length - 1] = corte;
      else cortes.push(corte);
      inicio = corte;
    }
    return cortes;
  }

  // Último índice con y < valor (búsqueda binaria; -1 si no hay).
  function indiceAntesDe(ordenadas, valor) {
    let bajo = 0;
    let alto = ordenadas.length;
    while (bajo < alto) {
      const medio = (bajo + alto) >> 1;
      if (ordenadas[medio].y < valor) bajo = medio + 1; else alto = medio;
    }
    return bajo - 1;
  }

  async function bytesDeImagen(img) {
    const src = img.currentSrc || img.src;
    if (/^data:image\//i.test(src)) {
      // El tipo se mira en los bytes, no en el data: (un .docx puede declarar
      // PNG para una foto JPEG: la librería docx guarda todo como .png).
      const bytes = await (await fetch(src)).arrayBuffer();
      const b = new Uint8Array(bytes, 0, 4);
      if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return { bytes, png: true };
      if (b[0] === 0xff && b[1] === 0xd8) return { bytes, png: false };
    }
    // GIF, WebP, SVG...: se pasan a PNG con un canvas.
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    canvas.getContext('2d').drawImage(img, 0, 0);
    const blob = await new Promise((r) => canvas.toBlob(r, 'image/png'));
    return { bytes: await blob.arrayBuffer(), png: true };
  }

  async function convertir(paginas, opciones = {}) {
    const pdf = await PDFLib.PDFDocument.create();
    if (opciones.titulo) pdf.setTitle(opciones.titulo);

    const fuentes = new Map();
    async function fuenteEstandar(familia, negrita, cursiva) {
      const S = PDFLib.StandardFonts;
      const nombre = {
        Helvetica: [S.Helvetica, S.HelveticaBold, S.HelveticaOblique, S.HelveticaBoldOblique],
        Times: [S.TimesRoman, S.TimesRomanBold, S.TimesRomanItalic, S.TimesRomanBoldItalic],
        Courier: [S.Courier, S.CourierBold, S.CourierOblique, S.CourierBoldOblique],
      }[familia][(negrita ? 1 : 0) + (cursiva ? 2 : 0)];
      if (!fuentes.has(nombre)) fuentes.set(nombre, await pdf.embedFont(nombre));
      return fuentes.get(nombre);
    }
    let noto = null;
    async function fuenteNoto() {
      if (!noto) {
        const bytes = await cargarNoto();
        pdf.registerFontkit(window.fontkit);
        noto = await pdf.embedFont(bytes, { subset: false });
      }
      return noto;
    }

    const cjk = new Map(); // 'SC-Regular' → fuente incrustada
    async function fuenteCjk(region, negrita) {
      const clave = `${region}-${negrita ? 'Bold' : 'Regular'}`;
      if (!cjk.has(clave)) {
        const bytes = await cargarCjk(region, negrita ? 'Bold' : 'Regular');
        pdf.registerFontkit(window.fontkit);
        cjk.set(clave, await pdf.embedFont(bytes, { subset: true }));
      }
      return cjk.get(clave);
    }
    // Idioma de los caracteres Han: el que muestre el resto del documento (se decide en la pasada 1).
    let hanPorDefecto = 'SC';
    const cubre = (f, texto) => [...texto].every((c) => f.embedder.font.hasGlyphForCodePoint(c.codePointAt(0)));
    const regionDe = (texto) => (KANA.test(texto) ? 'JP' : HANGUL.test(texto) ? 'KR' : hanPorDefecto);
    // La fuente de su idioma; si le faltan caracteres (un texto chino dentro de un documento japonés: la japonesa no
    // trae los simplificados), la primera de las otras que los tenga todos.
    async function fuenteCjkQueCubra(texto, negrita) {
      const primera = regionDe(texto);
      let elegida = null;
      for (const region of [primera, ...['SC', 'JP', 'KR'].filter((r) => r !== primera)]) {
        const f = await fuenteCjk(region, negrita);
        elegida ||= f;
        if (cubre(f, texto)) return f;
      }
      return elegida;
    }

    const imagenesIncrustadas = new Map();

    // Dibuja una lista de piezas en una hoja. aX/aY pasan de px a pt de la hoja; `recorte` (solo para el
    // contenido) limita los fondos que ocupan varias hojas a la que se está dibujando.
    async function pintar(hoja, lista, aX, aY, recorte) {
      for (const p of lista) {
        if (p.tipo === 'fondo') {
          // Un fondo puede ocupar varias hojas: se recorta a esta. El relleno
          // de la propia hoja (margen) no se recorta: es el papel.
          let arriba = p.y, abajo = p.y + p.alto;
          if (recorte) { arriba = Math.max(p.y, recorte.primera ? -recorte.margenArriba : recorte.desde); abajo = Math.min(p.y + p.alto, recorte.hasta); }
          if (abajo <= arriba) continue;
          hoja.drawRectangle({ x: aX(p.x), y: aY(abajo), width: p.ancho * PX_A_PT, height: (abajo - arriba) * PX_A_PT, color: p.color });
          continue;
        }
        if (p.tipo === 'imagen') {
          let incrustada = imagenesIncrustadas.get(p.img);
          if (!incrustada) {
            const datos = await bytesDeImagen(p.img);
            incrustada = datos.png ? await pdf.embedPng(datos.bytes) : await pdf.embedJpg(datos.bytes);
            imagenesIncrustadas.set(p.img, incrustada);
          }
          hoja.drawImage(incrustada, { x: aX(p.x), y: aY(p.y + p.alto), width: p.ancho * PX_A_PT, height: p.alto * PX_A_PT });
          continue;
        }
        const e = p.e;
        const tamano = e.tamano * PX_A_PT;
        const base = aY(p.y + e.ascenso * p.alto);
        let fuente = await fuenteEstandar(e.familia, e.negrita, e.cursiva);
        let anchoNatural;
        try {
          anchoNatural = fuente.widthOfTextAtSize(p.texto, tamano);
        } catch {
          // Un carácter fuera de WinAnsi: la fuente estándar no lo puede escribir.
          fuente = await fuenteNoto();
          // Ni Noto Sans lo tiene: chino, japonés o coreano.
          if ((HAN.test(p.texto) || KANA.test(p.texto) || HANGUL.test(p.texto) || SIMBOLOS.test(p.texto)) && !cubre(fuente, p.texto)) fuente = await fuenteCjkQueCubra(p.texto, e.negrita);
          anchoNatural = fuente.widthOfTextAtSize(p.texto, tamano);
        }
        // Tz: la palabra ocupa en el PDF el mismo ancho que en pantalla.
        const estiramiento = !p.campo && anchoNatural > 0 ? Math.min(200, Math.max(50, (100 * p.ancho * PX_A_PT) / anchoNatural)) : 100;
        hoja.pushOperators(PDFLib.setCharacterSqueeze(estiramiento));
        hoja.drawText(p.texto, { x: aX(p.x), y: base, size: tamano, font: fuente, color: e.color });
        hoja.pushOperators(PDFLib.setCharacterSqueeze(100));
        if (e.subrayado) {
          hoja.drawLine({ start: { x: aX(p.x), y: base - tamano * 0.12 }, end: { x: aX(p.x + p.ancho), y: base - tamano * 0.12 }, thickness: Math.max(0.5, tamano * 0.06), color: e.color });
        }
      }
    }

    // Un número de página se midió como «1»: con más cifras, lo que lo sigue en su renglón (hasta el primer hueco grande) se corre
    // lo que haga falta; a la derecha o centrado, se corre el renglón para el otro lado.
    async function acomodarRenglon(lista, campo) {
      const e = campo.e;
      const mas = (await fuenteEstandar(e.familia, e.negrita, e.cursiva)).widthOfTextAtSize(campo.texto, e.tamano * PX_A_PT) / PX_A_PT - campo.ancho;
      if (mas < 0.5) return;
      const renglon = lista.filter((p) => p.tipo === 'texto' && Math.abs(p.y + p.alto / 2 - campo.y - campo.alto / 2) < campo.alto / 2).sort((a, b) => a.x - b.x);
      const k = renglon.indexOf(campo), seguido = (a, b) => b.x - (a.x + a.ancho) < e.tamano;
      let ini = k, fin = k;
      while (ini > 0 && seguido(renglon[ini - 1], renglon[ini])) ini--;
      while (fin + 1 < renglon.length && seguido(renglon[fin], renglon[fin + 1])) fin++;
      const atras = /right|end/.test(campo.alinea) ? mas : campo.alinea === 'center' ? mas / 2 : 0;
      for (let i = ini; i <= fin; i++) renglon[i].x += (i > k ? mas : 0) - atras;
      campo.ancho += mas;
    }

    // Pasada 1: cortes de cada grupo (el total de hojas hace falta para NUMPAGES).
    const grupos = [];
    for (const pagina of paginas) {
      const { elemento, anchoPx, altoPx } = pagina;
      const margenArriba = pagina.margenArribaPx || 0;
      const margenAbajo = pagina.margenAbajoPx || 0;
      const r = elemento.getBoundingClientRect();
      // Encabezados y pies (data-repetido): se miden ahora y se esconden mientras se recoge el contenido.
      const repetidos = pagina.repetidos ? [...elemento.querySelectorAll('[data-repetido]')].map((el) => {
        const e = el.getBoundingClientRect();
        return { el, tipo: el.dataset.repetido, cual: el.dataset.cual, dist: parseFloat(el.dataset.dist || '0') / PX_A_PT, x: e.left - r.left, ancho: e.width, alto: e.height };
      }) : [];
      for (const rep of repetidos) rep.el.style.display = 'none';
      // Un encabezado o pie más alto que su margen empuja el texto (como en Word): el contenido de cada hoja empieza
      // después del encabezado y termina antes del pie.
      const margenSuperior = Math.max(margenArriba, ...repetidos.filter((x) => x.tipo === 'encabezado').map((x) => x.dist + x.alto));
      const margenInferior = Math.max(margenAbajo, ...repetidos.filter((x) => x.tipo === 'pie').map((x) => x.dist + x.alto));
      const altoContenido = Math.max(altoPx - margenSuperior - margenInferior, altoPx * 0.25);
      // Notas al pie (data-notas): se miden, se esconden del texto y se dibujan al pie de la hoja que las cita.
      const bloqueNotas = elemento.querySelector(':scope > [data-notas]');
      const notas = new Map();
      let altoSeparador = 0;
      if (bloqueNotas) {
        const textos = [...bloqueNotas.querySelectorAll(':scope > [data-nota-texto]')];
        const separador = bloqueNotas.firstElementChild;
        altoSeparador = separador && !separador.dataset.notaTexto ? 33 : 0; // como la línea de la raya en Word: un renglón con su espacio (25 pt)
        const ancho = bloqueNotas.getBoundingClientRect().width, x = bloqueNotas.getBoundingClientRect().left - r.left;
        // Las notas de un mismo renglón que no dejan lugar al texto (Word las sigue en la hoja siguiente) quedan al final de la sección.
        const porRenglon = new Map();
        for (const el of elemento.querySelectorAll('[data-nota]')) {
          const y = Math.round(el.getBoundingClientRect().top / 4);
          porRenglon.set(el.dataset.nota, y);
        }
        const usado = new Map();
        for (const el of textos) {
          const alto = el.getBoundingClientRect().height, y = porRenglon.get(el.dataset.notaTexto);
          const total = (usado.get(y) || 0) + alto;
          if (total > altoContenido * 0.6) continue;
          usado.set(y, total);
          notas.set(el.dataset.notaTexto, { el, alto, x, ancho });
        }
        if (notas.size === textos.length) bloqueNotas.style.display = 'none';
        else for (const n of notas.values()) n.el.style.display = 'none';
      }
      const origen = { x: r.left, y: r.top + margenArriba };
      const { piezas, saltos } = recogerPiezas(elemento, origen);
      const fondos = piezas.filter((p) => p.tipo === 'fondo');
      for (const p of piezas) {
        if (p.tipo === 'fondo' || p.tipo === 'imagen' || !p.texto) continue;
        if (KANA.test(p.texto)) hanPorDefecto = 'JP';
        else if (HANGUL.test(p.texto) && hanPorDefecto === 'SC') hanPorDefecto = 'KR';
      }
      const ordenadas = piezas.filter((p) => p.tipo !== 'fondo').sort((a, b) => a.y - b.y);
      // Hoja con contenido más corto que ella: lo que sobra es el relleno mínimo, no contenido.
      let altoTotal = r.height > altoPx + 1 ? Math.max(r.height - margenArriba - margenAbajo, 1) : altoContenido;
      if (pagina.medirContenido) {
        // Word: hasta dónde llega de verdad el contenido (un párrafo vacío al final también cuenta y puede llevar a una hoja más).
        let fondo = 0;
        for (const hijo of elemento.children) {
          if (hijo.dataset.repetido || getComputedStyle(hijo).position === 'absolute') continue;
          fondo = Math.max(fondo, hijo.getBoundingClientRect().bottom - (r.top + margenArriba));
        }
        altoTotal = Math.max(fondo, 1);
      }
      const llamadas = ordenadas.filter((p) => p.nota && notas.has(p.nota)).map((p) => ({ y: p.y, alto: p.alto, nota: notas.get(p.nota).alto }));
      const cortes = calcularCortes(ordenadas, altoContenido, altoTotal, saltos.filter((y) => y > 0), llamadas.length ? repartoDeNotas(llamadas, altoSeparador) : null);
      // Cada pieza a su hoja una sola vez (lo de antes del primer corte, como un
      // encabezado, va a la primera).
      const porHoja = cortes.map(() => []);
      let hojaActual = 0;
      for (const p of ordenadas) {
        while (hojaActual + 1 < cortes.length && p.y >= cortes[hojaActual + 1]) hojaActual++;
        porHoja[hojaActual].push(p);
      }
      grupos.push({ pagina, margenArriba: margenSuperior, margenInferior, margenOriginal: margenArriba, fondos, cortes, porHoja, repetidos, r, bloqueNotas, notas, altoSeparador });
    }
    const totalHojas = grupos.reduce((a, g) => a + g.cortes.length, 0);

    // Pasada 2: se dibuja.
    let numeroHoja = 0;
    for (const g of grupos) {
      const { pagina, margenArriba, margenOriginal, fondos, cortes, porHoja, repetidos } = g;
      const { anchoPx, altoPx } = pagina;
      if (pagina.numeroInicial !== undefined) numeroHoja = pagina.numeroInicial - 1;
      for (let i = 0; i < cortes.length; i++) {
        numeroHoja++;
        if (opciones.alAvanzar) opciones.alAvanzar(i, cortes.length);
        // Respiro para la página cada tanto: un libro son cientos de hojas.
        if (i % 20 === 19) await new Promise((r) => setTimeout(r, 0));
        const desde = cortes[i];
        const hasta = i + 1 < cortes.length ? cortes[i + 1] : Infinity;
        const hoja = pdf.addPage([anchoPx * PX_A_PT, altoPx * PX_A_PT]);
        const altoHoja = altoPx * PX_A_PT;
        // px de contenido → pt de la hoja (pdf-lib mide desde abajo).
        const aX = (x) => x * PX_A_PT;
        const aY = (y) => altoHoja - (y - desde + margenArriba) * PX_A_PT;
        for (const p of porHoja[i].filter((x) => x.campo)) {
          p.texto = p.campo === 'NUMPAGES' ? String(totalHojas) : String(numeroHoja);
          await acomodarRenglon(porHoja[i], p);
        }
        await pintar(hoja, [...fondos, ...porHoja[i]], aX, aY, { desde, hasta, primera: i === 0, margenArriba: margenOriginal });

        // Notas al pie de esta hoja: la raya y los textos, pegados al margen de abajo.
        const citadas = [...new Set(porHoja[i].map((p) => p.nota).filter((n) => n && g.notas.has(n)))];
        if (citadas.length) {
          g.bloqueNotas.style.display = '';
          const altoNotas = citadas.reduce((a, n) => a + g.notas.get(n).alto, 0) + g.altoSeparador;
          let arriba = altoPx - g.margenInferior - altoNotas + g.altoSeparador;
          const primera = g.notas.get(citadas[0]);
          hoja.drawLine({ start: { x: primera.x * PX_A_PT, y: altoHoja - (arriba - 8) * PX_A_PT }, end: { x: (primera.x + 192) * PX_A_PT, y: altoHoja - (arriba - 8) * PX_A_PT }, thickness: 0.5 });
          for (const n of citadas) {
            const nota = g.notas.get(n);
            nota.el.style.display = '';
            const e = nota.el.getBoundingClientRect();
            const { piezas: pn } = recogerPiezas(nota.el, { x: e.left, y: e.top });
            const y0 = arriba;
            await pintar(hoja, pn.sort((a, b) => (a.tipo === 'fondo' ? 0 : 1) - (b.tipo === 'fondo' ? 0 : 1)), (x) => (nota.x + x) * PX_A_PT, (y) => altoHoja - (y0 + y) * PX_A_PT, null);
            arriba += nota.alto;
          }
          g.bloqueNotas.style.display = 'none';
        }
        // Encabezado y pie de esta hoja: el de la primera página, el de las pares o el normal.
        for (const tipo of ['encabezado', 'pie']) {
          const candidatos = repetidos.filter((x) => x.tipo === tipo);
          const par = numeroHoja % 2 === 0;
          // Con página de portada, la primera hoja usa su propio encabezado o ninguno (no cae en el normal).
          const rep = i === 0 && pagina.paginaPortada ? candidatos.find((x) => x.cual === 'first')
            : (pagina.parImpar && par && candidatos.find((x) => x.cual === 'even')) || candidatos.find((x) => x.cual === 'default');
          if (!rep) continue;
          for (const c of rep.el.querySelectorAll('[data-campo]')) c.textContent = c.dataset.campo === 'NUMPAGES' ? String(totalHojas) : String(numeroHoja);
          rep.el.style.display = '';
          const e = rep.el.getBoundingClientRect();
          const { piezas: pr } = recogerPiezas(rep.el, { x: e.left, y: e.top });
          rep.el.style.display = 'none';
          const arriba = tipo === 'encabezado' ? rep.dist : altoPx - rep.dist - e.height;
          await pintar(hoja, pr.sort((a, b) => (a.tipo === 'fondo' ? 0 : 1) - (b.tipo === 'fondo' ? 0 : 1)), (x) => (rep.x + x) * PX_A_PT, (y) => altoHoja - (arriba + y) * PX_A_PT, null);
        }
      }
    }
    return pdf.save();
  }

  // La hoja fuera de pantalla donde se arma el documento para medirlo
  // (.lienzo-pdf en estilos.css; con clase 'libro', una hoja A4 con letra de
  // libro). Quien la pide la saca con remove() al terminar. Antes cada página
  // tenía su propio <div id="lienzoPdf"> con sus estilos.
  function crearLienzo(clase) {
    const lienzo = document.createElement('div');
    lienzo.className = 'lienzo-pdf' + (clase ? ' ' + clase : '');
    lienzo.setAttribute('aria-hidden', 'true');
    document.body.appendChild(lienzo);
    return lienzo;
  }

  window.HtmlAPdf = { convertir, crearLienzo };
})();
