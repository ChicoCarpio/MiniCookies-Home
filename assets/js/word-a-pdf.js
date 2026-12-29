/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Word (.docx) → PDF, compartido por "Word ↔ PDF" y "Unir PDF".
//
// Dos pasos, porque Word → PDF muestra el documento antes de descargarlo:
//  - aHtml(archivo): el maquetador propio (docx-maquetador.js) arma el documento con
//    su diseño (hojas, márgenes, encabezados, tablas, dibujos). El contenido pasa
//    por el mismo sanitizador que el resto del sitio.
//  - aPdf(documento): se vuelve a dibujar fuera de pantalla y html-a-pdf.js
//    escribe el PDF, sin imprimir.
//
// Requiere: ZipPropio, XmlLigero, DocxBase, DocxEstilos, PptxTexto (las fuentes con
// los anchos de Office), DocxMaquetador, emf.js + imagenes-office.js,
// seguridad-html.js, pdf-lib y html-a-pdf.js.
// Uso: const bytes = await WordAPdf.aPdf(await WordAPdf.aHtml(archivo));

(function () {
  async function aHtml(archivo) {
    // Las tablas pegadas de Excel (EMF) pasan antes a PNG: el navegador no las dibuja.
    // Un .doc o un .odt (con formatos-word.js en la página) se pasa a .docx primero
    const datos = typeof FormatosWord !== 'undefined' ? await FormatosWord.comoDocx(await archivo.arrayBuffer()) : await archivo.arrayBuffer();
    const docx = await ImagenesOffice.docxConImagenesComunes(datos);
    const { html } = await DocxMaquetador.aHtml(docx);
    return { nombre: archivo.name.replace(/\.(docx|doc|odt)$/i, ''), html: sanitizarHtml(html) };
  }

  // Columnas al final de una sección: Word llena una hasta abajo antes de pasar a la otra (no las empareja), y lo que no cabe sigue
  // en la hoja siguiente. El navegador pone las columnas que sobran a la derecha: el bloque se parte donde empieza la primera de
  // ellas (un Range parte los párrafos como hace falta) y lo que sigue va a un bloque nuevo en otra hoja.
  function llenarColumnas(caja) {
    const seccion = caja.closest('section.docx');
    const e = getComputedStyle(seccion);
    const altoHoja = (parseFloat(e.minHeight) || 0) - parseFloat(e.paddingTop) - parseFloat(e.paddingBottom);
    let libre = (parseFloat(e.minHeight) || 0) - parseFloat(e.paddingBottom) - (caja.getBoundingClientRect().top - seccion.getBoundingClientRect().top);
    if (!(libre > 40) || !(altoHoja > 40) || !(parseInt(caja.dataset.llenar, 10) > 1)) return;
    // Las notas al pie citadas en lo que se ve de la caja (y antes de ella, en la primera hoja) le quitan alto: van debajo de las columnas.
    const altoNotas = new Map([...seccion.querySelectorAll('[data-nota-texto]')].map((n) => [n.dataset.notaTexto, n.getBoundingClientRect().height]));
    const llamadas = altoNotas.size ? [...seccion.querySelectorAll('[data-nota]')] : [];
    const notasDe = (actual, primera) => {
      const limite = actual.getBoundingClientRect().right - 1;
      let suma = 0;
      for (const l of llamadas) {
        const aqui = actual.contains(l) ? l.getBoundingClientRect().left < limite : primera && !!(l.compareDocumentPosition(actual) & Node.DOCUMENT_POSITION_FOLLOWING);
        const alto = aqui ? altoNotas.get(l.dataset.nota) || 0 : 0;
        if (alto <= altoHoja * 0.6) suma += alto; // las más largas quedan al final (html-a-pdf.js)
      }
      return suma ? suma + 33 : 0; // 33: la raya
    };
    // Un tope de hojas por si algo más alto que la hoja no deja avanzar.
    for (let hoja = 0; hoja < 200 && caja; hoja++) {
      caja.style.height = `${libre}px`;
      caja.style.columnFill = 'auto';
      caja.style.orphans = caja.style.widows = '1';
      if (llamadas.length) {
        let alto = libre;
        for (let vuelta = 0; vuelta < 10; vuelta++) {
          const nuevo = Math.max(libre - notasDe(caja, hoja === 0), 40);
          if (nuevo >= alto - 1) break;
          alto = nuevo;
          caja.style.height = `${alto}px`;
        }
      }
      if (caja.scrollWidth <= caja.clientWidth + 1) return;
      const corte = primerPuntoAfuera(caja);
      if (!corte) { caja.style.height = ''; caja.style.columnFill = ''; return; }
      const rango = document.createRange();
      rango.setStart(corte.nodo, corte.indice);
      rango.setEnd(caja, caja.childNodes.length);
      const resto = caja.cloneNode(false);
      resto.appendChild(rango.extractContents());
      resto.style.breakBefore = 'page';
      resto.style.paddingTop = '3px'; // el texto sube apenas sobre su caja: sin esto, su primer renglón quedaría en la hoja anterior
      // Un párrafo partido por la mitad no vuelve a llevar su sangría de primera línea ni su espacio de antes.
      const primero = resto.firstElementChild, ultimo = caja.lastElementChild;
      if (primero && ultimo && (ultimo.textContent.trim() || ultimo.querySelector('img'))) { primero.style.textIndent = '0'; primero.style.marginTop = '0'; }
      caja.after(resto);
      caja = resto;
      libre = altoHoja - 4;
    }
  }

  // El primer carácter (o imagen) que quedó a la derecha de la caja: ahí empieza la primera columna que ya no es de esta hoja.
  function primerPuntoAfuera(caja) {
    const limite = caja.getBoundingClientRect().right - 1;
    const rango = document.createRange();
    const recorrido = document.createTreeWalker(caja, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    for (let nodo = recorrido.nextNode(); nodo; nodo = recorrido.nextNode()) {
      if (nodo.nodeType === 1) {
        if (nodo.tagName === 'IMG' && nodo.getBoundingClientRect().left >= limite) return { nodo: nodo.parentNode, indice: [...nodo.parentNode.childNodes].indexOf(nodo) };
        continue;
      }
      if (!nodo.data.trim()) continue;
      rango.selectNodeContents(nodo);
      if (![...rango.getClientRects()].some((r) => r.left >= limite)) continue;
      // Búsqueda binaria del primer carácter que cae afuera.
      let a = 0, b = nodo.data.length - 1;
      while (a < b) {
        const m = (a + b) >> 1;
        rango.setStart(nodo, 0);
        rango.setEnd(nodo, m + 1);
        if ([...rango.getClientRects()].some((r) => r.width > 0 && r.left >= limite)) b = m; else a = m + 1;
      }
      return { nodo, indice: a };
    }
    return null;
  }

  // alAvanzar(hoja, total), como en HtmlAPdf.convertir.
  async function aPdf(documento, alAvanzar) {
    const lienzo = HtmlAPdf.crearLienzo();
    try {
      lienzo.innerHTML = documento.html;
      await Promise.all([...lienzo.querySelectorAll('img')].map((img) => img.decode().catch(() => {})));
      await document.fonts.ready;
      for (const caja of lienzo.querySelectorAll('[data-llenar]')) llenarColumnas(caja);
      // El maquetador arma un <section class="docx"> por hoja de Word, con el
      // tamaño de hoja como ancho/alto mínimo y los márgenes como relleno.
      const paginas = [...lienzo.querySelectorAll('section.docx')].map((seccion) => {
        const e = getComputedStyle(seccion);
        return {
          elemento: seccion,
          anchoPx: parseFloat(e.width),
          altoPx: parseFloat(e.minHeight) || seccion.getBoundingClientRect().height,
          margenArribaPx: parseFloat(e.paddingTop),
          margenAbajoPx: parseFloat(e.paddingBottom),
          // Encabezados y pies repetidos en cada hoja, y numeración de páginas.
          medirContenido: true,
          repetidos: !!seccion.querySelector('[data-repetido]'),
          paginaPortada: seccion.dataset.titulopg === '1',
          parImpar: seccion.dataset.parimpar === '1',
          numeroInicial: seccion.dataset.pginicio !== undefined ? parseInt(seccion.dataset.pginicio, 10) : undefined,
        };
      });
      return await HtmlAPdf.convertir(paginas, { titulo: documento.nombre, alAvanzar });
    } finally {
      lienzo.remove();
    }
  }

  window.WordAPdf = { aHtml, aPdf };
})();
