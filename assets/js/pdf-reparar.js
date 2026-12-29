/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Reparar un PDF dañado: la lógica de «Reparar PDF» (reparar-pdf.html), para que la página y su módulo de Flujos
// (flujos-modulos.js) hagan lo mismo. Solo usa lienzos: también corre en los hilos de trabajo de Flujos.
// Necesita pdf-lib (PDFLib) y assets/js/pdfjs.js (abrirPdf).
//
//   const r = await PdfReparar.reparar(buffer, { alAvanzar })
//        buffer: ArrayBuffer del archivo. alAvanzar({ nivel, pagina, total }): nivel 1 al empezar; nivel 2 (sin página)
//        cuando el 1 no alcanzó, y después una vez por página.
//        -> { bytes, nivel, recuperadas, posibles, sinLetra?, sinTexto? }   (páginas reconstruidas a las que se les perdió una fuente: sinLetra, con otra
//           en su lugar; sinTexto, sin poder mostrar su texto: se conservan dibujos e imágenes)
//           nivel 1: se volvió a escribir la estructura (el texto sigue siendo texto);
//           nivel 2: cada página quedó como imagen. recuperadas de posibles: páginas que salieron de las que tenía.
//        Lanza un Error con `codigo`: 'sin-paginas' (nivel 1) o 'sin-nada' (no se pudo rescatar ninguna página). Un PDF
//        protegido lanza el error de pdf-lib («…is encrypted…»): no está dañado, hay que desbloquearlo primero.
(function () {
  const OPCIONES_TOLERANTES = { ignoreEncryption: true, throwOnInvalidObject: false, updateMetadata: false };

  // Un PDF cortado (descarga o copia interrumpida) pierde el final: la tabla
  // xref y el "trailer", que es lo que indica dónde empieza el documento. Sin
  // eso ni pdf-lib ni PDF.js lo abren, aunque las páginas sigan todas ahí. Si
  // falta, se descarta el último objeto incompleto y se agrega un trailer que
  // apunta al catálogo (/Type /Catalog); después los dos niveles trabajan sobre
  // eso. Devuelve null si el archivo no parece cortado o no tiene catálogo.
  function completarFinalFaltante(buffer) {
    const bytes = new Uint8Array(buffer);
    // Texto byte a byte (sin decodificar), para buscar marcadores y cortar en
    // la misma posición de los bytes originales.
    let texto = '';
    for (let i = 0; i < bytes.length; i += 0x8000) texto += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    if (/startxref\s+\d+\s*%%EOF\s*$/.test(texto.slice(-2048))) return null;

    let catalogo = null, mayorNumero = 0;
    for (const m of texto.matchAll(/(\d+)\s+(\d+)\s+obj\b([\s\S]*?)endobj/g)) {
      mayorNumero = Math.max(mayorNumero, parseInt(m[1], 10));
      if (/\/Type\s*\/Catalog\b/.test(m[3])) catalogo = `${m[1]} ${m[2]} R`;
    }
    const finUltimoObjeto = texto.lastIndexOf('endobj');
    if (!catalogo || finUltimoObjeto < 0) return null;

    const cola = `\ntrailer\n<< /Size ${mayorNumero + 1} /Root ${catalogo} >>\nstartxref\n0\n%%EOF\n`;
    const resultado = new Uint8Array(finUltimoObjeto + 6 + cola.length);
    resultado.set(bytes.subarray(0, finUltimoObjeto + 6));
    for (let i = 0; i < cola.length; i++) resultado[finUltimoObjeto + 6 + i] = cola.charCodeAt(i);
    return resultado.buffer;
  }

  // ───────── Reconstrucción ─────────
  // Lo que más se pierde en un archivo cortado es el índice: el catálogo y el árbol de páginas suelen ir al final. Las páginas y lo que dibujan siguen ahí.
  // Se leen todos los objetos que quedaron, se juntan las páginas (en el orden del árbol que haya y, las sueltas, en el orden del archivo) y se arma un
  // árbol nuevo. El texto sigue siendo texto.
  const MAX_PAGINAS = 20000;

  async function reconstruir(original) {
    const { PDFDocument, PDFName, PDFDict, PDFArray, PDFRef, PDFStream, PDFRawStream } = PDFLib;
    const bytes = new Uint8Array(original);
    let texto = '';
    for (let i = 0; i < bytes.length; i += 0x8000) texto += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    if (/\/Filter\s*\/Standard\b/.test(texto)) return null;          // cifrado: sin la clave no hay nada que rearmar
    const fin = texto.lastIndexOf('endobj');
    if (fin < 0) return null;
    let mayor = 0;
    for (const m of texto.matchAll(/(\d{1,9})\s+\d{1,5}\s+obj\b/g)) mayor = Math.max(mayor, +m[1]);
    const n = mayor + 1;
    const cola = '\n' + n + ' 0 obj\n<< /Type /Catalog >>\nendobj\ntrailer\n<< /Size ' + (n + 1) + ' /Root ' + n + ' 0 R >>\nstartxref\n0\n%%EOF\n';
    const armado = new Uint8Array(fin + 6 + cola.length);
    armado.set(bytes.subarray(0, fin + 6));
    for (let i = 0; i < cola.length; i++) armado[fin + 6 + i] = cola.charCodeAt(i);
    const doc = await PDFDocument.load(armado, OPCIONES_TOLERANTES);
    const ctx = doc.context, N = (s) => PDFName.of(s);
    const ver = (x) => (x instanceof PDFRef ? ctx.lookup(x) : x);
    const dic = (x) => { const v = ver(x); return v instanceof PDFDict ? v : v instanceof PDFStream ? v.dict : null; };
    const tipo = (d) => { const t = ver(d.get(N('Type'))); return t ? String(t) : ''; };

    const sueltas = [], arboles = [];
    for (const [ref, obj] of ctx.enumerateIndirectObjects()) {
      if (!(obj instanceof PDFDict)) continue;
      if (tipo(obj) === '/Page') sueltas.push([ref, obj]); else if (tipo(obj) === '/Pages') arboles.push([ref, obj]);
    }
    let declaradas = 0;
    for (const [, a] of arboles) { const c = ver(a.get(N('Count'))); if (c && c.asNumber) declaradas = Math.max(declaradas, c.asNumber()); }
    // el orden: el de los árboles que quedaron (desde los que no cuelgan de otro), y lo demás por número de objeto
    const paginas = [], vistos = new Set();
    const bajar = (ref, nivel) => {
      const d = dic(ref);
      if (!d || vistos.has(d) || nivel > 64 || paginas.length >= MAX_PAGINAS) return;
      vistos.add(d);
      if (tipo(d) === '/Page') { if (ref instanceof PDFRef) paginas.push([ref, d]); return; }
      const hijos = ver(d.get(N('Kids')));
      if (hijos instanceof PDFArray) for (let i = 0; i < hijos.size(); i++) bajar(hijos.get(i), nivel + 1);
    };
    arboles.sort((a, b) => (dic(a[1].get(N('Parent'))) ? 1 : 0) - (dic(b[1].get(N('Parent'))) ? 1 : 0) || a[0].objectNumber - b[0].objectNumber);
    for (const [ref] of arboles) bajar(ref, 0);
    for (const [ref, d] of sueltas.sort((a, b) => a[0].objectNumber - b[0].objectNumber)) if (!vistos.has(d) && paginas.length < MAX_PAGINAS) { vistos.add(d); paginas.push([ref, d]); }

    const heredado = (d, clave) => {
      for (let p = d, k = 0; p && k < 64; p = dic(p.get(N('Parent'))), k++) { const v = p.get(N(clave)); if (v !== undefined && ver(v) !== undefined) return v; }
      return undefined;
    };
    // Sin su fuente, un texto en códigos de dos bytes saldría como letras sin sentido: se quitan sus bloques BT…ET y queda lo demás
    const quitarTexto = (d, trozos, nombres) => {
      let todo = '';
      for (const t of trozos) {
        const s = ver(t);
        if (!(s instanceof PDFRawStream)) return;
        try { const c = PDFLib.decodePDFRawStream(s).decode(); for (let i = 0; i < c.length; i += 0x8000) todo += String.fromCharCode.apply(null, c.subarray(i, i + 0x8000)); todo += '\n'; } catch (e) { return; }
      }
      const limpio = todo.replace(/(^|\s)BT\s[\s\S]*?\sET(?=\s|$)/g, (bloque, antes) => {
        const usadas = [...bloque.matchAll(/\/([^\s/<>[\]()]+)\s+[\d.]+\s+Tf/g)].map((m) => m[1]);
        return nombres.has('*') || usadas.some((u) => nombres.has(u)) ? antes : bloque;
      });
      const salida = new Uint8Array(limpio.length);
      for (let i = 0; i < limpio.length; i++) salida[i] = limpio.charCodeAt(i);
      d.set(N('Contents'), ctx.register(ctx.flateStream(salida)));
      return /(^|\s)(Do|BT|BI)(\s|$)/.test(limpio);          // ¿queda texto, una imagen o un formulario?
    };
    const cajaPorDefecto = paginas.map(([, d]) => heredado(d, 'MediaBox')).find(Boolean) || ctx.obj([0, 0, 612, 792]);
    let helvetica = null, vacio = null, sinLetra = 0, sinTexto = 0, perdidas = 0, conAlgo = 0;
    const lasQueVan = [];
    for (const [ref, d] of paginas) {
      // el contenido: sin ninguno de los trozos que decía tener, la página se perdió
      const cont = d.get(N('Contents'));
      let trozos = [];
      if (cont !== undefined) {
        const v = ver(cont);
        trozos = v instanceof PDFArray ? Array.from({ length: v.size() }, (_, i) => v.get(i)) : [cont];
        const quedan = trozos.filter((t) => ver(t) instanceof PDFStream);
        if (!quedan.length && trozos.length) { perdidas++; continue; }
        if (quedan.length < trozos.length) d.set(N('Contents'), ctx.obj(quedan));
        trozos = quedan;
      }
      for (const clave of ['Resources', 'MediaBox', 'CropBox', 'Rotate']) {
        const v = heredado(d, clave);
        if (v !== undefined) d.set(N(clave), v); else d.delete(N(clave));
      }
      if (!d.get(N('MediaBox'))) d.set(N('MediaBox'), cajaPorDefecto);
      let recursos = dic(d.get(N('Resources')));
      if (!recursos) { recursos = ctx.obj({}); d.set(N('Resources'), recursos); }
      // Letras que se perdieron: con texto de un byte sirve una fuente estándar; con códigos de dos bytes saldría cualquier cosa, así que se deja sin letra.
      let dosBytes = false;
      for (const t of trozos) {
        const s = ver(t);
        if (!(s instanceof PDFRawStream)) continue;
        try { const c = PDFLib.decodePDFRawStream(s).decode(); if (/<00[0-9A-Fa-f]{2}[0-9A-Fa-f]*>\s*(Tj|TJ|')|\[\s*<00[0-9A-Fa-f]{2}/.test(String.fromCharCode.apply(null, c.subarray(0, 60000)))) dosBytes = true; } catch (e) { /* trozo cortado */ }
      }
      let faltaLetra = false;
      const sinFuente = new Set();          // nombres cuyo texto no se puede mostrar
      const fuentes = dic(recursos.get(N('Font')));
      if (fuentes) for (const [nombre, v] of fuentes.entries()) {
        const f = dic(v);
        const desc = f && ver(f.get(N('DescendantFonts')));
        const rota = !f || (String(ver(f.get(N('Subtype')))) === '/Type0' && !(desc instanceof PDFArray && dic(desc.get(0))));
        if (!rota) continue;
        faltaLetra = true;
        if (!helvetica) helvetica = ctx.register(ctx.obj({ Type: 'Font', Subtype: 'Type1', BaseFont: 'Helvetica', Encoding: 'WinAnsiEncoding' }));
        if (!dosBytes) fuentes.set(nombre, helvetica); else { fuentes.delete(nombre); sinFuente.add(String(nombre).slice(1)); }
      } else if (recursos.get(N('Font')) !== undefined) { faltaLetra = true; recursos.delete(N('Font')); if (dosBytes) sinFuente.add('*'); }
      if (!sinFuente.size || quitarTexto(d, trozos, sinFuente) !== false) conAlgo++;
      if (faltaLetra) { if (dosBytes) sinTexto++; else sinLetra++; }
      // imágenes y formularios perdidos: uno vacío en su lugar, para que ningún lector se queje
      const objetos = dic(recursos.get(N('XObject')));
      if (objetos) for (const [nombre, v] of objetos.entries()) {
        if (ver(v) instanceof PDFStream) continue;
        if (!vacio) vacio = ctx.register(ctx.stream('', { Type: 'XObject', Subtype: 'Form', BBox: [0, 0, 0, 0] }));
        objetos.set(nombre, vacio);
      }
      for (const clave of ['ExtGState', 'ColorSpace', 'Pattern', 'Shading']) {
        const g = dic(recursos.get(N(clave)));
        if (g) for (const [nombre, v] of g.entries()) if (v instanceof PDFRef && ctx.lookup(v) === undefined) g.delete(nombre);
      }
      // Las anotaciones enteras se quedan (lo escrito en un formulario, resaltados, notas); las rotas y los enlaces internos se van
      const notas = ver(d.get(N('Annots')));
      const sanas = [];
      if (notas instanceof PDFArray) for (let i = 0; i < notas.size(); i++) {
        const a = dic(notas.get(i));
        if (!a || (String(ver(a.get(N('Subtype')))) === '/Link' && !(dic(a.get(N('A'))) && String(ver(dic(a.get(N('A'))).get(N('S')))) === '/URI'))) continue;
        a.delete(N('P')); a.delete(N('Parent')); a.delete(N('Popup'));
        sanas.push(notas.get(i));
      }
      if (sanas.length) d.set(N('Annots'), ctx.obj(sanas)); else d.delete(N('Annots'));
      lasQueVan.push([ref, d]);
    }
    if (!lasQueVan.length) return null;
    // (pdf-lib pide su propia clase de árbol: un diccionario cualquiera no lo sabe recorrer)
    const arbol = PDFLib.PDFPageTree.withContext(ctx);
    arbol.set(N('Kids'), ctx.obj(lasQueVan.map(([ref]) => ref)));
    arbol.set(N('Count'), ctx.obj(lasQueVan.length));
    const raizPaginas = ctx.register(arbol);
    for (const [, d] of lasQueVan) d.set(N('Parent'), raizPaginas);
    doc.catalog.set(N('Pages'), raizPaginas);
    // a un documento limpio: solo viaja lo que las páginas usan
    const limpio = await PDFDocument.create();
    const copiadas = await limpio.copyPages(await PDFDocument.load(await doc.save(), OPCIONES_TOLERANTES), lasQueVan.map((_, i) => i));
    for (const c of copiadas) limpio.addPage(c);
    return { bytes: await limpio.save(), paginas: lasQueVan.length, declaradas: Math.max(declaradas, paginas.length), sinLetra, sinTexto, perdidas, vacio: !conAlgo };
  }

  // Cuántas páginas tiene el original según lo que se puede ver: lo que encuentra
  // el visor y los objetos de página que hay en los bytes (el mayor de los dos).
  async function paginasDelOriginal(bytes) {
    let paginasVisor = 0;
    try { paginasVisor = (await abrirPdf(bytes.slice(0), { stopAtErrors: false })).numPages; } catch (e) { /* el visor ni lo abre */ }
    const objetosPagina = (new TextDecoder('latin1').decode(bytes).match(/\/Type\s*\/Page(?!s)/g) || []).length;
    return Math.max(paginasVisor, objetosPagina);
  }

  // Las páginas que el visor de verdad puede abrir: en un archivo cortado declara las del índice (p. ej. 40) aunque casi ninguna esté
  async function paginasQueAbren(bytes) {
    const doc = await abrirPdf(bytes, { stopAtErrors: false });
    let n = 0;
    for (let i = 1; i <= Math.min(doc.numPages, MAX_PAGINAS); i++) { try { await doc.getPage(i); n++; } catch (e) { /* esa no está */ } }
    return n;
  }

  async function intentarNivel1(bytes) {
    const pdf = await PDFLib.PDFDocument.load(bytes, OPCIONES_TOLERANTES);
    if (pdf.getPageCount() === 0) throw Object.assign(new Error('El PDF no tiene páginas'), { codigo: 'sin-paginas' });
    const guardado = await pdf.save();
    // El nivel 1 puede "funcionar" y dejar solo unas páginas (un archivo cortado a
    // la mitad). Se compara con las páginas que el visor encuentra en el original:
    // si el nivel 1 pierde páginas, no se da por bueno y pasa al nivel 2.
    const referencia = await paginasDelOriginal(bytes);
    const paginasGuardadas = (await PDFLib.PDFDocument.load(guardado, OPCIONES_TOLERANTES)).getPageCount();
    if (paginasGuardadas < referencia) throw new Error(`Nivel 1: ${paginasGuardadas} de ${referencia} páginas`);
    return guardado;
  }

  async function intentarNivel2(bytes, alAvanzar) {
    const pdfjsDoc = await abrirPdf(bytes, { stopAtErrors: false });
    if (pdfjsDoc.numPages === 0) throw Object.assign(new Error('No se pudo rescatar ninguna página'), { codigo: 'sin-nada' });
    const pdfNuevo = await PDFLib.PDFDocument.create();
    for (let i = 1; i <= pdfjsDoc.numPages; i++) {
      alAvanzar({ nivel: 2, pagina: i, total: pdfjsDoc.numPages });
      let pagina;
      try { pagina = await pdfjsDoc.getPage(i); } catch (e) { continue; }
      const viewport = pagina.getViewport({ scale: 2 });
      const canvas = document.createElement('canvas');
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      await pagina.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
      const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/jpeg', 0.9));
      const imagenEmbebida = await pdfNuevo.embedJpg(new Uint8Array(await blob.arrayBuffer()));
      const paginaNueva = pdfNuevo.addPage([viewport.width, viewport.height]);
      paginaNueva.drawImage(imagenEmbebida, { x: 0, y: 0, width: viewport.width, height: viewport.height });
      canvas.width = canvas.height = 0;
    }
    if (!pdfNuevo.getPageCount()) throw Object.assign(new Error('No se pudo rescatar ninguna página'), { codigo: 'sin-nada' });
    return pdfNuevo.save();
  }

  async function reparar(buffer, { alAvanzar } = {}) {
    const avisar = alAvanzar || (() => {});
    // Si el archivo está cortado, se le reconstruye el final antes de todo.
    const original = completarFinalFaltante(buffer) || buffer;

    // Un PDF protegido no está dañado: el nivel 1 (ignoreEncryption) lo
    // "reparaba" guardando el contenido todavía cifrado, y el resultado no
    // abría. Se avisa que hay que desbloquearlo primero.
    try {
      await PDFLib.PDFDocument.load(original.slice(0), { throwOnInvalidObject: false, updateMetadata: false });
    } catch (errorCarga) {
      if (/encrypted/i.test(errorCarga.message)) throw errorCarga;
    }

    let bytes, nivel = 1;
    avisar({ nivel: 1 });
    try {
      bytes = await intentarNivel1(original.slice(0));
    } catch (errorNivel1) {
      console.warn('Nivel 1 falló, probando la reconstrucción:', errorNivel1);
      let rehecho = null;
      try { rehecho = await reconstruir(buffer.slice(0)); } catch (e) { console.warn('La reconstrucción falló:', e); }
      // vale si no rescata menos páginas de las que el visor alcanza a ver (que quedarían como imagen)
      let visibles = 0;
      try { visibles = await paginasQueAbren(original.slice(0)); } catch (e) { /* no lo abre */ }
      // las que perdieron su contenido el visor las abre en blanco: no cuentan
      // páginas todas en blanco no son una reparación
      if (rehecho && rehecho.vacio && !visibles) throw Object.assign(new Error('Se encontraron las páginas, pero las fuentes estaban en la parte perdida y no hay imágenes: no queda nada que mostrar.'), { codigo: 'sin-texto' });
      if (rehecho && !rehecho.vacio && rehecho.paginas + rehecho.perdidas >= visibles) {
        const posibles = Math.max(rehecho.declaradas, await paginasDelOriginal(original.slice(0)));
        return { bytes: rehecho.bytes, nivel: 1, recuperadas: rehecho.paginas, posibles, sinLetra: rehecho.sinLetra, sinTexto: rehecho.sinTexto };
      }
      nivel = 2;
      avisar({ nivel: 2 });
      try {
        bytes = await intentarNivel2(original.slice(0), avisar);
      } catch (errorNivel2) {
        if (errorNivel2.codigo) throw errorNivel2;
        throw Object.assign(new Error('No se pudo rescatar ninguna página'), { codigo: 'sin-nada' });
      }
    }
    // Cuántas páginas salieron de cuántas tiene el original: un nivel puede
    // "funcionar" dejando solo unas pocas.
    const recuperadas = (await PDFLib.PDFDocument.load(bytes.slice(0), OPCIONES_TOLERANTES)).getPageCount();
    const posibles = await paginasDelOriginal(original.slice(0));
    return { bytes, nivel, recuperadas, posibles };
  }

  window.PdfReparar = { reparar };
})();
