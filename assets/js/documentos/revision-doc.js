/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Revisión de un .docx, como la pestaña «Revisar» de Word: aceptar o rechazar todos los cambios con control de cambios y ver o quitar los comentarios.
// Trabaja sobre el archivo entero (cuerpo, encabezados, pies y notas) y devuelve otro .docx; el editor lo vuelve a abrir.
//
//   await RevisionDoc.leer(bytes)                 → { cambios: número, comentarios: [{ id, autor, fecha, texto }] }
//   await RevisionDoc.resolver(bytes, 'aceptar' | 'rechazar') → Uint8Array
//   await RevisionDoc.quitarComentarios(bytes, ids?)          → Uint8Array (sin ids: todos)
//   await RevisionDoc.leerNotas(bytes) → [{ tipo: 'pie' | 'final', id, texto, editable }];  cambiarNota(bytes, tipo, id, texto) y quitarNota(bytes, tipo, id) → Uint8Array
//
// Requiere zip-propio.js. Usa DOMParser: solo en una página.
(function () {
  'use strict';
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  // La variante estricta del formato usa otro espacio de nombres: se lee como la de siempre y al escribir vuelve al suyo.
  const W_ESTRICTO = 'http://purl.oclc.org/ooxml/wordprocessingml/main', estrictos = new WeakSet();
  const PARTES = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;
  // Lo que se conserva o se quita al aceptar; al rechazar, al revés.
  const PUESTO = new Set(['ins', 'moveTo']), BORRADO = new Set(['del', 'moveFrom']);
  const ANTERIORES = new Set(['rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'trPrChange', 'tcPrChange', 'tblPrExChange', 'tblGridChange', 'numberingChange']);
  const RANGOS = /^(moveFromRange|moveToRange|customXml(Ins|Del|MoveFrom|MoveTo)Range)(Start|End)$/;

  const esW = (n, local) => !!n && n.nodeType === 1 && n.namespaceURI === W && n.localName === local;
  const hijo = (n, local) => [...n.children].find((c) => esW(c, local)) || null;
  const todos = (raiz) => [...raiz.getElementsByTagNameNS(W, '*')];
  // lo que un XML no puede llevar (una tabulación vertical pegada desde otro programa, por ejemplo) dejaría el archivo dañado
  const limpio = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, ' ');
  function analizar(xml) {
    const estricto = xml.includes(W_ESTRICTO), doc = new DOMParser().parseFromString(estricto ? xml.split(W_ESTRICTO).join(W) : xml, 'application/xml');
    if (estricto) estrictos.add(doc);
    return doc;
  }
  // La parte principal casi siempre es word/document.xml, pero Word en la web guarda a veces word/document2.xml: lo dice _rels/.rels.
  async function principal(zip) {
    const xml = await textoDe(zip, '_rels/.rels');
    const r = xml && [...analizar(xml).getElementsByTagName('Relationship')].find((x) => /\/officeDocument$/.test(x.getAttribute('Type') || ''));
    const ruta = r ? (r.getAttribute('Target') || '').replace(/^\/+/, '') : '';
    return zip.file(ruta) ? ruta : 'word/document.xml';
  }
  const relsDe = (ruta) => ruta.replace(/([^/]+)$/, '_rels/$1.rels');

  async function abrir(bytes) {
    const zip = await ZipPropio.loadAsync(bytes);
    const partes = [], cuerpo = await principal(zip);
    for (const ruta of Object.keys(zip.files).filter((r) => PARTES.test(r) || r === cuerpo).sort()) {
      const doc = analizar(await zip.file(ruta).async('string'));
      if (doc.getElementsByTagName('parsererror').length) continue;
      partes.push({ ruta, doc });
    }
    return { zip, partes, cuerpo };
  }
  const escribir = (zip, ruta, doc) => { const xml = new XMLSerializer().serializeToString(doc); zip.file(ruta, estrictos.has(doc) ? xml.split(W).join(W_ESTRICTO) : xml); };

  // La marca de párrafo, de fila o de celda va dentro de las propiedades: no es un tramo de texto.
  const esMarca = (e) => ['rPr', 'trPr', 'tcPr', 'numPr'].includes(e.parentNode.localName);
  const esCambio = (e) => (PUESTO.has(e.localName) || BORRADO.has(e.localName) || ANTERIORES.has(e.localName) || /^cell(Ins|Del|Merge)$/.test(e.localName));

  async function textoDe(zip, ruta) { return zip.file(ruta) ? zip.file(ruta).async('string') : ''; }

  async function leer(bytes) {
    const { zip, partes } = await abrir(bytes);
    let cambios = 0;
    for (const p of partes) cambios += todos(p.doc).filter(esCambio).length;
    const comentarios = [];
    const xml = await textoDe(zip, 'word/comments.xml');
    if (xml) {
      const doc = analizar(xml);
      for (const c of doc.getElementsByTagNameNS(W, 'comment')) {
        const texto = [...c.getElementsByTagNameNS(W, 'p')].map((p) => [...p.getElementsByTagNameNS(W, 't')].map((t) => t.textContent).join('')).join('\n').trim();
        comentarios.push({ id: c.getAttributeNS(W, 'id'), autor: c.getAttributeNS(W, 'author') || '', fecha: c.getAttributeNS(W, 'date') || '', texto });
      }
    }
    return { cambios, comentarios };
  }

  // Pone los hijos de `e` en su lugar.
  function desenvolver(e) {
    while (e.firstChild) e.parentNode.insertBefore(e.firstChild, e);
    e.remove();
  }

  // Devuelve las propiedades a como estaban: el contenido del *Change reemplaza al de su padre (conservando lo que el cambio no registra).
  function restaurar(cambio) {
    const prop = cambio.parentNode, antes = cambio.firstElementChild;
    if (cambio.localName === 'numberingChange') { cambio.remove(); return; }
    const quedan = { pPr: ['rPr', 'sectPr'], sectPr: ['headerReference', 'footerReference'], trPr: ['ins', 'del'], tcPr: ['cellIns', 'cellDel'], rPr: ['ins', 'del', 'moveFrom', 'moveTo'] }[prop.localName] || [];
    const guardados = [...prop.children].filter((c) => c !== cambio && c.namespaceURI === W && quedan.includes(c.localName));
    while (prop.firstChild) prop.firstChild.remove();
    if (antes) while (antes.firstChild) prop.appendChild(antes.firstChild);
    // En la secuencia del esquema, las referencias van al principio de sectPr y el resto al final.
    if (prop.localName === 'sectPr') for (const g of guardados.slice().reverse()) prop.insertBefore(g, prop.firstChild);
    else for (const g of guardados) prop.appendChild(g);
  }

  // Une un párrafo cuya marca desaparece con el que le sigue: su contenido pasa al principio del siguiente, que conserva sus propiedades.
  function unirConSiguiente(p) {
    // entre los dos puede haber marcas sueltas (el final de un marcador): entran también, detrás del contenido de este
    const sueltas = [];
    let sig = p.nextElementSibling;
    while (sig && sig.namespaceURI === W && /^(bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|permStart|permEnd|proofErr)$/.test(sig.localName)) { sueltas.push(sig); sig = sig.nextElementSibling; }
    if (!esW(sig, 'p')) return;
    // (w:pPr es siempre el primero: buscarlo entre todos hacía cuadrático unir miles de párrafos)
    const pPr = esW(sig.firstElementChild, 'pPr') ? sig.firstElementChild : null;
    const antes = pPr ? pPr.nextSibling : sig.firstChild;
    for (const c of [...p.childNodes]) if (!esW(c, 'pPr')) sig.insertBefore(c, antes);
    for (const c of sueltas) sig.insertBefore(c, antes);
    p.remove();
  }

  function resolverParte(doc, aceptar) {
    const quitar = aceptar ? BORRADO : PUESTO, dejar = aceptar ? PUESTO : BORRADO;
    // 1) las propiedades anteriores
    for (const e of todos(doc).filter((n) => ANTERIORES.has(n.localName))) { if (!e.parentNode) continue; if (aceptar) e.remove(); else restaurar(e); }
    // 2) filas y celdas enteras
    for (const e of todos(doc).filter((n) => (PUESTO.has(n.localName) || BORRADO.has(n.localName)) && esW(n.parentNode, 'trPr'))) {
      const fila = e.parentNode.parentNode;
      if (quitar.has(e.localName) && fila.parentNode) {
        const tabla = fila.parentNode;
        fila.remove();
        if (esW(tabla, 'tbl') && !hijo(tabla, 'tr')) tabla.remove();
      } else e.remove();
    }
    for (const e of todos(doc).filter((n) => /^cell(Ins|Del|Merge)$/.test(n.localName))) {
      const celda = e.parentNode && e.parentNode.parentNode;
      if (e.localName === (aceptar ? 'cellDel' : 'cellIns') && esW(celda, 'tc') && celda.parentNode) {
        const fila = celda.parentNode, tabla = fila.parentNode;
        celda.remove();
        // una fila sin celdas (o una tabla sin filas) deja el archivo dañado
        if (esW(fila, 'tr') && !hijo(fila, 'tc') && !hijo(fila, 'sdt')) { fila.remove(); if (esW(tabla, 'tbl') && !hijo(tabla, 'tr')) tabla.remove(); }
      } else e.remove();
    }
    // 3) marcas de párrafo: se anotan antes de tocar los tramos
    const marcas = [];
    for (const p of [...doc.getElementsByTagNameNS(W, 'p')]) {
      const pPr = hijo(p, 'pPr'), rPr = pPr && hijo(pPr, 'rPr');
      if (!rPr) continue;
      for (const m of [...rPr.children]) {
        if (m.namespaceURI !== W || !(PUESTO.has(m.localName) || BORRADO.has(m.localName))) continue;
        if (quitar.has(m.localName)) marcas.push(p);
        m.remove();
      }
    }
    // 4) los tramos
    for (const e of todos(doc).filter((n) => quitar.has(n.localName) && !esMarca(n))) if (e.parentNode) e.remove();
    for (const e of todos(doc).filter((n) => dejar.has(n.localName) && !esMarca(n))) if (e.parentNode) desenvolver(e);
    if (!aceptar) {
      for (const e of todos(doc).filter((n) => n.localName === 'delText' || n.localName === 'delInstrText')) {
        const nuevo = doc.createElementNS(W, e.prefix + ':' + (e.localName === 'delText' ? 't' : 'instrText'));
        for (const a of [...e.attributes]) nuevo.setAttributeNS(a.namespaceURI, a.name, a.value);
        while (e.firstChild) nuevo.appendChild(e.firstChild);
        e.replaceWith(nuevo);
      }
    }
    for (const e of todos(doc).filter((n) => RANGOS.test(n.localName))) e.remove();
    for (const p of marcas.reverse()) if (p.parentNode) unirConSiguiente(p);
    // Una celda o una nota no puede quedar sin ningún párrafo.
    for (const c of [...doc.getElementsByTagNameNS(W, 'tc')]) if (!hijo(c, 'p')) c.appendChild(doc.createElementNS(W, c.prefix + ':p'));
  }

  async function resolver(bytes, modo) {
    const { zip, partes } = await abrir(bytes);
    for (const p of partes) { resolverParte(p.doc, modo === 'aceptar'); escribir(zip, p.ruta, p.doc); }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  // La parte del comentario `id` (sus marcas ya están en el texto): crea word/comments.xml si no existe y lo anota en las relaciones y los tipos
  async function agregarComentario(bytes, { id, texto, autor }) {
    const { zip, cuerpo } = await abrir(bytes);
    texto = limpio(texto); autor = limpio(autor || '');
    const RUTA = 'word/comments.xml';
    let xml = await textoDe(zip, RUTA);
    const nuevo = !xml;
    if (nuevo) xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="' + W + '"/>';
    const doc = analizar(xml);
    if (doc.getElementsByTagName('parsererror').length) throw new Error(RUTA);
    const crear = (n) => doc.createElementNS(W, 'w:' + n);
    const c = crear('comment');
    c.setAttributeNS(W, 'w:id', String(id));
    c.setAttributeNS(W, 'w:author', autor || 'Autor');
    c.setAttributeNS(W, 'w:date', new Date().toISOString().replace(/\.\d+Z$/, 'Z'));
    c.setAttributeNS(W, 'w:initials', (autor || 'A').split(/\s+/).map((x) => x.charAt(0)).join('').slice(0, 4).toUpperCase());
    String(texto).split(/\r?\n/).forEach((linea, i) => {
      const p = crear('p');
      if (!i) { const r = crear('r'); r.appendChild(crear('annotationRef')); p.appendChild(r); }
      const r = crear('r'), t = crear('t');
      t.textContent = linea;
      t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
      r.appendChild(t); p.appendChild(r); c.appendChild(p);
    });
    doc.documentElement.appendChild(c);
    escribir(zip, RUTA, doc);
    if (nuevo) {
      for (const [ruta, etiqueta, atributos] of [
        [relsDe(cuerpo), 'Relationship', { Id: 'rIdComentarios1', Type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments', Target: cuerpo.startsWith('word/') ? 'comments.xml' : '/' + RUTA }],
        ['[Content_Types].xml', 'Override', { PartName: '/' + RUTA, ContentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml' }]]) {
        const d = analizar(await textoDe(zip, ruta) || '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
        // si ya estaba nombrada (sin su parte), no se repite
        const clave = etiqueta === 'Override' ? 'PartName' : 'Type';
        for (const x of [...d.getElementsByTagName(etiqueta)]) if (x.getAttribute(clave) === atributos[clave]) x.remove();
        const e = d.createElementNS(d.documentElement.namespaceURI, etiqueta);
        for (const k in atributos) e.setAttribute(k, atributos[k]);
        d.documentElement.appendChild(e);
        escribir(zip, ruta, d);
      }
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  async function quitarComentarios(bytes, ids) {
    const { zip, partes, cuerpo } = await abrir(bytes);
    const quienes = ids ? new Set(ids.map(String)) : null;
    const toca = (e) => !quienes || quienes.has(e.getAttributeNS(W, 'id'));
    for (const p of partes) {
      for (const e of todos(p.doc).filter((n) => /^(commentRangeStart|commentRangeEnd|commentReference)$/.test(n.localName) && toca(n))) {
        const run = e.parentNode;
        e.remove();
        // La referencia va en un tramo propio: si solo le quedan sus propiedades, sobra.
        if (esW(run, 'r') && [...run.children].every((c) => esW(c, 'rPr'))) run.remove();
      }
      escribir(zip, p.ruta, p.doc);
    }
    const xml = await textoDe(zip, 'word/comments.xml');
    if (xml && quienes) {
      const doc = analizar(xml);
      for (const c of [...doc.getElementsByTagNameNS(W, 'comment')]) if (toca(c)) c.remove();
      if (doc.getElementsByTagNameNS(W, 'comment').length) { escribir(zip, 'word/comments.xml', doc); return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }); }
    }
    // Sin comentarios: se quitan sus partes y lo que las nombra.
    const fuera = Object.keys(zip.files).filter((r) => /^word\/(comments[A-Za-z]*|people)\.xml$/.test(r));
    for (const r of fuera) zip.remove(r);
    for (const [ruta, etiqueta, atributo] of [[relsDe(cuerpo), 'Relationship', 'Target'], ['[Content_Types].xml', 'Override', 'PartName']]) {
      const texto = await textoDe(zip, ruta);
      if (!texto) continue;
      const doc = analizar(texto);
      for (const n of [...doc.getElementsByTagName(etiqueta)]) {
        const destino = (n.getAttribute(atributo) || '').replace(/^\/?(word\/)?/, 'word/');
        if (fuera.includes(destino)) n.remove();
      }
      escribir(zip, ruta, doc);
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  // ───────── Notas al pie y al final ─────────
  const NOTAS = [['pie', 'word/footnotes.xml', 'footnote', 'footnoteReference'], ['final', 'word/endnotes.xml', 'endnote', 'endnoteReference']];
  // Una nota con enlaces, campos, dibujos o tablas no se reescribe desde un cuadro de texto: se muestra, pero no se cambia.
  const sencilla = (nota) => !todos(nota).some((e) => /^(drawing|pict|object|hyperlink|fldSimple|instrText|tbl|sdt|ins|del|footnoteReference|endnoteReference)$/.test(e.localName));
  const textoDeNota = (nota) => [...nota.getElementsByTagNameNS(W, 'p')].map((p) => [...p.getElementsByTagNameNS(W, '*')].map((e) => (e.localName === 't' ? e.textContent : e.localName === 'tab' && e.parentNode.localName === 'r' ? '\t' : '')).join('')).join('\n').replace(/^[ \t]+/, '');
  const notasDe = (doc, etiqueta) => [...doc.getElementsByTagNameNS(W, etiqueta)].filter((n) => !n.getAttributeNS(W, 'type') || n.getAttributeNS(W, 'type') === 'normal');

  async function leerNotas(bytes) {
    const { partes } = await abrir(bytes);
    const salida = [];
    for (const [tipo, ruta, etiqueta] of NOTAS) {
      const p = partes.find((x) => x.ruta === ruta);
      if (p) for (const n of notasDe(p.doc, etiqueta)) salida.push({ tipo, id: n.getAttributeNS(W, 'id'), texto: textoDeNota(n), editable: sencilla(n) });
    }
    return salida;
  }

  async function cambiarNota(bytes, tipo, id, texto) {
    const { zip, partes } = await abrir(bytes);
    const [, ruta, etiqueta] = NOTAS.find((x) => x[0] === tipo);
    const parte = partes.find((x) => x.ruta === ruta);
    const nota = parte && notasDe(parte.doc, etiqueta).find((n) => n.getAttributeNS(W, 'id') === String(id));
    if (!nota || !sencilla(nota)) throw new Error('nota ' + id);
    const doc = parte.doc, crear = (nombre) => doc.createElementNS(W, nota.prefix + ':' + nombre);
    const parrafos = [...nota.children].filter((c) => esW(c, 'p'));
    const primero = parrafos[0] || nota.appendChild(crear('p'));
    const runs = [...primero.getElementsByTagNameNS(W, 'r')];
    const marca = runs.find((r) => [...r.children].some((c) => c.localName === 'footnoteRef' || c.localName === 'endnoteRef'));
    const conTexto = runs.find((r) => r !== marca && hijo(r, 't') && hijo(r, 't').textContent.trim()) || runs.find((r) => r !== marca);
    const formato = conTexto && hijo(conTexto, 'rPr'), pPr = hijo(primero, 'pPr');
    const tramo = (linea) => {
      const r = crear('r');
      if (formato) r.appendChild(formato.cloneNode(true));
      linea.split('\t').forEach((parteDeLinea, i) => {
        if (i) r.appendChild(crear('tab'));
        const t = r.appendChild(crear('t'));
        t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        t.textContent = parteDeLinea;
      });
      return r;
    };
    for (const c of [...primero.children]) if (c !== pPr && c !== marca) c.remove();
    for (const p of parrafos.slice(1)) p.remove();
    const lineas = limpio(texto).replace(/\r/g, '').split('\n');
    primero.appendChild(tramo((marca ? ' ' : '') + lineas[0]));
    for (const linea of lineas.slice(1)) {
      const p = nota.appendChild(crear('p'));
      if (pPr) p.appendChild(pPr.cloneNode(true));
      p.appendChild(tramo(linea));
    }
    escribir(zip, ruta, doc);
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  // Quita la nota y su llamada en el texto.
  async function quitarNota(bytes, tipo, id) {
    const { zip, partes } = await abrir(bytes);
    const [, ruta, etiqueta, referencia] = NOTAS.find((x) => x[0] === tipo);
    for (const p of partes) {
      let tocada = false;
      if (p.ruta === ruta) for (const n of notasDe(p.doc, etiqueta)) if (n.getAttributeNS(W, 'id') === String(id)) { n.remove(); tocada = true; }
      for (const e of [...p.doc.getElementsByTagNameNS(W, referencia)]) {
        if (e.getAttributeNS(W, 'id') !== String(id)) continue;
        const run = e.parentNode;
        e.remove();
        if (esW(run, 'r') && [...run.children].every((c) => esW(c, 'rPr'))) run.remove();
        tocada = true;
      }
      if (tocada) escribir(zip, p.ruta, p.doc);
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  globalThis.RevisionDoc = { leer, resolver, quitarComentarios, agregarComentario, leerNotas, cambiarNota, quitarNota };
})();
