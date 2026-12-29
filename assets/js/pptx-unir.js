/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Une varias presentaciones .pptx en una, cada diapositiva con su diseño: de cada presentación que se agrega se copian sus patrones, diseños, temas,
// diapositivas, notas, gráficos e imágenes (se sigue el grafo de relaciones y se renombra lo que choca) y se anotan en la primera. El tamaño de
// diapositiva, el patrón de notas y los estilos de tabla que ya tenga la primera mandan. Los comentarios de las agregadas no se copian.
//
//   const { bytes, avisos } = await PptxUnir.unir([{ nombre, datos: ArrayBuffer }, …]);   avisos: Set con 'tamano' y/o 'comentarios'
//
// Requiere zip-propio.js, mensajes-error.js y ooxml-paquete.js (DOMParser: solo en una página).
(function () {
  'use strict';
  const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const MAX_PARTES = 20000, MAX_BYTES = 1024 * 1024 * 1024;   // lo que se descomprime de las agregadas
  const hijos = (nodo, nombre) => [...nodo.children].filter((n) => n.localName === nombre);
  const hijo = (nodo, nombre) => hijos(nodo, nombre)[0] || null;

  async function abrir(archivo) {
    let zip = null;
    try { zip = await ZipPropio.loadAsync(archivo.datos); } catch (e) { /* no es un zip */ }
    const raiz = zip ? (await relacionesDeParte(zip, '')).find((r) => r.tipo.endsWith('/officeDocument')) : null;
    const ruta = raiz && raiz.destino;
    const pres = ruta ? await leerXmlDeZip(zip, ruta) : null;
    if (!pres || pres.documentElement.localName !== 'presentation') throw errorMC('pptx-unir-no-legible', { archivo: archivo.nombre }, '«{archivo}» no es una presentación .pptx que se pueda leer (puede estar dañada, tener contraseña o ser un .ppt antiguo).');
    // La variante Strict usa otros espacios de nombres: mezclarla perdería diapositivas o dañaría el archivo.
    if (pres.documentElement.namespaceURI !== P) throw errorMC('pptx-unir-estricto', { archivo: archivo.nombre }, '«{archivo}» está guardada como «Presentación Open XML estricta». Guardala en PowerPoint como «Presentación de PowerPoint (.pptx)» y volvé a probar.');
    const tipos = await leerXmlDeZip(zip, '[Content_Types].xml');
    if (!tipos) throw errorMC('pptx-unir-no-legible', { archivo: archivo.nombre }, '«{archivo}» no es una presentación .pptx que se pueda leer (puede estar dañada, tener contraseña o ser un .ppt antiguo).');
    const rels = await relacionesDeParte(zip, ruta);
    return { zip, ruta, pres, tipos, rels, porId: new Map(rels.map((r) => [r.id, r])) };
  }

  const tamano = (pres) => { const s = hijo(pres.documentElement, 'sldSz'); return s ? s.getAttribute('cx') + 'x' + s.getAttribute('cy') : ''; };
  // Las partes que lista presentation.xml, en orden (p:sldMasterIdLst, p:sldIdLst, p:notesMasterIdLst).
  function listadas(origen, lista) {
    const nodo = hijo(origen.pres.documentElement, lista);
    return nodo ? [...nodo.children].map((n) => origen.porId.get(n.getAttributeNS(R, 'id'))).filter((r) => r && origen.zip.file(r.destino)).map((r) => r.destino) : [];
  }

  // Los nombres de las partes no distinguen mayúsculas, y uno declarado en [Content_Types].xml cuenta aunque su parte falte: `usados` los tiene en minúscula.
  function nombreLibre(destino, ruta) {
    if (!destino.usados.has(ruta.toLowerCase())) return ruta;
    const m = /^(.*?)(\d*)(\.[^./]*)?$/.exec(ruta), serie = (m[1] + '|' + (m[3] || '')).toLowerCase();
    for (let n = destino.siguientes.get(serie) || 1; ; n++) {
      const otra = m[1] + n + (m[3] || '');
      if (!destino.usados.has(otra.toLowerCase())) { destino.siguientes.set(serie, n + 1); return otra; }
    }
  }

  function declararTipo(destino, origen, rutaVieja, rutaNueva) {
    const raiz = destino.tipos.documentElement;
    const propio = [...origen.tipos.getElementsByTagName('Override')].find((n) => (n.getAttribute('PartName') || '').toLowerCase() === '/' + rutaVieja.toLowerCase());
    if (propio) {
      const nuevo = destino.tipos.createElementNS(CT, 'Override');
      nuevo.setAttribute('PartName', '/' + rutaNueva);
      nuevo.setAttribute('ContentType', propio.getAttribute('ContentType'));
      raiz.appendChild(nuevo);
      return;
    }
    const ext = rutaNueva.slice(rutaNueva.lastIndexOf('.') + 1).toLowerCase();
    const hay = (doc) => [...doc.getElementsByTagName('Default')].find((n) => (n.getAttribute('Extension') || '').toLowerCase() === ext);
    if (hay(destino.tipos)) return;
    const suyo = hay(origen.tipos);
    if (!suyo) return;
    const nuevo = destino.tipos.createElementNS(CT, 'Default');
    nuevo.setAttribute('Extension', ext);
    nuevo.setAttribute('ContentType', suyo.getAttribute('ContentType'));
    raiz.insertBefore(nuevo, raiz.firstChild);
  }

  // Los comentarios modernos se anotan también dentro de la diapositiva: sin su parte, esa anotación hace que PowerPoint pida reparar.
  function sinAnotacionDeComentarios(xml) {
    return xml.replace(/<p:ext\b[^<>]*>\s*<p188:commentRel\b[^<>]*\/>\s*<\/p:ext>/g, '').replace(/<p:extLst>\s*<\/p:extLst>/g, '');
  }

  // Copia una parte y todo lo que alcanza. `mapa`: ruta en el origen → ruta en el destino.
  async function copiar(destino, origen, ruta, mapa, avisos) {
    if (mapa.has(ruta)) return mapa.get(ruta);
    const nueva = nombreLibre(destino, ruta);
    mapa.set(ruta, nueva);
    destino.usados.add(nueva.toLowerCase());
    const demasiado = () => errorMC('pptx-unir-demasiadas-partes', {}, 'Las presentaciones son demasiado grandes para unirlas.');
    if (++destino.copiadas > MAX_PARTES) throw demasiado();
    let contenido = await origen.zip.file(ruta).async('uint8array');
    destino.bytes += contenido.length;
    if (destino.bytes > MAX_BYTES) throw demasiado();
    const relaciones = await relacionesDeParte(origen.zip, ruta);
    const salida = [];
    let sinComentarios = false;
    for (const rel of relaciones) {
      if (/comments?$|\/commentAuthors$/i.test(rel.tipo)) { sinComentarios = true; avisos.add('comentarios'); continue; }
      let meta = rel.destino;
      if (!rel.externa) {
        if (!origen.zip.file(meta)) continue;
        meta = '/' + await copiar(destino, origen, meta, mapa, avisos);
      }
      salida.push({ id: rel.id, tipo: rel.tipo, meta, externa: rel.externa });
    }
    if (sinComentarios && /\.xml$/i.test(ruta)) contenido = new TextEncoder().encode(sinAnotacionDeComentarios(new TextDecoder().decode(contenido)));
    destino.zip.file(nueva, contenido);
    declararTipo(destino, origen, ruta, nueva);
    if (salida.length) {
      const doc = document.implementation.createDocument(PR, 'Relationships');
      for (const r of salida) {
        const n = doc.createElementNS(PR, 'Relationship');
        n.setAttribute('Id', r.id); n.setAttribute('Type', r.tipo); n.setAttribute('Target', r.meta);
        if (r.externa) n.setAttribute('TargetMode', 'External');
        doc.documentElement.appendChild(n);
      }
      guardarXmlEnZip(destino.zip, rutaRelsDeParte(nueva), doc);
    }
    return nueva;
  }

  // Relación nueva desde presentation.xml; devuelve su Id.
  function relacionar(destino, tipo, ruta) {
    let n = destino.siguienteRel;
    destino.siguienteRel++;
    const id = 'rIdU' + n;
    const nodo = destino.relsDoc.createElementNS(PR, 'Relationship');
    nodo.setAttribute('Id', id); nodo.setAttribute('Type', R + '/' + tipo); nodo.setAttribute('Target', '/' + ruta);
    destino.relsDoc.documentElement.appendChild(nodo);
    return id;
  }

  function anotar(destino, lista, elemento, relId, numero, antesDe) {
    const raiz = destino.pres.documentElement;
    let nodo = hijo(raiz, lista);
    if (!nodo) {
      nodo = destino.pres.createElementNS(P, 'p:' + lista);
      raiz.insertBefore(nodo, antesDe.map((n) => hijo(raiz, n)).find(Boolean) || null);
    }
    const n = destino.pres.createElementNS(P, 'p:' + elemento);
    if (numero !== null) n.setAttribute('id', String(numero));
    n.setAttributeNS(R, 'r:id', relId);
    nodo.appendChild(n);
  }

  // Los identificadores de patrones y diseños comparten numeración en toda la presentación (desde 2147483648) y los de diapositivas la suya
  // (de 256 a 2147483647). Se da el primero libre: el que sigue al mayor podría pasarse del tope.
  async function numeradores(destino) {
    const patrones = new Set(), diapositivas = new Set();
    const numerador = (usados, n) => () => { while (usados.has(n)) n++; return n++; };
    for (const n of destino.pres.getElementsByTagName('*')) {
      if (n.localName === 'sldMasterId') patrones.add(Number(n.getAttribute('id')));
      if (n.localName === 'sldId' && n.parentNode.localName === 'sldIdLst') diapositivas.add(Number(n.getAttribute('id')));
    }
    for (const ruta of listadas(destino, 'sldMasterIdLst')) {
      const doc = await leerXmlDeZip(destino.zip, ruta);
      for (const n of doc.getElementsByTagName('*')) if (n.localName === 'sldLayoutId') patrones.add(Number(n.getAttribute('id')));
    }
    return { patron: numerador(patrones, 2147483648), diapositiva: numerador(diapositivas, 256) };
  }

  async function unirEstilosDeTabla(destino, origen) {
    const suyo = origen.rels.find((r) => r.tipo.endsWith('/tableStyles')), mio = destino.rels.find((r) => r.tipo.endsWith('/tableStyles'));
    if (!suyo || !mio || !origen.zip.file(suyo.destino) || !destino.zip.file(mio.destino)) return;
    const a = await leerXmlDeZip(destino.zip, mio.destino), b = await leerXmlDeZip(origen.zip, suyo.destino);
    const hay = new Set(hijos(a.documentElement, 'tblStyle').map((n) => n.getAttribute('styleId')));
    let cambios = false;
    for (const estilo of hijos(b.documentElement, 'tblStyle')) {
      if (hay.has(estilo.getAttribute('styleId'))) continue;
      a.documentElement.appendChild(a.importNode(estilo, true));
      cambios = true;
    }
    if (cambios) guardarXmlEnZip(destino.zip, mio.destino, a);
  }

  async function unir(archivos) {
    if (!archivos || archivos.length < 2) throw errorMC('pptx-unir-pocas', {}, 'Se necesitan al menos dos presentaciones.');
    const destino = await abrir(archivos[0]);
    destino.usados = new Set([...Object.keys(destino.zip.files), ...[...destino.tipos.getElementsByTagName('Override')].map((n) => (n.getAttribute('PartName') || '').slice(1))].map((r) => r.toLowerCase()));
    destino.siguientes = new Map();
    destino.copiadas = 0;
    destino.relsDoc = await leerXmlDeZip(destino.zip, rutaRelsDeParte(destino.ruta));
    // Si la primera ya salió de esta herramienta, sus rIdU no se repiten.
    destino.siguienteRel = 1 + Math.max(0, ...[...destino.relsDoc.getElementsByTagName('Relationship')].map((n) => Number((/^rIdU(\d+)$/.exec(n.getAttribute('Id')) || [])[1]) || 0));
    destino.bytes = 0;
    const avisos = new Set();
    const ids = await numeradores(destino);
    for (const archivo of archivos.slice(1)) {
      const origen = await abrir(archivo);
      if (tamano(origen.pres) !== tamano(destino.pres)) avisos.add('tamano');
      const mapa = new Map();
      // Un solo patrón de notas por presentación: las notas agregadas usan el que ya hay.
      const misNotas = destino.rels.find((r) => r.tipo.endsWith('/notesMaster'));
      const susNotas = origen.rels.find((r) => r.tipo.endsWith('/notesMaster'));
      if (misNotas && susNotas) mapa.set(susNotas.destino, misNotas.destino);

      const patrones = [], diapositivas = [];
      for (const ruta of listadas(origen, 'sldMasterIdLst')) patrones.push(await copiar(destino, origen, ruta, mapa, avisos));
      for (const ruta of listadas(origen, 'sldIdLst')) diapositivas.push(await copiar(destino, origen, ruta, mapa, avisos));

      for (const ruta of patrones) {
        const idPatron = ids.patron();
        const doc = await leerXmlDeZip(destino.zip, ruta);
        for (const n of doc.getElementsByTagName('*')) if (n.localName === 'sldLayoutId') n.setAttribute('id', String(ids.patron()));
        guardarXmlEnZip(destino.zip, ruta, doc);
        anotar(destino, 'sldMasterIdLst', 'sldMasterId', relacionar(destino, 'slideMaster', ruta), idPatron, ['notesMasterIdLst', 'handoutMasterIdLst', 'sldIdLst', 'sldSz']);
      }
      const nuevos = [];
      for (const ruta of diapositivas) {
        const id = ids.diapositiva();
        anotar(destino, 'sldIdLst', 'sldId', relacionar(destino, 'slide', ruta), id, ['sldSz', 'notesSz']);
        nuevos.push(id);
      }
      if (!misNotas && susNotas && mapa.has(susNotas.destino)) {
        const rel = relacionar(destino, 'notesMaster', mapa.get(susNotas.destino));
        anotar(destino, 'notesMasterIdLst', 'notesMasterId', rel, null, ['handoutMasterIdLst', 'sldIdLst', 'sldSz']);
        destino.rels.push({ id: rel, tipo: R + '/notesMaster', destino: mapa.get(susNotas.destino), externa: false });
      }
      // Con secciones, cada diapositiva tiene que estar en una: las nuevas van a la última.
      const secciones = [...destino.pres.getElementsByTagName('*')].filter((n) => n.localName === 'section');
      const lista = secciones.length && hijo(secciones[secciones.length - 1], 'sldIdLst');
      if (lista) for (const id of nuevos) {
        const n = destino.pres.createElementNS(lista.namespaceURI, (lista.prefix ? lista.prefix + ':' : '') + 'sldId');
        n.setAttribute('id', String(id));
        lista.appendChild(n);
      }
      await unirEstilosDeTabla(destino, origen);
    }
    guardarXmlEnZip(destino.zip, destino.ruta, destino.pres);
    guardarXmlEnZip(destino.zip, rutaRelsDeParte(destino.ruta), destino.relsDoc);
    guardarXmlEnZip(destino.zip, '[Content_Types].xml', destino.tipos);
    const bytes = await destino.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    return { bytes, avisos };
  }

  globalThis.PptxUnir = { unir };
})();
