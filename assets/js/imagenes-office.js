/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Imágenes que vienen dentro de un Word/Excel/PowerPoint → un formato común.
//
// Office guarda las tablas y gráficos pegados desde Excel como EMF (dibujo
// vectorial de Windows) que ningún navegador muestra y casi nada fuera de
// Office abre. Acá:
//  - PNG, JPEG, GIF y SVG quedan como están.
//  - EMF se dibuja con emf.js (lector propio) y sale como PNG al doble de
//    tamaño, para que el texto de una tabla se lea.
//  - Otros que el navegador sí abre (BMP, WebP...) pasan a PNG.
//  - WMF y TIFF se leen con imagenes-antiguas.js y salen como PNG.
//  - Lo que no se puede abrir (un TIFF de fax) se devuelve tal cual.
//
// Requiere: emf.js e imagenes-antiguas.js (y ZipPropio para docxConImagenesComunes).
// Uso: const { bytes, extension, tipo } = await ImagenesOffice.aFormatoComun(bytes, contentType);
//      const docxLimpio = await ImagenesOffice.docxConImagenesComunes(arrayBuffer); // requiere ZipPropio

(function () {
  function tipoDe(bytes, contentType) {
    const b = bytes;
    if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'png';
    if (b[0] === 0xff && b[1] === 0xd8) return 'jpg';
    if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return 'gif';
    if ((b[0] === 0x49 && b[1] === 0x49 && b[2] === 42 && b[3] === 0) || (b[0] === 0x4d && b[1] === 0x4d && b[2] === 0 && b[3] === 42)) return 'tiff';
    if (b[0] === 0x01 && b[1] === 0x00 && b[2] === 0x00 && b[3] === 0x00 && b[40] === 0x20 && b[41] === 0x45 && b[42] === 0x4d && b[43] === 0x46) return 'emf'; // " EMF" en el encabezado
    if ((b[0] === 0xd7 && b[1] === 0xcd && b[2] === 0xc6 && b[3] === 0x9a) || (b[0] === 0x01 && b[1] === 0x00 && b[2] === 0x09 && b[3] === 0x00)) return 'wmf';
    const ct = (contentType || '').toLowerCase();
    if (/svg/.test(ct)) return 'svg';
    if (/emf/.test(ct)) return 'emf';
    if (/wmf/.test(ct)) return 'wmf';
    return ct.split('/')[1] || 'bin';
  }

  async function canvasAPng(dibujar, ancho, alto) {
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(ancho));
    canvas.height = Math.max(1, Math.round(alto));
    const ctx = canvas.getContext('2d');
    await dibujar(ctx, canvas.width, canvas.height);
    const blob = await new Promise((r) => canvas.toBlob(r, 'image/png'));
    return new Uint8Array(await blob.arrayBuffer());
  }

  async function aFormatoComun(entrada, contentType) {
    const bytes = entrada instanceof Uint8Array ? entrada : new Uint8Array(entrada);
    const tipo = tipoDe(bytes, contentType);
    if (['png', 'jpg', 'gif', 'svg'].includes(tipo)) {
      return { bytes, extension: tipo, tipo: tipo === 'jpg' ? 'image/jpeg' : tipo === 'svg' ? 'image/svg+xml' : `image/${tipo}` };
    }
    try {
      let png;
      if (tipo === 'emf') {
        const canvas = await Emf.dibujar(bytes, { escalaMaxima: 2, ladoMaximo: 3000 });
        png = await canvasAPng((ctx) => ctx.drawImage(canvas, 0, 0), canvas.width, canvas.height);
      } else if (tipo === 'wmf' || tipo === 'tiff') {
        const canvas = await ImagenesAntiguas[tipo === 'wmf' ? 'wmf' : 'tiff'](bytes);
        png = await canvasAPng((ctx) => ctx.drawImage(canvas, 0, 0), canvas.width, canvas.height);
      } else {
        const mapa = await createImageBitmap(new Blob([bytes]));
        png = await canvasAPng((ctx) => ctx.drawImage(mapa, 0, 0), mapa.width, mapa.height);
      }
      return { bytes: png, extension: 'png', tipo: 'image/png' };
    } catch {
      // No se pudo convertir: mejor el original que perder la imagen.
      return { bytes, extension: tipo, tipo: contentType || 'application/octet-stream' };
    }
  }

  // Un .docx con sus imágenes en formato común: cada EMF (u otro que el
  // navegador no muestra) de word/media/ pasa a PNG, y se actualizan las
  // relaciones (*.rels) y [Content_Types].xml. Lo que se dibuje después
  // (docx-maquetador, docx-lector) ve un Word normal. Requiere ZipPropio.
  async function docxConImagenesComunes(entrada) {
    const zip = await ZipPropio.loadAsync(entrada);
    const cambios = new Map(); // 'media/image1.emf' → 'media/image1.png'
    for (const ruta of Object.keys(zip.files).filter((n) => /^word\/media\/[^/]+$/.test(n))) {
      const extension = ruta.split('.').pop().toLowerCase();
      if (['png', 'jpg', 'jpeg', 'gif', 'svg'].includes(extension)) continue;
      const original = await zip.file(ruta).async('uint8array');
      const comun = await aFormatoComun(original, 'image/' + extension);
      if (comun.extension === extension) continue; // no se pudo: queda como estaba
      const nueva = ruta.replace(/\.[^.]+$/, '.' + comun.extension);
      zip.remove(ruta);
      zip.file(nueva, comun.bytes);
      cambios.set(ruta.slice('word/'.length), nueva.slice('word/'.length));
    }
    if (!cambios.size) return entrada;
    for (const rels of Object.keys(zip.files).filter((n) => /^word\/_rels\/.+\.rels$/.test(n))) {
      let xml = await zip.file(rels).async('string');
      for (const [antes, despues] of cambios) xml = xml.split(`Target="${antes}"`).join(`Target="${despues}"`);
      zip.file(rels, xml);
    }
    let tipos = await zip.file('[Content_Types].xml').async('string');
    for (const extension of new Set([...cambios.values()].map((r) => r.split('.').pop()))) {
      if (!new RegExp(`Extension="${extension}"`, 'i').test(tipos)) {
        tipos = tipos.replace('</Types>', `<Default Extension="${extension}" ContentType="image/${extension === 'jpg' ? 'jpeg' : extension}"/></Types>`);
      }
    }
    zip.file('[Content_Types].xml', tipos);
    return zip.generateAsync({ type: 'arraybuffer' });
  }

  window.ImagenesOffice = { aFormatoComun, docxConImagenesComunes };
})();
