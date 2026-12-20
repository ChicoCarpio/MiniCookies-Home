/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Los módulos de Flujos (assets/js/flujos.js). Cada uno es un adaptador fino sobre la pieza compartida que
// usa también la herramienta de su página: el flujo y la página hacen lo mismo con el mismo código.
//
//   leer-codigos        LeerCodigos (lector-codigos.html)            imagen|pdf -> igual   (guarda datos.codigos; con
//                       esfuerzo alto suma Vestigator, como la página)
//   recortar-documento  EscanerDocumento + Custos (escanear-documento.html)   imagen -> imagen
//   girar-imagen        GirarImagen (rotar-imagen.html)              imagen -> imagen
//   comprimir-imagen    ComprimirImagen (comprimir-imagen.html)      imagen -> imagen
//   imagen-a-pdf        miniaturas.js + pdf-lib (pdf-imagenes.html)  imagen -> pdf (un PDF por imagen; códigos en una tabla debajo)
//   pdf-a-imagenes      PdfAImagenes (pdf-imagenes.html)             pdf -> imágenes (abre: una por página)
//   extraer-imagenes-pdf PdfExtraerImagenes (extraer-imagenes.html)  pdf -> imágenes (abre: las incrustadas)
//   unir-pdf            PdfUnir (unir-pdf.html)                      todos los pdf -> un pdf
// Etapa 2 (2026-11-10):
//   documento-a-pdf     ArchivoAPdf (unir-pdf.html)                  documento|texto -> pdf
//   ocr-pdf, ocr-texto  Ocr (ocr-pdf.html)                           imagen|pdf -> pdf buscable | texto
//   pdf-a-texto         textoDePdf de pdf-texto.js (pdf-texto.html)  pdf -> texto
//   redimensionar-imagen, convertir-imagen, quitar-metadatos   ImagenBasica (sus 3 páginas)   imagen -> imagen
//   rotar-pdf, comprimir-pdf, numerar-pdf, marca-agua-pdf      PdfRetoques (sus 4 páginas)    pdf -> pdf
// Etapa 3 (2026-11-10):
//   pdf-a-pdfa          pdfa.js (pdf-a-pdfa.html)                     pdf -> pdf
//   extraer-paginas, dividir-pdf, metadatos-pdf   PdfRetoques (sus páginas)   pdf -> pdf (dividir abre: uno por página)
//   powerpoint-a-imagenes  motor propio de PowerPoint vía ArchivoAPdf.preparar   documento -> imágenes (abre)
//   extraer-imagenes-documento  imagenesDeDocumento (extraer-medios-zip.js)    documento -> imágenes (abre)
//   marca-agua-imagen   MarcaAguaImagen; borde-imagen, redondear-esquinas   ImagenBasica   imagen -> imagen
// Etapa 4 (2026-11-13):
//   ordenar-lineas, quitar-lineas, encabezado-pie-texto, arreglar-codificacion   TextoRetoques (sus 4 páginas)   texto -> texto
//   reparar-pdf         PdfReparar (reparar-pdf.html)                 pdf -> pdf
// Etapa 5 (2026-12-12):
//   clasificar-documento, extraer-datos, informe-tabla   DocumentoCampos (documento-campos.js)   pdf|texto -> igual; informe: todos -> .csv
//   El OCR deja su texto en datos.texto; las condiciones de un paso (flujos.js) y estos módulos lo leen.
//
// Un módulo que junta (forma 'juntar', como unir-pdf) es el que se usa para unir varias entradas, pero el tramo
// común acepta cualquier módulo que reciba lo que llega de todas: unir PDF es solo el primero de ese tipo.
//
// Cada módulo carga lo que necesita la primera vez que se usa (preparar). Necesita assets/js/vendor.js antes.
// Los marcados con `hilo: true` corren en los hilos de trabajo de flujos-hilo.js (ver flujos.js, «hilos»): su código y
// el de sus piezas solo pueden usar canvas e imágenes de la página, nada de DOMParser ni elementos de verdad. Quedan
// en la página: unir PDF (junta), documento a PDF y PowerPoint a imágenes (sus motores usan la página) y el OCR, que
// ya reparte cada página entre los hilos de Librarius.
// Agregar una herramienta: separar su lógica en una pieza compartida de assets/js, usarla en su página y
// escribir aquí su ficha (ver el contrato en flujos.js).
(function () {
  const F = window.Flujos;
  const js = (archivo) => F.cargarScript(F.rutaJs(archivo));

  // ---------- utilidades de imagen ----------
  const LADO_MAX_FUENTE = 4096;   // como el escáner: más grande no mejora el resultado y gasta memoria

  async function lienzoDe(blob, ladoMax) {
    const mapa = await createImageBitmap(blob);   // aplica la orientación EXIF de las fotos de celular
    const escala = ladoMax ? Math.min(1, ladoMax / Math.max(mapa.width, mapa.height)) : 1;
    const lienzo = document.createElement('canvas');
    lienzo.width = Math.max(1, Math.round(mapa.width * escala));
    lienzo.height = Math.max(1, Math.round(mapa.height * escala));
    // En la CPU desde el principio (se leen sus píxeles): un lienzo en la GPU achica distinto al dibujarlo en otro
    // (Custos veía otra imagen) y el resultado cambiaba entre la página y los hilos.
    lienzo.getContext('2d', { willReadFrequently: true }).drawImage(mapa, 0, 0, lienzo.width, lienzo.height);
    mapa.close();
    return lienzo;
  }

  function aBlob(lienzo, tipo, calidad) {
    return new Promise((ok, mal) => lienzo.toBlob((b) => (b ? ok(b) : mal(new Error('toBlob'))), tipo, calidad));
  }

  const EXT = { 'image/jpeg': '.jpg', 'image/png': '.png', 'image/webp': '.webp' };
  const conExtension = (nombre, tipo) => F.base(nombre) + (EXT[tipo] || '.png');
  // Partes de los nombres de archivo que genera este archivo (también corre en el hilo de trabajo, donde no existe t): se eligen por idioma.
  const NOMBRES = { es: { unido: 'unido', pagina: 'pagina', diapositiva: 'diapositiva', hoja: 'hoja' }, en: { unido: 'merged', pagina: 'page', diapositiva: 'slide', hoja: 'sheet' } };
  const nom = (clave) => NOMBRES[(window.idiomaActual && idiomaActual()) === 'en' ? 'en' : 'es'][clave];

  // ---------- 1. Leer códigos QR y de barras ----------
  F.registrar({
    id: 'leer-codigos',
    icono: '🔍',
    nombre: { es: 'Leer códigos QR y de barras', en: 'Read QR and barcodes' },
    descripcion: { es: 'Busca un código en cada archivo y guarda lo que dice para los pasos siguientes.', en: 'Looks for a code in each file and keeps what it says for the next steps.' },
    entra: ['imagen', 'pdf'], sale: 'igual', hilo: true, forma: 'uno',
    pesado: (o) => o.esfuerzo === 'alto',   // cada hilo carga además las dos redes
    opciones: [
      { id: 'esfuerzo', tipo: 'select', defecto: 'normal', etiqueta: { es: 'Esfuerzo', en: 'Effort' },
        valores: [{ valor: 'normal', es: 'Normal', en: 'Normal' }, { valor: 'alto', es: 'Alto (QR difíciles, con IA)', en: 'High (hard QR codes, with AI)' }] },
      { id: 'sinCodigo', tipo: 'select', defecto: 'seguir', etiqueta: { es: 'Si no hay código', en: 'If there is no code' },
        valores: [{ valor: 'seguir', es: 'Seguir con el archivo', en: 'Keep the file' }, { valor: 'quitar', es: 'Quitarlo del flujo', en: 'Drop it from the flow' }] },
    ],
    async preparar() {
      await F.cargarScript(rutaVendor('zxing-wasm/3.1.8/iife/reader/index.js'));
      await js('pdfjs.js');
      await js('leer-codigos.js');
    },
    async ejecutar(f, o) {
      let aFondo;   // solo con esfuerzo alto: las redes se bajan recién entonces
      if (o.esfuerzo === 'alto') {
        await js('ort-pagina.js');
        await js('vestigator.js');
        await Vestigator.cargar();   // si no se puede, el paso falla y queda a la vista: no se baja a normal en silencio
        aFondo = (lienzo) => Vestigator.buscar(lienzo);
      }
      const codigos = f.tipo === 'pdf'
        ? await LeerCodigos.dePdf(f.blob, null, null, aFondo)
        : await LeerCodigos.deImagen(f.blob, '', aFondo);
      if (!codigos.length && o.sinCodigo === 'quitar') return null;
      const vistos = new Set();   // el mismo código en dos páginas de un PDF se anota una vez
      const nuevos = codigos.filter((c) => !vistos.has(c.formato + '\n' + c.texto) && vistos.add(c.formato + '\n' + c.texto));
      return { ...f, datos: { ...f.datos, codigos: [...(f.datos.codigos || []), ...nuevos.map((c) => ({ texto: c.texto, formato: c.formato }))] } };
    },
  });

  // ---------- 2. Recortar documento (escáner con IA) ----------
  const areaCuadrilatero = (q) => Math.abs(q.reduce((s, p, i) => { const n = q[(i + 1) % 4]; return s + p.x * n.y - n.x * p.y; }, 0)) / 2;
  const MEJORAS = [
    { valor: 'color', es: 'Color realzado', en: 'Enhanced color' },
    { valor: 'original', es: 'Original', en: 'Original' },
    { valor: 'gris', es: 'Escala de grises', en: 'Grayscale' },
    { valor: 'bn', es: 'Blanco y negro', en: 'Black and white' },
  ];
  F.registrar({
    id: 'recortar-documento',
    icono: '📄',
    nombre: { es: 'Recortar documento (escáner con IA)', en: 'Crop document (AI scanner)' },
    descripcion: { es: 'Encuentra la hoja en la foto, la endereza y recorta el fondo. Si hay varias hojas, guarda solo la principal, cada una por separado o todas juntas.',
      en: 'Finds the sheet in the photo, straightens it and crops the background. If there are several sheets, it keeps only the main one, each one separately or all together.' },
    entra: ['imagen'], sale: 'imagen', hilo: true, forma: 'abrir',
    opciones: [
      { id: 'mejora', tipo: 'select', defecto: 'color', etiqueta: { es: 'Mejora', en: 'Enhancement' }, valores: MEJORAS },
      { id: 'hojas', tipo: 'select', defecto: 'mejor', etiqueta: { es: 'Si la foto trae varias hojas', en: 'If the photo has several sheets' },
        valores: [{ valor: 'mejor', es: 'Solo la hoja principal (una imagen por foto)', en: 'Only the main sheet (one image per photo)' },
          { valor: 'separadas', es: 'Cada hoja por separado (una imagen por hoja)', en: 'Each sheet separately (one image per sheet)' },
          { valor: 'grupo', es: 'Todas juntas en una sola imagen (el grupo)', en: 'All together in a single image (the group)' }] },
      { id: 'esfuerzo', tipo: 'select', defecto: 'normal', etiqueta: { es: 'Esfuerzo', en: 'Effort' },
        valores: [{ valor: 'normal', es: 'Normal', en: 'Normal' }, { valor: 'alto', es: 'Alto (revisa la foto también por partes)', en: 'High (also checks the photo in parts)' }] },
      { id: 'sinHoja', tipo: 'select', defecto: 'dejar', etiqueta: { es: 'Si no encuentra la hoja', en: 'If no sheet is found' },
        valores: [{ valor: 'dejar', es: 'Dejar la foto como está', en: 'Keep the photo as is' }, { valor: 'quitar', es: 'Quitarla del flujo', en: 'Drop it from the flow' }] },
    ],
    async preparar() {
      await js('escaner-documento.js');
      await js('ort-pagina.js');
      await js('custos.js');
      const carga = Custos.cargar();
      // En un hilo (flujos-hilo.js) se espera la carga: con muchos hilos cargando a la vez puede pasar los 15 s de
      // esperar() y las primeras fotos saldrían solo con el motor clásico.
      if (typeof HTMLImageElement === 'undefined') await carga;
    },
    async ejecutar(f, o) {
      const lienzo = await lienzoDe(f.blob, LADO_MAX_FUENTE);
      const datos = lienzo.getContext('2d', { willReadFrequently: true }).getImageData(0, 0, lienzo.width, lienzo.height);
      const areaFoto = lienzo.width * lienzo.height;
      // Recorta y endereza un cuadrilátero y lo guarda como JPG.
      const recortar = async (esquinas) => {
        const { ancho, alto } = EscanerDocumento.tamanoSalida(esquinas, 2400);
        const recta = EscanerDocumento.enderezar(datos, esquinas, ancho, alto);
        EscanerDocumento.mejorar(recta, o.mejora, {});
        const salida = document.createElement('canvas');
        salida.width = recta.width; salida.height = recta.height;
        salida.getContext('2d').putImageData(new ImageData(recta.data, recta.width, recta.height), 0, 0);
        return aBlob(salida, 'image/jpeg', 0.88);
      };
      // Igual que el escáner: primero el motor clásico y, si Custos está listo, se combinan los dos.
      let hallazgo = EscanerDocumento.detectarEsquinas(datos);
      let custos = null;
      if (await Custos.esperar(15000)) {
        try { custos = await Custos.buscarHojas(lienzo, lienzo.width, lienzo.height, o.esfuerzo); } catch (e) { /* queda el clásico */ }
      }
      // Varias hojas en la foto (solo las ve Custos): por separado o todas juntas, si la persona lo pidió.
      if (custos && o.hojas && o.hojas !== 'mejor') {
        const lista = Custos.hojasDe(custos).filter((h) => areaCuadrilatero(h.esquinas) <= 0.92 * areaFoto);
        if (lista.length >= 2) {
          if (o.hojas === 'grupo') {
            const xs = lista.flatMap((h) => h.esquinas.map((p) => p.x)), ys = lista.flatMap((h) => h.esquinas.map((p) => p.y));
            const x0 = Math.max(0, Math.min(...xs)), x1 = Math.min(lienzo.width - 1, Math.max(...xs)), y0 = Math.max(0, Math.min(...ys)), y1 = Math.min(lienzo.height - 1, Math.max(...ys));
            return { ...f, blob: await recortar([{ x: x0, y: y0 }, { x: x1, y: y0 }, { x: x1, y: y1 }, { x: x0, y: y1 }]), nombre: conExtension(f.nombre, 'image/jpeg'), tipo: 'imagen' };
          }
          const salidas = [];
          for (let k = 0; k < lista.length; k++) {
            salidas.push({ ...f, blob: await recortar(lista[k].esquinas), nombre: conExtension(`${F.base(f.nombre)}-${nom('hoja')}${k + 1}.jpg`, 'image/jpeg'), tipo: 'imagen' });
          }
          return salidas;
        }
      }
      if (custos) hallazgo = Custos.combinar(custos, hallazgo);
      if (!hallazgo.encontrado) return o.sinHoja === 'quitar' ? null : f;
      // Un «documento» que ocupa casi toda la foto suele ser el borde de la foto misma (madera, una pared):
      // recortar un par de por ciento no aporta y no es motivo para quitarla. Pasa tal cual.
      if (areaCuadrilatero(hallazgo.esquinas) > 0.92 * areaFoto) return f;
      return { ...f, blob: await recortar(hallazgo.esquinas), nombre: conExtension(f.nombre, 'image/jpeg'), tipo: 'imagen' };
    },
  });

  // ---------- 3. Girar imagen ----------
  F.registrar({
    id: 'girar-imagen',
    icono: '🔄',
    nombre: { es: 'Girar o voltear imagen', en: 'Rotate or flip image' },
    descripcion: { es: 'Gira en pasos de 90° o voltea, sin perder calidad.', en: 'Rotates in 90° steps or flips, without losing quality.' },
    entra: ['imagen'], sale: 'imagen', hilo: true, forma: 'uno',
    opciones: [
      { id: 'giro', tipo: 'select', defecto: '90', etiqueta: { es: 'Girar', en: 'Rotate' },
        valores: [{ valor: '0', es: 'No girar', en: 'Do not rotate' }, { valor: '90', es: '90° a la derecha', en: '90° right' },
          { valor: '180', es: '180°', en: '180°' }, { valor: '270', es: '90° a la izquierda', en: '90° left' }] },
      { id: 'voltear', tipo: 'select', defecto: 'no', etiqueta: { es: 'Voltear', en: 'Flip' },
        valores: [{ valor: 'no', es: 'No voltear', en: 'Do not flip' }, { valor: 'h', es: 'Horizontal', en: 'Horizontal' }, { valor: 'v', es: 'Vertical', en: 'Vertical' }] },
    ],
    async preparar() { await js('girar-imagen.js'); },
    async ejecutar(f, o) {
      let lienzo = await lienzoDe(f.blob);
      if (o.giro !== '0') lienzo = GirarImagen.rotar(lienzo, Number(o.giro));
      if (o.voltear !== 'no') lienzo = GirarImagen.voltear(lienzo, o.voltear === 'h');
      const tipo = GirarImagen.formatoDeSalida(f.blob.type || 'image/png', false);
      return { ...f, blob: await aBlob(lienzo, tipo, 0.92), nombre: conExtension(f.nombre, tipo) };
    },
  });

  // ---------- 4. Comprimir imagen ----------
  F.registrar({
    id: 'comprimir-imagen',
    icono: '🗜️',
    nombre: { es: 'Comprimir imagen', en: 'Compress image' },
    descripcion: { es: 'Vuelve a guardar la imagen como JPG o WebP con la calidad elegida.', en: 'Saves the image again as JPG or WebP at the chosen quality.' },
    entra: ['imagen'], sale: 'imagen', hilo: true, forma: 'uno',
    opciones: [
      { id: 'calidad', tipo: 'numero', defecto: 70, min: 10, max: 95, paso: 5, etiqueta: { es: 'Calidad (%)', en: 'Quality (%)' } },
      { id: 'formato', tipo: 'select', defecto: 'image/jpeg', etiqueta: { es: 'Formato', en: 'Format' },
        valores: [{ valor: 'image/jpeg', es: 'JPG', en: 'JPG' }, { valor: 'image/webp', es: 'WebP', en: 'WebP' }] },
    ],
    async preparar() { await js('comprimir-imagen.js'); },
    async ejecutar(f, o) {
      const blob = await ComprimirImagen.comprimir(f.blob, { calidad: o.calidad / 100, formato: o.formato });
      return { ...f, blob, nombre: conExtension(f.nombre, blob.type) };
    },
  });

  // ---------- 5. Imagen a PDF (un PDF por imagen) ----------
  // Cuadro de los códigos leídos: una tabla JUSTO DEBAJO de la imagen, con aspecto de comentario (fondo amarillo
  // claro y borde), a todo el ancho. Una fila por código: tipo | contenido. Pedidos del usuario (2026-11-10): el
  // texto suelto al pie se leía mal, y el cuadro no debe tapar la imagen. En las páginas que miden lo que la imagen
  // («ajustar-*», «original») la página crece hacia abajo; en A4/Carta exactos el contenido se achica para dejarle
  // lugar y la hoja conserva su tamaño estándar. Con Helvetica si el texto entra en su juego de caracteres
  // (queda seleccionable); si trae algo que Helvetica no tiene (emoji, chino…), el texto se dibuja como imagen
  // sobre el mismo cuadro.
  const MAX_LINEAS = 10;
  const TITULO_CUADRO = { es: 'Códigos leídos', en: 'Codes read' };

  function partir(texto, ancho, medir) {
    const lineas = [];
    for (const parrafo of String(texto).split(/\r?\n/)) {
      let actual = '';
      for (const ch of parrafo) {   // por caracter: una URL larga no tiene espacios donde cortar
        if (actual && medir(actual + ch) > ancho) { lineas.push(actual); actual = ''; }
        actual += ch;
      }
      lineas.push(actual);
    }
    return lineas;
  }

  async function ponerCuadro(pdf, pagina, filas, tamano) {
    const { width: W, height: H } = pagina.getSize();
    const tam = Math.max(9, Math.min(16, W * 0.02));
    const pad = tam * 0.6, inter = tam * 1.3, margen = tam, anchoMax = W - 2 * margen;
    const titulo = TITULO_CUADRO[(window.idiomaActual && idiomaActual()) === 'en' ? 'en' : 'es'];
    const [normal, negrita] = await Promise.all([pdf.embedFont(PDFLib.StandardFonts.Helvetica), pdf.embedFont(PDFLib.StandardFonts.HelveticaBold)]);
    let comoTexto = true;
    try { [titulo, ...filas.flat()].forEach((x) => normal.encodeText(x)); } catch (e) { comoTexto = false; }
    const ctx = document.createElement('canvas').getContext('2d');
    const medirCon = (negr) => (comoTexto
      ? (x) => (negr ? negrita : normal).widthOfTextAtSize(x, tam)
      : (x) => { ctx.font = `${negr ? 'bold ' : ''}${tam}px sans-serif`; return ctx.measureText(x).width; });
    const medir = medirCon(false), medirN = medirCon(true);

    // Medidas: columna del tipo al ancho del más largo; la del contenido, lo que quede (partida en líneas).
    const col1 = Math.min(anchoMax * 0.35, Math.max(...filas.map((f) => medirN(f[0]))));
    const col2Max = anchoMax - col1 - 3 * pad;
    let quedan = MAX_LINEAS;
    const celdas = [];
    for (const [tipo, contenido] of filas) {
      if (quedan <= 0) break;
      let lineas = partir(contenido, col2Max, medir);
      if (lineas.length > quedan) { lineas = lineas.slice(0, quedan); lineas[quedan - 1] = lineas[quedan - 1].slice(0, -1) + '…'; }
      quedan -= lineas.length;
      celdas.push({ tipo: partir(tipo, col1, medirN)[0], lineas });
    }
    const anchoCaja = anchoMax;   // a todo el ancho: se lee como una tabla debajo de la imagen
    const altoTitulo = inter + pad;
    const altoFilas = celdas.map((c) => c.lineas.length * inter + pad);
    const altoCaja = altoTitulo + altoFilas.reduce((a, b) => a + b, 0) + pad * 0.5;
    // Lugar para la tabla debajo de la imagen (en PDF, y crece hacia arriba).
    const espacio = altoCaja + 2 * margen;
    let y0;
    if (tamano === 'a4' || tamano === 'carta') {
      // La página con la imagen entra achicada en una página nueva del mismo tamaño. No con scaleContent: lo que
      // se dibuja después cae en el mismo flujo de contenido, dentro de la transformación, y la tabla también se
      // achicaba y se corría encima de la imagen (visto en la prueba del 2026-11-10).
      const s = (H - espacio) / H;
      const incrustada = await pdf.embedPage(pagina);
      const indice = pdf.getPages().indexOf(pagina);
      const nueva = pdf.insertPage(indice + 1, [W, H]);
      nueva.drawPage(incrustada, { x: (W - W * s) / 2, y: espacio, xScale: s, yScale: s });
      pdf.removePage(indice);
      pagina = nueva;
      y0 = margen;
    } else {
      pagina.setMediaBox(0, -espacio, W, H + espacio);
      y0 = -espacio + margen;
    }
    const x0 = margen;

    pagina.drawRectangle({ x: x0, y: y0, width: anchoCaja, height: altoCaja, color: PDFLib.rgb(1, 0.98, 0.8), opacity: 0.86,
      borderColor: PDFLib.rgb(0.78, 0.66, 0.2), borderWidth: Math.max(0.6, tam * 0.06), borderOpacity: 0.95 });

    // Posiciones (desde arriba de la caja) de cada texto, para dibujarlos igual como texto o como imagen.
    const textos = [{ s: titulo, x: pad, yArriba: pad, negr: true }];
    const lineasSep = [];
    let y = altoTitulo;
    celdas.forEach((c, i) => {
      lineasSep.push(y);
      textos.push({ s: c.tipo, x: pad, yArriba: y + pad * 0.5, negr: true });
      c.lineas.forEach((l, k) => textos.push({ s: l, x: pad + col1 + pad, yArriba: y + pad * 0.5 + k * inter, negr: false }));
      y += altoFilas[i];
    });
    const arriba = y0 + altoCaja;
    const colorSep = PDFLib.rgb(0.78, 0.66, 0.2);
    lineasSep.forEach((yy) => pagina.drawLine({ start: { x: x0 + pad * 0.5, y: arriba - yy }, end: { x: x0 + anchoCaja - pad * 0.5, y: arriba - yy }, thickness: 0.5, color: colorSep, opacity: 0.6 }));
    const colorTexto = PDFLib.rgb(0.13, 0.13, 0.13);
    if (comoTexto) {
      textos.forEach((t) => pagina.drawText(t.s, { x: x0 + t.x, y: arriba - t.yArriba - tam * 0.95, size: tam, font: t.negr ? negrita : normal, color: colorTexto }));
      return;
    }
    const k = 3;   // el texto como imagen se dibuja a 3x para que se lea bien impreso; fondo transparente
    const c = document.createElement('canvas');
    c.width = Math.ceil(anchoCaja * k); c.height = Math.ceil(altoCaja * k);
    const g = c.getContext('2d');
    g.fillStyle = '#222'; g.textBaseline = 'top';
    textos.forEach((t) => { g.font = `${t.negr ? 'bold ' : ''}${tam * k}px sans-serif`; g.fillText(t.s, t.x * k, (t.yArriba + tam * 0.1) * k); });
    const png = await pdf.embedPng(new Uint8Array(await (await aBlob(c, 'image/png')).arrayBuffer()));
    pagina.drawImage(png, { x: x0, y: y0, width: anchoCaja, height: altoCaja });
  }

  F.registrar({
    id: 'imagen-a-pdf',
    icono: '🖼️',
    nombre: { es: 'Imagen a PDF', en: 'Image to PDF' },
    descripcion: { es: 'Un PDF por cada imagen. Si un paso anterior leyó un código, lo muestra en un cuadro debajo de la imagen.', en: 'One PDF per image. If an earlier step read a code, it shows it in a box below the image.' },
    entra: ['imagen'], sale: 'pdf', hilo: true, forma: 'uno',
    opciones: [
      { id: 'tamano', tipo: 'select', defecto: 'ajustar-a4', etiqueta: { es: 'Tamaño de página', en: 'Page size' },
        valores: [
          { valor: 'ajustar-a4', es: 'Ancho A4, alto según la imagen', en: 'A4 width, height to fit the image' },
          { valor: 'ajustar-carta', es: 'Ancho Carta, alto según la imagen', en: 'Letter width, height to fit the image' },
          { valor: 'a4', es: 'A4 (con márgenes)', en: 'A4 (with margins)' },
          { valor: 'carta', es: 'Carta (con márgenes)', en: 'Letter (with margins)' },
          { valor: 'original', es: 'Tamaño de la imagen', en: 'Image size' }] },
      { id: 'pie', tipo: 'casilla', defecto: true, etiqueta: { es: 'Mostrar los códigos leídos en un cuadro', en: 'Show the codes read in a box' } },
    ],
    async preparar() {
      await F.cargarScript(rutaVendor('pdf-lib/1.17.1/pdf-lib.min.js'));
      await js('miniaturas.js');
    },
    async ejecutar(f, o) {
      const pdf = await PDFLib.PDFDocument.create();
      agregarPaginaConImagen(pdf, await incrustarImagenEnPdf(pdf, f.blob), o.tamano);
      const codigos = f.datos.codigos || [];
      if (o.pie && codigos.length) {
        const nombre = (c) => (window.LeerCodigos ? LeerCodigos.nombreFormato(c.formato) : c.formato);
        await ponerCuadro(pdf, pdf.getPage(0), codigos.map((c) => [nombre(c), c.texto]), o.tamano);
      }
      if (codigos.length) pdf.setKeywords(codigos.map((c) => c.texto));
      const bytes = await pdf.save();
      return { ...f, blob: new Blob([bytes], { type: 'application/pdf' }), nombre: F.base(f.nombre) + '.pdf', tipo: 'pdf' };
    },
  });

  // ---------- 6. PDF a imágenes (una por página) ----------
  const fichaDeImagen = (f, img, nombre) => ({ ...f, datos: { ...f.datos }, blob: img.blob, tipo: 'imagen', nombre });
  F.registrar({
    id: 'pdf-a-imagenes',
    icono: '🖼️',
    nombre: { es: 'PDF a imágenes (cada página)', en: 'PDF to images (each page)' },
    descripcion: { es: 'Convierte cada página del PDF en una imagen; cada una sigue el flujo por su cuenta.', en: 'Turns each page of the PDF into an image; each one goes on through the flow on its own.' },
    entra: ['pdf'], sale: 'imagen', hilo: true, forma: 'abrir',
    opciones: [
      { id: 'escala', tipo: 'select', defecto: '2', etiqueta: { es: 'Resolución', en: 'Resolution' },
        valores: [{ valor: '1.5', es: 'Normal', en: 'Normal' }, { valor: '2', es: 'Alta', en: 'High' }, { valor: '3', es: 'Muy alta', en: 'Very high' }] },
      { id: 'formato', tipo: 'select', defecto: 'image/png', etiqueta: { es: 'Formato', en: 'Format' },
        valores: [{ valor: 'image/png', es: 'PNG', en: 'PNG' }, { valor: 'image/jpeg', es: 'JPG', en: 'JPG' }] },
    ],
    async preparar() { await js('pdfjs.js'); await js('pdf-a-imagenes.js'); },
    async ejecutar(f, o) {
      const paginas = await PdfAImagenes.renderizar(f.blob, { escala: Number(o.escala), formato: o.formato, calidad: 0.92 });
      const ext = o.formato === 'image/jpeg' ? '.jpg' : '.png', ancho = String(paginas.length).length;
      return paginas.map((p) => fichaDeImagen(f, p, `${F.base(f.nombre)}-${nom('pagina')}-${String(p.pagina).padStart(ancho, '0')}${ext}`));
    },
  });

  // ---------- 7. Extraer las imágenes incrustadas de un PDF ----------
  F.registrar({
    id: 'extraer-imagenes-pdf',
    icono: '🧩',
    nombre: { es: 'Extraer imágenes de PDF (incrustadas)', en: 'Extract images from PDF (embedded)' },
    descripcion: { es: 'Saca las imágenes que el PDF lleva adentro, sin el texto; cada una sigue el flujo por su cuenta.', en: 'Takes out the images the PDF carries inside, without the text; each one goes on through the flow on its own.' },
    entra: ['pdf'], sale: 'imagen', hilo: true, forma: 'abrir',
    opciones: [
      { id: 'sinImagenes', tipo: 'select', defecto: 'avisar', etiqueta: { es: 'Si el PDF no trae imágenes', en: 'If the PDF has no images' },
        valores: [{ valor: 'avisar', es: 'Avisar en el resumen', en: 'Report it in the summary' }, { valor: 'pagina', es: 'Usar cada página como imagen', en: 'Use each page as an image' }] },
    ],
    async preparar() { await js('pdfjs.js'); await js('pdf-extraer-imagenes.js'); await js('pdf-a-imagenes.js'); },
    async ejecutar(f, o) {
      const imagenes = await PdfExtraerImagenes.extraer(f.blob, {});
      if (imagenes.length) return imagenes.map((i) => fichaDeImagen(f, i, `${F.base(f.nombre)}-${i.nombre}`));
      if (o.sinImagenes === 'pagina') {
        const paginas = await PdfAImagenes.renderizar(f.blob, { escala: 2, formato: 'image/png', calidad: 0.92 });
        return paginas.map((p) => fichaDeImagen(f, p, `${F.base(f.nombre)}-${nom('pagina')}-${p.pagina}.png`));
      }
      return [];   // queda en «lo que no pasó» como quitado en este paso
    },
  });

  // ---------- 8. Unir PDF ----------
  F.registrar({
    id: 'unir-pdf',
    icono: '📎',
    nombre: { es: 'Unir en un solo PDF', en: 'Merge into one PDF' },
    descripcion: { es: 'Junta todos los PDF que llegan a este paso, en el orden de los archivos.', en: 'Joins every PDF that reaches this step, in the order of the files.' },
    entra: ['pdf'], sale: 'pdf', forma: 'juntar',
    opciones: [],
    async preparar() {
      await F.cargarScript(rutaVendor('pdf-lib/1.17.1/pdf-lib.min.js'));
      await js('pdf-unir.js');
    },
    async ejecutar(fichas) {
      const bytes = await PdfUnir.unir(fichas.map((f) => f.blob));
      const codigos = fichas.flatMap((f) => f.datos.codigos || []);
      return { nombre: `${nom('unido')}.pdf`, blob: new Blob([bytes], { type: 'application/pdf' }), tipo: 'pdf', datos: codigos.length ? { codigos } : {}, origen: `${nom('unido')}.pdf` };
    },
  });

  // ================= Etapa 2 =================
  const PDF_LIB = () => F.cargarScript(rutaVendor('pdf-lib/1.17.1/pdf-lib.min.js'));
  // Las piezas que miran archivo.name o archivo.type reciben un File con el nombre y el tipo de la ficha.
  const comoArchivo = (f, tipo) => new File([f.blob], f.nombre, { type: tipo || f.blob.type || '' });
  const fichaPdf = (f, bytes) => ({ ...f, blob: new Blob([bytes], { type: 'application/pdf' }), nombre: F.base(f.nombre) + '.pdf', tipo: 'pdf' });
  const MAX_TEXTO = 200000;   // lo que se guarda del texto de un archivo en su ficha (datos.texto)
  const fichaTexto = (f, texto) => ({ ...f, blob: new Blob([texto], { type: 'text/plain;charset=utf-8' }), nombre: F.base(f.nombre) + '.txt', tipo: 'texto' });
  const SEPARADOR_PAGINA = { es: '\n\n--- Página siguiente ---\n\n', en: '\n\n--- Next page ---\n\n' };   // como en ocr-pdf y pdf-texto
  const separador = () => SEPARADOR_PAGINA[(window.idiomaActual && idiomaActual()) === 'en' ? 'en' : 'es'];

  // ---------- 9. Documento a PDF ----------
  F.registrar({
    id: 'documento-a-pdf',
    icono: '📑',
    nombre: { es: 'Documento a PDF', en: 'Document to PDF' },
    descripcion: { es: 'Pasa Word, Excel, CSV, PowerPoint, EPUB, Markdown o texto a PDF, con los mismos motores que Unir PDF.', en: 'Turns Word, Excel, CSV, PowerPoint, EPUB, Markdown or text into PDF, with the same engines as Merge PDF.' },
    entra: ['documento', 'texto'], sale: 'pdf', forma: 'uno',
    opciones: [],
    async preparar() { await PDF_LIB(); },   // archivo-a-pdf.js ya está en la página; cada formato trae su motor al usarse
    async ejecutar(f) {
      return fichaPdf(f, await ArchivoAPdf.convertir(comoArchivo(f)));
    },
  });

  // ---------- 10 y 11. OCR (PDF buscable o texto) ----------
  const IDIOMAS_OCR = [
    { valor: 'spa+eng', es: 'Español e inglés', en: 'Spanish and English' },
    { valor: 'spa', es: 'Español', en: 'Spanish' },
    { valor: 'eng', es: 'Inglés', en: 'English' },
    { valor: 'por', es: 'Portugués', en: 'Portuguese' },
    { valor: 'fra', es: 'Francés', en: 'French' },
    { valor: 'deu', es: 'Alemán', en: 'German' },
    { valor: 'ita', es: 'Italiano', en: 'Italian' },
    { valor: 'nld', es: 'Neerlandés', en: 'Dutch' },
    { valor: 'swe', es: 'Sueco', en: 'Swedish' },
    { valor: 'dan', es: 'Danés', en: 'Danish' },
    { valor: 'nor', es: 'Noruego', en: 'Norwegian' },
    { valor: 'fin', es: 'Finés', en: 'Finnish' },
    { valor: 'pol', es: 'Polaco', en: 'Polish' },
    { valor: 'ces', es: 'Checo', en: 'Czech' },
    { valor: 'slk', es: 'Eslovaco', en: 'Slovak' },
    { valor: 'hun', es: 'Húngaro', en: 'Hungarian' },
    { valor: 'ron', es: 'Rumano', en: 'Romanian' },
    { valor: 'tur', es: 'Turco', en: 'Turkish' },
    { valor: 'cat', es: 'Catalán', en: 'Catalan' },
    { valor: 'hrv', es: 'Croata', en: 'Croatian' },
    { valor: 'slv', es: 'Esloveno', en: 'Slovenian' },
    { valor: 'lit', es: 'Lituano', en: 'Lithuanian' },
    { valor: 'lav', es: 'Letón', en: 'Latvian' },
    { valor: 'est', es: 'Estonio', en: 'Estonian' },
    { valor: 'chi_sim', es: 'Chino simplificado', en: 'Simplified Chinese' },
    { valor: 'jpn', es: 'Japonés', en: 'Japanese' },
    { valor: 'kor', es: 'Coreano', en: 'Korean' },
    { valor: 'rus', es: 'Ruso', en: 'Russian' },
    { valor: 'ukr', es: 'Ucraniano', en: 'Ukrainian' },
    { valor: 'bel', es: 'Bielorruso', en: 'Belarusian' },
    { valor: 'bul', es: 'Búlgaro', en: 'Bulgarian' },
    { valor: 'srp', es: 'Serbio (cirílico)', en: 'Serbian (Cyrillic)' },
    { valor: 'mkd', es: 'Macedonio', en: 'Macedonian' },
  ];
  const OPCIONES_OCR = [
    { id: 'idiomas', tipo: 'select', defecto: 'spa+eng', etiqueta: { es: 'Idioma del texto', en: 'Text language' }, valores: IDIOMAS_OCR },
    { id: 'enderezar', tipo: 'casilla', defecto: true, etiqueta: { es: 'Enderezar páginas torcidas', en: 'Straighten tilted pages' } },
    { id: 'esfuerzo', tipo: 'select', defecto: 'normal', etiqueta: { es: 'Esfuerzo', en: 'Effort' },
      valores: [{ valor: 'normal', es: 'Normal', en: 'Normal' }, { valor: 'alto', es: 'Alto (párrafos y títulos, con IA)', en: 'High (paragraphs and titles, with AI)' }] },   // alto suma Dispositor: el texto sale por párrafos
  ];
  // Varios archivos a la vez (simultaneos): todos comparten el mismo lector de Librarius (ocr-librarius.js pone las páginas en fila y
  // reparte cada una entre sus hilos), así que el tope solo limita cuántos archivos se abren y se dibujan juntos (la memoria).
  // Los flujos guardados con las opciones viejas «motor» o «preproceso» siguen andando: Flujos descarta las opciones que no existen.
  const OCR_SIMULTANEOS = () => {
    const nucleos = navigator.hardwareConcurrency || 2;
    const movil = navigator.userAgentData ? navigator.userAgentData.mobile : /Mobi|Android|iPhone|iPad/i.test(navigator.userAgent);
    return movil ? 1 : Math.max(1, Math.min(4, Math.floor(nucleos / 2)));
  };
  const motoresOcr = new Map();   // idiomas (+ «+estructura» con esfuerzo alto) -> Promise<lector>, compartido por los dos módulos y por todos los archivos de una ejecución
  async function conMotorOcr(idiomas, estructura, fn) {
    const llave = idiomas + (estructura ? '+estructura' : '');
    if (!motoresOcr.has(llave)) {
      const p = Ocr.crearWorker(idiomas.split('+'), { estructura });
      motoresOcr.set(llave, p);
      p.catch(() => motoresOcr.delete(llave));      // no se reusa uno que no arrancó
    }
    return fn(await motoresOcr.get(llave));
  }
  async function cerrarMotoresOcr() {
    const lista = [...motoresOcr.values()];
    motoresOcr.clear();
    for (const p of lista) { try { await (await p).terminate(); } catch (e) { /* ya cerrado */ } }
  }
  function reconocer(f, o) {
    return conMotorOcr(o.idiomas, o.esfuerzo === 'alto', async (worker) => {
      const pdf = await PDFLib.PDFDocument.create();
      const textos = [];
      // De a una página: las de un PDF largo, todas dibujadas a la vez, no entran en la memoria.
      await Ocr.recorrerPaginas(comoArchivo(f, f.tipo === 'pdf' ? 'application/pdf' : undefined), o.enderezar, async (pagina) => {
        textos.push(await Ocr.agregarPagina(pdf, worker, pagina));
      });
      return { pdf, texto: textos.join(separador()) };
    });
  }
  const prepararOcr = async () => {
    await PDF_LIB();
    await js('pdfjs.js');
    await js('ocr-librarius.js?v=20');   // versión: ver ocr-librarius.js
    await js('ocr.js?v=3');
  };
  F.registrar({
    id: 'ocr-pdf',
    icono: '🔤',
    nombre: { es: 'OCR: PDF con texto buscable', en: 'OCR: searchable PDF' },
    descripcion: { es: 'Reconoce el texto de fotos y escaneos y entrega un PDF igual al original donde se puede buscar y copiar.', en: 'Recognizes the text in photos and scans and gives back a PDF that looks the same but can be searched and copied.' },
    entra: ['imagen', 'pdf'], sale: 'pdf', forma: 'uno',
    opciones: OPCIONES_OCR,
    preparar: prepararOcr,
    terminar: cerrarMotoresOcr,
    simultaneos: OCR_SIMULTANEOS,
    async ejecutar(f, o) {
      const { pdf, texto } = await reconocer(f, o);
      return { ...fichaPdf(f, await pdf.save()), datos: { ...f.datos, texto: texto.slice(0, MAX_TEXTO) } };   // el texto sigue en la ficha: «Clasificar» y las condiciones lo leen
    },
  });
  F.registrar({
    id: 'ocr-texto',
    icono: '🔤',
    nombre: { es: 'OCR: sacar el texto (.txt)', en: 'OCR: get the text (.txt)' },
    descripcion: { es: 'Reconoce el texto de fotos y escaneos y lo guarda en un archivo de texto.', en: 'Recognizes the text in photos and scans and saves it as a text file.' },
    entra: ['imagen', 'pdf'], sale: 'texto', forma: 'uno',
    opciones: OPCIONES_OCR,
    preparar: prepararOcr,
    terminar: cerrarMotoresOcr,
    simultaneos: OCR_SIMULTANEOS,
    async ejecutar(f, o) {
      const { texto } = await reconocer(f, o);
      return { ...fichaTexto(f, texto), datos: { ...f.datos, texto: texto.slice(0, MAX_TEXTO) } };
    },
  });

  // ---------- 12. PDF a texto ----------
  F.registrar({
    id: 'pdf-a-texto',
    icono: '📝',
    nombre: { es: 'PDF a texto (.txt)', en: 'PDF to text (.txt)' },
    descripcion: { es: 'Saca el texto que el PDF ya trae, con sus párrafos y tablas. Para escaneos, usá el OCR.', en: 'Takes out the text the PDF already has, with its paragraphs and tables. For scans, use OCR.' },
    entra: ['pdf'], sale: 'texto', hilo: true, forma: 'uno',
    opciones: [
      { id: 'sinTexto', tipo: 'select', defecto: 'dejar', etiqueta: { es: 'Si el PDF no tiene texto (escaneo)', en: 'If the PDF has no text (scan)' },
        valores: [{ valor: 'dejar', es: 'Dejar el .txt vacío', en: 'Keep the empty .txt' }, { valor: 'quitar', es: 'Quitarlo del flujo', en: 'Drop it from the flow' }] },
    ],
    async preparar() { await PDF_LIB(); await js('pdfjs.js'); await js('tablas-texto.js'); await js('pdf-texto.js'); },
    async ejecutar(f, o) {
      const { texto, sinTexto } = await textoDePdf(f.blob, separador());
      if (sinTexto && o.sinTexto === 'quitar') return null;
      return fichaTexto(f, texto);
    },
  });

  // ---------- 13. Redimensionar imagen ----------
  F.registrar({
    id: 'redimensionar-imagen',
    icono: '📐',
    nombre: { es: 'Redimensionar imagen', en: 'Resize image' },
    descripcion: { es: 'Cambia el tamaño manteniendo la proporción: por el lado más largo, por el ancho o en porcentaje.', en: 'Changes the size keeping the proportions: by the longest side, by the width or by a percentage.' },
    entra: ['imagen'], sale: 'imagen', hilo: true, forma: 'uno',
    opciones: [
      { id: 'medida', tipo: 'select', defecto: 'lado', etiqueta: { es: 'Medida', en: 'Measure' },
        valores: [{ valor: 'lado', es: 'Lado más largo (px)', en: 'Longest side (px)' }, { valor: 'ancho', es: 'Ancho (px)', en: 'Width (px)' },
          { valor: 'porcentaje', es: 'Porcentaje (%)', en: 'Percentage (%)' }] },
      { id: 'valor', tipo: 'numero', defecto: 1600, min: 1, max: 8000, etiqueta: { es: 'Valor', en: 'Value' } },
      { id: 'agrandar', tipo: 'casilla', defecto: false, etiqueta: { es: 'Agrandar también las imágenes más chicas', en: 'Also enlarge smaller images' } },
      { id: 'suavizado', tipo: 'select', defecto: 'suave', etiqueta: { es: 'Calidad', en: 'Quality' },
        valores: [{ valor: 'suave', es: 'Suave (recomendado)', en: 'Smooth (recommended)' }, { valor: 'nitido', es: 'Nítido (pixel art)', en: 'Sharp (pixel art)' }] },
    ],
    async preparar() { await js('imagen-basica.js'); },
    async ejecutar(f, o) {
      const mapa = await createImageBitmap(f.blob);   // aplica la orientación EXIF de las fotos de celular
      try {
        const w = mapa.width, h = mapa.height;
        let escala = o.medida === 'porcentaje' ? o.valor / 100 : o.medida === 'ancho' ? o.valor / w : o.valor / Math.max(w, h);
        if (!o.agrandar) escala = Math.min(1, escala);
        const ancho = Math.max(1, Math.round(w * escala)), alto = Math.max(1, Math.round(h * escala));
        if (ancho === w && alto === h) return f;
        if (ancho > ImagenBasica.LIMITE_DIMENSION_PX || alto > ImagenBasica.LIMITE_DIMENSION_PX || ancho * alto > ImagenBasica.LIMITE_MEGAPIXELES * 1e6) {
          throw new Error(`${ancho}×${alto} px`);
        }
        const lienzo = ImagenBasica.escalar(mapa, w, h, ancho, alto, o.suavizado);
        const tipo = ImagenBasica.formatoDeSalida(f.blob.type);
        return { ...f, blob: await aBlob(lienzo, tipo, 0.92), nombre: conExtension(f.nombre, tipo) };
      } finally { mapa.close(); }
    },
  });

  // ---------- 14. Convertir formato de imagen ----------
  F.registrar({
    id: 'convertir-imagen',
    icono: '🔁',
    nombre: { es: 'Convertir formato de imagen', en: 'Convert image format' },
    descripcion: { es: 'Guarda la imagen como PNG, JPG o WebP. En JPG lo transparente queda blanco.', en: 'Saves the image as PNG, JPG or WebP. In JPG, transparent areas turn white.' },
    entra: ['imagen'], sale: 'imagen', hilo: true, forma: 'uno',
    opciones: [
      { id: 'formato', tipo: 'select', defecto: 'image/jpeg', etiqueta: { es: 'Formato', en: 'Format' },
        valores: [{ valor: 'image/png', es: 'PNG', en: 'PNG' }, { valor: 'image/jpeg', es: 'JPG', en: 'JPG' }, { valor: 'image/webp', es: 'WebP', en: 'WebP' }] },
      { id: 'calidad', tipo: 'numero', defecto: 85, min: 10, max: 100, paso: 5, etiqueta: { es: 'Calidad JPG/WebP (%)', en: 'JPG/WebP quality (%)' } },
    ],
    async preparar() { await js('imagen-basica.js'); },
    async ejecutar(f, o) {
      const mapa = await createImageBitmap(f.blob);
      try {
        const blob = await ImagenBasica.convertir(mapa, o.formato, o.calidad / 100);
        if (!blob) throw new Error('toBlob');
        return { ...f, blob, nombre: conExtension(f.nombre, blob.type) };   // si el navegador no sabe WebP, sale PNG
      } finally { mapa.close(); }
    },
  });

  // ---------- 15. Quitar metadatos (EXIF) ----------
  F.registrar({
    id: 'quitar-metadatos',
    icono: '🧹',
    nombre: { es: 'Quitar metadatos EXIF', en: 'Remove EXIF metadata' },
    descripcion: { es: 'Saca cámara, fecha y ubicación GPS. Un JPG derecho queda idéntico, sin recomprimir.', en: 'Removes camera, date and GPS location. An upright JPG stays identical, without recompressing.' },
    entra: ['imagen'], sale: 'imagen', hilo: true, forma: 'uno',
    opciones: [],
    async preparar() { await js('imagen-basica.js'); },
    async ejecutar(f) {
      const archivo = comoArchivo(f);
      const mapa = await createImageBitmap(f.blob);   // con la orientación ya aplicada, por si hay que redibujar
      try {
        const blob = await ImagenBasica.quitarMetadatos(archivo, mapa);
        return { ...f, blob, nombre: conExtension(f.nombre, blob.type) };
      } finally { mapa.close(); }
    },
  });

  // ---------- 16 a 19. Retoques de PDF ----------
  const abrirPdfLib = async (f) => PDFLib.PDFDocument.load(await f.blob.arrayBuffer());
  const prepararRetoques = async () => { await PDF_LIB(); await js('miniaturas.js'); await js('pdf-retoques.js'); };

  F.registrar({
    id: 'rotar-pdf',
    icono: '↻',
    nombre: { es: 'Rotar PDF', en: 'Rotate PDF' },
    descripcion: { es: 'Gira todas las páginas.', en: 'Rotates every page.' },
    entra: ['pdf'], sale: 'pdf', hilo: true, forma: 'uno',
    opciones: [
      { id: 'grados', tipo: 'select', defecto: '90', etiqueta: { es: 'Girar', en: 'Rotate' },
        valores: [{ valor: '90', es: '90° a la derecha', en: '90° right' }, { valor: '180', es: '180°', en: '180°' }, { valor: '270', es: '90° a la izquierda', en: '90° left' }] },
    ],
    preparar: prepararRetoques,
    async ejecutar(f, o) {
      const pdf = await abrirPdfLib(f);
      PdfRetoques.rotar(pdf, Number(o.grados));
      return fichaPdf(f, await pdf.save());
    },
  });

  F.registrar({
    id: 'comprimir-pdf',
    icono: '🗜️',
    nombre: { es: 'Comprimir PDF', en: 'Compress PDF' },
    descripcion: { es: 'Recomprime las fotos a color del PDF; el texto no cambia. Si no baja de peso, queda el original.', en: 'Recompresses the color photos in the PDF; the text does not change. If it does not get lighter, the original stays.' },
    entra: ['pdf'], sale: 'pdf', hilo: true, forma: 'uno',
    opciones: [
      { id: 'calidad', tipo: 'numero', defecto: 65, min: 20, max: 90, paso: 5, etiqueta: { es: 'Calidad de las fotos (%)', en: 'Photo quality (%)' } },
      { id: 'ladoMaximo', tipo: 'select', defecto: '1600', etiqueta: { es: 'Tamaño de las fotos', en: 'Photo size' },
        valores: [{ valor: '0', es: 'Sin reducir', en: 'Do not reduce' }, { valor: '2500', es: 'Hasta 2500 px (impresión)', en: 'Up to 2500 px (print)' },
          { valor: '1600', es: 'Hasta 1600 px (pantalla)', en: 'Up to 1600 px (screen)' }, { valor: '1000', es: 'Hasta 1000 px (lo más liviano)', en: 'Up to 1000 px (lightest)' }] },
    ],
    preparar: prepararRetoques,
    async ejecutar(f, o) {
      const { bytes } = await PdfRetoques.optimizar(await f.blob.arrayBuffer(), { calidad: o.calidad / 100, ladoMaximo: Number(o.ladoMaximo) });
      return fichaPdf(f, bytes);
    },
  });

  F.registrar({
    id: 'numerar-pdf',
    icono: '#️⃣',
    nombre: { es: 'Numerar páginas', en: 'Number pages' },
    descripcion: { es: 'Agrega el número de página en la esquina elegida.', en: 'Adds the page number in the chosen corner.' },
    entra: ['pdf'], sale: 'pdf', hilo: true, forma: 'uno',
    opciones: [
      { id: 'posicion', tipo: 'select', defecto: 'bottom-center', etiqueta: { es: 'Posición', en: 'Position' },
        valores: [
          { valor: 'bottom-right', es: 'Abajo a la derecha', en: 'Bottom right' }, { valor: 'bottom-center', es: 'Abajo al centro', en: 'Bottom center' },
          { valor: 'bottom-left', es: 'Abajo a la izquierda', en: 'Bottom left' }, { valor: 'top-right', es: 'Arriba a la derecha', en: 'Top right' },
          { valor: 'top-center', es: 'Arriba al centro', en: 'Top center' }, { valor: 'top-left', es: 'Arriba a la izquierda', en: 'Top left' }] },
      { id: 'inicio', tipo: 'numero', defecto: 1, min: 1, max: 99999, etiqueta: { es: 'Empezar en', en: 'Start at' } },
    ],
    preparar: prepararRetoques,
    async ejecutar(f, o) {
      const pdf = await abrirPdfLib(f);
      await PdfRetoques.numerar(pdf, { inicio: o.inicio, posicion: o.posicion });
      return fichaPdf(f, await pdf.save());
    },
  });

  F.registrar({
    id: 'marca-agua-pdf',
    icono: '💧',
    nombre: { es: 'Marca de agua en PDF', en: 'Watermark on PDF' },
    descripcion: { es: 'Escribe un texto en diagonal y semitransparente sobre cada página.', en: 'Writes a diagonal, semi-transparent text over every page.' },
    entra: ['pdf'], sale: 'pdf', hilo: true, forma: 'uno',
    opciones: [
      { id: 'texto', tipo: 'texto', defecto: 'CONFIDENCIAL', max: 80, etiqueta: { es: 'Texto', en: 'Text' } },
      { id: 'tamano', tipo: 'numero', defecto: 60, min: 20, max: 150, etiqueta: { es: 'Tamaño máximo de letra', en: 'Maximum font size' } },
      { id: 'opacidad', tipo: 'numero', defecto: 15, min: 5, max: 50, etiqueta: { es: 'Opacidad (%)', en: 'Opacity (%)' } },
      { id: 'repeticiones', tipo: 'numero', defecto: 1, min: 1, max: 20, etiqueta: { es: 'Repeticiones por página', en: 'Copies per page' } },
    ],
    preparar: prepararRetoques,
    async ejecutar(f, o) {
      const pdf = await abrirPdfLib(f);
      await PdfRetoques.marcaDeAgua(pdf, { texto: o.texto, tamanoMaximo: o.tamano, opacidad: o.opacidad / 100, repeticiones: o.repeticiones });
      return fichaPdf(f, await pdf.save());
    },
  });

  // ================= Etapa 3 =================
  const enIdioma = (textos) => textos[(window.idiomaActual && idiomaActual()) === 'en' ? 'en' : 'es'];
  const fallo = (textos) => new Error(enIdioma(textos));
  const abrirPdfLibSinMetadatos = async (f) => PDFLib.PDFDocument.load(await f.blob.arrayBuffer(), { updateMetadata: false });

  // ---------- 20. PDF ↔ PDF/A ----------
  F.registrar({
    id: 'pdf-a-pdfa',
    icono: '🗄️',
    nombre: { es: 'PDF a PDF/A (archivo)', en: 'PDF to PDF/A (archiving)' },
    descripcion: { es: 'Marca el PDF como PDF/A para guardarlo a largo plazo, o le quita esa marca.', en: 'Marks the PDF as PDF/A for long-term storage, or removes that mark.' },
    entra: ['pdf'], sale: 'pdf', hilo: true, forma: 'uno',
    opciones: [
      { id: 'accion', tipo: 'select', defecto: 'agregar', etiqueta: { es: 'Qué hacer', en: 'What to do' },
        valores: [{ valor: 'agregar', es: 'Pasar a PDF/A', en: 'Turn into PDF/A' }, { valor: 'quitar', es: 'Quitar la marca PDF/A', en: 'Remove the PDF/A mark' }] },
      { id: 'parte', tipo: 'select', defecto: '2', etiqueta: { es: 'Versión', en: 'Version' },
        valores: [{ valor: '1', es: 'PDF/A-1 (la más estricta)', en: 'PDF/A-1 (strictest)' }, { valor: '2', es: 'PDF/A-2 (recomendada)', en: 'PDF/A-2 (recommended)' },
          { valor: '3', es: 'PDF/A-3 (permite adjuntos)', en: 'PDF/A-3 (allows attachments)' }] },
    ],
    async preparar() { await PDF_LIB(); await js('pdfa.js'); },
    async ejecutar(f, o) {
      const pdf = await abrirPdfLibSinMetadatos(f);
      if (o.accion === 'agregar') await agregarConformidadPdfA(pdf, { parte: o.parte, nivel: 'B' });
      else quitarConformidadPdfA(pdf);
      return fichaPdf(f, await pdf.save());
    },
  });

  // ---------- 21 a 23. Extraer páginas, dividir, metadatos ----------
  F.registrar({
    id: 'extraer-paginas',
    icono: '✂️',
    nombre: { es: 'Extraer páginas de PDF', en: 'Extract PDF pages' },
    descripcion: { es: 'Deja solo las páginas indicadas, en ese orden (por ejemplo 1-3, 5).', en: 'Keeps only the pages given, in that order (for example 1-3, 5).' },
    entra: ['pdf'], sale: 'pdf', hilo: true, forma: 'uno',
    opciones: [{ id: 'rango', tipo: 'texto', defecto: '1', max: 200, etiqueta: { es: 'Páginas', en: 'Pages' } }],
    preparar: prepararRetoques,
    async ejecutar(f, o) {
      const pdf = await abrirPdfLib(f);
      let indices;
      try {
        indices = PdfRetoques.indicesDeRango(o.rango, pdf.getPageCount());
      } catch (e) {
        if (e.codigo === 'rango') throw fallo({ es: `«${e.trozo}» no existe: el PDF tiene ${e.max} páginas`, en: `“${e.trozo}” does not exist: the PDF has ${e.max} pages` });
        if (e.codigo) throw fallo({ es: `no entiendo las páginas «${o.rango}» (ejemplo: 1-3, 5)`, en: `cannot read the pages “${o.rango}” (example: 1-3, 5)` });
        throw e;
      }
      return fichaPdf(f, await (await PdfRetoques.extraerPaginas(pdf, indices)).save());
    },
  });

  F.registrar({
    id: 'dividir-pdf',
    icono: '📄',
    nombre: { es: 'Dividir PDF (un PDF por página)', en: 'Split PDF (one PDF per page)' },
    descripcion: { es: 'Separa cada página en su propio PDF; cada una sigue el flujo por su cuenta.', en: 'Puts each page in its own PDF; each one goes on through the flow on its own.' },
    entra: ['pdf'], sale: 'pdf', hilo: true, forma: 'abrir',
    opciones: [],
    preparar: prepararRetoques,
    async ejecutar(f) {
      const partes = await PdfRetoques.dividir(await abrirPdfLib(f));
      const ancho = String(partes.length).length;
      return partes.map((bytes, i) => ({ ...fichaPdf(f, bytes), datos: { ...f.datos }, nombre: `${F.base(f.nombre)}-${nom('pagina')}-${String(i + 1).padStart(ancho, '0')}.pdf` }));
    },
  });

  F.registrar({
    id: 'metadatos-pdf',
    icono: '🏷️',
    nombre: { es: 'Metadatos del PDF', en: 'PDF metadata' },
    descripcion: { es: 'Pone título, autor, asunto o palabras clave. Un campo vacío deja lo que el PDF ya tenía.', en: 'Sets title, author, subject or keywords. An empty field keeps what the PDF already had.' },
    entra: ['pdf'], sale: 'pdf', hilo: true, forma: 'uno',
    opciones: [
      { id: 'titulo', tipo: 'texto', defecto: '', max: 200, etiqueta: { es: 'Título', en: 'Title' } },
      { id: 'autor', tipo: 'texto', defecto: '', max: 200, etiqueta: { es: 'Autor', en: 'Author' } },
      { id: 'asunto', tipo: 'texto', defecto: '', max: 200, etiqueta: { es: 'Asunto', en: 'Subject' } },
      { id: 'palabras', tipo: 'texto', defecto: '', max: 200, etiqueta: { es: 'Palabras clave', en: 'Keywords' } },
    ],
    preparar: prepararRetoques,
    async ejecutar(f, o) {
      const pdf = await abrirPdfLibSinMetadatos(f);
      const campos = {};
      for (const k of ['titulo', 'autor', 'asunto', 'palabras']) if (o[k].trim()) campos[k] = o[k].trim();
      PdfRetoques.ponerMetadatos(pdf, campos);
      return fichaPdf(f, await pdf.save());
    },
  });

  // ---------- 24. PowerPoint a imágenes ----------
  F.registrar({
    id: 'powerpoint-a-imagenes',
    icono: '🖼️',
    nombre: { es: 'PowerPoint a imágenes', en: 'PowerPoint to images' },
    descripcion: { es: 'Dibuja cada diapositiva como imagen PNG; cada una sigue el flujo por su cuenta.', en: 'Draws each slide as a PNG image; each one goes on through the flow on its own.' },
    entra: ['documento'], sale: 'imagen', forma: 'abrir',
    opciones: [],
    async preparar() { await PDF_LIB(); await ArchivoAPdf.preparar('powerpoint'); },
    async ejecutar(f) {
      const archivo = comoArchivo(f);
      if (ArchivoAPdf.formatoDe(archivo) !== 'powerpoint') throw fallo({ es: 'no es una presentación (.pptx, .ppt u .odp)', en: 'not a presentation (.pptx, .ppt or .odp)' });
      const imagenes = await renderizarDiapositivasComoImagenes(archivo, document.createElement('canvas'), null, { conImagenes: true });
      const ancho = String(imagenes.length).length;
      return imagenes.map((img, i) => {
        if (img.url) URL.revokeObjectURL(img.url);
        return { ...f, datos: { ...f.datos }, blob: img.png, tipo: 'imagen', nombre: `${F.base(f.nombre)}-${nom('diapositiva')}-${String(i + 1).padStart(ancho, '0')}.png` };
      });
    },
  });

  // ---------- 25. Extraer las imágenes de un documento ----------
  // Solo las que el navegador sabe abrir: EMF, WMF, TIFF o SVG no podrían seguir por los pasos de imagen.
  const TIPO_POR_EXTENSION = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jfif: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' };
  F.registrar({
    id: 'extraer-imagenes-documento',
    icono: '🧩',
    nombre: { es: 'Extraer imágenes de documentos', en: 'Extract images from documents' },
    descripcion: { es: 'Saca las fotos que llevan adentro un Word, Excel, PowerPoint o EPUB; cada una sigue el flujo por su cuenta.', en: 'Takes out the pictures inside a Word, Excel, PowerPoint or EPUB file; each one goes on through the flow on its own.' },
    entra: ['documento'], sale: 'imagen', hilo: true, forma: 'abrir',
    opciones: [],
    async preparar() { await js('zip-propio.js'); await js('formatos-word.js'); await js('formatos-powerpoint.js'); await js('extraer-medios-zip.js'); },
    async ejecutar(f) {
      let imagenes;
      try {
        imagenes = await imagenesDeDocumento(comoArchivo(f));
      } catch (e) {
        if (e.codigo === 'formato') throw fallo({ es: 'no es un Word, Excel, PowerPoint ni EPUB', en: 'not a Word, Excel, PowerPoint or EPUB file' });
        throw e;
      }
      return imagenes
        .map((i) => ({ i, tipo: TIPO_POR_EXTENSION[((/\.([^.]+)$/.exec(i.nombre) || [])[1] || '').toLowerCase()] }))
        .filter((x) => x.tipo)
        .map(({ i, tipo }) => ({ ...f, datos: { ...f.datos }, blob: new Blob([i.blob], { type: tipo }), tipo: 'imagen', nombre: `${F.base(f.nombre)}-${i.nombre}` }));
    },
  });

  // ---------- 26 a 28. Marca de agua, borde y esquinas de imagen ----------
  const POSICIONES = [
    { valor: 'repartida', es: 'Repartida por toda la imagen', en: 'Spread over the whole image' },
    { valor: 'arriba-izquierda', es: 'Arriba a la izquierda', en: 'Top left' }, { valor: 'arriba-centro', es: 'Arriba al centro', en: 'Top center' },
    { valor: 'arriba-derecha', es: 'Arriba a la derecha', en: 'Top right' }, { valor: 'centro-izquierda', es: 'Al centro a la izquierda', en: 'Middle left' },
    { valor: 'centro-centro', es: 'En el centro', en: 'Center' }, { valor: 'centro-derecha', es: 'Al centro a la derecha', en: 'Middle right' },
    { valor: 'abajo-izquierda', es: 'Abajo a la izquierda', en: 'Bottom left' }, { valor: 'abajo-centro', es: 'Abajo al centro', en: 'Bottom center' },
    { valor: 'abajo-derecha', es: 'Abajo a la derecha', en: 'Bottom right' },
  ];
  // Dibuja en un lienzo nuevo con `dibujar(lienzo, mapa)` y guarda en el formato de la imagen (o el pedido).
  async function retocarImagen(f, dibujar, tipoFijo) {
    const mapa = await createImageBitmap(f.blob);   // aplica la orientación EXIF de las fotos de celular
    try {
      const lienzo = document.createElement('canvas');
      dibujar(lienzo, mapa);
      const tipo = tipoFijo || ImagenBasica.formatoDeSalida(f.blob.type);
      return { ...f, blob: await aBlob(lienzo, tipo, 0.92), nombre: conExtension(f.nombre, tipo) };
    } finally { mapa.close(); }
  }

  F.registrar({
    id: 'marca-agua-imagen',
    icono: '💧',
    nombre: { es: 'Marca de agua en imagen', en: 'Watermark on image' },
    descripcion: { es: 'Escribe un texto semitransparente sobre la imagen, en una posición o repartido.', en: 'Writes a semi-transparent text over the image, in one place or spread out.' },
    entra: ['imagen'], sale: 'imagen', hilo: true, forma: 'uno',
    opciones: [
      { id: 'texto', tipo: 'texto', defecto: 'CONFIDENCIAL', max: 80, etiqueta: { es: 'Texto', en: 'Text' } },
      { id: 'posicion', tipo: 'select', defecto: 'centro-centro', etiqueta: { es: 'Posición', en: 'Position' }, valores: POSICIONES },
      { id: 'repeticiones', tipo: 'numero', defecto: 6, min: 1, max: 20, etiqueta: { es: 'Repeticiones (si va repartida)', en: 'Copies (when spread out)' } },
      { id: 'tamano', tipo: 'numero', defecto: 60, min: 20, max: 150, etiqueta: { es: 'Tamaño de letra', en: 'Font size' } },
      { id: 'opacidad', tipo: 'numero', defecto: 30, min: 5, max: 100, etiqueta: { es: 'Opacidad (%)', en: 'Opacity (%)' } },
      { id: 'angulo', tipo: 'numero', defecto: -45, min: -90, max: 90, etiqueta: { es: 'Ángulo (°)', en: 'Angle (°)' } },
    ],
    async preparar() { await js('imagen-basica.js'); await js('marca-agua-imagen.js'); },
    ejecutar(f, o) {
      return retocarImagen(f, (lienzo, mapa) => MarcaAguaImagen.dibujar(lienzo, mapa, {
        tipo: 'texto', texto: o.texto, tamano: o.tamano, opacidad: o.opacidad / 100, angulo: o.angulo, posicion: o.posicion, repeticiones: o.repeticiones,
      }));
    },
  });

  F.registrar({
    id: 'borde-imagen',
    icono: '🖼️',
    nombre: { es: 'Agregar borde a la imagen', en: 'Add a border to the image' },
    descripcion: { es: 'Rodea la imagen con un borde del color y grosor elegidos.', en: 'Surrounds the image with a border of the chosen color and width.' },
    entra: ['imagen'], sale: 'imagen', hilo: true, forma: 'uno',
    opciones: [
      { id: 'grosor', tipo: 'numero', defecto: 20, min: 1, max: 200, etiqueta: { es: 'Grosor (px)', en: 'Width (px)' } },
      { id: 'color', tipo: 'color', defecto: '#ffffff', etiqueta: { es: 'Color', en: 'Color' } },
    ],
    async preparar() { await js('imagen-basica.js'); },
    ejecutar(f, o) {
      const g = { arriba: o.grosor, derecha: o.grosor, abajo: o.grosor, izquierda: o.grosor };
      return retocarImagen(f, (lienzo, mapa) => ImagenBasica.dibujarConBorde(lienzo, mapa, g, o.color));
    },
  });

  F.registrar({
    id: 'redondear-esquinas',
    icono: '⬭',
    nombre: { es: 'Redondear esquinas', en: 'Round corners' },
    descripcion: { es: 'Redondea las esquinas (100 % = óvalo o círculo). Sale en PNG para que lo de afuera quede transparente.', en: 'Rounds the corners (100% = oval or circle). Comes out as PNG so the outside stays transparent.' },
    entra: ['imagen'], sale: 'imagen', hilo: true, forma: 'uno',
    opciones: [{ id: 'radio', tipo: 'numero', defecto: 20, min: 0, max: 100, etiqueta: { es: 'Redondeo (%)', en: 'Rounding (%)' } }],
    async preparar() { await js('imagen-basica.js'); },
    ejecutar(f, o) {
      return retocarImagen(f, (lienzo, mapa) => ImagenBasica.dibujarRedondeada(lienzo, mapa, o.radio), 'image/png');
    },
  });

  // ================= Etapa 4 (2026-11-13) =================
  // Lo que seguía faltando después de un paso que entrega texto (OCR, PDF a texto), y reparar un PDF antes de usarlo.

  // ---------- 29 a 32. Retoques de texto ----------
  const prepararTexto = async () => { await js('leer-texto.js'); await js('texto-retoques.js'); };
  // Lee el .txt con su codificación, le aplica `cambiar(texto)` y lo guarda con los mismos saltos de línea que traía.
  async function retocarTexto(f, cambiar) {
    const { texto, finDeLinea } = await leerTextoArchivo(f.blob);
    return fichaTexto(f, conFinDeLinea(cambiar(texto), finDeLinea));
  }

  F.registrar({
    id: 'ordenar-lineas',
    icono: '🔤',
    nombre: { es: 'Ordenar líneas de texto', en: 'Sort text lines' },
    descripcion: { es: 'Ordena las líneas del texto por orden alfabético o por el número con el que empiezan.', en: 'Sorts the lines of the text alphabetically or by the number they start with.' },
    entra: ['texto'], sale: 'texto', hilo: true, forma: 'uno',
    opciones: [
      { id: 'orden', tipo: 'select', defecto: 'alfabetico-asc', etiqueta: { es: 'Orden', en: 'Order' },
        valores: [{ valor: 'alfabetico-asc', es: 'Alfabético (A→Z)', en: 'Alphabetical (A→Z)' }, { valor: 'alfabetico-desc', es: 'Alfabético (Z→A)', en: 'Alphabetical (Z→A)' },
          { valor: 'numerico-asc', es: 'Numérico (menor a mayor)', en: 'Numeric (lowest first)' }, { valor: 'numerico-desc', es: 'Numérico (mayor a menor)', en: 'Numeric (highest first)' }] },
      { id: 'ignorarMayusculas', tipo: 'casilla', defecto: true, etiqueta: { es: 'No distinguir mayúsculas de minúsculas', en: 'Ignore upper and lower case' } },
    ],
    preparar: prepararTexto,
    ejecutar(f, o) {
      const idioma = (window.idiomaActual && idiomaActual()) === 'en' ? 'en' : 'es';
      return retocarTexto(f, (texto) => TextoRetoques.ordenar(texto, { orden: o.orden, ignorarMayusculas: o.ignorarMayusculas, idioma }));
    },
  });

  F.registrar({
    id: 'quitar-lineas',
    icono: '🧹',
    nombre: { es: 'Quitar líneas duplicadas o vacías', en: 'Remove duplicate or empty lines' },
    descripcion: { es: 'Saca del texto las líneas en blanco y las que se repiten (queda la primera).', en: 'Takes out the blank lines and the repeated ones (the first one stays).' },
    entra: ['texto'], sale: 'texto', hilo: true, forma: 'uno',
    opciones: [
      { id: 'vacias', tipo: 'casilla', defecto: true, etiqueta: { es: 'Quitar las líneas vacías', en: 'Remove empty lines' } },
      { id: 'duplicadas', tipo: 'casilla', defecto: true, etiqueta: { es: 'Quitar las líneas repetidas', en: 'Remove repeated lines' } },
    ],
    preparar: prepararTexto,
    ejecutar(f, o) {
      return retocarTexto(f, (texto) => TextoRetoques.quitarLineas(texto, { vacias: o.vacias, duplicadas: o.duplicadas }).texto);
    },
  });

  F.registrar({
    id: 'encabezado-pie-texto',
    icono: '📝',
    nombre: { es: 'Encabezado y pie de texto', en: 'Text header and footer' },
    descripcion: { es: 'Agrega un texto al principio y otro al final. Un campo vacío no agrega nada.', en: 'Adds a text at the start and another at the end. An empty field adds nothing.' },
    entra: ['texto'], sale: 'texto', hilo: true, forma: 'uno',
    opciones: [
      { id: 'encabezado', tipo: 'texto', defecto: '', max: 200, etiqueta: { es: 'Encabezado', en: 'Header' } },
      { id: 'pie', tipo: 'texto', defecto: '', max: 200, etiqueta: { es: 'Pie', en: 'Footer' } },
    ],
    preparar: prepararTexto,
    ejecutar(f, o) {
      return retocarTexto(f, (texto) => TextoRetoques.encabezadoPie(texto, o.encabezado.trim(), o.pie.trim()));
    },
  });

  F.registrar({
    id: 'arreglar-codificacion',
    icono: '🔣',
    nombre: { es: 'Arreglar codificación del texto', en: 'Fix text encoding' },
    descripcion: { es: 'Corrige los acentos rotos («canciÃ³n») y deja el texto en UTF-8 con los saltos de línea elegidos.', en: 'Fixes broken accents (“canciÃ³n”) and leaves the text as UTF-8 with the chosen line endings.' },
    entra: ['texto'], sale: 'texto', hilo: true, forma: 'uno',
    opciones: [
      { id: 'finDeLinea', tipo: 'select', defecto: 'lf', etiqueta: { es: 'Saltos de línea', en: 'Line endings' },
        valores: [{ valor: 'lf', es: 'Unix / Mac (LF)', en: 'Unix / Mac (LF)' }, { valor: 'crlf', es: 'Windows (CRLF)', en: 'Windows (CRLF)' }] },
      { id: 'bom', tipo: 'casilla', defecto: false, etiqueta: { es: 'Agregar la marca BOM (para abrir en Excel)', en: 'Add the BOM mark (to open in Excel)' } },
    ],
    async preparar() { await js('texto-retoques.js'); },
    async ejecutar(f, o) {
      const { texto } = TextoRetoques.arreglarCodificacion(new Uint8Array(await f.blob.arrayBuffer()));
      const final = o.finDeLinea === 'crlf' ? texto.replace(/\n/g, '\r\n') : texto;
      return fichaTexto(f, o.bom ? '﻿' + final : final);
    },
  });

  // ---------- 33. Reparar PDF ----------
  F.registrar({
    id: 'reparar-pdf',
    icono: '🩹',
    nombre: { es: 'Reparar PDF', en: 'Repair PDF' },
    descripcion: { es: 'Intenta rescatar un PDF dañado o cortado. Si no alcanza con rearmarlo, cada página queda como imagen.', en: 'Tries to rescue a damaged or cut-off PDF. If rebuilding it is not enough, each page becomes an image.' },
    entra: ['pdf'], sale: 'pdf', hilo: true, forma: 'uno',
    opciones: [],
    async preparar() { await PDF_LIB(); await js('pdfjs.js'); await js('pdf-reparar.js'); },
    async ejecutar(f) {
      try {
        return fichaPdf(f, (await PdfReparar.reparar(await f.blob.arrayBuffer())).bytes);
      } catch (e) {
        if (e.codigo === 'sin-nada' || e.codigo === 'sin-paginas') throw fallo({ es: 'no se pudo rescatar ninguna página', en: 'no page could be rescued' });
        throw e;
      }
    },
  });

  // ---------- 35. Clasificar, extraer datos e informe en tabla (2026-12-12) ----------
  // Reglas que se ven y se cambian (DocumentoCampos), sin IA: cada archivo lleva su texto en datos.texto (lo pone el OCR, o se lee del PDF
  // o del .txt), y estos módulos le agregan datos.clase y datos.campos. Las condiciones de un paso («solo si…») también leen ese texto.
  const prepararCampos = async () => { await PDF_LIB(); await js('pdfjs.js'); await js('tablas-texto.js'); await js('pdf-texto.js'); await js('documento-campos.js'); };
  /** El texto de un archivo: el de su ficha, el del .txt o el del PDF (un escaneo sin texto pide pasar antes por el OCR). */
  async function textoDeFicha(f) {
    if (typeof f.datos.texto === 'string') return f.datos.texto;
    if (f.tipo === 'texto') return f.blob.text();
    if (f.tipo === 'pdf') {
      const { texto, sinTexto } = await textoDePdf(f.blob, separador());
      if (sinTexto) throw fallo({ es: 'es un escaneo sin texto: pasalo antes por el OCR', en: 'it is a scan with no text: run it through OCR first' });
      return texto;
    }
    throw fallo({ es: 'no tiene texto: pasalo antes por el OCR', en: 'it has no text: run it through OCR first' });
  }

  F.registrar({
    id: 'clasificar-documento',
    icono: '🗂️',
    nombre: { es: 'Clasificar documento por palabras', en: 'Classify document by words' },
    descripcion: { es: 'Lee el texto del archivo (el del OCR, el del PDF o el del .txt) y le pone una clase según las palabras que aparecen: la que más palabras suma. Las reglas son tuyas, con el formato «Clase: palabra, palabra; Otra clase: palabra». Después se pueden poner condiciones («solo si su clase es…») o dejar cada archivo en una carpeta de su clase.', en: 'Reads the text of the file (from OCR, the PDF or the .txt) and gives it a class based on the words that appear: the class with the most words wins. The rules are yours, in the form “Class: word, word; Other class: word”. Later steps can have conditions (“only if its class is…”) or put each file in a folder named after its class.' },
    entra: ['pdf', 'texto'], sale: 'igual', forma: 'uno',
    opciones: [
      { id: 'reglas', tipo: 'texto', defecto: 'Factura: factura, invoice, total a pagar; Recibo: recibo, receipt, comprobante; Contrato: contrato, contract, clausula; Carta: estimado, atentamente, dear sir', max: 800,
        etiqueta: { es: 'Clases y palabras', en: 'Classes and words' } },
      { id: 'sinClase', tipo: 'texto', defecto: 'Sin clasificar', max: 40, etiqueta: { es: 'Clase si ninguna coincide', en: 'Class if none matches' } },
      { id: 'carpeta', tipo: 'casilla', defecto: false, etiqueta: { es: 'Poner cada archivo en una carpeta de su clase (en el .zip)', en: 'Put each file in a folder of its class (in the .zip)' } },
    ],
    preparar: prepararCampos,
    async ejecutar(f, o) {
      const texto = await textoDeFicha(f);
      const clase = DocumentoCampos.clasificar(texto, DocumentoCampos.leerReglas(o.reglas), o.sinClase);
      const limpia = clase.replace(/[\\/:*?"<>|]/g, '-').trim() || 'Sin clasificar';
      return { ...f, nombre: o.carpeta && f.nombre.indexOf('/') === -1 ? `${limpia}/${f.nombre}` : f.nombre, datos: { ...f.datos, texto: texto.slice(0, MAX_TEXTO), clase } };
    },
  });

  F.registrar({
    id: 'extraer-datos',
    icono: '🔎',
    nombre: { es: 'Extraer datos (fecha, total, número, correo)', en: 'Extract data (date, total, number, email)' },
    descripcion: { es: 'Busca en el texto del archivo la fecha, el total, el número de factura o de recibo y el correo, y los guarda para el «Informe en tabla». Son reglas de texto, no IA: si el documento tiene un formato raro, revisá la tabla antes de usarla.', en: 'Looks in the text of the file for the date, the total, the invoice or receipt number and the email, and keeps them for the “Table report”. They are text rules, not AI: if the document has an unusual layout, check the table before relying on it.' },
    entra: ['pdf', 'texto'], sale: 'igual', forma: 'uno',
    opciones: [
      { id: 'fecha', tipo: 'casilla', defecto: true, etiqueta: { es: 'Fecha', en: 'Date' } },
      { id: 'total', tipo: 'casilla', defecto: true, etiqueta: { es: 'Total', en: 'Total' } },
      { id: 'numero', tipo: 'casilla', defecto: true, etiqueta: { es: 'Número de factura o recibo', en: 'Invoice or receipt number' } },
      { id: 'correo', tipo: 'casilla', defecto: false, etiqueta: { es: 'Correo electrónico', en: 'Email address' } },
    ],
    preparar: prepararCampos,
    async ejecutar(f, o) {
      const texto = await textoDeFicha(f);
      const campos = DocumentoCampos.extraer(texto, ['fecha', 'total', 'numero', 'correo'].filter((c) => o[c]));
      return { ...f, datos: { ...f.datos, texto: texto.slice(0, MAX_TEXTO), campos: { ...(f.datos.campos || {}), ...campos } } };
    },
  });

  F.registrar({
    id: 'informe-tabla',
    icono: '📊',
    nombre: { es: 'Informe en tabla (.csv para Excel)', en: 'Table report (.csv for Excel)' },
    descripcion: { es: 'Junta todos los archivos en una tabla: una fila por archivo, con su clase, la fecha, el total, el número y los códigos que tenga. Se abre en Excel. Los archivos en sí no siguen: el resultado es solo la tabla.', en: 'Gathers all the files into one table: one row per file, with its class, date, total, number and any codes it has. It opens in Excel. The files themselves do not go on: the result is just the table.' },
    entra: ['imagen', 'pdf', 'documento', 'texto'], sale: 'documento', forma: 'juntar', final: true,
    opciones: [
      { id: 'separador', tipo: 'select', defecto: ';', etiqueta: { es: 'Separador de columnas', en: 'Column separator' },
        valores: [{ valor: ';', es: 'Punto y coma (Excel en español)', en: 'Semicolon (Excel in Spanish)' }, { valor: ',', es: 'Coma (Excel en inglés)', en: 'Comma (Excel in English)' }] },
    ],
    preparar: async () => { await js('documento-campos.js'); },
    async ejecutar(fichas, o) {
      const en = (window.idiomaActual && idiomaActual()) === 'en';
      const columnas = en ? ['File', 'Class', 'Date', 'Total', 'Number', 'Email', 'Codes'] : ['Archivo', 'Clase', 'Fecha', 'Total', 'Número', 'Correo', 'Códigos'];
      const filas = fichas.map((f) => {
        const c = f.datos.campos || {};
        return [f.origen || f.nombre, f.datos.clase || '', c.fecha || '', c.total || '', c.numero || '', c.correo || '', (f.datos.codigos || []).map((x) => x.texto).join(' | ')];
      });
      const nombre = en ? 'report.csv' : 'informe.csv';
      const blob = new Blob([DocumentoCampos.csv(columnas, filas, o.separador)], { type: 'text/csv;charset=utf-8' });
      return { nombre, blob, tipo: 'documento', datos: {}, origen: nombre };
    },
  });

})();
