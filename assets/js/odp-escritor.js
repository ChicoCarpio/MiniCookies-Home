/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Escritor de .odp propio: toma un .pptx, lo lee ya resuelto con el motor propio (PptxModelo: herencia del tema, del patrón y del diseño aplicada) y lo
// escribe como OpenDocument Presentation. Cada forma va con su trazado, su relleno, su línea y su texto con formato, así que no depende de estilos heredados.
//
//   const { bytes, mensajes } = await OdpEscritor.desdePptx(bytesPptx);     // mensajes: claves de lo que no pasa tal cual
//
// Se llevan: fondos, formas (trazado), texto con formato, viñetas y numeración, imágenes (con su recorte), tablas, grupos (deshechos), giro y notas.
// Los gráficos van como imagen. No se llevan: animaciones, transiciones, sonido ni vídeo.
// Requiere zip-propio.js, pptx-modelo.js, pptx-geometria.js y pptx-dibujo.js (para los gráficos y los recortes).
(function () {
  'use strict';
  const EMU_CM = 360000;
  const NS = ['office:office', 'style:style', 'text:text', 'table:table', 'draw:drawing', 'presentation:presentation']
    .map((s) => { const [p, n] = s.split(':'); return 'xmlns:' + p + '="urn:oasis:names:tc:opendocument:xmlns:' + n + ':1.0"'; }).join(' ')
    + ' xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"';
  const MIME = { png: 'image/png', jpg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', emf: 'image/x-emf', wmf: 'image/x-wmf', tiff: 'image/tiff', webp: 'image/webp' };
  const INVALIDOS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g;
  const esc = (s) => String(s == null ? '' : s).replace(INVALIDOS, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const red = (v) => Math.round((Number.isFinite(v) ? v : 0) * 1000) / 1000;
  const cm = (emu) => red(emu / EMU_CM) + 'cm';
  const hex = (c) => '#' + [c.r, c.g, c.b].map((v) => Math.max(0, Math.min(255, Math.round(v) || 0)).toString(16).padStart(2, '0')).join('');
  const pct = (v) => Math.round(Math.max(0, Math.min(1, v)) * 100) + '%';
  const NUMEROS = { arabic: '1', alphaLc: 'a', alphaUc: 'A', romanLc: 'i', romanUc: 'I' };

  async function desdePptx(bytes) {
    const zip = await ZipPropio.loadAsync(bytes);
    const pres = await PptxModelo.abrir(null, { zip });
    const mensajes = new Set();
    const salida = new ZipPropio();
    const medios = new Map();               // clave → ruta dentro del .odp
    const estilos = new Map();              // contenido → nombre (estilos automáticos)
    const listas = new Map();
    const degradados = new Map(), rellenosImagen = new Map(), guiones = new Map();
    let flechas = false, nMedios = 0;

    const estilo = (familia, prefijo, cuerpo) => {
      const clave = familia + '|' + cuerpo;
      let n = estilos.get(clave);
      if (!n) { n = prefijo + (estilos.size + 1); estilos.set(clave, n); }
      return n;
    };
    const nombrar = (mapa, prefijo, cuerpo) => { let n = mapa.get(cuerpo); if (!n) { n = prefijo + (mapa.size + 1); mapa.set(cuerpo, n); } return n; };

    function guardarMedio(clave, datos, ext) {
      let r = medios.get(clave);
      if (!r) { r = 'Pictures/imagen' + (++nMedios) + '.' + ext; salida.file(r, datos); medios.set(clave, r); }
      return r;
    }
    const enPng = (lienzo) => new Promise((ok, mal) => lienzo.toBlob((b) => (b ? b.arrayBuffer().then((a) => ok(new Uint8Array(a))) : mal(new Error('sin imagen'))), 'image/png'));
    function tipoDe(ruta, datos) {
      if (datos[0] === 0x89 && datos[1] === 0x50) return 'png';
      if (datos[0] === 0xFF && datos[1] === 0xD8) return 'jpg';
      if (datos[0] === 0x47 && datos[1] === 0x49) return 'gif';
      const ext = (ruta.split('.').pop() || '').toLowerCase();
      return MIME[ext === 'jpeg' ? 'jpg' : ext] ? (ext === 'jpeg' ? 'jpg' : ext) : null;
    }
    // La imagen de un relleno o de una foto; con recorte, se guarda ya recortada
    async function imagenDe(img) {
      const archivo = zip.file(img.ruta);
      if (!archivo) return null;
      const re = img.recorte, recortada = re && (re.l || re.t || re.r || re.b) && re.l + re.r < 1 && re.t + re.b < 1 && re.l >= 0 && re.t >= 0 && re.r >= 0 && re.b >= 0;
      if (recortada) {
        const dec = await pres.imagen(img.ruta);
        if (dec) {
          const c = document.createElement('canvas');
          const an = Math.max(1, dec.ancho * (1 - re.l - re.r)), al = Math.max(1, dec.alto * (1 - re.t - re.b));
          // un lienzo tiene un tamaño máximo: una imagen que lo pasa se guarda más chica
          const escala = Math.min(1, 8192 / an, 8192 / al);
          c.width = Math.max(1, Math.round(an * escala));
          c.height = Math.max(1, Math.round(al * escala));
          try {
            c.getContext('2d').drawImage(dec.fuente, dec.ancho * re.l, dec.alto * re.t, an, al, 0, 0, c.width, c.height);
            return guardarMedio(img.ruta + '|' + [re.l, re.t, re.r, re.b].join(','), await enPng(c), 'png');
          } catch (e) { console.warn(e); }   // sin recortar, mejor que sin descarga
        }
      }
      const datos = await archivo.async('uint8array'), ext = tipoDe(img.ruta, datos);
      return ext ? guardarMedio(img.ruta, datos, ext) : null;
    }

    // ── relleno, línea y sombra → propiedades gráficas ──
    async function propsRelleno(r) {
      if (!r) return ' draw:fill="none"';
      if (r.tipo === 'solido') return ` draw:fill="solid" draw:fill-color="${hex(r.color)}"` + (r.color.a < 1 ? ` draw:opacity="${pct(r.color.a)}"` : '');
      if (r.tipo === 'trama') {
        const mezcla = { r: (r.fg.r + r.bg.r) / 2, g: (r.fg.g + r.bg.g) / 2, b: (r.fg.b + r.bg.b) / 2 };
        return ` draw:fill="solid" draw:fill-color="${hex(mezcla)}"`;
      }
      if (r.tipo === 'degradado') {
        const a = r.paradas[0].color, z = r.paradas[r.paradas.length - 1].color;
        const radial = !!r.ruta;
        // en ODF 0 grados va de arriba abajo y el ángulo crece en sentido antihorario; en OOXML 0 va de izquierda a derecha, horario
        const angulo = radial ? 0 : ((90 - (r.angulo || 0)) % 360 + 360) % 360;
        const paradas = radial ? r.paradas.map((q) => ({ pos: 1 - q.pos, color: q.color })).reverse() : r.paradas;
        const medias = paradas.length > 2 ? paradas.map((q) => `<loext:gradient-stop svg:offset="${red(q.pos)}" loext:color-type="rgb" loext:color-value="${hex(q.color)}"/>`).join('') : '';
        const nombre = nombrar(degradados, 'Degradado', `draw:style="${radial ? 'radial' : 'linear'}" draw:start-color="${hex(radial ? z : a)}" draw:end-color="${hex(radial ? a : z)}" draw:angle="${red(angulo)}deg"|${medias}`);
        return ` draw:fill="gradient" draw:fill-gradient-name="${nombre}"` + (a.a < 1 || z.a < 1 ? ` draw:opacity="${pct((a.a + z.a) / 2)}"` : '');
      }
      if (r.tipo === 'imagen') {
        const ruta = await imagenDe(r);
        if (!ruta) return ' draw:fill="none"';
        const nombre = nombrar(rellenosImagen, 'Relleno', `xlink:href="${ruta}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"`);
        return ` draw:fill="bitmap" draw:fill-image-name="${nombre}" style:repeat="${r.mosaico ? 'repeat' : 'stretch'}"` + (r.alfa < 1 ? ` draw:opacity="${pct(r.alfa)}"` : '');
      }
      return ' draw:fill="none"';
    }
    function propsLinea(l) {
      const r = l && l.relleno;
      if (!r) return ' draw:stroke="none"';
      const color = r.tipo === 'solido' ? r.color : r.tipo === 'degradado' ? r.paradas[0].color : r.tipo === 'trama' ? r.fg : null;
      if (!color) return ' draw:stroke="none"';
      let s = ` svg:stroke-color="${hex(color)}" svg:stroke-width="${cm(l.ancho)}"` + (color.a < 1 ? ` svg:stroke-opacity="${pct(color.a)}"` : '');
      if (l.guion !== 'solid') {
        const largo = Array.isArray(l.guion) ? l.guion[0] * 100 || 400 : /lg/i.test(l.guion) ? 800 : /dot/i.test(l.guion) && !/dash/i.test(l.guion) ? 100 : 400;
        const nombre = nombrar(guiones, 'Guion', `draw:style="rect" draw:dots1="1" draw:dots1-length="${Math.round(largo)}%" draw:distance="${/sysDot|^dot$/.test(l.guion) ? 200 : 300}%"`);
        s += ` draw:stroke="dash" draw:stroke-dash="${nombre}"`;
      } else s += ' draw:stroke="solid"';
      const punta = Math.max(0.2, (l.ancho / EMU_CM) * 3);
      if (l.inicio) { flechas = true; s += ` draw:marker-start="Flecha" draw:marker-start-width="${red(punta)}cm"`; }
      if (l.fin) { flechas = true; s += ` draw:marker-end="Flecha" draw:marker-end-width="${red(punta)}cm"`; }
      return s;
    }
    function propsSombra(s) {
      if (!s) return '';
      const a = (s.direccion * Math.PI) / 180;
      return ` draw:shadow="visible" draw:shadow-offset-x="${cm(Math.cos(a) * s.distancia)}" draw:shadow-offset-y="${cm(Math.sin(a) * s.distancia)}" draw:shadow-color="${hex(s.color)}" draw:shadow-opacity="${pct(s.color.a)}"`;
    }

    // ── texto ──
    const contenidoTexto = (t) => esc(t).replace(/\t/g, '<text:tab/>').replace(/ {2,}/g, (m) => ' <text:s text:c="' + (m.length - 1) + '"/>').replace(/^ /, '<text:s/>');
    function estiloLetra(t) {
      const c = t.relleno && (t.relleno.tipo === 'solido' ? t.relleno.color : t.relleno.tipo === 'degradado' ? t.relleno.paradas[0].color : null);
      const tam = red(t.tamano || 18) + 'pt', fuente = esc(t.fuente || 'Calibri');
      let p = `fo:font-family="${fuente}" fo:font-size="${tam}" style:font-size-asian="${tam}" style:font-size-complex="${tam}"`;
      if (t.fuenteEa) p += ` style:font-family-asian="${esc(t.fuenteEa)}"`;
      if (c) p += ` fo:color="${hex(c)}"`;
      if (t.negrita) p += ' fo:font-weight="bold" style:font-weight-asian="bold"';
      if (t.cursiva) p += ' fo:font-style="italic" style:font-style-asian="italic"';
      if (t.subrayado) p += ' style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"';
      if (t.tachado) p += ' style:text-line-through-style="solid"';
      if (t.base) p += ` style:text-position="${Math.round(t.base * 100)}% 58%"`;
      if (t.mayusculas === 'all') p += ' fo:text-transform="uppercase"';
      if (t.mayusculas === 'small') p += ' fo:font-variant="small-caps"';
      if (t.espaciado) p += ` fo:letter-spacing="${red(t.espaciado)}pt"`;
      if (t.resaltado) p += ` fo:background-color="${hex(t.resaltado)}"`;
      return estilo('text', 'T', `<style:text-properties ${p}/>`);
    }
    function estiloParrafo(p, enLista) {
      const alin = { l: 'start', ctr: 'center', r: 'end', just: 'justify', dist: 'justify' }[p.alineacion] || 'start';
      let a = `fo:text-align="${alin}"`;
      if (!enLista) a += ` fo:margin-left="${cm(p.margen)}" fo:text-indent="${cm(p.sangria)}"`;
      const tam = (p.trozos[0] || p.fin || { tamano: 18 }).tamano || 18;
      // el espacio de antes y después, en puntos (el porcentual se calcula con el tamaño de la letra)
      const puntos = (e) => (e.pts !== undefined ? e.pts : (e.pct || 0) * tam * 1.2);
      a += ` fo:margin-top="${red(puntos(p.antes))}pt" fo:margin-bottom="${red(puntos(p.despues))}pt"`;
      if (p.interlineado.pct !== undefined) a += ` fo:line-height="${Math.round(p.interlineado.pct * 100)}%"`;
      else a += ` fo:line-height="${red(p.interlineado.pts)}pt"`;
      if (p.rtl) a += ' style:writing-mode="rl-tb"';
      // el tamaño del párrafo vacío es el de su marca final
      const letra = p.trozos.length ? '' : `<style:text-properties fo:font-size="${red(tam)}pt"/>`;
      return estilo('paragraph', 'P', `<style:paragraph-properties ${a}/>${letra}`);
    }
    function estiloLista(p) {
      const v = p.vineta, nivel = p.nivel + 1;
      const sangria = Math.max(0, -p.sangria), antes = Math.max(0, p.margen - sangria);
      const props = `<style:list-level-properties text:space-before="${cm(antes)}" text:min-label-width="${cm(sangria)}"/>`;
      const c = v.color || (p.trozos[0] && p.trozos[0].relleno && p.trozos[0].relleno.color);
      const texto = `<style:text-properties fo:font-family="${esc(v.fuente || 'Arial')}"${c ? ` fo:color="${hex(c)}"` : ''} fo:font-size="${v.puntos ? red(v.puntos) + 'pt' : Math.round((v.escala || 1) * 100) + '%'}"/>`;
      let xml;
      if (v.tipo === 'numero') {
        const esq = v.esquema || 'arabicPeriod';
        const fmt = NUMEROS[Object.keys(NUMEROS).find((k) => esq.startsWith(k)) || 'arabic'];
        const antesDe = /ParenBoth/.test(esq) ? '(' : '', despuesDe = /Paren/.test(esq) ? ')' : /Plain/.test(esq) ? '' : '.';
        xml = `<text:list-level-style-number text:level="${nivel}" style:num-format="${fmt}" style:num-prefix="${antesDe}" style:num-suffix="${despuesDe}" text:start-value="${v.inicio || 1}">${props}${texto}</text:list-level-style-number>`;
      } else {
        xml = `<text:list-level-style-bullet text:level="${nivel}" text:bullet-char="${esc(v.caracter || '•')}">${props}${texto}</text:list-level-style-bullet>`;
      }
      return nombrar(listas, 'L', xml);
    }
    function textoXml(texto) {
      if (!texto) return '';
      let sal = '', abierta = null, items = [];
      // seguidos de la misma lista van en un solo text:list (así la numeración corre)
      const cerrar = () => { if (abierta) sal += `<text:list text:style-name="${abierta.nombre}">${items.join('')}</text:list>`; abierta = null; items = []; };
      for (const p of texto.parrafos) {
        const conVineta = p.vineta && p.vineta.tipo !== 'imagen' && p.trozos.some((t) => t.texto);
        let dentro = '';
        for (const t of p.trozos) {
          if (t.salto) { dentro += '<text:line-break/>'; continue; }
          if (t.texto) dentro += `<text:span text:style-name="${estiloLetra(t)}">${contenidoTexto(t.texto)}</text:span>`;
        }
        const parrafo = `<text:p text:style-name="${estiloParrafo(p, conVineta)}">${dentro}</text:p>`;
        if (!conVineta) { cerrar(); sal += parrafo; continue; }
        const nombre = estiloLista(p);
        if (!abierta || abierta.nombre !== nombre) { cerrar(); abierta = { nombre }; }
        let item = parrafo;
        for (let n = 0; n < p.nivel; n++) item = `<text:list><text:list-item>${item}</text:list-item></text:list>`;
        items.push(`<text:list-item>${item}</text:list-item>`);
      }
      cerrar();
      return sal;
    }
    function propsCuerpo(cuerpo) {
      if (!cuerpo) return '';
      const m = cuerpo.margenes;
      const ancla = { t: 'top', ctr: 'middle', b: 'bottom' }[cuerpo.ancla] || 'top';
      return ` fo:padding-left="${cm(m.l)}" fo:padding-top="${cm(m.t)}" fo:padding-right="${cm(m.r)}" fo:padding-bottom="${cm(m.b)}" draw:textarea-vertical-align="${ancla}" draw:textarea-horizontal-align="justify" fo:wrap-option="${cuerpo.ajuste === 'none' ? 'no-wrap' : 'wrap'}" draw:auto-grow-height="false" draw:auto-grow-width="false"`
        + (cuerpo.autoajuste && cuerpo.autoajuste.tipo === 'reducir' ? ' draw:fit-to-size="shrink-to-fit"' : '');
    }

    // Caja en la diapositiva → atributos de posición; con giro, ODF gira alrededor del origen y en sentido antihorario
    function posicion(c) {
      const tam = ` svg:width="${cm(Math.max(c.w, 1))}" svg:height="${cm(Math.max(c.h, 1))}"`;
      if (!c.rot) return `${tam} svg:x="${cm(c.x)}" svg:y="${cm(c.y)}"`;
      const r = (c.rot * Math.PI) / 180, cx = c.x + c.w / 2, cy = c.y + c.h / 2;
      const x = cx - (c.w / 2) * Math.cos(r) + (c.h / 2) * Math.sin(r), y = cy - (c.w / 2) * Math.sin(r) - (c.h / 2) * Math.cos(r);
      return `${tam} draw:transform="rotate (${red(-r)}) translate (${cm(x)} ${cm(y)})"`;
    }

    async function formaXml(el, c) {
      const geo = el.geometria && el.geometria.def ? PptxGeometria.trazar(el.geometria.def, Math.max(c.w, 1), Math.max(c.h, 1), el.geometria.ajustes) : null;
      const U = 360;                 // unidades del viewBox: milésimas de centímetro
      const W = Math.max(1, Math.round(c.w / U)), H = Math.max(1, Math.round(c.h / U));
      const px = (x) => Math.round((c.flipH ? c.w - x : x) / U), py = (y) => Math.round((c.flipV ? c.h - y : y) / U);
      let trazado = '';
      for (const r of geo ? geo.rutas : []) {
        const partes = [];
        for (const k of r.cmds) {
          if (k[0] === 'Z') partes.push('Z');
          else if (k[0] === 'C') partes.push('C ' + [1, 3, 5].map((i) => px(k[i]) + ' ' + py(k[i + 1])).join(' '));
          else partes.push(k[0] + ' ' + px(k[1]) + ' ' + py(k[2]));
        }
        if (!partes.length) continue;
        trazado += partes.join(' ') + (r.relleno === 'none' ? ' F' : '') + (r.trazo ? '' : ' S') + ' N ';
      }
      if (!trazado) trazado = `M 0 0 L ${W} 0 ${W} ${H} 0 ${H} Z N`;
      const t = geo ? geo.texto : { l: 0, t: 0, r: c.w, b: c.h };
      const areas = [t.l, t.t, t.r, t.b].map((v) => Math.round(v / U)).join(' ');
      const nombre = estilo('graphic', 'gr', `<style:graphic-properties${await propsRelleno(el.relleno)}${propsLinea(el.linea)}${propsSombra(el.sombra)}${propsCuerpo(el.texto && el.texto.cuerpo)}/>`);
      return `<draw:custom-shape draw:style-name="${nombre}"${el.nombre ? ` draw:name="${esc(el.nombre)}"` : ''} draw:layer="layout"${posicion(c)}>${textoXml(el.texto)}`
        + `<draw:enhanced-geometry svg:viewBox="0 0 ${W} ${H}" draw:type="non-primitive" draw:text-areas="${areas}" draw:enhanced-path="${trazado.trim()}"/></draw:custom-shape>`;
    }

    const marco = (c, nombre, dentro, gr) => `<draw:frame${gr ? ` draw:style-name="${gr}"` : ''}${nombre ? ` draw:name="${esc(nombre)}"` : ''} draw:layer="layout"${posicion(c)}>${dentro}</draw:frame>`;
    const imagenXml = (ruta) => `<draw:image xlink:href="${ruta}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"><text:p/></draw:image>`;

    function sobreFondo(r, fondo) {
      if (!r) return fondo;
      // el fondo de un estilo de tabla del tema suele ser un degradado: para mezclar vale su color del medio
      const b = fondo && (fondo.tipo === 'solido' ? fondo.color : fondo.tipo === 'degradado' ? fondo.paradas[Math.floor(fondo.paradas.length / 2)].color : null);
      if (r.tipo !== 'solido' || r.color.a >= 1 || !b) return r;
      const a = r.color.a, mezcla = (k) => r.color[k] * a + b[k] * (1 - a);
      return { tipo: 'solido', color: { r: mezcla('r'), g: mezcla('g'), b: mezcla('b'), a: b.a + (1 - b.a) * a } };
    }
    async function tablaXml(el, c) {
      const nC = el.columnas.length, nF = el.filas.length;
      const rejilla = Array.from({ length: nF }, () => new Array(nC).fill(null));
      for (const celda of el.celdas) {
        for (let f = celda.fila; f < celda.fila + celda.filas && f < nF; f++) for (let k = celda.col; k < celda.col + celda.cols && k < nC; k++) rejilla[f][k] = f === celda.fila && k === celda.col ? celda : true;
      }
      let cols = '';
      for (const w of el.columnas) cols += `<table:table-column table:style-name="${estilo('table-column', 'co', `<style:table-column-properties style:column-width="${cm(w)}"/>`)}"/>`;
      let filas = '';
      for (let f = 0; f < nF; f++) {
        filas += `<table:table-row table:style-name="${estilo('table-row', 'ro', `<style:table-row-properties style:row-height="${cm(el.filas[f])}"/>`)}">`;
        for (let k = 0; k < nC; k++) {
          const celda = rejilla[f][k];
          if (celda === true) { filas += '<table:covered-table-cell/>'; continue; }
          if (!celda) { filas += '<table:table-cell/>'; continue; }
          const m = celda.texto ? celda.texto.cuerpo : null;
          const relleno = await propsRelleno(sobreFondo(celda.relleno, el.fondo));
          const borde = (b) => (b && b.linea && b.linea.relleno && b.linea.relleno.tipo === 'solido' ? `${red(b.linea.ancho / 12700)}pt solid ${hex(b.linea.relleno.color)}` : 'none');
          const bordes = ['l:left', 'r:right', 't:top', 'b:bottom'].map((x) => { const [a, z] = x.split(':'); return ` fo:border-${z}="${borde(celda.bordes[a])}"`; }).join('');
          const vertical = m ? { t: 'top', ctr: 'middle', b: 'bottom' }[m.ancla] || 'top' : 'top';
          const margenes = m ? ` fo:padding-left="${cm(m.margenes.l)}" fo:padding-top="${cm(m.margenes.t)}" fo:padding-right="${cm(m.margenes.r)}" fo:padding-bottom="${cm(m.margenes.b)}"` : '';
          const nombre = estilo('table-cell', 'ce', `<style:graphic-properties${relleno} draw:textarea-vertical-align="${vertical}"${margenes}/><style:paragraph-properties${bordes}/>`);
          filas += `<table:table-cell table:style-name="${nombre}"${celda.cols > 1 ? ` table:number-columns-spanned="${celda.cols}"` : ''}${celda.filas > 1 ? ` table:number-rows-spanned="${celda.filas}"` : ''}>${textoXml(celda.texto)}</table:table-cell>`;
        }
        filas += '</table:table-row>';
      }
      return marco(c, el.nombre, `<table:table>${cols}${filas}</table:table>`);
    }

    async function graficoXml(el, c) {
      // un gráfico que no se puede dibujar no puede dejar sin descarga a toda la presentación
      try {
        const lienzo = document.createElement('canvas');
        lienzo.width = 1400;
        lienzo.height = Math.max(1, Math.min(2800, Math.round((1400 * c.h) / Math.max(c.w, 1))));
        await PptxDibujo.dibujar({ ancho: c.w, alto: c.h, imagen: pres.imagen }, { fondo: null, elementos: [{ ...el, xfrm: { x: 0, y: 0, w: c.w, h: c.h, rot: 0 } }] }, lienzo);
        const xml = marco(c, el.nombre, imagenXml(guardarMedio('grafico' + nMedios, await enPng(lienzo), 'png')));
        mensajes.add('odp-graficos');
        return xml;
      } catch (e) { console.warn(e); mensajes.add('odp-imagen'); return ''; }
    }

    // Recorre las formas; `lugar` lleva de las coordenadas del grupo a las de la diapositiva
    async function elementosXml(lista, lugar) {
      let sal = '';
      for (const el of lista) {
        if (!el.xfrm) continue;
        const c = lugar(el.xfrm);
        if (el.tipo === 'grupo') {
          const h = el.xfrm.hijos || { x: el.xfrm.x, y: el.xfrm.y, w: el.xfrm.w, h: el.xfrm.h };
          const sx = h.w ? c.w / h.w : 1, sy = h.h ? c.h / h.h : 1, gr = (c.rot * Math.PI) / 180, gcx = c.x + c.w / 2, gcy = c.y + c.h / 2;
          const dentro = (x) => {
            const w = x.w * sx, hh = x.h * sy;
            let cx = c.x + (x.x - h.x) * sx + w / 2, cy = c.y + (x.y - h.y) * sy + hh / 2;
            if (c.flipH) cx = 2 * gcx - cx;
            if (c.flipV) cy = 2 * gcy - cy;
            const rx = gcx + (cx - gcx) * Math.cos(gr) - (cy - gcy) * Math.sin(gr), ry = gcy + (cx - gcx) * Math.sin(gr) + (cy - gcy) * Math.cos(gr);
            const giro = (c.flipH !== c.flipV ? -x.rot : x.rot) + c.rot;
            return { x: rx - w / 2, y: ry - hh / 2, w, h: hh, rot: giro, flipH: x.flipH !== c.flipH, flipV: x.flipV !== c.flipV };
          };
          const hijos = el.relleno ? el.hijos.map((z) => (z.relleno && z.relleno.tipo === 'grupo' ? { ...z, relleno: el.relleno } : z)) : el.hijos;
          sal += await elementosXml(hijos, dentro);
        } else if (el.tipo === 'forma') sal += await formaXml(el, c);
        else if (el.tipo === 'imagen' && el.geometria && el.geometria.prst && el.geometria.prst !== 'rect') {
          // una foto recortada a una forma: la forma con la imagen de relleno
          sal += await formaXml({ ...el, relleno: el.imagen }, c);
        } else if (el.tipo === 'imagen') {
          const ruta = await imagenDe(el.imagen);
          if (!ruta) { mensajes.add('odp-imagen'); continue; }
          const gr = estilo('graphic', 'gr', `<style:graphic-properties draw:fill="none"${propsLinea(el.linea)}${propsSombra(el.sombra)}${c.flipH ? ' style:mirror="horizontal"' : ''}/>`);
          sal += marco(c, el.nombre, imagenXml(ruta), gr);
        } else if (el.tipo === 'tabla') sal += await tablaXml(el, c);
        else if (el.tipo === 'grafico') {
          if (el.grafico) sal += await graficoXml(el, c);
          else mensajes.add('odp-imagen');
          if (el.encima) sal += await elementosXml(el.encima, (x) => ({ ...x, x: c.x + x.x, y: c.y + x.y }));
        }
      }
      return sal;
    }

    // Las notas del orador: el marcador de cuerpo de la parte notesSlide de la diapositiva
    async function notasDe(ruta) {
      const rels = zip.file(ruta.replace(/([^/]+)$/, '_rels/$1.rels'));
      if (!rels) return [];
      const doc = new DOMParser().parseFromString(await rels.async('string'), 'application/xml');
      const rel = [...doc.getElementsByTagName('Relationship')].find((r) => /\/notesSlide$/.test(r.getAttribute('Type') || ''));
      if (!rel) return [];
      const destino = new URL(rel.getAttribute('Target'), 'http://p/' + ruta).pathname.slice(1);
      const parte = zip.file(destino);
      if (!parte) return [];
      const notas = new DOMParser().parseFromString(await parte.async('string'), 'application/xml');
      for (const sp of notas.getElementsByTagName('p:sp')) {
        const ph = sp.getElementsByTagName('p:ph')[0];
        if (!ph || ph.getAttribute('type') !== 'body') continue;
        return [...sp.getElementsByTagName('a:p')].map((p) => [...p.getElementsByTagName('a:t')].map((t) => t.textContent).join(''));
      }
      return [];
    }

    let paginas = '';
    for (let i = 0; i < pres.cantidad; i++) {
      const d = await pres.diapositiva(i);
      const fondo = d.fondo ? await propsRelleno(d.fondo) : ' draw:fill="none"';
      const dp = estilo('drawing-page', 'dp', `<style:drawing-page-properties${fondo} presentation:visibility="${d.oculta ? 'hidden' : 'visible'}"/>`);
      let formas = await elementosXml(d.elementos, (x) => ({ ...x }));
      const notas = await notasDe(d.ruta);
      if (notas.some((n) => n.trim())) {
        formas += '<presentation:notes><draw:frame draw:layer="layout" presentation:class="notes" svg:x="2cm" svg:y="14cm" svg:width="17cm" svg:height="13cm"><draw:text-box>'
          + notas.map((n) => `<text:p>${contenidoTexto(n)}</text:p>`).join('') + '</draw:text-box></draw:frame></presentation:notes>';
      }
      paginas += `<draw:page draw:name="page${i + 1}" draw:style-name="${dp}" draw:master-page-name="Predeterminado">${formas}</draw:page>`;
    }

    // ── estilos automáticos y partes ──
    const PREFIJOS_FAMILIA = [...estilos].map(([clave, nombre]) => {
      const corte = clave.indexOf('|'), familia = clave.slice(0, corte), cuerpo = clave.slice(corte + 1);
      return `<style:style style:name="${nombre}" style:family="${familia}">${cuerpo}</style:style>`;
    }).join('');
    const estilosLista = [...listas].map(([xml, nombre]) => `<text:list-style style:name="${nombre}">${xml}</text:list-style>`).join('');
    const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS} office:version="1.3"><office:automatic-styles>${PREFIJOS_FAMILIA}${estilosLista}</office:automatic-styles>`
      + `<office:body><office:presentation>${paginas}</office:presentation></office:body></office:document-content>`;
    const nombrados = [...degradados].map(([clave, n]) => { const [a, medias] = clave.split('|'); return medias ? `<draw:gradient draw:name="${n}" ${a}>${medias}</draw:gradient>` : `<draw:gradient draw:name="${n}" ${a}/>`; }).join('')
      + [...rellenosImagen].map(([a, n]) => `<draw:fill-image draw:name="${n}" ${a}/>`).join('')
      + [...guiones].map(([a, n]) => `<draw:stroke-dash draw:name="${n}" ${a}/>`).join('')
      + (flechas ? '<draw:marker draw:name="Flecha" svg:viewBox="0 0 20 30" svg:d="M10 0l-10 30h20z"/>' : '');
    const styles = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS} office:version="1.3"><office:styles>${nombrados}</office:styles>`
      + `<office:automatic-styles><style:page-layout style:name="PM1"><style:page-layout-properties fo:page-width="${cm(pres.ancho)}" fo:page-height="${cm(pres.alto)}" style:print-orientation="${pres.ancho >= pres.alto ? 'landscape' : 'portrait'}" fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm"/></style:page-layout></office:automatic-styles>`
      + '<office:master-styles><style:master-page style:name="Predeterminado" style:page-layout-name="PM1"/></office:master-styles></office:document-styles>';

    const zipFinal = new ZipPropio();
    zipFinal.file('mimetype', 'application/vnd.oasis.opendocument.presentation', { compression: 'STORE' });
    zipFinal.file('content.xml', content);
    zipFinal.file('styles.xml', styles);
    const entradas = ['content.xml:text/xml', 'styles.xml:text/xml'];
    for (const ruta of medios.values()) {
      zipFinal.file(ruta, await salida.file(ruta).async('uint8array'));
      entradas.push(ruta + ':' + MIME[ruta.split('.').pop()]);
    }
    zipFinal.file('META-INF/manifest.xml', '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
      + '<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.presentation"/>'
      + entradas.map((e) => { const i = e.lastIndexOf(':'); return `<manifest:file-entry manifest:full-path="${e.slice(0, i)}" manifest:media-type="${e.slice(i + 1)}"/>`; }).join('') + '</manifest:manifest>');
    return { bytes: await zipFinal.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), mensajes: [...mensajes] };
  }

  globalThis.OdpEscritor = { desdePptx };
})();
