/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Lectores de WMF (metarchivo de Windows) y TIFF → canvas. Ningún navegador muestra estas imágenes, y un Office viejo o un
// escáner las dejan dentro de los documentos.
//
//  WMF: líneas, polígonos, rectángulos, elipses, texto con su fuente y color, y mapas de bits (como emf.js, que es el formato
//       que lo reemplazó). Lo que no cubre se ignora.
//  TIFF: la primera página, sin compresión, LZW, Deflate o PackBits, en blanco y negro, grises, paleta, RGB o CMYK de 8 o
//       16 bits. Las compresiones de fax (CCITT) y JPEG no se leen: la función lanza y la imagen queda como estaba.
//
// Requiere: emf.js (Emf.dibACanvas).
// Uso: const canvas = await ImagenesAntiguas.wmf(bytes, { ladoMaximo });  await ImagenesAntiguas.tiff(bytes)

(function () {
  const MAX_PIXELES = 40e6;
  const MAX_REGISTROS = 200000; // de un WMF: uno armado a propósito trae millones y no terminaría de dibujarse

  // ───────── WMF ─────────
  async function wmf(entrada, opciones = {}) {
    const bytes = entrada instanceof Uint8Array ? entrada : new Uint8Array(entrada);
    const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let inicio = 0, limites = null, porPulgada = 0;
    if (v.getUint32(0, true) === 0x9ac6cdd7) { // encabezado «placeable»: dice el rectángulo y las unidades por pulgada
      limites = [v.getInt16(6, true), v.getInt16(8, true), v.getInt16(10, true), v.getInt16(12, true)];
      porPulgada = v.getUint16(14, true);
      inicio = 22;
    }
    if (![1, 2].includes(v.getUint16(inicio, true)) || v.getUint16(inicio + 2, true) !== 9) throw new Error('No es un archivo WMF.');
    const registros = [];
    for (let o = inicio + 18; o + 6 <= bytes.length && registros.length < MAX_REGISTROS;) {
      const tam = v.getUint32(o, true) * 2, funcion = v.getUint16(o + 4, true);
      if (tam < 6 || o + tam > bytes.length || funcion === 0) break;
      registros.push({ funcion, p: o + 6, fin: o + tam });
      o += tam;
    }
    const s = (o) => v.getInt16(o, true);
    if (!limites) { // sin él, mandan el origen y el tamaño de ventana del propio dibujo
      let org = [0, 0], ext = null;
      for (const r of registros) {
        if (r.funcion === 0x020b) org = [s(r.p + 2), s(r.p)];
        if (r.funcion === 0x020c && !ext) ext = [s(r.p + 2), s(r.p)];
      }
      if (!ext) throw new Error('WMF sin tamaño.');
      limites = [org[0], org[1], org[0] + ext[0], org[1] + ext[1]];
    }
    const anchoL = Math.abs(limites[2] - limites[0]) || 1, altoL = Math.abs(limites[3] - limites[1]) || 1;
    const natural = porPulgada ? [(anchoL / porPulgada) * 192, (altoL / porPulgada) * 192] : [anchoL, altoL];
    const tope = opciones.ladoMaximo || 3000;
    const escala = Math.min(1, tope / Math.max(natural[0], natural[1]));
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(natural[0] * escala));
    canvas.height = Math.max(1, Math.round(natural[1] * escala));
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    const color = (o) => `rgb(${v.getUint8(o)},${v.getUint8(o + 1)},${v.getUint8(o + 2)})`;
    let e = { org: [limites[0], limites[1]], ext: [limites[2] - limites[0] || 1, limites[3] - limites[1] || 1], lapiz: { estilo: 0, ancho: 0, color: '#000' },
      pincel: { estilo: 0, color: '#fff' }, fuente: { alto: 12, peso: 400, cursiva: false, giro: 0, nombre: 'Arial' }, texto: '#000', fondo: '#fff', alinea: 0, regla: 'evenodd', actual: [0, 0], guardados: 0 };
    const pila = [], objetos = [];
    const X = (x) => ((x - e.org[0]) / e.ext[0]) * canvas.width;
    const Y = (y) => ((y - e.org[1]) / e.ext[1]) * canvas.height;
    const escalaX = () => canvas.width / Math.abs(e.ext[0]), escalaY = () => canvas.height / Math.abs(e.ext[1]);
    const trazar = () => {
      if (e.lapiz.estilo === 5) return;
      ctx.strokeStyle = e.lapiz.color;
      ctx.lineWidth = Math.max(e.lapiz.ancho * escalaX(), 1);
      ctx.stroke();
    };
    const rellenar = () => { if (e.pincel.estilo !== 1) { ctx.fillStyle = e.pincel.color; ctx.fill(e.regla); } };
    const nuevoObjeto = (obj) => { let i = 0; while (objetos[i]) i++; if (i < 4096) objetos[i] = obj; };
    const puntos = (o, n) => Array.from({ length: n }, (_, i) => [X(s(o + i * 4)), Y(s(o + i * 4 + 2))]);
    const camino = (pts, cerrar) => { pts.forEach(([x, y], i) => (i ? ctx.lineTo(x, y) : ctx.moveTo(x, y))); if (cerrar) ctx.closePath(); };
    const rect = (x0, y0, x1, y1) => { ctx.beginPath(); ctx.rect(Math.min(X(x0), X(x1)), Math.min(Y(y0), Y(y1)), Math.abs(X(x1) - X(x0)), Math.abs(Y(y1) - Y(y0))); };

    function texto(x, y, cadena, dx) {
      const f = e.fuente;
      const tamano = Math.max(Math.abs(f.alto) * escalaY(), 1);
      const [ox, oy] = e.alinea & 1 ? e.actual : [x, y];
      ctx.save();
      ctx.translate(X(ox), Y(oy));
      if (f.giro) ctx.rotate((-f.giro / 10) * Math.PI / 180);
      ctx.font = `${f.cursiva ? 'italic ' : ''}${f.peso >= 600 ? 'bold ' : ''}${tamano}px "${f.nombre.replace(/["\\]/g, '')}", Arial, sans-serif`;
      ctx.fillStyle = e.texto;
      ctx.textBaseline = (e.alinea & 24) === 24 ? 'alphabetic' : e.alinea & 8 ? 'bottom' : 'top';
      const total = dx ? dx.reduce((a, b) => a + b, 0) * escalaX() : ctx.measureText(cadena).width;
      let px = (e.alinea & 6) === 6 ? -total / 2 : e.alinea & 2 ? -total : 0;
      if (dx) for (let i = 0; i < cadena.length; i++) { ctx.fillText(cadena[i], px, 0); px += dx[i] * escalaX(); }
      else ctx.fillText(cadena, px, 0);
      ctx.restore();
    }
    // El texto viene en la página de códigos de Windows (comillas, rayas y el euro no están donde en Latin-1).
    const cp1252 = new TextDecoder('windows-1252');
    const cadenaDe = (o, n) => cp1252.decode(bytes.subarray(o, o + n));

    // DIB pegado al final del registro (cabecera, paleta y bits).
    async function mapa(o, fin, dest, origen) {
      const cabecera = v.getUint32(o, true), bits = v.getUint16(o + 14, true), compresion = v.getUint32(o + 16, true);
      const ancho = v.getInt32(o + 4, true), alto = Math.abs(v.getInt32(o + 8, true));
      if (!(ancho > 0 && alto > 0 && ancho * alto <= MAX_PIXELES)) return;
      if (compresion === 1 || compresion === 2) return; // RLE: no se lee
      let colores = v.getUint32(o + 32, true);
      if (!colores && bits <= 8) colores = 1 << bits;
      const offBits = o + cabecera + colores * 4 + (compresion === 3 && cabecera === 40 ? 12 : 0);
      // Los bits tienen que estar en el registro: muchos registros de 60 bytes que dicen medir 6000×6000 no terminaban nunca.
      if (compresion < 4 && Math.floor((ancho * bits + 31) / 32) * 4 * alto > fin - offBits + 4) return;
      const img = await Emf.dibACanvas(v, bytes, o, offBits - o, offBits, fin - offBits);
      const [dx, dy, dw, dh] = dest;
      ctx.drawImage(img, origen[0], origen[1], origen[2] || ancho, origen[3] || alto, X(dx), Y(dy), X(dx + dw) - X(dx), Y(dy + dh) - Y(dy));
    }

    for (const r of registros) {
      const p = r.p;
      try {
        switch (r.funcion) {
          case 0x020b: e.org = [s(p + 2), s(p)]; break;
          case 0x020c: e.ext = [s(p + 2) || 1, s(p) || 1]; break;
          case 0x0106: e.regla = v.getUint16(p, true) === 2 ? 'nonzero' : 'evenodd'; break;
          case 0x012e: e.alinea = v.getUint16(p, true); break;
          case 0x0209: e.texto = color(p); break;
          case 0x0201: e.fondo = color(p); break;
          case 0x001e: pila.push({ ...e, org: [...e.org], ext: [...e.ext], actual: [...e.actual] }); ctx.save(); break;
          case 0x0127: if (pila.length) { e = pila.pop(); ctx.restore(); } break;
          case 0x02fa: nuevoObjeto({ tipo: 'lapiz', estilo: v.getUint16(p, true) & 0xf, ancho: s(p + 2), color: color(p + 6) }); break;
          case 0x02fc: nuevoObjeto({ tipo: 'pincel', estilo: v.getUint16(p, true) === 1 ? 1 : 0, color: color(p + 2) }); break;
          case 0x02fb: {
            let nombre = '';
            for (let i = 0; i < 32 && p + 18 + i < r.fin; i++) { const c = v.getUint8(p + 18 + i); if (!c) break; nombre += String.fromCharCode(c); }
            nuevoObjeto({ tipo: 'fuente', alto: s(p), giro: s(p + 4), peso: s(p + 8), cursiva: !!v.getUint8(p + 10), nombre: nombre || 'Arial' });
            break;
          }
          case 0x00f7: case 0x06ff: nuevoObjeto({ tipo: 'otro' }); break;
          case 0x0142: case 0x01f9: nuevoObjeto({ tipo: 'pincel', estilo: 0, color: '#999' }); break;
          case 0x012d: { const o = objetos[v.getUint16(p, true)]; if (o && o.tipo !== 'otro') e[o.tipo] = o; break; }
          case 0x01f0: objetos[v.getUint16(p, true)] = undefined; break;
          case 0x0214: e.actual = [s(p + 2), s(p)]; break;
          case 0x0213: {
            const b = [s(p + 2), s(p)];
            ctx.beginPath(); ctx.moveTo(X(e.actual[0]), Y(e.actual[1])); ctx.lineTo(X(b[0]), Y(b[1])); trazar();
            e.actual = b;
            break;
          }
          case 0x041b: rect(s(p + 6), s(p + 4), s(p + 2), s(p)); rellenar(); trazar(); break;
          case 0x061c: rect(s(p + 10), s(p + 8), s(p + 6), s(p + 4)); rellenar(); trazar(); break;
          case 0x0418: {
            const x0 = X(s(p + 6)), y0 = Y(s(p + 4)), x1 = X(s(p + 2)), y1 = Y(s(p));
            ctx.beginPath(); ctx.ellipse((x0 + x1) / 2, (y0 + y1) / 2, Math.abs(x1 - x0) / 2, Math.abs(y1 - y0) / 2, 0, 0, Math.PI * 2); rellenar(); trazar();
            break;
          }
          case 0x0324: case 0x0325: {
            const n = v.getUint16(p, true);
            ctx.beginPath(); camino(puntos(p + 2, Math.min(n, (r.fin - p - 2) / 4 | 0)), r.funcion === 0x0324);
            if (r.funcion === 0x0324) rellenar();
            trazar();
            break;
          }
          case 0x0538: {
            const cuantos = v.getUint16(p, true);
            let q = p + 2 + cuantos * 2;
            ctx.beginPath();
            for (let i = 0; i < cuantos && q < r.fin; i++) {
              const n = v.getUint16(p + 2 + i * 2, true);
              camino(puntos(q, Math.min(n, (r.fin - q) / 4 | 0)), true);
              q += n * 4;
            }
            rellenar(); trazar();
            break;
          }
          case 0x061d: { // PATBLT: un rectángulo con el pincel
            const h = s(p + 4), w = s(p + 6), y = s(p + 8), x = s(p + 10);
            rect(x, y, x + w, y + h); rellenar();
            break;
          }
          case 0x0521: {
            const n = v.getUint16(p, true), q = p + 2 + n + (n & 1);
            texto(s(q + 2), s(q), cadenaDe(p + 2, n), null);
            break;
          }
          case 0x0a32: {
            const y = s(p), x = s(p + 2), n = v.getUint16(p + 4, true), opc = v.getUint16(p + 6, true);
            let q = p + 8;
            if (opc & 6) { if (opc & 2) { rect(s(q), s(q + 2), s(q + 4), s(q + 6)); ctx.fillStyle = e.fondo; ctx.fill(); } q += 8; }
            const t = cadenaDe(q, n);
            q += n + (n & 1);
            texto(x, y, t, q + n * 2 <= r.fin ? Array.from({ length: n }, (_, i) => s(q + i * 2)) : null);
            break;
          }
          case 0x0f43: await mapa(p + 22, r.fin, [s(p + 20), s(p + 18), s(p + 16), s(p + 14)], [s(p + 12), s(p + 10), s(p + 8), s(p + 6)]); break;
          case 0x0b41: if (r.fin - p > 24) await mapa(p + 20, r.fin, [s(p + 18), s(p + 16), s(p + 14), s(p + 12)], [s(p + 10), s(p + 8), s(p + 6), s(p + 4)]); break;
          case 0x0940: if (r.fin - p > 20) await mapa(p + 16, r.fin, [s(p + 14), s(p + 12), s(p + 10), s(p + 8)], [s(p + 6), s(p + 4), s(p + 10), s(p + 8)]); break;
          default: break;
        }
      } catch (error) { /* un registro que no se entiende no tira el resto del dibujo */ }
    }
    return canvas;
  }

  // ───────── TIFF ─────────
  // Las etiquetas que se usan: leer cualquiera dejaba que un archivo de 1 MB con miles de etiquetas de un millón de valores llenara la memoria.
  const ETIQUETAS = new Set([256, 257, 258, 259, 262, 266, 273, 277, 278, 279, 284, 317, 320, 322, 338]);
  const ANCHOS_DE_TIPO = [0, 1, 1, 2, 4, 8, 1, 1, 2, 4, 8, 4, 8];

  // La tabla guarda, por código, el código anterior y su última letra: ocupa siempre lo mismo (4096 entradas), aunque el archivo
  // siga escribiendo sin reiniciarla.
  function lzw(datos, esperado) {
    const salida = new Uint8Array(esperado);
    const previo = new Uint16Array(4096), letra = new Uint8Array(4096), largo = new Uint16Array(4096), primera = new Uint8Array(4096);
    for (let k = 0; k < 256; k++) { letra[k] = primera[k] = k; largo[k] = 1; }
    let n = 0, bits = 0, cuantos = 0, i = 0, ancho = 9, siguiente = 258, anterior = -1;
    while (n < esperado) {
      while (cuantos < ancho && i < datos.length) { bits = ((bits << 8) | datos[i++]) >>> 0; cuantos += 8; }
      if (cuantos < ancho) break;
      const codigo = (bits >>> (cuantos - ancho)) & ((1 << ancho) - 1);
      cuantos -= ancho;
      if (codigo === 257) break;
      if (codigo === 256) { ancho = 9; siguiente = 258; anterior = -1; continue; }
      if (codigo > 257 && (anterior < 0 || codigo > siguiente || (codigo === siguiente && siguiente > 4095))) break;
      if (anterior >= 0 && siguiente < 4096) {
        previo[siguiente] = anterior;
        primera[siguiente] = primera[anterior];
        letra[siguiente] = primera[codigo === siguiente ? anterior : codigo];
        largo[siguiente] = largo[anterior] + 1;
        siguiente++;
      }
      // Se escribe de atrás hacia adelante; lo que pase de lo esperado se pierde.
      for (let k = n + largo[codigo] - 1, c = codigo; k >= n; k--, c = previo[c]) if (k < esperado) salida[k] = letra[c];
      n += largo[codigo];
      anterior = codigo;
      if (siguiente >= (1 << ancho) - 1 && ancho < 12) ancho++;
    }
    return salida;
  }

  function packBits(datos, esperado) {
    const salida = new Uint8Array(esperado);
    let n = 0;
    for (let i = 0; i < datos.length && n < esperado;) {
      const c = (datos[i++] << 24) >> 24;
      if (c >= 0) for (let k = 0; k <= c && n < esperado; k++) salida[n++] = datos[i++];
      else if (c !== -128) { const b = datos[i++]; for (let k = 0; k <= -c && n < esperado; k++) salida[n++] = b; }
    }
    return salida;
  }

  async function inflar(datos, esperado) {
    const flujo = new Blob([datos]).stream().pipeThrough(new DecompressionStream('deflate'));
    const salida = new Uint8Array(esperado);
    let n = 0;
    // Se lee por partes y se corta en lo esperado: un archivo armado a propósito no se descomprime entero.
    for (const lector = flujo.getReader(); n < esperado;) {
      const { done, value } = await lector.read();
      if (done) break;
      salida.set(value.subarray(0, esperado - n), n);
      n += value.length;
      if (n >= esperado) lector.cancel().catch(() => {});
    }
    return salida;
  }

  async function tiff(entrada) {
    const bytes = entrada instanceof Uint8Array ? entrada : new Uint8Array(entrada);
    const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const orden = v.getUint16(0, false);
    if (orden !== 0x4949 && orden !== 0x4d4d) throw new Error('No es un TIFF.');
    const le = orden === 0x4949;
    const u16 = (o) => v.getUint16(o, le), u32 = (o) => v.getUint32(o, le);
    if (u16(2) !== 42) throw new Error('No es un TIFF.');
    const etiquetas = new Map();
    const ifd = u32(4);
    for (let i = 0, n = u16(ifd); i < n; i++) {
      const o = ifd + 2 + i * 12, tipo = u16(o + 2), cuantos = u32(o + 4), tam = ANCHOS_DE_TIPO[tipo] || 0;
      if (!tam || cuantos > 1e6 || !ETIQUETAS.has(u16(o)) || etiquetas.has(u16(o))) continue;
      const donde = tam * cuantos <= 4 ? o + 8 : u32(o + 8);
      if (donde + tam * cuantos > bytes.length) continue;
      etiquetas.set(u16(o), Array.from({ length: cuantos }, (_, k) => (tam === 1 ? bytes[donde + k] : tam === 2 ? u16(donde + k * 2) : u32(donde + k * tam))));
    }
    const uno = (t, defecto) => (etiquetas.has(t) ? etiquetas.get(t)[0] : defecto);
    const ancho = uno(256, 0), alto = uno(257, 0), bits = uno(258, 1), compresion = uno(259, 1), foto = uno(262, 1);
    const muestras = uno(277, 1), predictor = uno(317, 1);
    if (!(ancho > 0 && alto > 0 && ancho * alto <= MAX_PIXELES)) throw new Error('TIFF sin tamaño usable.');
    if (![1, 5, 8, 32773, 32946].includes(compresion) || uno(284, 1) !== 1 || etiquetas.has(322) || ![1, 4, 8, 16].includes(bits) || muestras > 8) throw new Error('TIFF de un tipo que no se lee.');
    // Los colores que no se conocen (YCbCr, Lab) o sin sus muestras completas saldrían con otros colores sin avisar.
    const minimas = { 0: 1, 1: 1, 2: 3, 3: 1, 5: 4 }[foto];
    if (!minimas || muestras < minimas || (foto === 3 && !etiquetas.has(320)) || ((foto === 2 || foto === 5) && bits < 8) || uno(266, 1) !== 1) throw new Error('TIFF de un tipo que no se lee.');
    const porFila = Math.ceil((ancho * muestras * bits) / 8);
    const filasPorTira = Math.min(uno(278, alto) || alto, alto);
    const tiras = etiquetas.get(273) || [], largos = etiquetas.get(279) || [];
    const datos = new Uint8Array(porFila * alto);
    for (let t = 0, fila = 0; t < tiras.length && fila < alto; t++, fila += filasPorTira) {
      const filas = Math.min(filasPorTira, alto - fila), esperado = porFila * filas;
      const tira = bytes.subarray(tiras[t], tiras[t] + (largos[t] ?? bytes.length));
      const parte = compresion === 1 ? tira.subarray(0, esperado) : compresion === 5 ? lzw(tira, esperado) : compresion === 32773 ? packBits(tira, esperado) : await inflar(tira, esperado);
      datos.set(parte, fila * porFila);
    }
    if (predictor === 2 && (bits === 8 || bits === 16)) {
      for (let y = 0; y < alto; y++) {
        const base = y * porFila;
        if (bits === 8) for (let x = muestras; x < ancho * muestras; x++) datos[base + x] = (datos[base + x] + datos[base + x - muestras]) & 255;
        else {
          const dv = new DataView(datos.buffer, base, porFila);
          for (let x = muestras; x < ancho * muestras; x++) dv.setUint16(x * 2, (dv.getUint16(x * 2, le) + dv.getUint16((x - muestras) * 2, le)) & 0xffff, le);
        }
      }
    }
    const paleta = etiquetas.get(320);
    const canvas = document.createElement('canvas');
    canvas.width = ancho; canvas.height = alto;
    const ctx = canvas.getContext('2d');
    const imagen = ctx.createImageData(ancho, alto);
    const maximo = bits === 16 ? 255 : (1 << bits) - 1;
    const muestra = (fila, k) => {
      if (bits === 8) return datos[fila + k];
      if (bits === 16) return datos[fila + k * 2 + (le ? 1 : 0)];
      const porByte = 8 / bits;
      return (datos[fila + Math.floor(k / porByte)] >> ((porByte - 1 - (k % porByte)) * bits)) & maximo;
    };
    const conAlfa = uno(338, 0) === 2 || uno(338, 0) === 1;
    for (let y = 0; y < alto; y++) {
      const fila = y * porFila;
      for (let x = 0; x < ancho; x++) {
        const k = x * muestras, d = (y * ancho + x) * 4;
        let r, g, b, a = 255;
        if (foto === 3 && paleta) {
          const i = muestra(fila, k), n = paleta.length / 3;
          r = paleta[i] >> 8; g = paleta[n + i] >> 8; b = paleta[2 * n + i] >> 8;
        } else if (foto === 2) {
          r = muestra(fila, k); g = muestra(fila, k + 1); b = muestra(fila, k + 2);
          if (muestras > 3 && conAlfa) a = muestra(fila, k + 3);
        } else if (foto === 5) {
          const c = muestra(fila, k), m = muestra(fila, k + 1), am = muestra(fila, k + 2), n = muestra(fila, k + 3);
          r = ((255 - c) * (255 - n)) / 255; g = ((255 - m) * (255 - n)) / 255; b = ((255 - am) * (255 - n)) / 255;
        } else {
          let gris = Math.round((muestra(fila, k) * 255) / maximo);
          if (foto === 0) gris = 255 - gris;
          r = g = b = gris;
          if (muestras > 1 && conAlfa) a = muestra(fila, k + 1);
        }
        imagen.data[d] = r; imagen.data[d + 1] = g; imagen.data[d + 2] = b; imagen.data[d + 3] = a;
      }
    }
    ctx.putImageData(imagen, 0, 0);
    return canvas;
  }

  window.ImagenesAntiguas = { wmf, tiff };
})();
