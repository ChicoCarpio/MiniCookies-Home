/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Escritores de audio propios. Las muestras entran como las da el navegador (un Float32Array por canal, de -1 a 1).
//
//   AudioCodificar.wav(canales, frecuencia, bits)        → Uint8Array  WAV PCM de 16 o 24 bits
//   AudioCodificar.flac(canales, frecuencia)             → Uint8Array  FLAC de 16 bits (predictores fijos y códigos de Rice; sin pérdida)
//   await AudioCodificar.admite(tipo, canales, frecuencia, bitrate)  → si el navegador codifica 'opus' o 'aac' (WebCodecs)
//   await AudioCodificar.opus(canales, bitrate, avance)  → Uint8Array  Ogg Opus (las muestras a 48000 Hz)
//   await AudioCodificar.aac(canales, frecuencia, bitrate, avance) → Uint8Array  AAC en ADTS
(function () {
  'use strict';

  // El navegador decodifica los enteros positivos dividiendo por tope − 1 y los negativos por tope: al volver a enteros, igual (si no, cambia el último bit).
  const entera = (x, tope) => { const n = Math.round(x * (x > 0 ? tope - 1 : tope)); return n > tope - 1 ? tope - 1 : n < -tope ? -tope : n || 0; };
  const ceder = () => new Promise((listo) => setTimeout(listo, 0));

  // ───────── WAV ─────────
  function wav(canales, frecuencia, bits) {
    const nc = canales.length, n = canales[0].length, ancho = bits === 24 ? 3 : 2, datos = n * nc * ancho;
    if (datos > 0xFFFFFFFF - 44) throw new Error('WAV: demasiado largo');
    const out = new Uint8Array(44 + datos + (datos & 1)), v = new DataView(out.buffer);
    const texto = (pos, s) => { for (let i = 0; i < s.length; i++) out[pos + i] = s.charCodeAt(i); };
    texto(0, 'RIFF'); v.setUint32(4, out.length - 8, true); texto(8, 'WAVE'); texto(12, 'fmt ');
    v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, nc, true); v.setUint32(24, frecuencia, true);
    v.setUint32(28, frecuencia * nc * ancho, true); v.setUint16(32, nc * ancho, true); v.setUint16(34, ancho * 8, true);
    texto(36, 'data'); v.setUint32(40, datos, true);
    const tope = bits === 24 ? 8388608 : 32768;
    let p = 44;
    for (let i = 0; i < n; i++) for (let c = 0; c < nc; c++) {
      const s = entera(canales[c][i], tope);
      out[p++] = s & 255; out[p++] = (s >> 8) & 255;
      if (ancho === 3) out[p++] = (s >> 16) & 255;
    }
    return out;
  }

  // ───────── FLAC ─────────
  const CRC8 = new Uint8Array(256), CRC16 = new Uint16Array(256);
  for (let i = 0; i < 256; i++) {
    let a = i, b = i << 8;
    for (let k = 0; k < 8; k++) { a = a & 0x80 ? ((a << 1) ^ 0x07) & 255 : (a << 1) & 255; b = b & 0x8000 ? ((b << 1) ^ 0x8005) & 65535 : (b << 1) & 65535; }
    CRC8[i] = a; CRC16[i] = b;
  }

  function escritorDeBits(capacidad) {
    let buf = new Uint8Array(capacidad), largo = 0, acum = 0, nbits = 0;
    function byte(b) {
      if (largo === buf.length) { const otro = new Uint8Array(buf.length * 2); otro.set(buf); buf = otro; }
      buf[largo++] = b;
    }
    function bits(valor, n) {   // n ≤ 24
      acum = ((acum << n) | (valor & ((1 << n) - 1))) >>> 0;
      nbits += n;
      while (nbits >= 8) { nbits -= 8; byte((acum >>> nbits) & 255); }
      acum &= (1 << nbits) - 1;
    }
    return {
      bits,
      unario(q) { while (q >= 16) { bits(0, 16); q -= 16; } bits(1, q + 1); },
      alinear() { if (nbits) bits(0, 8 - nbits); },
      largo: () => largo,
      datos: () => buf.subarray(0, largo),
      crc8(desde) { let c = 0; for (let i = desde; i < largo; i++) c = CRC8[c ^ buf[i]]; return c; },
      crc16(desde) { let c = 0; for (let i = desde; i < largo; i++) c = ((c << 8) ^ CRC16[(c >> 8) ^ buf[i]]) & 65535; return c; },
    };
  }

  const BLOQUE = 4096;

  // El residuo de cada predictor fijo (orden 0 a 4) sobre las muestras x, en r (desde el índice `orden`).
  function residuo(x, n, orden, r) {
    for (let i = orden; i < n; i++) {
      r[i] = orden === 0 ? x[i] : orden === 1 ? x[i] - x[i - 1] : orden === 2 ? x[i] - 2 * x[i - 1] + x[i - 2]
        : orden === 3 ? x[i] - 3 * x[i - 1] + 3 * x[i - 2] - x[i - 3] : x[i] - 4 * x[i - 1] + 6 * x[i - 2] - 4 * x[i - 3] + x[i - 4];
    }
  }

  // Reparte el residuo en 2^p particiones, cada una con su parámetro de Rice; devuelve la opción que menos bits ocupa.
  function particiones(u, n, orden) {
    let mejor = null;
    for (let p = 0; p <= 6; p++) {
      const cuantas = 1 << p;
      if (n % cuantas || n / cuantas <= orden) break;
      const tam = n / cuantas, params = [];
      let total = 0;
      for (let j = 0; j < cuantas; j++) {
        const desde = j ? j * tam : orden, hasta = (j + 1) * tam;
        let suma = 0;
        for (let i = desde; i < hasta; i++) suma += u[i];
        const media = suma / (hasta - desde);
        let k = media > 1 ? Math.floor(Math.log2(media)) : 0;
        if (k > 14) k = 14;
        let bitsAqui = 4;
        for (let i = desde; i < hasta; i++) bitsAqui += (u[i] >>> k) + 1 + k;
        params.push(k);
        total += bitsAqui;
      }
      if (!mejor || total < mejor.total) mejor = { total, p, params };
    }
    return mejor;
  }

  function subcuadro(w, x, n, r, u) {
    let constante = true;
    for (let i = 1; i < n && constante; i++) constante = x[i] === x[0];
    if (constante) { w.bits(0, 8); w.bits(x[0], 16); return; }
    let orden = 0, menor = Infinity;
    for (let o = 0; o <= Math.min(4, n - 1); o++) {
      residuo(x, n, o, r);
      let s = 0;
      for (let i = o; i < n; i++) s += r[i] < 0 ? -r[i] : r[i];
      if (s < menor) { menor = s; orden = o; }
    }
    residuo(x, n, orden, r);
    for (let i = orden; i < n; i++) u[i] = r[i] >= 0 ? 2 * r[i] : -2 * r[i] - 1;
    const rice = particiones(u, n, orden);
    if (!rice || rice.total + orden * 16 >= n * 16) {   // tal cual ocupa menos
      w.bits(2, 8);
      for (let i = 0; i < n; i++) w.bits(x[i], 16);
      return;
    }
    w.bits((8 | orden) << 1, 8);
    for (let i = 0; i < orden; i++) w.bits(x[i], 16);
    w.bits(0, 2); w.bits(rice.p, 4);
    const tam = n >> rice.p;
    for (let j = 0; j < 1 << rice.p; j++) {
      const k = rice.params[j];
      w.bits(k, 4);
      for (let i = j ? j * tam : orden; i < (j + 1) * tam; i++) { w.unario(u[i] >>> k); if (k) w.bits(u[i], k); }
    }
  }

  function numeroDeCuadro(w, n) {   // como UTF-8, extendido
    if (n < 0x80) { w.bits(n, 8); return; }
    let extra = 1;
    while (n >= 2 ** (5 * extra + 6)) extra++;
    w.bits((0xFF << (7 - extra)) & 0xFF | Math.floor(n / 2 ** (6 * extra)), 8);
    for (let i = extra - 1; i >= 0; i--) w.bits(0x80 | (Math.floor(n / 2 ** (6 * i)) & 0x3F), 8);
  }

  function flac(canales, frecuencia) {
    const nc = canales.length, n = canales[0].length;
    if (nc < 1 || nc > 8 || !(frecuencia > 0 && frecuencia < 655351)) throw new Error('FLAC: canales o frecuencia fuera de rango');
    const w = escritorDeBits(Math.max(1024, n * nc));
    for (const b of [0x66, 0x4C, 0x61, 0x43, 0x80, 0, 0, 34]) w.bits(b, 8);
    w.bits(BLOQUE, 16); w.bits(BLOQUE, 16); w.bits(0, 24); w.bits(0, 24);
    w.bits(frecuencia, 20); w.bits(nc - 1, 3); w.bits(15, 5);
    w.bits(Math.floor(n / 2 ** 32), 4); w.bits(Math.floor(n / 65536) & 65535, 16); w.bits(n & 65535, 16);
    for (let i = 0; i < 16; i++) w.bits(0, 8);   // MD5 sin calcular (permitido)
    const x = new Int32Array(BLOQUE), r = new Int32Array(BLOQUE), u = new Uint32Array(BLOQUE);
    for (let inicio = 0, cuadro = 0; inicio < n; inicio += BLOQUE, cuadro++) {
      const largo = Math.min(BLOQUE, n - inicio), desde = w.largo();
      w.bits(0xFFF8, 16);
      w.bits(largo === BLOQUE ? 0xC : 0x7, 4); w.bits(0, 4);
      w.bits(nc - 1, 4); w.bits(4, 3); w.bits(0, 1);
      numeroDeCuadro(w, cuadro);
      if (largo !== BLOQUE) w.bits(largo - 1, 16);
      w.bits(w.crc8(desde), 8);
      for (let c = 0; c < nc; c++) {
        for (let i = 0; i < largo; i++) x[i] = entera(canales[c][inicio + i], 32768);
        subcuadro(w, x, largo, r, u);
      }
      w.alinear();
      w.bits(w.crc16(desde), 16);
    }
    return w.datos().slice();
  }

  // ───────── WebCodecs: Opus (en Ogg) y AAC (ADTS) ─────────
  const config = (tipo, nc, frecuencia, bitrate) => (tipo === 'opus'
    ? { codec: 'opus', sampleRate: 48000, numberOfChannels: nc, bitrate: bitrate || 128000 }
    : { codec: 'mp4a.40.2', sampleRate: frecuencia, numberOfChannels: nc, bitrate: bitrate || 128000, aac: { format: 'adts' } });

  async function admite(tipo, canales, frecuencia, bitrate) {
    if (typeof AudioEncoder === 'undefined' || canales > 2) return false;
    try { return !!(await AudioEncoder.isConfigSupported(config(tipo, canales, frecuencia, bitrate))).supported; } catch (e) { return false; }
  }

  async function codificar(cfg, canales, avance) {
    const trozos = [];
    let descripcion = null, fallo = null;
    const enc = new AudioEncoder({
      output: (chunk, meta) => {
        if (meta && meta.decoderConfig && meta.decoderConfig.description && !descripcion) descripcion = new Uint8Array(meta.decoderConfig.description.slice(0));
        const b = new Uint8Array(chunk.byteLength);
        chunk.copyTo(b);
        trozos.push({ datos: b, duracion: chunk.duration });
      },
      error: (e) => { fallo = e; },
    });
    enc.configure(cfg);
    const n = canales[0].length, nc = canales.length, paso = 48000;
    for (let i = 0; i < n && !fallo; i += paso) {
      const largo = Math.min(paso, n - i), plano = new Float32Array(largo * nc);
      for (let c = 0; c < nc; c++) plano.set(canales[c].subarray(i, i + largo), c * largo);
      const d = new AudioData({ format: 'f32-planar', sampleRate: cfg.sampleRate, numberOfFrames: largo, numberOfChannels: nc, timestamp: Math.round(i / cfg.sampleRate * 1e6), data: plano });
      enc.encode(d);
      d.close();
      while (enc.encodeQueueSize > 4 && !fallo) await ceder();
      if (avance) avance((i + largo) / n);
      await ceder();
    }
    if (!fallo) await enc.flush();
    if (enc.state !== 'closed') enc.close();
    if (fallo) throw fallo;
    return { trozos, descripcion };
  }

  // Páginas Ogg: un paquete (o varios) por página, con su posición en muestras y un CRC propio.
  const CRC_OGG = new Uint32Array(256);
  for (let i = 0; i < 256; i++) { let c = i << 24; for (let k = 0; k < 8; k++) c = c & 0x80000000 ? (c << 1) ^ 0x04C11DB7 : c << 1; CRC_OGG[i] = c >>> 0; }

  function pagina(paquetes, tipo, posicion, serie, numero) {
    const segmentos = [];
    let datos = 0;
    for (const p of paquetes) { for (let r = p.length; r >= 255; r -= 255) segmentos.push(255); segmentos.push(p.length % 255); datos += p.length; }
    const out = new Uint8Array(27 + segmentos.length + datos), v = new DataView(out.buffer);
    out.set([0x4F, 0x67, 0x67, 0x53, 0, tipo]);
    v.setUint32(6, posicion % 4294967296, true); v.setUint32(10, Math.floor(posicion / 4294967296), true);
    v.setUint32(14, serie, true); v.setUint32(18, numero, true);
    out[26] = segmentos.length; out.set(segmentos, 27);
    let pos = 27 + segmentos.length;
    for (const p of paquetes) { out.set(p, pos); pos += p.length; }
    let c = 0;
    for (let i = 0; i < out.length; i++) c = ((c << 8) ^ CRC_OGG[(c >>> 24) ^ out[i]]) >>> 0;
    v.setUint32(22, c, true);
    return out;
  }

  const unir = (partes) => {
    const out = new Uint8Array(partes.reduce((a, p) => a + p.length, 0));
    let pos = 0;
    for (const p of partes) { out.set(p, pos); pos += p.length; }
    return out;
  };

  async function opus(canales, bitrate, avance) {
    const nc = canales.length, total = canales[0].length;
    const { trozos, descripcion } = await codificar(config('opus', nc, 48000, bitrate), canales, avance);
    let cabeza = descripcion;
    if (!cabeza || cabeza.length < 19) {
      cabeza = new Uint8Array(19);
      cabeza.set([0x4F, 0x70, 0x75, 0x73, 0x48, 0x65, 0x61, 0x64, 1, nc, 0x38, 1, 0x80, 0xBB, 0, 0, 0, 0, 0]);
    }
    const salto = cabeza[10] | (cabeza[11] << 8);
    const etiquetas = new TextEncoder().encode('OpusTags\u000c\u0000\u0000\u0000Mini Cookies\u0000\u0000\u0000\u0000');
    const serie = 0x4D43, paginas = [pagina([cabeza], 2, 0, serie, 0), pagina([etiquetas], 0, 0, serie, 1)];
    let posicion = 0, grupo = [], segmentos = 0, numero = 2;
    for (let i = 0; i < trozos.length; i++) {
      const t = trozos[i];
      grupo.push(t.datos);
      segmentos += Math.floor(t.datos.length / 255) + 1;
      posicion += Math.round((t.duracion || 20000) * 0.048);
      const ultimo = i === trozos.length - 1;
      if (ultimo || grupo.length === 50 || segmentos + Math.floor(trozos[i + 1].datos.length / 255) + 1 > 255) {
        // La última posición recorta el relleno del codificador: se oye justo lo que había.
        paginas.push(pagina(grupo, ultimo ? 4 : 0, ultimo ? Math.min(posicion, total + salto) : posicion, serie, numero++));
        grupo = []; segmentos = 0;
      }
    }
    return unir(paginas);
  }

  async function aac(canales, frecuencia, bitrate, avance) {
    const { trozos } = await codificar(config('aac', canales.length, frecuencia, bitrate), canales, avance);
    return unir(trozos.map((t) => t.datos));
  }

  globalThis.AudioCodificar = { wav, flac, admite, opus, aac };
})();
