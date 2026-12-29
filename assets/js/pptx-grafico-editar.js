/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Datos de un gráfico de PowerPoint para editarlos: las categorías, los nombres de las series y sus valores. Al cambiarlos se reescriben las cachés del
// gráfico (c:strCache, c:numCache), sus referencias y las celdas del libro de Excel incrustado, así PowerPoint muestra lo mismo al abrir sus datos.
//
//   const g = await GraficoEditar.leer(zip, rutaDiapositiva, idDelMarco);   // { categorias, series: [{ nombre, valores }], … } o null (dispersión de
//                                                                           //   burbujas, categorías de varios niveles o series con categorías distintas)
//   const cambios = await GraficoEditar.escribir(zip, g, { categorias, series });   // [{ ruta, datos, antes }] para PresentacionEditable
//   GraficoEditar.aTexto(g, coma) / GraficoEditar.deTexto(texto, g)         // la tabla «categoría;serie 1;serie 2» del cuadro de diálogo
// Requiere zip-propio.js.
(function () {
  'use strict';
  const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NS_S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const CABECERA = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const MAX_FILAS = 2000;

  const analizar = (t) => new DOMParser().parseFromString(t, 'application/xml');
  const escribirXml = (doc) => CABECERA + new XMLSerializer().serializeToString(doc.documentElement);
  const hijo = (e, n) => (e ? [...e.children].find((x) => x.localName === n) || null : null);
  const hijos = (e, n) => (e ? [...e.children].filter((x) => x.localName === n) : []);
  const resolver = (desde, destino) => new URL(destino, 'http://p/' + desde).pathname.slice(1);

  async function relaciones(zip, ruta) {
    const f = zip.file(ruta.replace(/([^/]+)$/, '_rels/$1.rels'));
    if (!f) return [];
    return [...analizar(await f.async('string')).getElementsByTagName('Relationship')]
      .map((r) => ({ id: r.getAttribute('Id'), tipo: r.getAttribute('Type') || '', destino: r.getAttribute('TargetMode') === 'External' ? null : resolver(ruta, r.getAttribute('Target')) }));
  }

  // Lo que hay en c:tx, c:cat, c:val… : la fórmula de su referencia (si la tiene) y los puntos guardados
  function fuente(el) {
    const ref = hijo(el, 'strRef') || hijo(el, 'numRef');
    if (hijo(el, 'multiLvlStrRef')) return null;
    const cache = ref ? hijo(ref, 'strCache') || hijo(ref, 'numCache') : hijo(el, 'strLit') || hijo(el, 'numLit');
    if (!cache) return ref ? { ref, f: (hijo(ref, 'f') || {}).textContent || '', puntos: [], cache: null } : null;
    const pts = hijos(cache, 'pt');
    const n = Math.max(parseInt((hijo(cache, 'ptCount') || { getAttribute: () => '0' }).getAttribute('val'), 10) || 0, ...pts.map((p) => +p.getAttribute('idx') + 1), 0);
    if (n > MAX_FILAS) return null;
    const puntos = new Array(n).fill('');
    for (const p of pts) puntos[+p.getAttribute('idx')] = (hijo(p, 'v') || {}).textContent || '';
    return { ref, f: ref ? (hijo(ref, 'f') || {}).textContent || '' : '', puntos, cache };
  }

  function seriesDe(doc) {
    const area = doc.getElementsByTagNameNS(NS_C, 'plotArea')[0];
    if (!area) return [];
    const sal = [];
    for (const tipo of area.children) if (/Chart$/.test(tipo.localName)) for (const ser of hijos(tipo, 'ser')) sal.push({ tipo: tipo.localName, ser });
    return sal.sort((a, b) => +(hijo(a.ser, 'order') || a.ser).getAttribute('val') - +(hijo(b.ser, 'order') || b.ser).getAttribute('val'));
  }

  async function leer(zip, rutaDiapositiva, idMarco) {
    const dia = zip.file(rutaDiapositiva);
    if (!dia) return null;
    const doc = analizar(await dia.async('string'));
    const marco = [...doc.getElementsByTagName('p:graphicFrame')].find((m) => { const nv = m.getElementsByTagName('p:cNvPr')[0]; return nv && nv.getAttribute('id') === String(idMarco); });
    const ref = marco && marco.getElementsByTagNameNS(NS_C, 'chart')[0];
    if (!ref) return null;
    const rel = (await relaciones(zip, rutaDiapositiva)).find((r) => r.id === ref.getAttributeNS(NS_R, 'id'));
    if (!rel || !rel.destino || !zip.file(rel.destino)) return null;
    const chart = analizar(await zip.file(rel.destino).async('string'));
    const lista = seriesDe(chart);
    if (!lista.length || lista.some((s) => s.tipo === 'bubbleChart')) return null;
    const series = [];
    let categorias = null;
    for (const { ser } of lista) {
      const cat = hijo(ser, 'cat') || hijo(ser, 'xVal'), val = hijo(ser, 'val') || hijo(ser, 'yVal'), tx = hijo(ser, 'tx');
      const c = cat ? fuente(cat) : null, v = val ? fuente(val) : null;
      if (!v || (cat && !c)) return null;
      const n = tx ? fuente(tx) : null;
      const nombre = n ? n.puntos[0] || '' : tx && hijo(tx, 'v') ? hijo(tx, 'v').textContent : '';
      const cats = c ? c.puntos : v.puntos.map((_, i) => String(i + 1));
      if (categorias === null) categorias = cats.slice();
      // todas las series tienen que compartir las categorías: así cabe en una tabla
      else if (c && (cats.length !== categorias.length || cats.some((x, i) => x !== categorias[i]))) return null;
      series.push({ nombre, valores: v.puntos.slice() });
    }
    for (const s of series) while (s.valores.length < categorias.length) s.valores.push('');
    // en un gráfico de dispersión la primera columna son los valores del eje horizontal: números
    return { ruta: rel.destino, categorias, series, xNumerica: lista.some((s) => s.tipo === 'scatterChart') };
  }

  // ───────── La tabla del cuadro de diálogo ─────────
  function aTexto(g, coma) {
    const celda = (x) => String(x == null ? '' : x).replace(/[;\t\r\n]+/g, ' ');
    const numero = (x) => (coma ? celda(x).replace('.', ',') : celda(x));
    return [['', ...g.series.map((s) => s.nombre)].map(celda).join(';'), ...g.categorias.map((c, i) => [g.xNumerica ? numero(c) : celda(c), ...g.series.map((s) => numero(s.valores[i]))].join(';'))].join('\n');
  }
  // Devuelve { categorias, series } o { error: 'columnas'|'vacio'|'numero'|'grande', fila }
  function deTexto(texto, g) {
    const lineas = String(texto).split(/\r?\n/);
    while (lineas.length && !lineas[lineas.length - 1].trim()) lineas.pop();
    if (lineas.length < 2) return { error: 'vacio' };
    if (lineas.length - 1 > MAX_FILAS) return { error: 'grande' };
    const filas = lineas.map((l) => (l.indexOf('\t') >= 0 ? l.split('\t') : l.split(';')).map((c) => c.trim()));
    const nC = g.series.length + 1;
    for (let i = 0; i < filas.length; i++) if (filas[i].length !== nC) return { error: 'columnas', fila: i + 1 };
    const series = g.series.map((s, k) => ({ nombre: filas[0][k + 1], valores: [] }));
    for (let i = 1; i < filas.length; i++) {
      for (let k = g.xNumerica ? -1 : 0; k < series.length; k++) {
        let x = filas[i][k + 1];
        if (x !== '') {
          // coma o punto decimal; con los dos, el último es el decimal y el otro separa miles
          const coma = x.lastIndexOf(','), punto = x.lastIndexOf('.');
          x = coma > punto ? x.replace(/\./g, '').replace(',', '.') : x.replace(/,/g, '');
          x = x.replace(/\s/g, '');
          if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(x)) return { error: 'numero', fila: i + 1 };
          x = String(Number(x));
        }
        if (k < 0) filas[i][0] = x; else series[k].valores.push(x);
      }
    }
    return { categorias: filas.slice(1).map((f) => f[0]), series };
  }

  // ───────── Referencias de celdas ─────────
  const numeroColumna = (l) => [...l].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const letras = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
  // 'Hoja 1'!$B$2:$B$5 → { hoja, prefijo, col, fila, col2, fila2 }
  function rango(f) {
    const m = /^('(?:[^']|'')+'|[^'!]+)!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(f || '');
    if (!m) return null;
    return { prefijo: m[1], hoja: m[1].replace(/^'|'$/g, '').replace(/''/g, "'"), col: numeroColumna(m[2]), fila: +m[3], col2: numeroColumna(m[4] || m[2]), fila2: +(m[5] || m[3]) };
  }
  // la misma referencia con `n` filas (solo columnas verticales: es como PowerPoint arma sus datos)
  const conFilas = (r, n) => r.prefijo + '!$' + letras(r.col) + '$' + r.fila + (n > 1 ? ':$' + letras(r.col) + '$' + (r.fila + n - 1) : '');

  function ponerCache(el, valores, numerico, celdas) {
    const f = fuente(el);
    if (!f) return;
    const doc = el.ownerDocument, crear = (n, texto) => { const e = doc.createElementNS(NS_C, 'c:' + n); if (texto !== undefined) e.textContent = texto; return e; };
    let cache = f.cache;
    if (!cache) { cache = crear(numerico ? 'numCache' : 'strCache'); f.ref.appendChild(cache); }
    const esNumero = cache.localName === 'numCache' || cache.localName === 'numLit';
    for (const e of [...cache.children]) if (e.localName === 'pt' || e.localName === 'ptCount') e.remove();
    const resto = cache.firstElementChild && cache.firstElementChild.localName === 'formatCode' ? cache.firstElementChild.nextSibling : cache.firstChild;
    const cuenta = crear('ptCount');
    cuenta.setAttribute('val', String(valores.length));
    cache.insertBefore(cuenta, resto);
    const despues = cuenta.nextSibling;
    valores.forEach((v, i) => {
      if (v === '' || (esNumero && !Number.isFinite(Number(v)))) return;
      const pt = crear('pt');
      pt.setAttribute('idx', String(i));
      pt.appendChild(crear('v', String(v)));
      cache.insertBefore(pt, despues);
    });
    const r = f.ref && rango(f.f);
    if (!r || r.col !== r.col2) return;
    hijo(f.ref, 'f').textContent = conFilas(r, valores.length);
    // las celdas del libro: las nuevas con su valor y las que sobran, vacías
    const antes = r.fila2 - r.fila + 1;
    for (let i = 0; i < Math.max(antes, valores.length); i++) celdas.push({ hoja: r.hoja, col: r.col, fila: r.fila + i, valor: i < valores.length ? valores[i] : '', numero: esNumero });
  }

  async function libroCon(bytes, celdas) {
    const libro = await ZipPropio.loadAsync(bytes);
    const wb = analizar(await libro.file('xl/workbook.xml').async('string'));
    const rels = await relaciones(libro, 'xl/workbook.xml');
    const hojas = new Map();
    for (const s of wb.getElementsByTagNameNS(NS_S, 'sheet')) {
      const rel = rels.find((r) => r.id === s.getAttributeNS(NS_R, 'id'));
      if (rel) hojas.set(s.getAttribute('name'), rel.destino);
    }
    for (const nombre of new Set(celdas.map((c) => c.hoja))) {
      const ruta = hojas.get(nombre);
      if (!ruta || !libro.file(ruta)) continue;
      const doc = analizar(await libro.file(ruta).async('string'));
      const datos = doc.getElementsByTagNameNS(NS_S, 'sheetData')[0];
      const crear = (n) => doc.createElementNS(NS_S, n);
      for (const c of celdas.filter((x) => x.hoja === nombre)) {
        let fila = hijos(datos, 'row').find((f) => +f.getAttribute('r') === c.fila);
        if (!fila) {
          fila = crear('row'); fila.setAttribute('r', String(c.fila));
          datos.insertBefore(fila, hijos(datos, 'row').find((f) => +f.getAttribute('r') > c.fila) || null);
        }
        fila.removeAttribute('spans');
        const ref = letras(c.col) + c.fila;
        let celda = hijos(fila, 'c').find((x) => x.getAttribute('r') === ref);
        if (!celda) {
          celda = crear('c'); celda.setAttribute('r', ref);
          fila.insertBefore(celda, hijos(fila, 'c').find((x) => numeroColumna(x.getAttribute('r').replace(/\d+/g, '')) > c.col) || null);
        }
        while (celda.firstChild) celda.firstChild.remove();
        celda.removeAttribute('t');
        if (c.valor === '') continue;
        if (c.numero && Number.isFinite(Number(c.valor))) { const v = crear('v'); v.textContent = String(c.valor); celda.appendChild(v); }
        else {
          celda.setAttribute('t', 'inlineStr');
          const is = crear('is'), t = crear('t');
          t.textContent = String(c.valor); t.setAttribute('xml:space', 'preserve');
          is.appendChild(t); celda.appendChild(is);
        }
      }
      const dim = doc.getElementsByTagNameNS(NS_S, 'dimension')[0];
      if (dim) dim.remove();
      libro.file(ruta, escribirXml(doc));
      await ajustarTablas(libro, ruta, doc, celdas.filter((x) => x.hoja === nombre));
    }
    return libro.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  // La tabla del libro (PowerPoint arma los datos como tabla): su rango sigue a las filas, y los nombres de columna tienen que ser los de la fila de títulos
  // (si no coinciden, Excel dice que el libro está dañado)
  async function ajustarTablas(libro, rutaHoja, hoja, celdas) {
    for (const rel of await relaciones(libro, rutaHoja)) {
      if (!/\/table$/.test(rel.tipo) || !libro.file(rel.destino)) continue;
      const doc = analizar(await libro.file(rel.destino).async('string'));
      const tabla = doc.documentElement;
      const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(tabla.getAttribute('ref') || '');
      if (!m) continue;
      const c1 = numeroColumna(m[1]), c2 = numeroColumna(m[3]), f1 = +m[2];
      const usadas = celdas.filter((c) => c.col >= c1 && c.col <= c2 && c.fila > f1 && c.valor !== '').map((c) => c.fila);
      if (!usadas.length) continue;
      const ref = m[1] + f1 + ':' + m[3] + Math.max(...usadas);
      tabla.setAttribute('ref', ref);
      const filtro = tabla.getElementsByTagNameNS(NS_S, 'autoFilter')[0];
      if (filtro) filtro.setAttribute('ref', ref);
      const columnas = [...tabla.getElementsByTagNameNS(NS_S, 'tableColumn')];
      const vistos = new Set();
      columnas.forEach((col, i) => {
        const titulo = celdas.find((c) => c.fila === f1 && c.col === c1 + i);
        let nombre = titulo && titulo.valor !== '' ? String(titulo.valor) : col.getAttribute('name');
        for (let n = 2; vistos.has(nombre.toLowerCase()); n++) nombre = String(titulo.valor) + n;
        vistos.add(nombre.toLowerCase());
        col.setAttribute('name', nombre);
      });
      libro.file(rel.destino, escribirXml(doc));
    }
  }

  async function escribir(zip, g, nuevo) {
    const antes = await zip.file(g.ruta).async('string');
    const chart = analizar(antes), celdas = [];
    seriesDe(chart).forEach(({ ser }, k) => {
      const s = nuevo.series[k];
      if (!s) return;
      const tx = hijo(ser, 'tx'), cat = hijo(ser, 'cat') || hijo(ser, 'xVal'), val = hijo(ser, 'val') || hijo(ser, 'yVal');
      if (tx && hijo(tx, 'v')) hijo(tx, 'v').textContent = s.nombre;
      else if (tx) ponerCache(tx, [s.nombre], false, celdas);
      if (cat) ponerCache(cat, nuevo.categorias, false, celdas);
      ponerCache(val, s.valores, true, celdas);
    });
    const cambios = [{ ruta: g.ruta, datos: escribirXml(chart), antes }];
    // el libro incrustado (si el gráfico lo tiene y es un .xlsx)
    const externo = chart.getElementsByTagNameNS(NS_C, 'externalData')[0];
    const rel = externo && (await relaciones(zip, g.ruta)).find((r) => r.id === externo.getAttributeNS(NS_R, 'id'));
    if (rel && rel.destino && /\.xls[xm]$/i.test(rel.destino) && zip.file(rel.destino) && celdas.length) {
      const bytes = await zip.file(rel.destino).async('uint8array');
      cambios.push({ ruta: rel.destino, datos: await libroCon(bytes, celdas), antes: bytes });
    }
    return cambios;
  }

  globalThis.GraficoEditar = { leer, escribir, aTexto, deTexto };
})();
