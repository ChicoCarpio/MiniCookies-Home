/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Datos de un gráfico de PowerPoint para editarlos: las categorías, los nombres de las series y sus valores. Al cambiarlos se reescriben las cachés del
// gráfico (c:strCache, c:numCache), sus referencias y las celdas del libro de Excel incrustado, así PowerPoint muestra lo mismo al abrir sus datos.
//
//   const g = await GraficoEditar.leer(zip, rutaDiapositiva, idDelMarco);   // { categorias, series: [{ nombre, valores }], … } o null (dispersión de
//                                                                           //   burbujas, categorías de varios niveles o series con categorías distintas)
//   const cambios = await GraficoEditar.escribir(zip, g, { categorias, series });   // [{ ruta, datos, antes }] para PresentacionEditable
//   GraficoEditar.aTexto(g, coma) / GraficoEditar.deTexto(texto, g, coma)   // la tabla «categoría;serie 1;serie 2» del cuadro de diálogo
// Requiere zip-propio.js.
(function () {
  'use strict';
  const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NS_S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const CABECERA = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const MAX_FILAS = 2000, FILAS_HOJA = 1048576, COLUMNAS_HOJA = 16384;

  const analizar = (t) => new DOMParser().parseFromString(t, 'application/xml');
  const escribirXml = (doc) => CABECERA + new XMLSerializer().serializeToString(doc.documentElement);
  const hijo = (e, n) => (e ? [...e.children].find((x) => x.localName === n) || null : null);
  const hijos = (e, n) => (e ? [...e.children].filter((x) => x.localName === n) : []);
  const resolver = (desde, destino) => { try { return new URL(destino || '', 'http://p/' + desde).pathname.slice(1); } catch (e) { return null; } };
  // lo que un XML no puede llevar (una tabulación vertical pegada desde PowerPoint, por ejemplo) dejaría el archivo dañado
  const limpio = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, ' ');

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
    const pts = [];
    let n = parseInt((hijo(cache, 'ptCount') || { getAttribute: () => '0' }).getAttribute('val'), 10) || 0;
    for (const p of hijos(cache, 'pt')) {
      const i = Number(p.getAttribute('idx') || NaN);
      if (Number.isInteger(i) && i >= 0) { pts.push([i, p]); n = Math.max(n, i + 1); }
    }
    if (n > MAX_FILAS) return null;
    const puntos = new Array(Math.max(n, 0)).fill('');
    for (const [i, p] of pts) puntos[i] = (hijo(p, 'v') || {}).textContent || '';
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
    // una serie puede tener más valores que categorías: esas filas van con la categoría vacía
    const filas = series.reduce((m, s) => Math.max(m, s.valores.length), categorias.length);
    while (categorias.length < filas) categorias.push('');
    for (const s of series) while (s.valores.length < filas) s.valores.push('');
    // en un gráfico de dispersión la primera columna son los valores del eje horizontal: números
    return { ruta: rel.destino, categorias, series, xNumerica: lista.some((s) => s.tipo === 'scatterChart') };
  }

  // ───────── La tabla del cuadro de diálogo ─────────
  const celda = (x) => String(x == null ? '' : x).replace(/[;\t\r\n]+/g, ' ');
  const conComa = (x, coma) => (coma ? celda(x).replace('.', ',') : celda(x));
  function aTexto(g, coma) {
    const numero = (x) => conComa(x, coma);
    return [['', ...g.series.map((s) => s.nombre)].map(celda).join(';'), ...g.categorias.map((c, i) => [g.xNumerica ? numero(c) : celda(c), ...g.series.map((s) => numero(s.valores[i]))].join(';'))].join('\n');
  }
  // Devuelve { categorias, series } o { error: 'columnas'|'vacio'|'numero'|'grande', fila }
  // `coma` es el mismo de aTexto: con false (inglés), «1,234» son mil doscientos treinta y cuatro. Lo que no se tocó vuelve exactamente como estaba en el
  // archivo (un nombre con punto y coma, un «#N/A»).
  function deTexto(texto, g, coma) {
    const lineas = limpio(texto).split(/\r?\n/);
    while (lineas.length && !lineas[lineas.length - 1].trim()) lineas.pop();
    if (lineas.length < 2) return { error: 'vacio' };
    if (lineas.length - 1 > MAX_FILAS) return { error: 'grande' };
    const filas = lineas.map((l) => (l.indexOf('\t') >= 0 ? l.split('\t') : l.split(';')).map((c) => c.trim()));
    const nC = g.series.length + 1;
    for (let i = 0; i < filas.length; i++) if (filas[i].length !== nC) return { error: 'columnas', fila: i + 1 };
    const series = g.series.map((s, k) => ({ nombre: s.nombre !== undefined && celda(s.nombre).trim() === filas[0][k + 1] ? s.nombre : filas[0][k + 1], valores: [] }));
    for (let i = 1; i < filas.length; i++) {
      for (let k = g.xNumerica ? -1 : 0; k < series.length; k++) {
        let x = filas[i][k + 1];
        const deAntes = (k < 0 ? g.categorias || [] : g.series[k].valores || [])[i - 1];
        if (deAntes && conComa(deAntes, coma).trim() === x) x = deAntes;
        else if (x !== '') {
          if (coma === false && /^[-+]?\d{1,3}(,\d{3})+(\.\d*)?$/.test(x)) x = x.replace(/,/g, '');
          // coma o punto decimal; con los dos, el último es el decimal y el otro separa miles
          const posComa = x.lastIndexOf(','), punto = x.lastIndexOf('.');
          x = posComa > punto ? x.replace(/\./g, '').replace(',', '.') : x.replace(/,/g, '');
          x = x.replace(/\s/g, '');
          if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(x) || !Number.isFinite(Number(x))) return { error: 'numero', fila: i + 1 };
          x = String(Number(x));
        }
        if (k < 0) filas[i][0] = x; else series[k].valores.push(x);
      }
    }
    return { categorias: filas.slice(1).map((f, i) => { const de = (g.categorias || [])[i]; return de && celda(de).trim() === f[0] ? de : f[0]; }), series };
  }

  // ───────── Referencias de celdas ─────────
  const numeroColumna = (l) => [...l].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const letras = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
  // 'Hoja 1'!$B$2:$B$5 → { hoja, prefijo, col, fila, col2, fila2 }
  function rango(f) {
    const m = /^('(?:[^']|'')+'|[^'!]+)!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(f || '');
    if (!m) return null;
    const r = { prefijo: m[1], hoja: m[1].replace(/^'|'$/g, '').replace(/''/g, "'"), col: numeroColumna(m[2]), fila: +m[3], col2: numeroColumna(m[4] || m[2]), fila2: +(m[5] || m[3]) };
    // la referencia viene del archivo: fuera de la hoja, o al revés, no se usa
    return r.fila >= 1 && r.fila <= r.fila2 && r.fila2 <= FILAS_HOJA && r.col <= r.col2 && r.col2 <= COLUMNAS_HOJA ? r : null;
  }
  // la misma referencia con `n` lugares hacia abajo o, si las series van por filas, hacia la derecha
  const conLugares = (r, n, porFilas) => r.prefijo + '!$' + letras(r.col) + '$' + r.fila + (n > 1 ? ':$' + letras(r.col + (porFilas ? n - 1 : 0)) + '$' + (r.fila + (porFilas ? 0 : n - 1)) : '');
  // ¿Las series van por filas (los datos hacia la derecha)? Con una sola categoría lo dice el nombre: está al lado del valor y no arriba.
  function vanPorFilas(lista) {
    const de = (el) => { const x = el && fuente(el); return x ? rango(x.f) : null; };
    return lista.some(({ ser }) => {
      const v = de(hijo(ser, 'val') || hijo(ser, 'yVal')), n = de(hijo(ser, 'tx'));
      if (!v || v.fila !== v.fila2) return false;
      return v.col !== v.col2 || (!!n && n.fila === v.fila && n.col !== v.col);
    });
  }
  // Las categorías eran números (años) y ahora hay texto: la referencia pasa a ser de texto, que si no esa categoría queda en blanco
  function pasarATexto(el, f) {
    const doc = el.ownerDocument, crear = (n) => doc.createElementNS(NS_C, 'c:' + n), cache = crear(f.ref ? 'strCache' : 'strLit');
    if (f.ref) {
      const ref = crear('strRef'), formula = crear('f');
      formula.textContent = f.f;
      ref.append(formula, cache);
      f.ref.replaceWith(ref);
    } else f.cache.replaceWith(cache);
    return fuente(el);
  }

  function ponerCache(el, valores, numerico, celdas, porFilas) {
    let f = fuente(el);
    if (!f) return;
    const puntos = f.puntos, conNumeros = numerico || /^num/.test((f.cache || f.ref).localName);
    if (!numerico && conNumeros && valores.some((v) => v !== '' && !Number.isFinite(Number(v)))) f = pasarATexto(el, f);
    const doc = el.ownerDocument, crear = (n, texto) => { const e = doc.createElementNS(NS_C, 'c:' + n); if (texto !== undefined) e.textContent = texto; return e; };
    let cache = f.cache;
    if (!cache) { cache = crear(f.ref.localName === 'numRef' ? 'numCache' : 'strCache'); f.ref.appendChild(cache); }
    const esNumero = cache.localName === 'numCache' || cache.localName === 'numLit';
    for (const e of [...cache.children]) if (e.localName === 'pt' || e.localName === 'ptCount') e.remove();
    const resto = cache.firstElementChild && cache.firstElementChild.localName === 'formatCode' ? cache.firstElementChild.nextSibling : cache.firstChild;
    const cuenta = crear('ptCount');
    cuenta.setAttribute('val', String(valores.length));
    cache.insertBefore(cuenta, resto);
    const despues = cuenta.nextSibling;
    valores.forEach((v, i) => {
      if (v === '' || (esNumero && !Number.isFinite(Number(v)) && v !== puntos[i])) return;
      const pt = crear('pt');
      pt.setAttribute('idx', String(i));
      pt.appendChild(crear('v', String(v)));
      cache.insertBefore(pt, despues);
    });
    const r = f.ref && rango(f.f);
    if (!r || (porFilas ? r.fila !== r.fila2 : r.col !== r.col2)) return;
    if (porFilas ? r.col + valores.length - 1 > COLUMNAS_HOJA : r.fila + valores.length - 1 > FILAS_HOJA) return;
    hijo(f.ref, 'f').textContent = conLugares(r, valores.length, porFilas);
    // las celdas del libro: las nuevas con su valor y las que sobran, vacías (una referencia a la columna entera no se recorre entera)
    const antes = Math.min(porFilas ? r.col2 - r.col + 1 : r.fila2 - r.fila + 1, MAX_FILAS);
    for (let i = 0; i < Math.max(antes, valores.length); i++) {
      const valor = i < valores.length ? valores[i] : '';
      // un «#N/A» que nadie tocó se queda como está en su celda
      if (numerico && valor !== '' && !Number.isFinite(Number(valor))) continue;
      celdas.push({ hoja: r.hoja, col: r.col + (porFilas ? i : 0), fila: r.fila + (porFilas ? 0 : i), valor, numero: conNumeros });
    }
  }

  // Los hijos `nombre` de `padre` por su número de fila o de columna, en orden. El atributo «r» es opcional en el formato: a los que no lo tienen se les pone.
  function indice(padre, nombre, numeroDe, referencia) {
    const lista = [], porNumero = new Map();
    let n = 0;
    for (const e of hijos(padre, nombre)) {
      const r = e.getAttribute('r');
      n = r ? numeroDe(r) : n + 1;
      if (!r) e.setAttribute('r', referencia(n));
      lista.push(n); porNumero.set(n, e);
    }
    return {
      de: (k) => porNumero.get(k) || null,
      agregar(k, e) {
        let a = 0, b = lista.length;
        while (a < b) { const m = (a + b) >> 1; if (lista[m] > k) b = m; else a = m + 1; }
        padre.insertBefore(e, a < lista.length ? porNumero.get(lista[a]) : null);
        e.setAttribute('r', referencia(k));
        lista.splice(a, 0, k); porNumero.set(k, e);
        return e;
      },
    };
  }

  async function libroCon(bytes, celdas) {
    const libro = await ZipPropio.loadAsync(bytes);
    const wb = analizar(await libro.file('xl/workbook.xml').async('string'));
    const rels = await relaciones(libro, 'xl/workbook.xml');
    const hojas = new Map();
    for (const s of wb.getElementsByTagNameNS(NS_S, 'sheet')) {
      const rel = rels.find((r) => r.id === s.getAttributeNS(NS_R, 'id'));
      if (rel && rel.destino) hojas.set(s.getAttribute('name'), rel.destino);
    }
    let sinFormula = false;
    for (const nombre of new Set(celdas.map((c) => c.hoja))) {
      const ruta = hojas.get(nombre);
      if (!ruta || !libro.file(ruta)) continue;
      const doc = analizar(await libro.file(ruta).async('string'));
      const datos = doc.getElementsByTagNameNS(NS_S, 'sheetData')[0];
      if (!datos) continue;
      const crear = (n) => doc.createElementNS(NS_S, n);
      const filas = indice(datos, 'row', Number, String), porFila = new Map();
      const propias = celdas.filter((x) => x.hoja === nombre);
      // al final van los títulos que la tabla obliga a cambiar (vacíos o repetidos)
      for (const c of propias.concat(await ajustarTablas(libro, ruta, propias))) {
        let fila = filas.de(c.fila);
        if (!fila) { if (c.valor === '') continue; fila = filas.agregar(c.fila, crear('row')); }
        if (!porFila.has(c.fila)) { fila.removeAttribute('spans'); porFila.set(c.fila, indice(fila, 'c', (r) => numeroColumna(r.replace(/\d+/g, '')), (n) => letras(n) + c.fila)); }
        const enFila = porFila.get(c.fila);
        let ce = enFila.de(c.col);
        if (!ce) { if (c.valor === '') continue; ce = enFila.agregar(c.col, crear('c')); }
        const esNumero = c.numero && Number.isFinite(Number(c.valor)), formula = hijo(ce, 'f');
        if (formula) {
          // una fórmula que ya da ese valor se queda
          const v = (hijo(ce, 'v') || {}).textContent;
          if (c.valor !== '' && v !== undefined && (esNumero ? v !== '' && Number(v) === Number(c.valor) : v === String(c.valor))) continue;
          sinFormula = true;
          // si era la primera de unas compartidas, las demás se quedan con su valor
          if (formula.getAttribute('t') === 'shared' && formula.hasAttribute('ref')) for (const f of [...datos.getElementsByTagNameNS(NS_S, 'f')]) if (f !== formula && f.getAttribute('t') === 'shared' && f.getAttribute('si') === formula.getAttribute('si')) f.remove();
        }
        while (ce.firstChild) ce.firstChild.remove();
        for (const a of ['t', 'cm', 'vm']) ce.removeAttribute(a);
        if (c.valor === '') continue;
        if (esNumero) { const v = crear('v'); v.textContent = String(c.valor); ce.appendChild(v); }
        else {
          ce.setAttribute('t', 'inlineStr');
          const is = crear('is'), t = crear('t');
          t.textContent = String(c.valor); t.setAttribute('xml:space', 'preserve');
          is.appendChild(t); ce.appendChild(is);
        }
      }
      const dim = doc.getElementsByTagNameNS(NS_S, 'dimension')[0];
      if (dim) dim.remove();
      libro.file(ruta, escribirXml(doc));
    }
    // El orden de cálculo nombra cada celda con fórmula: si una dejó de tenerla, Excel da el libro por dañado. Sin esa parte la rehace él.
    if (sinFormula && libro.file('xl/calcChain.xml')) {
      libro.remove('xl/calcChain.xml');
      for (const [parte, etiqueta, atributo] of [['xl/_rels/workbook.xml.rels', 'Relationship', 'Target'], ['[Content_Types].xml', 'Override', 'PartName']]) {
        const doc = analizar(await libro.file(parte).async('string'));
        for (const e of [...doc.getElementsByTagName(etiqueta)]) if (/(^|\/)calcChain\.xml$/.test(e.getAttribute(atributo) || '')) e.remove();
        libro.file(parte, escribirXml(doc));
      }
    }
    return libro.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  // La tabla del libro (PowerPoint arma los datos como tabla): su rango sigue a las filas, y los nombres de columna tienen que ser los de la fila de títulos
  // (si no coinciden, si faltan o si se repiten, Excel dice que el libro está dañado). Devuelve las celdas de título que hay que cambiar por eso.
  async function ajustarTablas(libro, rutaHoja, celdas) {
    const titulos = [];
    for (const rel of await relaciones(libro, rutaHoja)) {
      if (!/\/table$/.test(rel.tipo) || !rel.destino || !libro.file(rel.destino)) continue;
      const doc = analizar(await libro.file(rel.destino).async('string'));
      const tabla = doc.documentElement;
      const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(tabla.getAttribute('ref') || '');
      if (!m) continue;
      const c1 = numeroColumna(m[1]), c2 = numeroColumna(m[3]), f1 = +m[2];
      const usadas = celdas.filter((c) => c.col >= c1 && c.col <= c2 && c.fila > f1 && c.valor !== '').map((c) => c.fila);
      if (!usadas.length) continue;
      const ref = m[1] + f1 + ':' + m[3] + usadas.reduce((a, b) => Math.max(a, b));
      tabla.setAttribute('ref', ref);
      const filtro = tabla.getElementsByTagNameNS(NS_S, 'autoFilter')[0];
      if (filtro) filtro.setAttribute('ref', ref);
      const columnas = [...tabla.getElementsByTagNameNS(NS_S, 'tableColumn')];
      const tituloDe = (i) => celdas.find((c) => c.fila === f1 && c.col === c1 + i);
      const vistos = new Set(columnas.filter((col, i) => !tituloDe(i)).map((col) => (col.getAttribute('name') || '').toLowerCase()));
      columnas.forEach((col, i) => {
        const titulo = tituloDe(i);
        if (!titulo) return;
        const base = String(titulo.valor).trim() ? String(titulo.valor) : ' ';   // sin nombre, un espacio, como PowerPoint
        let nombre = base;
        for (let n = 2; vistos.has(nombre.toLowerCase()); n++) nombre = base + n;
        vistos.add(nombre.toLowerCase());
        col.setAttribute('name', nombre);
        if (nombre !== String(titulo.valor)) titulos.push({ ...titulo, valor: nombre, numero: false });
      });
      libro.file(rel.destino, escribirXml(doc));
    }
    return titulos;
  }

  async function escribir(zip, g, nuevo) {
    const antes = await zip.file(g.ruta).async('string');
    const chart = analizar(antes), celdas = [];
    const lista = seriesDe(chart), porFilas = vanPorFilas(lista);
    const crear = (n) => chart.createElementNS(NS_C, 'c:' + n);
    const catDe = (ser) => hijo(ser, 'cat') || hijo(ser, 'xVal');
    // un gráfico sin categorías (muestra 1, 2, 3…): si se escribieron, se guardan en el propio gráfico
    const faltanCats = !lista.some(({ ser }) => catDe(ser)) && nuevo.categorias.some((c, i) => c !== '' && c !== String(i + 1));
    lista.forEach(({ ser }, k) => {
      const s = nuevo.series[k];
      if (!s) return;
      const val = hijo(ser, 'val') || hijo(ser, 'yVal');
      if (faltanCats) { const nueva = crear(val.localName === 'yVal' ? 'xVal' : 'cat'); nueva.appendChild(crear(g.xNumerica ? 'numLit' : 'strLit')); ser.insertBefore(nueva, val); }
      const tx = hijo(ser, 'tx'), cat = catDe(ser);
      if (s.nombre !== g.series[k].nombre) {
        if (tx && hijo(tx, 'v')) hijo(tx, 'v').textContent = s.nombre;
        else if (tx) ponerCache(tx, [s.nombre], false, celdas, false);
        else {
          const nuevoTx = crear('tx'), v = crear('v'), orden = hijo(ser, 'order') || hijo(ser, 'idx');
          v.textContent = s.nombre; nuevoTx.appendChild(v);
          ser.insertBefore(nuevoTx, orden ? orden.nextSibling : ser.firstChild);
        }
      }
      if (cat) ponerCache(cat, nuevo.categorias, false, celdas, porFilas);
      ponerCache(val, s.valores, true, celdas, porFilas);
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
