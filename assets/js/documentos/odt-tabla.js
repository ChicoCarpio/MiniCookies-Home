/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Tablas de un .odt para EdicionDoc (Fase 6b, etapa 6b.5): crear una tabla y cambiar su estructura (filas y columnas) sobre el XML de un <table:table>. Sin DOM.
// La misma interfaz que TablaDoc (tabla-doc.js, Word): nueva, insertarFila, eliminarFila, insertarColumna, eliminarColumna. Solo entiende tablas «planas»:
// columnas y filas directas, celdas sin combinar ni repetidas (`number-*-repeated`, `*-spanned`, celdas cubiertas). Con otra estructura devuelve null y el editor
// lo dice: mejor no tocar que dañar. Los estilos de tabla, columna y celda que se crean son automáticos (`MCTb`, `MCCo`, `MCCe`, ver odt-formato.js).
//
// Requiere xml-editar.js y odt-estilos.js. `crear(modelo, { formato })` lo llama OdtParrafo.
(function () {
  'use strict';
  const X = () => globalThis.XmlEditar;
  const A = (n) => globalThis.OdtEstilos.A(n);
  const NS = { table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0', text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0', office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
    style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0', fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0' };
  const decl = (...ns) => ns.map((n) => ` xmlns:${n}="${NS[n]}"`).join('');
  const redondo = (v) => Math.round(v * 100) / 100;

  function crear(modelo, { formato }) {
    const est = modelo.est;
    const estiloTabla = (ancho) => formato.registrarXml('MCTb', 'tabla|' + ancho, (n) => `<style:style${decl('style', 'table')} style:name="${n}" style:family="table"><style:table-properties style:width="${ancho}pt" table:align="margins"/></style:style>`);
    const estiloColumna = (ancho) => formato.registrarXml('MCCo', 'columna|' + ancho, (n) => `<style:style${decl('style')} style:name="${n}" style:family="table-column"><style:table-column-properties style:column-width="${ancho}pt"/></style:style>`);
    const estiloCelda = () => formato.registrarXml('MCCe', 'celda', (n) => `<style:style${decl('style', 'fo')} style:name="${n}" style:family="table-cell"><style:table-cell-properties fo:padding="2.8pt" fo:border="0.5pt solid #000000"/></style:style>`);
    let nTablas = 0;
    const nombreTabla = () => { let n; do n = 'MCTabla' + (++nTablas); while (modelo.xml.includes('table:name="' + n + '"')); return n; };

    function nueva(filas, columnas, anchoPt) {
      filas = Math.min(Math.max(Math.floor(filas) || 1, 1), 200); columnas = Math.min(Math.max(Math.floor(columnas) || 1, 1), 63);
      const total = redondo(Math.max(columnas * 10, anchoPt)), w = redondo(total / columnas);
      const celda = `<table:table-cell table:style-name="${estiloCelda()}" office:value-type="string"><text:p/></table:table-cell>`;
      const col = `<table:table-column table:style-name="${estiloColumna(w)}"/>`;
      return `<table:table${decl('table', 'text', 'office')} table:name="${nombreTabla()}" table:style-name="${estiloTabla(redondo(w * columnas))}">${col.repeat(columnas)}`
        + `<table:table-row>${celda.repeat(columnas)}</table:table-row>`.repeat(filas) + '</table:table>';
    }

    // La tabla: { raiz, cols, filas: [{ tr, celdas }], dueno } o null. En ODF cada lugar de la rejilla tiene su elemento: la celda o, si otra
    // combinada la tapa, una «covered-table-cell». `dueno[fila][columna]` es la celda que ocupa ese lugar: { f, c, filas, columnas, celda }.
    function analizar(xml) {
      const raiz = X().analizar(xml);
      if (raiz.local !== 'table') return null;
      const cols = [], filas = [];
      for (const h of raiz.hijos) {
        if (h.local === 'table-column') { const a = A(h); if (parseInt(a['number-columns-repeated'], 10) > 1) return null; cols.push(h); }
        else if (h.local === 'table-row') {
          const a = A(h);
          if (parseInt(a['number-rows-repeated'], 10) > 1) return null;
          const celdas = [];
          for (const c of h.hijos) {
            if (c.local !== 'table-cell' && c.local !== 'covered-table-cell') return null;
            if (parseInt(A(c)['number-columns-repeated'], 10) > 1) return null;
            celdas.push(c);
          }
          filas.push({ tr: h, celdas });
        } else if (h.local === 'table-header-rows' || h.local === 'table-rows' || h.local === 'table-columns' || h.local === 'table-row-group' || h.local === 'table-header-columns') return null;
      }
      if (!cols.length || !filas.length || filas.some((f) => f.celdas.length !== cols.length)) return null;
      const dueno = filas.map(() => new Array(cols.length).fill(null));
      for (let r = 0; r < filas.length; r++) for (let k = 0; k < cols.length; k++) {
        const c = filas[r].celdas[k];
        if (c.local !== 'table-cell') { if (!dueno[r][k]) return null; continue; }
        if (dueno[r][k]) return null;
        const q = A(c), d = { f: r, c: k, filas: parseInt(q['number-rows-spanned'], 10) || 1, columnas: parseInt(q['number-columns-spanned'], 10) || 1, celda: c };
        if (r + d.filas > filas.length || k + d.columnas > cols.length) return null;
        for (let i = 0; i < d.filas; i++) for (let j = 0; j < d.columnas; j++) {
          if (dueno[r + i][k + j] || ((i || j) && filas[r + i].celdas[k + j].local !== 'covered-table-cell')) return null;
          dueno[r + i][k + j] = d;
        }
      }
      return { raiz, cols, filas, dueno };
    }
    // LibreOffice junta las columnas y celdas iguales en una sola con «number-columns-repeated»: se separan antes de cambiar nada.
    function expandir(xml) {
      const raiz = X().analizar(xml), ed = [];
      const ver = (n) => {
        const veces = parseInt(A(n)['number-columns-repeated'], 10);
        if (!(veces > 1) || veces > 64) return;
        const clave = Object.keys(n.attrs).find((q) => q.slice(q.indexOf(':') + 1) === 'number-columns-repeated');
        const uno = X().ponerAtributo(xml.slice(n.ini, n.finApertura), clave, null) + xml.slice(n.finApertura, n.fin);
        ed.push({ ini: n.ini, fin: n.fin, texto: uno.repeat(veces) });
      };
      for (const h of raiz.hijos) {
        if (h.local === 'table-column') ver(h);
        else if (h.local === 'table-row') for (const c of h.hijos) ver(c);
      }
      return ed.length ? X().aplicar(xml, ed) : xml;
    }
    // La celda con otra medida de combinación (1 quita el atributo).
    function conMedida(xml, celda, filas, columnas) {
      let tag = xml.slice(celda.ini, celda.finApertura);
      const prefijo = celda.nombre.slice(0, celda.nombre.indexOf(':') + 1);
      for (const [nombre, v] of [['number-rows-spanned', filas], ['number-columns-spanned', columnas]]) {
        const clave = Object.keys(celda.attrs).find((q) => q.slice(q.indexOf(':') + 1) === nombre) || prefijo + nombre;
        tag = X().ponerAtributo(tag, clave, v > 1 ? String(v) : null);
      }
      return tag + xml.slice(celda.finApertura, celda.fin);
    }
    const tapada = (celda) => { const p = celda.nombre.slice(0, celda.nombre.indexOf(':') + 1); return `<${p}covered-table-cell/>`; };
    const prefijoTexto = (xml) => { const m = /<([\w.-]+:)p[\s>/]/.exec(xml); return m ? m[1] : 'text:'; };
    // Una celda nueva y vacía con el estilo de `modelo`
    function celdaVacia(xml, c) {
      const nom = c.nombre, p = prefijoTexto(xml), a = Object.keys(c.attrs).find((k) => k.slice(k.indexOf(':') + 1) === 'style-name');
      return `<${nom}${a ? ` ${a}="${X().escAttr(c.attrs[a])}"` : ''} office:value-type="string" xmlns:office="${NS.office}"><${p}p/></${nom}>`;
    }
    // Cambia el contenido de las filas: `textos[r]` es la lista de elementos (ya escritos) de la fila r.
    function conFilas(xml, t, textos) {
      return t.filas.map((f, r) => ({ ini: f.tr.ini, fin: f.tr.fin, texto: xml.slice(f.tr.ini, f.tr.finApertura) + textos[r].join('') + `</${f.tr.nombre}>` }));
    }
    const comoEstan = (xml, t) => t.filas.map((f) => f.celdas.map((c) => xml.slice(c.ini, c.fin)));

    function insertarFila(xml, i, despues) {
      xml = expandir(xml);
      const t = analizar(xml);
      if (!t || i < 0 || i >= t.filas.length) return null;
      // «después» de una combinada es debajo de toda ella
      const p = despues ? i + 1 : i;
      const textos = comoEstan(xml, t), nueva = [], crecen = new Set();
      for (let k = 0; k < t.cols.length; k++) {
        const arriba = p > 0 ? t.dueno[p - 1][k] : null;
        if (arriba && arriba.f + arriba.filas > p) { nueva.push(tapada(arriba.celda)); crecen.add(arriba); continue; }
        const d = t.dueno[i][k];
        nueva.push(d.c === k ? conMedida(celdaVacia(xml, d.celda), X().analizar(celdaVacia(xml, d.celda)), 1, d.columnas) : tapada(d.celda));
      }
      for (const d of crecen) textos[d.f][d.c] = conMedida(xml, d.celda, d.filas + 1, d.columnas);
      const tag = xml.slice(t.filas[i].tr.ini, t.filas[i].tr.finApertura);
      const fila = tag + nueva.join('') + `</${t.filas[i].tr.nombre}>`;
      const ed = conFilas(xml, t, textos);
      const donde = p < t.filas.length ? t.filas[p].tr.ini : t.filas[p - 1].tr.fin;
      if (p < t.filas.length) ed[p].texto = fila + ed[p].texto;
      else ed.push({ ini: donde, fin: donde, texto: fila });
      return X().aplicar(xml, ed);
    }
    function eliminarFila(xml, i) {
      xml = expandir(xml);
      const t = analizar(xml);
      if (!t || i < 0 || i >= t.filas.length) return null;
      if (t.filas.length === 1) return '';
      const textos = comoEstan(xml, t);
      for (const d of new Set(t.dueno[i])) {
        if (d.filas === 1) continue;
        // Si empieza en la fila que se va, pasa (con su contenido) a la de abajo.
        if (d.f === i) textos[i + 1][d.c] = conMedida(xml, d.celda, d.filas - 1, d.columnas);
        else textos[d.f][d.c] = conMedida(xml, d.celda, d.filas - 1, d.columnas);
      }
      const ed = conFilas(xml, t, textos);
      ed[i] = { ini: t.filas[i].tr.ini, fin: t.filas[i].tr.fin, texto: '' };
      return X().aplicar(xml, ed);
    }
    const anchoDe = (col) => { const s = A(col)['style-name'], v = s ? est.columna(s).ancho : undefined; return v > 0 ? v : null; };
    // Vuelve a repartir el ancho total entre las columnas que quedan (`nuevas`: ancho por columna existente; null = se queda igual)
    function reajustar(t, anchos) {
      const ed = [];
      t.cols.forEach((c, k) => {
        if (anchos[k] === null || anchos[k] === undefined) return;
        const clave = Object.keys(c.attrs).find((q) => q.slice(q.indexOf(':') + 1) === 'style-name');
        const tag = xml0.slice(c.ini, c.finApertura), nuevo = X().ponerAtributo(tag, clave || 'table:style-name', estiloColumna(redondo(anchos[k])));
        ed.push({ ini: c.ini, fin: c.finApertura, texto: nuevo });
      });
      return ed;
    }
    let xml0 = '';
    function insertarColumna(xml, c, despues) {
      xml = expandir(xml);
      const t = analizar(xml);
      if (!t || c < 0 || c >= t.cols.length) return null;
      xml0 = xml;
      const n = t.cols.length, ws = t.cols.map(anchoDe), total = ws.every((w) => w) ? ws.reduce((s, w) => s + w, 0) : null;
      const nuevoAncho = total ? total / (n + 1) : null;
      const ed = total ? reajustar(t, ws.map((w) => w * n / (n + 1))) : [];
      const col = t.cols[c], tagCol = xml.slice(col.ini, col.fin);
      const dc = despues ? col.fin : col.ini;
      const clave = Object.keys(col.attrs).find((q) => q.slice(q.indexOf(':') + 1) === 'style-name');
      ed.push({ ini: dc, fin: dc, texto: nuevoAncho ? X().ponerAtributo(tagCol, clave || 'table:style-name', estiloColumna(redondo(nuevoAncho))) : tagCol });
      const p = despues ? c + 1 : c;
      const textos = comoEstan(xml, t), crecen = new Set();
      t.filas.forEach((f, r) => {
        const antes = p > 0 ? t.dueno[r][p - 1] : null;
        let nueva;
        if (antes && antes.c + antes.columnas > p) { nueva = tapada(antes.celda); crecen.add(antes); } else nueva = celdaVacia(xml, t.dueno[r][c].celda);
        textos[r].splice(p, 0, nueva);
      });
      for (const d of crecen) textos[d.f][d.c] = conMedida(xml, d.celda, d.filas, d.columnas + 1);
      return X().aplicar(xml, ed.concat(conFilas(xml, t, textos)));
    }
    function eliminarColumna(xml, c) {
      xml = expandir(xml);
      const t = analizar(xml);
      if (!t || c < 0 || c >= t.cols.length) return null;
      if (t.cols.length === 1) return '';
      xml0 = xml;
      const n = t.cols.length, ws = t.cols.map(anchoDe), total = ws.every((w) => w) ? ws.reduce((s, w) => s + w, 0) : null;
      const resto = total ? total - ws[c] : null;
      const ed = total ? reajustar(t, ws.map((w, k) => (k === c ? null : w * total / resto))) : [];
      ed.push({ ini: t.cols[c].ini, fin: t.cols[c].fin, texto: '' });
      const textos = comoEstan(xml, t);
      const quita = t.filas.map(() => c);   // qué elemento sale de cada fila
      for (const d of new Set(t.dueno.map((fila) => fila[c]))) {
        if (d.columnas === 1) continue;
        textos[d.f][d.c] = conMedida(xml, d.celda, d.filas, d.columnas - 1);
        // Si empieza en la columna que se va, se queda ella (con su contenido) y sale el lugar tapado de al lado.
        if (d.c === c) for (let r = d.f; r < d.f + d.filas; r++) quita[r] = c + 1;
      }
      textos.forEach((fila, r) => fila.splice(quita[r], 1));
      return X().aplicar(xml, ed.concat(conFilas(xml, t, textos)));
    }

    return { nueva, analizar, insertarFila, eliminarFila, insertarColumna, eliminarColumna };
  }

  globalThis.OdtTabla = { crear };
})();
