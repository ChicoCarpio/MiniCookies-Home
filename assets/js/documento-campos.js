/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Clasificar un documento por palabras y sacarle datos sueltos (fecha, total, número, correo) a partir de su texto. Sin IA y sin
// página: son reglas que se ven y se cambian, y el mismo texto da siempre el mismo resultado. Las usan los módulos de Flujos
// «Clasificar documento», «Extraer datos» y «Informe en tabla».
//
//   DocumentoCampos.reglasPorDefecto            texto de ejemplo con el formato de las reglas
//   DocumentoCampos.leerReglas(texto)           [{ clase, palabras:[…] }]: «Factura: factura, invoice; Recibo: recibo»
//   DocumentoCampos.clasificar(texto, reglas, sinClase) -> clase   la que más palabras suma; la primera si empatan; sinClase si ninguna
//   DocumentoCampos.extraer(texto, campos)      -> { fecha?, total?, numero?, correo? }   campos: ['fecha','total','numero','correo']
//   DocumentoCampos.csv(columnas, filas, separador)  texto CSV con BOM, listo para Excel
(function () {
  /** Minúsculas y sin acentos. */
  const plano = (s) => String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();

  const reglasPorDefecto = 'Factura: factura, invoice, total a pagar; Recibo: recibo, receipt, comprobante; Contrato: contrato, contract, clausula; Carta: estimado, atentamente, dear sir';

  function leerReglas(texto) {
    return String(texto || '').split(/[;\n]/).map((parte) => {
      const i = parte.indexOf(':');
      if (i < 1) return null;
      const palabras = parte.slice(i + 1).split(',').map((x) => plano(x).trim()).filter(Boolean);
      const clase = parte.slice(0, i).trim();
      return clase && palabras.length ? { clase, palabras } : null;
    }).filter(Boolean);
  }

  function cuantas(textoPlano, palabra) {
    let n = 0, i = 0;
    while ((i = textoPlano.indexOf(palabra, i)) !== -1) { n++; i += palabra.length; }
    return n;
  }

  function clasificar(texto, reglas, sinClase) {
    const t = plano(texto);
    let mejor = null, mejorN = 0;
    for (const r of reglas) {
      const n = r.palabras.reduce((s, p) => s + (t.includes(p) ? 1 + Math.min(2, cuantas(t, p) - 1) * 0.1 : 0), 0);   // cuenta más una palabra distinta que la misma repetida
      if (n > mejorN) { mejor = r.clase; mejorN = n; }
    }
    return mejor || sinClase || '';
  }

  // ---------- fechas ----------
  const MESES = { enero: 1, ene: 1, febrero: 2, feb: 2, marzo: 3, mar: 3, abril: 4, abr: 4, mayo: 5, junio: 6, jun: 6, julio: 7, jul: 7, agosto: 8, ago: 8,
    setiembre: 9, septiembre: 9, sep: 9, sept: 9, octubre: 10, oct: 10, noviembre: 11, nov: 11, diciembre: 12, dic: 12,
    january: 1, jan: 1, february: 2, march: 3, april: 4, apr: 4, may: 5, june: 6, july: 7, august: 8, aug: 8, september: 9, october: 10, november: 11, december: 12, dec: 12 };
  const dos = (n) => String(n).padStart(2, '0');
  const fechaValida = (a, m, d) => a >= 1900 && a <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31;
  function iso(a, m, d) { return fechaValida(a, m, d) ? `${a}-${dos(m)}-${dos(d)}` : null; }

  function fecha(texto) {
    const t = plano(texto);
    const candidatos = [];
    let m;
    const r1 = /\b(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})\b/g;          // 2026-12-31
    while ((m = r1.exec(t))) candidatos.push([m.index, iso(+m[1], +m[2], +m[3])]);
    const r2 = /\b(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})\b/g;          // 31/12/2026 (día primero, como en español)
    while ((m = r2.exec(t))) candidatos.push([m.index, iso(+m[3], +m[2], +m[1]) || iso(+m[3], +m[1], +m[2])]);
    const r3 = /\b(\d{1,2})\s+(?:de\s+)?([a-z]{3,10})\.?\s+(?:de\s+|del\s+)?(\d{4})\b/g;     // 31 de diciembre de 2026
    while ((m = r3.exec(t))) if (MESES[m[2]]) candidatos.push([m.index, iso(+m[3], MESES[m[2]], +m[1])]);
    const r4 = /\b([a-z]{3,10})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})\b/g;               // December 31, 2026
    while ((m = r4.exec(t))) if (MESES[m[1]]) candidatos.push([m.index, iso(+m[3], MESES[m[1]], +m[2])]);
    const buenos = candidatos.filter((c) => c[1]).sort((a, b) => a[0] - b[0]);
    return buenos.length ? buenos[0][1] : '';
  }

  // ---------- importes ----------
  /** «1.234,56», «1,234.56», «1234.5» → '1234.56'; '' si no es un importe. */
  function numero(s) {
    let x = String(s).replace(/[^\d.,]/g, '');
    if (!/\d/.test(x)) return '';
    const punto = x.lastIndexOf('.'), coma = x.lastIndexOf(',');
    const decimal = Math.max(punto, coma);
    if (decimal === -1) return x;
    const parteDecimal = x.slice(decimal + 1), entera = x.slice(0, decimal).replace(/[.,]/g, '');
    if (parteDecimal.length === 3 && (punto === -1 || coma === -1) && !/^0+$/.test(entera)) return entera + parteDecimal;   // «1.234» son miles
    return entera + '.' + parteDecimal;
  }
  function total(texto) {
    const lineas = String(texto).split(/\r?\n/);
    let hallado = '';
    for (const linea of lineas) {
      const l = plano(linea);
      const m = /(?:^|[^a-z])(?:total|importe|amount due|balance due|monto)(?!\s*(?:de\s*)?(?:iva|impuesto|tax))[^\d\n]{0,28}?((?:[$€£₡]|crc|usd|eur)?\s*\d[\d.,\s]*\d|\d)/.exec(l);
      if (m) { const n = numero(m[1].replace(/\s/g, '')); if (n) hallado = n; }   // el último «total» del documento es el que vale
    }
    return hallado;
  }

  function numeroDocumento(texto) {
    const t = String(texto);
    const m = /(?:factura|invoice|recibo|receipt|comprobante|boleta|pedido|order)[^\S\n]*(?:n[uú]m(?:ero)?\.?|no\.?|n[º°o]|#)?[^\S\n]*[:#.]?[^\S\n]*([A-Za-z0-9][A-Za-z0-9\-/]{2,24})/i.exec(t);
    if (m && /\d/.test(m[1])) return m[1];
    return '';
  }

  function correo(texto) {
    const m = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/.exec(String(texto));
    return m ? m[0] : '';
  }

  function extraer(texto, campos) {
    const q = new Set(campos || []);
    const r = {};
    if (q.has('fecha')) r.fecha = fecha(texto);
    if (q.has('total')) r.total = total(texto);
    if (q.has('numero')) r.numero = numeroDocumento(texto);
    if (q.has('correo')) r.correo = correo(texto);
    return r;
  }

  function csv(columnas, filas, separador) {
    const sep = separador || ';';
    const celda = (v) => {
      let s = String(v == null ? '' : v);
      if (/^[=+\-@\t\r]/.test(s)) s = "'" + s;   // que Excel no lo tome por una fórmula
      return /["\n\r]/.test(s) || s.includes(sep) ? '"' + s.replace(/"/g, '""') + '"' : s;
    };
    return '\ufeff' + [columnas.map(celda).join(sep), ...filas.map((f) => f.map(celda).join(sep))].join('\r\n') + '\r\n';
  }

  window.DocumentoCampos = { reglasPorDefecto, leerReglas, clasificar, extraer, csv, fecha, total, numero, plano };
})();
