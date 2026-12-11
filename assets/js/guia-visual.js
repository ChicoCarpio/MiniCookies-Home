/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Diagramas interactivos de las guías (generar-guias.mjs, bloque «:::visual <nombre>»). El marcado trae una lista numerada de pasos
// (.visual-pasos) y un lugar vacío (.visual-escena); este script convierte los pasos en pestañas y dibuja la escena del paso elegido.
// Sin JavaScript queda la lista numerada, que se lee sola. Los datos salen de una corrida real del modelo publicado sobre una página
// sintética (investigacion-ocr-ia/ia/versus/guia-visual/generar-versus.py), en /assets/guias-visuales/.
(function () {
  'use strict';
  var DATOS = '/assets/guias-visuales/';
  var SVG = 'http://www.w3.org/2000/svg';

  function el(nombre, atributos, padre) {
    var n = document.createElementNS(SVG, nombre);
    for (var k in atributos) n.setAttribute(k, atributos[k]);
    if (padre) padre.appendChild(n);
    return n;
  }

  // Pasos como pestañas: clic, Enter o espacio. El paso activo queda en data-paso de la figura (el CSS muestra lo que toca).
  function pestanas(fig, alCambiar) {
    var pasos = Array.prototype.slice.call(fig.querySelectorAll('.visual-pasos > li'));
    function elegir(i) {
      pasos.forEach(function (li, j) { li.classList.toggle('activo', i === j); li.setAttribute('aria-pressed', i === j ? 'true' : 'false'); });
      fig.setAttribute('data-paso', String(i + 1));
      alCambiar(i + 1);
    }
    pasos.forEach(function (li, i) {
      li.tabIndex = 0;
      li.setAttribute('role', 'button');
      li.addEventListener('click', function () { elegir(i); });
      li.addEventListener('keydown', function (e) {
        if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); elegir(i); }
        if (e.key === 'ArrowDown' || e.key === 'ArrowRight') { e.preventDefault(); var s = pasos[Math.min(i + 1, pasos.length - 1)]; s.focus(); s.click(); }
        if (e.key === 'ArrowUp' || e.key === 'ArrowLeft') { e.preventDefault(); var a = pasos[Math.max(i - 1, 0)]; a.focus(); a.click(); }
      });
    });
    elegir(0);
  }

  // Versus: la página, el mapa de tinta (con un control para mezclarlo con la página), las líneas y el orden de lectura.
  function versus(fig) {
    fetch(DATOS + 'versus-ejemplo.json').then(function (r) { return r.json(); }).then(function (d) {
      var escena = fig.querySelector('.visual-escena');
      var svg = el('svg', { viewBox: '0 0 ' + d.ancho + ' ' + d.alto, role: 'img', 'aria-hidden': 'true' }, escena);
      var defs = el('defs', {}, svg);
      // El mapa es una imagen en gris (blanco = tinta segura): se pinta del color de acento con la transparencia de ese gris.
      var filtro = el('filter', { id: 'visualTinta', 'color-interpolation-filters': 'sRGB' }, defs);
      el('feColorMatrix', { type: 'matrix', values: '0 0 0 0 0.98  0 0 0 0 0.66  0 0 0 0 0.30  1.4 0 0 0 0' }, filtro);
      el('image', { href: DATOS + 'versus-pagina.webp', width: d.ancho, height: d.alto, class: 'v-pagina' }, svg);
      var mapa = el('g', { class: 'v-mapa' }, svg);
      el('rect', { width: d.ancho, height: d.alto, fill: '#15171a' }, mapa);
      el('image', { href: DATOS + 'versus-mapa.webp', width: d.ancho, height: d.alto, filter: 'url(#visualTinta)' }, mapa);
      var lineas = el('g', { class: 'v-lineas' }, svg);
      var orden = el('g', { class: 'v-orden' }, svg);
      var puntos = [];
      d.lineas.forEach(function (l, i) {
        var r = el('rect', {
          x: (l.cx - l.largo / 2).toFixed(1), y: (l.cy - l.alto / 2).toFixed(1), width: l.largo.toFixed(1), height: l.alto.toFixed(1), rx: 3,
          transform: 'rotate(' + l.ang + ' ' + l.cx + ' ' + l.cy + ')', pathLength: 1,
        }, lineas);
        r.style.transitionDelay = (i * 28) + 'ms';
        var a = l.ang * Math.PI / 180;
        var x0 = l.cx - Math.cos(a) * l.largo / 2, y0 = l.cy - Math.sin(a) * l.largo / 2;
        puntos.push(l.cx.toFixed(1) + ',' + l.cy.toFixed(1));
        var g = el('g', { class: 'v-numero', transform: 'translate(' + (x0 - 18).toFixed(1) + ' ' + y0.toFixed(1) + ')' }, orden);
        g.style.transitionDelay = (i * 40) + 'ms';
        el('circle', { r: 16 }, g);
        el('text', { 'text-anchor': 'middle', 'dominant-baseline': 'central' }, g).textContent = String(i + 1);
      });
      var camino = el('polyline', { points: puntos.join(' '), class: 'v-camino', pathLength: 1 }, orden);
      orden.insertBefore(camino, orden.firstChild);

      var control = fig.querySelector('.visual-control');
      var deslizador = control && control.querySelector('input');
      function mezcla() { mapa.style.opacity = deslizador ? deslizador.value / 100 : 0.85; }
      if (deslizador) deslizador.addEventListener('input', mezcla);
      pestanas(fig, function (paso) {
        if (control) control.hidden = paso !== 2;
        if (paso === 2) mezcla(); else mapa.style.opacity = '';
      });
      fig.classList.add('lista');
    }).catch(function () { /* sin datos: queda la lista de pasos */ });
  }

  // Textos del diagrama: «= clave: texto» en la guía → window.t('visual-clave'); se repintan al cambiar de idioma.
  function texto(clave) { return window.t ? window.t('visual-' + clave) : clave; }
  function html(etiqueta, clase, padre, contenido) {
    var n = document.createElement(etiqueta);
    if (clase) n.className = clase;
    if (contenido !== undefined) n.textContent = contenido;
    if (padre) padre.appendChild(n);
    return n;
  }
  function rotulo(padre, clave, etiqueta) { var n = html(etiqueta || 'span', 'v-rotulo', padre); n.setAttribute('data-vt', clave); n.textContent = texto(clave); return n; }
  function repintarRotulos(fig) { fig.querySelectorAll('[data-vt]').forEach(function (n) { n.textContent = texto(n.getAttribute('data-vt')); }); }
  function imagen(padre, datos, clase, escala) {
    var i = html('img', clase, padre);
    i.src = DATOS + datos.archivo; i.alt = ''; i.width = datos.ancho * escala; i.height = datos.alto * escala;
    return i;
  }
  var SIGNO = function (c) { return c === '' ? '·' : c === ' ' ? '␣' : c; };
  function nivel(p) { return p >= 0.95 ? 'alta' : p >= 0.8 ? 'media' : 'baja'; }

  // Librarius: el recorte de la línea, lo que ve en cada franja, cómo se arma el texto y la lectura de cabeza.
  function librarius(fig) {
    fetch(DATOS + 'librarius-ejemplo.json').then(function (r) { return r.json(); }).then(function (d) {
      var escena = fig.querySelector('.visual-escena');
      escena.classList.add('l-escena');
      var ESC = 3;
      // Paso 1: la línea recortada y la de letra clara antes y después de invertirla.
      var p1 = html('div', 'l-p1', escena);
      imagen(html('div', 'l-marco', p1), d.linea, 'l-pixel', 2);
      var clara = html('div', 'l-clara', p1);
      var a = html('div', 'l-par', clara); rotulo(a, 'original'); imagen(a, d.clara_original, 'l-pixel', 1.4);
      var b = html('div', 'l-par', clara); rotulo(b, 'invertida'); imagen(b, d.clara_invertida, 'l-pixel', 1.4);
      // Pasos 2 y 3: la tira con una franja por cada 4 píxeles.
      var tira = html('div', 'l-tira', escena);
      rotulo(tira, 'tocar', 'p');
      var pista = html('div', 'l-pista', tira);
      pista.style.width = (d.linea.ancho * ESC) + 'px';
      var botones = html('div', 'l-franjas', pista);
      imagen(pista, d.linea, 'l-pixel', ESC);
      var detalle = html('div', 'l-detalle', escena);
      var elegida = 0, menor = 2;
      d.franjas.forEach(function (f, i) {
        var bt = html('button', 'l-franja ' + (f[0][0] === '' ? 'blanco' : nivel(f[0][1])), botones, SIGNO(f[0][0]));
        bt.type = 'button';
        bt.style.left = (i * d.paso_px * ESC) + 'px';
        bt.style.width = (d.paso_px * ESC) + 'px';
        bt.addEventListener('click', function () { marcar(i); });
        if (f[0][0] !== '' && f[0][1] < menor) { menor = f[0][1]; elegida = i; }
      });
      function marcar(i) {
        botones.querySelectorAll('.l-franja').forEach(function (bt, j) { bt.classList.toggle('elegida', i === j); });
        detalle.textContent = '';
        var cab = html('div', 'l-detalle-cab', detalle);
        rotulo(cab, 'franja'); html('span', '', cab, ' ' + (i + 1));
        d.franjas[i].forEach(function (c) {
          var fila = html('div', 'l-cand', detalle);
          var s = html('span', 'l-cand-signo', fila);
          if (c[0] === '') rotulo(s, 'blanco'); else s.textContent = SIGNO(c[0]);
          var barra = html('span', 'l-cand-barra', fila); html('span', '', barra).style.width = Math.max(1, c[1] * 100) + '%';
          html('span', 'l-cand-num', fila, (c[1] * 100).toFixed(c[1] > 0.995 || c[1] < 0.005 ? 0 : 1) + ' %');
        });
      }
      marcar(elegida);
      // Paso 3: la secuencia cruda y el texto, cada letra con el color de su seguridad.
      var p3 = html('div', 'l-p3', escena);
      rotulo(p3, 'crudo', 'p');
      html('div', 'l-crudo', p3, d.franjas.map(function (f) { return f[0][0] === '' ? '·' : f[0][0] === ' ' ? '␣' : f[0][0]; }).join(''));
      html('div', 'l-flecha', p3, '↓');
      var salida = html('div', 'l-texto', p3);
      var previo = '';
      var maximo = 0, letra = null;
      d.franjas.forEach(function (f) {
        var c = f[0][0];
        if (c !== '' && c !== previo) { letra = html('span', '', salida, c); maximo = f[0][1]; letra.className = nivel(maximo); }
        else if (c !== '' && letra) { maximo = Math.max(maximo, f[0][1]); letra.className = nivel(maximo); }
        previo = c;
      });
      // Paso 4: al derecho y de cabeza.
      var p4 = html('div', 'l-p4', escena);
      [[d.linea, d.texto, d.seguridad, 'al-derecho'], [d.de_cabeza, d.texto_180, d.seguridad_180, 'de-cabeza']].forEach(function (x, k) {
        var fila = html('div', 'l-orient' + (k === 0 ? ' gana' : ''), p4);
        var cab = html('div', 'l-orient-cab', fila); rotulo(cab, x[3], 'strong');
        if (k === 0) { var g = rotulo(cab, 'gana'); g.className = 'v-rotulo etiqueta-guia'; }
        imagen(fila, x[0], 'l-pixel', 1.4);
        html('div', 'l-orient-texto', fila, x[1]);
        var seg = html('div', 'l-seg', fila); rotulo(seg, 'seguridad');
        var barra = html('span', 'l-cand-barra', seg); html('span', '', barra).style.width = (x[2] * 100) + '%';
        html('span', 'l-cand-num', seg, (x[2] * 100).toFixed(1) + ' %');
      });
      document.addEventListener('cambioIdioma', function () { repintarRotulos(fig); });
      // Al entrar al paso 2, la tira se desplaza hasta la franja elegida (puede quedar fuera de la vista en pantallas chicas).
      pestanas(fig, function (paso) {
        if (paso !== 2) return;
        var bt = botones.querySelector('.l-franja.elegida');
        if (bt) tira.scrollLeft = Math.max(0, bt.offsetLeft - tira.clientWidth / 2);
      });
      fig.classList.add('lista');
    }).catch(function () { /* sin datos: queda la lista de pasos */ });
  }

  // Custos: la entrada de 224x224 con margen, los cuatro mapas de calor, el punto de cada esquina con su duda y la hoja enderezada.
  var COLORES = ['#e74c3c', '#2e86de', '#27ae60', '#f39c12'];
  var NOMBRES = ['sup-izq', 'sup-der', 'inf-der', 'inf-izq'];
  function custos(fig) {
    fetch(DATOS + 'custos-ejemplo.json').then(function (r) { return r.json(); }).then(function (d) {
      var escena = fig.querySelector('.visual-escena');
      escena.classList.add('c-escena');
      var S = d.entrada;
      // Pasos 1 a 3: la entrada del modelo, con los mapas y los puntos encima.
      var p1 = html('div', 'c-p1', escena);
      var fotoChica = html('figure', 'c-foto-chica', p1);
      var img1 = html('img', 'c-img', fotoChica); img1.src = DATOS + 'custos-foto.webp'; img1.alt = ''; img1.width = d.foto[0] / 3; img1.height = d.foto[1] / 3;
      rotulo(html('figcaption', '', fotoChica), 'foto');
      var marco = html('figure', 'c-entrada', escena);
      var svg = el('svg', { viewBox: '0 0 ' + S + ' ' + S, 'aria-hidden': 'true' }, marco);
      rotulo(html('figcaption', '', marco), 'entrada');
      var defs = el('defs', {}, svg);
      el('rect', { width: S, height: S, fill: '#101214' }, svg);
      el('image', { href: DATOS + 'custos-entrada.png', width: S, height: S, class: 'c-base' }, svg);
      var mapas = el('g', { class: 'c-mapas' }, svg);
      var capas = COLORES.map(function (color, k) {
        var r = parseInt(color.slice(1, 3), 16) / 255, g = parseInt(color.slice(3, 5), 16) / 255, b = parseInt(color.slice(5, 7), 16) / 255;
        var f = el('filter', { id: 'custosColor' + k, 'color-interpolation-filters': 'sRGB' }, defs);
        el('feColorMatrix', { type: 'matrix', values: '0 0 0 0 ' + r + '  0 0 0 0 ' + g + '  0 0 0 0 ' + b + '  1.6 0 0 0 0' }, f);
        return el('image', { href: DATOS + 'custos-mapa-' + k + '.png', width: S, height: S, filter: 'url(#custosColor' + k + ')' }, mapas);
      });
      var puntos = el('g', { class: 'c-puntos' }, svg);
      d.esquinas_lienzo.forEach(function (q, k) {
        var x = q[0] * S, y = q[1] * S, radio = Math.max(2.5, Math.sqrt(d.duda[k]) * S * 2);
        el('circle', { cx: x, cy: y, r: radio.toFixed(2), class: 'c-duda', stroke: COLORES[k] }, puntos);
        el('path', { d: 'M' + (x - 6) + ' ' + y + 'h12M' + x + ' ' + (y - 6) + 'v12', stroke: COLORES[k], class: 'c-cruz' }, puntos);
      });
      // Botones para ver un solo mapa (paso 2) y la duda de cada esquina (paso 3).
      var chips = html('div', 'c-chips', escena);
      var activo = -1;
      function ver(k) {
        activo = k;
        capas.forEach(function (c, j) { c.style.opacity = k < 0 || k === j ? '' : '0'; });
        chips.querySelectorAll('button').forEach(function (b) { b.classList.toggle('activo', Number(b.getAttribute('data-k')) === k); });
      }
      [-1, 0, 1, 2, 3].forEach(function (k) {
        var b = html('button', 'c-chip', chips); b.type = 'button'; b.setAttribute('data-k', k);
        if (k >= 0) { var m = html('span', 'c-muestra', b); m.style.background = COLORES[k]; }
        rotulo(b, k < 0 ? 'todas' : NOMBRES[k]);
        if (k >= 0) { var n = html('span', 'c-duda-num', b); n.textContent = ' · '; rotulo(n, 'duda'); html('span', '', n, ' ' + (Math.sqrt(d.duda[k]) * 100).toFixed(1) + ' %'); }
        b.addEventListener('click', function () { ver(k); });
      });
      ver(-1);
      // Paso 4: la foto con el cuadrilátero y la hoja enderezada.
      var p4 = html('div', 'c-p4', escena);
      var f4 = html('figure', '', p4);
      var svg4 = el('svg', { viewBox: '0 0 ' + d.foto[0] + ' ' + d.foto[1], 'aria-hidden': 'true' }, f4);
      el('image', { href: DATOS + 'custos-foto.webp', width: d.foto[0], height: d.foto[1] }, svg4);
      el('polygon', { points: d.esquinas_foto.map(function (q) { return q[0] + ',' + q[1]; }).join(' '), class: 'c-hoja' }, svg4);
      d.esquinas_foto.forEach(function (q, k) { el('circle', { cx: q[0], cy: q[1], r: 16, fill: COLORES[k], class: 'c-esquina' }, svg4); });
      rotulo(html('figcaption', '', f4), 'foto');
      var f5 = html('figure', '', p4);
      var plana = html('img', 'c-img', f5); plana.src = DATOS + 'custos-plana.webp'; plana.alt = ''; plana.width = d.plana[0]; plana.height = d.plana[1];
      rotulo(html('figcaption', '', f5), 'resultado');
      document.addEventListener('cambioIdioma', function () { repintarRotulos(fig); });
      pestanas(fig, function (paso) { if (paso !== 2) ver(-1); });
      fig.classList.add('lista');
    }).catch(function () { /* sin datos: queda la lista de pasos */ });
  }

  // Dispositor: las zonas, los bloques que arma el separador, la clase y el orden de cada bloque, y el texto en «Normal» y en «Alto».
  var COLOR_CLASE = { titulo: '#8e44ad', parrafo: '#2e86de', lista: '#27ae60', tabla: '#16a085', imagen: '#d35400', pie_de_foto: '#c0392b', encabezado_pie: '#7f8c8d' };
  function dispositor(fig) {
    fetch(DATOS + 'dispositor-ejemplo.json').then(function (r) { return r.json(); }).then(function (d) {
      var escena = fig.querySelector('.visual-escena');
      escena.classList.add('d-escena');
      var marco = html('div', 'd-marco', escena);
      var svg = el('svg', { viewBox: '0 0 ' + d.ancho + ' ' + d.alto, 'aria-hidden': 'true' }, marco);
      el('image', { href: DATOS + 'dispositor-pagina.png', width: d.ancho, height: d.alto }, svg);
      var M = 6;
      // Paso 1: las zonas del modelo.
      var zonas = el('g', { class: 'd-zonas' }, svg);
      d.zonas.forEach(function (z) {
        var c = z.caja;
        el('rect', { x: c[0] - M, y: c[1] - M, width: c[2] - c[0] + 2 * M, height: c[3] - c[1] + 2 * M, rx: 6, fill: COLOR_CLASE[z.clase] || '#999', stroke: COLOR_CLASE[z.clase] || '#999' }, zonas);
      });
      // Pasos 2 y 3: los bloques (unión de sus líneas), con sus cortes, su clase y su número de orden.
      var porBloque = {};
      d.lineas.forEach(function (l) { (porBloque[l.bloque] = porBloque[l.bloque] || { clase: l.clase, cajas: [] }).cajas.push(l.caja); });
      var bloques = el('g', { class: 'd-bloques' }, svg), etiquetas = el('g', { class: 'd-etiquetas' }, svg);
      var orden = 0;
      Object.keys(porBloque).map(Number).sort(function (a, b) { return a - b; }).forEach(function (k, i) {
        var b = porBloque[k], c = b.cajas.reduce(function (u, q) { return [Math.min(u[0], q[0]), Math.min(u[1], q[1]), Math.max(u[2], q[2]), Math.max(u[3], q[3])]; });
        var color = COLOR_CLASE[b.clase] || '#999';
        var r = el('rect', { x: c[0] - M, y: c[1] - M, width: c[2] - c[0] + 2 * M, height: c[3] - c[1] + 2 * M, rx: 6, stroke: color }, bloques);
        r.style.transitionDelay = (i * 70) + 'ms';
        var fuera = b.clase === 'encabezado_pie';
        var g = el('g', { class: 'd-etq' + (fuera ? ' fuera' : ''), transform: 'translate(' + (c[0] - M - 24) + ' ' + (c[1] - M + 14) + ')' }, etiquetas);
        g.style.transitionDelay = (i * 70) + 'ms';
        el('circle', { r: 17, fill: color }, g);
        el('text', { 'text-anchor': 'middle', 'dominant-baseline': 'central' }, g).textContent = fuera ? '–' : String(++orden);
      });
      function rotularBloques() {}
      // Leyenda de clases (paso 1).
      var leyenda = html('div', 'd-leyenda', escena);
      var vistas = {};
      d.zonas.forEach(function (z) {
        if (vistas[z.clase]) return; vistas[z.clase] = true;
        var item = html('span', 'd-ley', leyenda); var m = html('span', 'c-muestra', item); m.style.background = COLOR_CLASE[z.clase] || '#999';
        rotulo(item, z.clase);
        if (z.clase === 'encabezado_pie') { var f = html('span', 'd-fuera', item, '(– '); rotulo(f, 'fuera'); f.appendChild(document.createTextNode(')')); }
      });
      // Paso 4: los dos textos.
      var p4 = html('div', 'd-p4', escena);
      var a = html('div', 'd-texto', p4); rotulo(a, 'normal', 'strong'); html('pre', '', a, d.textoNormal);
      var b = html('div', 'd-texto alto', p4); rotulo(b, 'alto', 'strong'); html('pre', '', b, d.markdown);
      document.addEventListener('cambioIdioma', function () { repintarRotulos(fig); rotularBloques(); });
      pestanas(fig, function () {});
      fig.classList.add('lista');
      rotularBloques();
    }).catch(function () { /* sin datos: queda la lista de pasos */ });
  }

  var VISUALES = { versus: versus, librarius: librarius, custos: custos, dispositor: dispositor };
  document.querySelectorAll('figure.guia-visual[data-visual]').forEach(function (fig) {
    var f = VISUALES[fig.getAttribute('data-visual')];
    if (f) f(fig);
  });
})();
