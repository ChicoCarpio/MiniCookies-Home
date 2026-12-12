/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Buscador por intención (2026-12-12). La portada buscaba por texto literal: cada palabra escrita tenía que estar en el título o la
// descripción, así que «quiero pasar un pdf a word» no encontraba nada («quiero», «pasar» y «un» no están en ningún título).
// Este módulo entiende lo que la persona quiere hacer, sin IA generativa y sin enviar nada a ningún lado:
//   1. Normaliza (minúsculas, sin acentos), quita las palabras vacías («quiero», «un», «para»…) y reduce cada palabra a su raíz.
//   2. Tiene un diccionario de sinónimos de acciones (pasar = convertir = cambiar; juntar = unir = combinar; sacar = extraer…),
//      de formatos (docx = Word; foto = imagen; pptx = PowerPoint…) y de frases («quitar la contraseña» = desbloquear).
//   3. Convierte igual los títulos, las descripciones y las palabras extra de cada herramienta (en español y en inglés a la vez,
//      así que una consulta en un idioma también encuentra en el otro).
//   4. Ordena por relevancia: pesa más lo que aparece en el título que en la descripción, y respeta el sentido («pdf a word»
//      no pone primero una herramienta que solo va de Word a PDF).
//   5. Si no hay resultados, corrige errores de tecleo, y como último recurso usa la búsqueda literal de siempre.
//
//   BuscadorIntencion.buscar(texto, herramientas)  →  [{ t: herramienta, puntaje }] (la más relevante primero)
//   herramientas: [{ h, i, u?, es: [título, descripción], en: [título, descripción], p?: [palabras extra], c?: [categorías] }]
(function (global) {
  'use strict';

  // ------------------------------------------------------------------ texto
  const norm = (s) => String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, ' ').trim();

  // Raíz ligera, igual en español y en inglés; se aplica a las dos orillas (consulta y herramientas), así que solo importa que
  // dos formas de la misma palabra den lo mismo («combiná»/«combinar», «imágenes»/«imagen», «merging»/«merge»).
  function raiz(w) {
    if (w.length > 5 && w.endsWith('ing')) w = w.slice(0, -3);
    else if (w.length > 4 && w.endsWith('ed')) w = w.slice(0, -2);
    else if (w.length > 5 && w.endsWith('es')) w = w.slice(0, -2);
    else if (w.length > 3 && w.endsWith('s') && !w.endsWith('ss')) w = w.slice(0, -1);
    if (w.length > 3 && /(ar|er|ir)$/.test(w)) w = w.slice(0, -1);
    if (w.length > 4 && w.endsWith('e')) w = w.slice(0, -1);
    return w;
  }

  const GENERICAS = new Set(['documento', 'document']); // dice poco por sí sola: «documento de Word» busca Word

  const PARADAS = new Set(('quiero quisiera quisiero necesito necesitas busco como puedo puedes podria podrias se me mi mis tu tus un una unos unas el la los las lo le les ' +
    'de del al a en y e o u que para por con sin es ha hay esta este esto esa ese eso ya muy mas menos solo cual cuales donde algo cosa herramienta herramientas ' +
    'dos varios varias algunos algunas cada todo toda todos todas programa sitio forma manera favor ayuda ayudame ayudar queres quieres necesita tengo tiene tener ser estoy estar usar uso archivo archivos fichero ' +
    'i want wanna need how can do does an the of my for with and or into in on from it is are be this that please help some any tool tools file files to your two several multiple various').split(' '));

  // ------------------------------------------------------------------ diccionario
  // Acciones: cada palabra (ya sin acentos) apunta a un concepto «@…». Una palabra puede estar en varios.
  const ACCIONES = {
    '@convertir': 'convertir convierte converti convertis pasar pasa pasas cambiar cambia cambias transformar transforma exportar exporta convert converting change turn transform export',
    '@unir': 'unir une uni juntar junta combinar combina fusionar fusiona mezclar mezcla apilar apila agrupar merge join combine concatenate append stack',
    '@dividir': 'dividir divide separar separa partir parte trocear cortar corta split separate cut',
    '@comprimir': 'comprimir comprime reducir reduce achicar achica aligerar aligera optimizar optimiza peso pesa pesado liviano ligero tamano compress shrink smaller lighter weight optimize',
    '@redimensionar': 'redimensionar redimensiona escalar escala agrandar agranda ampliar amplia achicar achica tamano dimension dimensiones resize scale enlarge size',
    '@extraer': 'extraer extrae sacar saca obtener obtene extract get pull grab',
    '@reparar': 'reparar repara arreglar arregla recuperar recupera danado dano danar danada corrupto roto repair fix recover corrupt broken damaged',
    '@desbloquear': 'desbloquear desbloquea unlock',
    '@proteger': 'proteger protege cifrar cifra encriptar encripta encrypt protect lock',
    '@rotar': 'rotar rota girar gira voltear voltea rotate flip spin',
    '@recortar': 'recortar recorta cortar corta crop trim cut',
    '@comparar': 'comparar compara diferencia diferencias diferente diferentes difference different compare diff',
    '@crear': 'crear crea generar genera generador creador hacer hace haz armar arma make maker create creator generate generator build',
    '@escanear': 'escanear escanea escaner digitalizar digitaliza scan scanner camara camera',
    '@ocr': 'ocr escaneado escaneada escaneados escaneadas scanned',
    '@editar': 'editar edita editor modificar modifica retocar retoca ajustar ajusta edit modify adjust tweak',
    '@quitar': 'quitar quita eliminar elimina borrar borra delete remove erase',
    '@ordenar': 'ordenar ordena reordenar reordena organizar organiza sort reorder arrange',
    '@numerar': 'numerar numera numeracion numbering number',
    '@buscar': 'buscar busca reemplazar reemplaza sustituir replace find search',
    '@ocultar': 'ocultar oculta censurar censura tapar tapa difuminar difumina pixelar pixela blur hide redact pixelate cover mask',
    '@agregar': 'agregar agrega poner pon anadir anade insertar inserta colocar coloca add insert put append',
    '@leer': 'leer lee leo lei leyendo lector read reader',
    '@validar': 'validar valida revisar revisa verificar verifica check validate verify',
    '@formatear': 'formatear formatea indentar indenta format indent beautify minificar minify',
    '@contar': 'contar cuenta contador cuanto cuantos cuantas count counter many',
    '@enviar': 'enviar envia mandar manda compartir comparte transferir send share transfer',
    '@celular': 'celular celu telefono movil phone mobile smartphone',
    '@voz': 'voz dictar dicta dictado transcribir transcribe transcripcion audio habla speech voice microfono microphone dictation transcribe record grabar graba',
    '@fondo': 'fondo background',
    '@contrasena': 'contrasena contrasenas password passwords',
  };
  // Formatos y tipos de contenido: «#…» (cuentan como más importantes y fijan el sentido de «X a Y»).
  const FORMATOS = {
    '#pdf': 'pdf',
    '#word': 'word docx doc odt rtf',
    '#excel': 'excel xlsx xls ods planilla planillas spreadsheet calc',
    '#csv': 'csv',
    '#powerpoint': 'powerpoint pptx ppt presentacion presentaciones diapositiva diapositivas slide slides deck',
    '#epub': 'epub ebook libro libros book books',
    '#markdown': 'markdown md',
    '#texto': 'texto txt text',
    '#imagen': 'imagen imagenes foto fotos fotografia fotografias picture pictures image images photo photos jpg jpeg png webp gif bmp heic tiff',
    '#qr': 'qr',
    '#barras': 'barras barcode',
    '#html': 'html',
    '#json': 'json',
    '#sticker': 'sticker stickers pegatina pegatinas',
  };
  // Palabras que equivalen a dos raíces normales.
  const EXTRAS = [['watermark', 'marca agua'], ['copyright', 'marca agua'], ['wifi', 'qr'], ['favicon', 'favicon icono'], ['icono', 'favicon'], ['icon', 'favicon']];

  const CONCEPTOS = new Map();
  const agregar = (clave, palabras) => {
    for (const p of palabras.split(' ')) {
      const r = raiz(norm(p));
      if (!r) continue;
      if (!CONCEPTOS.has(r)) CONCEPTOS.set(r, new Set());
      CONCEPTOS.get(r).add(clave);
    }
  };
  for (const [c, p] of Object.entries(ACCIONES)) agregar(c, p);
  for (const [c, p] of Object.entries(FORMATOS)) agregar(c, p);
  for (const [palabra, otras] of EXTRAS) for (const o of otras.split(' ')) agregar(raiz(o), palabra);

  // Frases: el texto normalizado completo dice algo que las palabras sueltas no dicen. Suman un concepto (no quitan nada).
  const FRASES = [
    [/\b(quitar|quita|sacar|saca|eliminar|elimina|borrar|borra|remover|remove|delete|crack|unlock|abrir|abre|open)\b.{0,25}\b(contrasena|clave|password|bloqueo|proteccion|protegido|protected)/, '@desbloquear'],
    [/\b(sin|without)\s+(la\s+)?(contrasena|clave|password)\b/, '@desbloquear'],
    [/\b(no recuerdo|olvide|forgot)\b.{0,20}\b(contrasena|clave|password)/, '@desbloquear'],
    [/\b(pon\w*|agreg\w*|anad\w*|coloc\w*|add|set|put|protect)\b.{0,25}\b(contrasena|clave|password)/, '@proteger'],
    [/\b(no abre|no se abre|no abren|no puedo abrir|no se puede abrir|won t open|wont open|doesn t open|does not open|can t open|cannot open)\b/, '@reparar'],
    [/\b(hoja|hojas|tabla|tablas)\s+(de\s+)?calculo\b/, '#excel'],
    [/\bpower\s+point\b/, '#powerpoint'],
    [/\b(texto|text|letras|palabras|words)\b.{0,12}\b(de|en|desde|from|of|in|on|out of)\b.{0,12}\b(imagen|imagenes|foto|fotos|escaneo|escaneos|escaneado|escaneada|captura|screenshot|image|photo|picture|scan|scanned)/, '@ocr'],
    [/\b(imagen|imagenes|foto|fotos|picture|image|photo|scan|escaneo|captura|screenshot)\b.{0,10}\b(a|to|en|into)\b.{0,10}\b(texto|text)\b/, '@ocr'],
    [/\b(muy grande|demasiado grande|muy pesad[oa]|bajar el peso|que pese|pesa mucho|too big|too large|large file|archivo grande|file size|make smaller|menos peso)\b/, '@comprimir'],
    [/\b(sin|quitar|quita|sacar|eliminar|remove|no)\s+(el\s+)?(fondo|background)\b/, '@fondo'],
  ];

  // Frases sin una palabra clave que las diga: «una hoja de un pdf» es una página; «quiero uno solo» es unir.
  FRASES.push([/\b(hoja|hojas)\b.{0,20}\bpdf\b|\bpdf\b.{0,20}\b(hoja|hojas)\b/, 'pagina'],
              [/\b(un solo|uno solo|en uno|en un solo|a single|into one|just one|solo uno|only one)\b/, '@unir']);

  // Lo que devuelve analizar(): una lista de términos; cada uno tiene alternativas (su raíz y sus conceptos) y un peso.
  function analizar(texto) {
    const n = norm(texto);
    const terminos = [];
    for (const p of n.split(' ')) {
      if (!p || p.length < 2 || PARADAS.has(p)) continue;
      const r = raiz(p);
      const alts = [r];
      const cs = CONCEPTOS.get(r);
      if (cs) alts.push(...cs);
      const formato = alts.find((a) => a[0] === '#');
      terminos.push({ alts, peso: formato ? 1.5 : GENERICAS.has(r) ? 0.5 : 1, formato: formato || null, plano: !cs });
    }
    for (const [re, concepto] of FRASES) {
      if (re.test(n)) terminos.push({ alts: [concepto], peso: 1.5, formato: concepto[0] === '#' ? concepto : null, plano: false, frase: true });
    }
    return { n, terminos };
  }

  // ------------------------------------------------------------------ índice de herramientas
  function conjunto(textos) {
    const s = new Set();
    for (const t of textos) for (const x of analizar(t).terminos) for (const a of x.alts) s.add(a);
    return s;
  }
  function formatosEnOrden(titulo) {
    const out = [];
    for (const x of analizar(titulo).terminos) if (x.formato && !x.frase && !out.includes(x.formato)) out.push(x.formato);
    return out;
  }
  // La categoría donde está la herramienta dice de qué formato es aunque su texto no lo nombre («Marca de agua» está en PDF).
  const TEXTO_CATEGORIA = { pdf: 'pdf', word: 'word', 'excel-csv': 'excel csv', powerpoint: 'powerpoint', texto: 'texto', markdown: 'markdown', epub: 'epub', imagenes: 'imagen' };
  const indices = new WeakMap();
  function indexar(lista) {
    if (indices.has(lista)) return indices.get(lista);
    const vocabulario = new Set();
    const fichas = lista.map((t, orden) => {
      const es = t.es || [], en = t.en || es;
      const titulo = conjunto([es[0] || '', en[0] || '']);
      const desc = conjunto([es[1] || '', en[1] || '']);
      const categoria = conjunto((t.c || []).map((c) => TEXTO_CATEGORIA[c] || ''));
      const extra = conjunto((t.p || []).concat(String(t.h || '').replace(/\.html$/, '').split('-').filter((x) => x.length > 2))); // el nombre del archivo también cuenta: «marca-agua-word» es de Word aunque su texto no lo diga
      for (const s of [titulo, desc, extra]) for (const a of s) if (a[0] !== '#' && a[0] !== '@') vocabulario.add(a);
      const crudo = ((es[0] || '') + ' ' + (en[0] || '')).toLowerCase();
      return {
        t, orden, titulo, desc, extra, categoria,
        textoTitulo: norm((es[0] || '') + ' ' + (en[0] || '')),
        formatos: formatosEnOrden(es[0] || en[0] || ''),
        direccional: !crudo.includes('↔') && (crudo.includes('→') || / (a|to) /.test(crudo)),
      };
    });
    const r = { fichas, vocabulario };
    indices.set(lista, r);
    return r;
  }

  // ------------------------------------------------------------------ puntaje
  // Un término (con sus alternativas) coincide con un conjunto si alguna alternativa está, o si una raíz de 4 letras o más es el
  // comienzo de una palabra del conjunto (se busca mientras se escribe: «comprim» ya encuentra «comprimir»).
  function coincide(termino, conjuntoDe) {
    for (const a of termino.alts) if (conjuntoDe.has(a)) return true;
    if (termino.plano && !termino.frase) {
      const a = termino.alts[0];
      if (a.length >= 4) for (const s of conjuntoDe) if (s[0] !== '#' && s[0] !== '@' && s.startsWith(a)) return true;
    }
    return false;
  }

  // ¿Está la palabra tal cual (su propia raíz), y no solo un concepto que la incluye? «webp» y «png» son los dos «imagen», pero la herramienta
  // que nombra «PNG, JPG y WebP» tiene que ganar a una que solo dice «imagen».
  const exacto = (termino, conjuntoDe) => conjuntoDe.has(termino.alts[0]);

  function puntuar(ficha, consulta) {
    let suma = 0, cuantos = 0, pesoTotal = 0, pesoHallado = 0;
    for (const x of consulta.terminos) {
      pesoTotal += x.peso;
      let valor = 0; // lo mejor de dónde aparece: el título pesa 3, las palabras extra 2,5, la descripción 1,3; si coincide por el concepto y no por la palabra misma, 0,4 de eso
      for (const [conjuntoDe, peso] of [[ficha.titulo, 3], [ficha.extra, 2.5], [ficha.categoria, 1.8], [ficha.desc, 1.3]]) {
        if (!coincide(x, conjuntoDe)) continue;
        valor = Math.max(valor, peso * (exacto(x, conjuntoDe) ? 1 : 0.4));
      }
      if (valor) { suma += x.peso * valor; pesoHallado += x.peso; cuantos++ }
    }
    if (!cuantos) return { suma: 0, cuantos: 0, fraccion: 0 };
    const fraccion = pesoHallado / pesoTotal;
    suma *= pesoHallado / pesoTotal; // quien cubre todo lo que se dijo gana a quien cubre solo una parte, aunque esa parte esté en su título
    if (consulta.n.length >= 3 && ficha.textoTitulo.includes(consulta.n)) suma += 4; // escribió el nombre de la herramienta
    // El sentido de «X a Y»: una herramienta que solo va de Y a X queda más abajo.
    const qf = [];
    for (const x of consulta.terminos) if (x.formato && !x.frase && !qf.includes(x.formato)) qf.push(x.formato);
    if (qf.length >= 2 && qf.every((f) => ficha.formatos.includes(f))) suma += 4; // el título habla justo de esos formatos
    if (ficha.direccional && qf.length >= 2) {
      const i = ficha.formatos.indexOf(qf[0]), j = ficha.formatos.indexOf(qf[1]);
      if (i !== -1 && j !== -1 && i > j) suma *= 0.5;
    }
    return { suma, cuantos, fraccion };
  }

  function ordenar(lista, consulta, fraccionMinima) {
    const { fichas } = indexar(lista);
    const hallados = [];
    for (const f of fichas) {
      const p = puntuar(f, consulta);
      if (p.cuantos && p.fraccion >= fraccionMinima) hallados.push({ t: f.t, puntaje: p.suma, orden: f.orden });
    }
    hallados.sort((a, b) => b.puntaje - a.puntaje || a.orden - b.orden);
    return hallados;
  }

  // Distancia de edición con tope (para corregir errores de tecleo).
  function distancia(a, b, tope) {
    if (Math.abs(a.length - b.length) > tope) return tope + 1;
    let previa = Array.from({ length: b.length + 1 }, (_, j) => j);
    for (let i = 1; i <= a.length; i++) {
      const fila = [i];
      let minFila = i;
      for (let j = 1; j <= b.length; j++) {
        fila[j] = Math.min(previa[j] + 1, fila[j - 1] + 1, previa[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
        if (fila[j] < minFila) minFila = fila[j];
      }
      if (minFila > tope) return tope + 1;
      previa = fila;
    }
    return previa[b.length];
  }

  // Una palabra que no aparece en ninguna herramienta («lleve», «papel») no puede ayudar a encontrar nada: si se parece a una que sí aparece, se la
  // toma por un error de tecleo («compirmir»); si no, queda como relleno y casi no pesa (para que no tape lo que sí se entendió).
  function ajustar(consulta, vocabulario) {
    const conoce = (a) => vocabulario.has(a) || (a.length >= 4 && [...vocabulario].some((v) => v.startsWith(a)));
    const terminos = consulta.terminos.map((x) => {
      if (!x.plano || x.frase || conoce(x.alts[0])) return x;
      const a = x.alts[0];
      if (a.length >= 5) {
        const tope = a.length >= 8 ? 2 : 1;
        let mejor = null, mejorD = tope + 1;
        for (const v of vocabulario) {
          const d = distancia(a, v, tope);
          if (d < mejorD) { mejorD = d; mejor = v; }
        }
        if (mejor) return { ...x, alts: [mejor, ...(CONCEPTOS.get(mejor) || [])], plano: false };
      }
      return { ...x, peso: x.peso * 0.25 };
    });
    return { n: consulta.n, terminos };
  }

  // La búsqueda de siempre (todas las palabras como texto dentro del título o la descripción): último recurso.
  function literal(texto, lista) {
    const partes = norm(texto).split(' ').filter(Boolean);
    if (!partes.length) return [];
    return lista.filter((t) => {
      const campo = norm(((t.es || []).join(' ')) + ' ' + ((t.en || []).join(' ')));
      return partes.every((p) => campo.indexOf(p) !== -1);
    }).map((t) => ({ t, puntaje: 0 }));
  }

  function buscar(texto, herramientas) {
    const consulta = analizar(texto);
    if (!consulta.terminos.length) return literal(texto, herramientas);
    // 1.º: la mayor parte de lo que dijo (55 % de su peso); 2.º: algo menos; 3.º: la búsqueda literal de siempre.
    const ajustada = ajustar(consulta, indexar(herramientas).vocabulario);
    let r = ordenar(herramientas, ajustada, 0.55);
    if (!r.length) r = ordenar(herramientas, ajustada, 0.4);
    // Con varias palabras, lo que apenas coincide con una de ellas queda fuera si hay algo mucho mejor («unir pdf» no necesita todos los PDF).
    if (r.length && ajustada.terminos.length >= 2) { const tope = r[0].puntaje * 0.4; r = r.filter((x) => x.puntaje >= tope); }
    return r.length ? r : literal(texto, herramientas);
  }

  const API = { buscar, _interno: { analizar, raiz, norm } };
  if (typeof module !== 'undefined' && module.exports) module.exports = API;
  global.BuscadorIntencion = API;
})(typeof window !== 'undefined' ? window : globalThis);
