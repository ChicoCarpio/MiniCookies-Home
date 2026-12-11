/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// SEO del build: lo que hace que Google y los buscadores con IA puedan
// descubrir y entender las páginas del sitio.
//
// Nada de esto se escribe a mano en los HTML. Se genera acá a partir de lo
// que cada página ya declara (su <title>, su <meta description> y su ruta),
// para que no pueda quedar desactualizado respecto al sitio real: si se
// agrega una herramienta, aparece sola en el sitemap y recibe sus etiquetas.
//
// Se agrega por página:
//   - <link rel="canonical">      una sola URL buena por página
//   - Open Graph y Twitter Card   cómo se ve al compartirla en un chat o red
//   - JSON-LD                     qué ES la página, en datos y no en prosa:
//                                 SoftwareApplication para cada herramienta
//                                 (esto es lo que permite que un buscador o
//                                 un asistente entienda "esta página une
//                                 PDFs" en vez de solo indexar palabras)
//   - BreadcrumbList              dónde está dentro del sitio
// Y para el sitio entero: robots.txt y sitemap.xml.

import { readFileSync, writeFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import { categoriaPrincipal } from './catalogo.mjs';

import { SITIO_ACTUAL, ES_SEGURO } from './destinos.mjs';

// El sitio que se está construyendo (www o seguro): ver destinos.mjs.
export const SITIO = SITIO_ACTUAL;
const IMAGEN_SOCIAL = SITIO + '/marca-logo/minicookies_expandido.png';

// Las 9 páginas de categoría, para las migas de pan de cada herramienta.
const CATEGORIAS = {
  pdf: 'PDF', word: 'Word', 'excel-csv': 'Excel / CSV', powerpoint: 'PowerPoint',
  epub: 'EPUB', markdown: 'Markdown', texto: 'Texto plano', imagenes: 'Imágenes',
  generales: 'Generales', escaner: 'Escáner', flujos: 'Flujos',
};
// Los mismos nombres en inglés, para las migas de pan de las páginas /en/ (los de la navegación del sitio).
const CATEGORIAS_EN = {
  pdf: 'PDF', word: 'Word', 'excel-csv': 'Excel / CSV', powerpoint: 'PowerPoint',
  epub: 'EPUB', markdown: 'Markdown', texto: 'Plain text', imagenes: 'Images',
  generales: 'General', escaner: 'Scanner', flujos: 'Flows',
};

const escXml = (s) => String(s)
  .replace(/&/g, '&amp;').replace(/</g, '&lt;')
  .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');

// El texto de un atributo o etiqueta ya viene escapado en el HTML; para
// meterlo en JSON-LD hay que devolverlo a texto plano primero.
const desescapar = (s) => String(s)
  .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&apos;/g, "'")
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

/**
 * Ruta de un archivo dentro del sitio -> la URL con la que se sirve.
 *
 * Cloudflare Pages entrega las páginas SIN la extensión y manda un 308 de
 * `/pdf.html` a `/pdf`. Así que la dirección buena —la que va en el canonical,
 * en hreflang, en Open Graph y en el sitemap— es la corta: declarar la otra
 * sería darle a Google como canónica una URL que redirige a otra.
 */
export function urlDe(rel) {
  const limpio = rel.replace(/\\/g, '/').replace(/\.html$/i, '');
  if (limpio === 'index') return SITIO + '/';
  // Una carpeta se sirve por su índice: /en/index -> /en/
  return SITIO + '/' + limpio.replace(/\/index$/, '/');
}

/**
 * Para cada herramienta, la categoría de sus migas de pan, sacada de
 * catalogo.json. Varias herramientas son bidireccionales y están en dos
 * categorías (ej. Word ↔ PDF): se usa la primera según el orden de CATEGORIAS,
 * que alcanza para ubicarla.
 */
export function indiceDeCategorias(catalogo) {
  return categoriaPrincipal(catalogo, Object.keys(CATEGORIAS));
}

const titulos = (html) => ({
  titulo: desescapar((html.match(/<title[^>]*>([\s\S]*?)<\/title>/i) || [, ''])[1].trim()),
  desc: desescapar((html.match(/<meta\s+name="description"[^>]*\scontent="([^"]*)"/i) || [, ''])[1].trim()),
});

/** La página pide no ser indexada: <meta name="robots" content="noindex">. */
export const esNoIndex = (html) => /<meta\s+name="robots"\s+content="[^"]*noindex/i.test(html);

/**
 * Agrega a una página sus etiquetas de SEO justo antes de </head>.
 * Si la página ya trae alguna escrita a mano, se respeta y no se duplica.
 */
export function inyectarSeo(html, rel, indice, conIngles, esIngles = false) {
  if (/<link[^>]+rel="canonical"/i.test(html)) return html;
  // Una página que no se indexa (la 404) no tiene URL propia que declarar.
  if (esNoIndex(html)) return html;

  const ruta = rel.replace(/\\/g, '/');
  const url = urlDe(esIngles ? 'en/' + ruta : ruta);
  const { titulo, desc } = titulos(html);
  if (!titulo) return html;

  const esHerramienta = ruta.startsWith('herramientas/');
  const archivo = ruta.replace(/^herramientas\//, '');
  const esCategoria = !esHerramienta && Object.prototype.hasOwnProperty.call(CATEGORIAS, archivo.replace(/\.html$/, ''));

  // Las migas de una página /en/ apuntan a las páginas /en/ y con los nombres en inglés.
  const pre = esIngles ? 'en/' : '';
  const migas = [{ name: esIngles ? 'Home' : 'Inicio', item: urlDe(pre + 'index.html') }];
  if (esHerramienta) {
    const cat = indice.get(archivo);
    // El sitio seguro no tiene páginas de categoría.
    if (cat && !ES_SEGURO) migas.push({ name: (esIngles ? CATEGORIAS_EN : CATEGORIAS)[cat], item: urlDe(pre + cat + '.html') });
    migas.push({ name: titulo.split('—')[0].split('|')[0].trim(), item: url });
  } else if (ruta.startsWith('guias/') && ruta !== 'guias/index.html') {
    migas.push({ name: esIngles ? 'Guides' : 'Guías', item: urlDe((esIngles ? 'en/' : '') + 'guias/') });
    migas.push({ name: titulo.split('—')[0].split('|')[0].trim(), item: url });
  } else if (ruta !== 'index.html') {
    migas.push({ name: titulo.split('—')[0].split('|')[0].trim(), item: url });
  }

  const datos = [];

  if (esHerramienta) {
    // El tipo que le dice a un buscador que esto es una herramienta que se
    // usa en el navegador, gratis, y qué hace — no un artículo.
    datos.push({
      '@context': 'https://schema.org',
      '@type': 'SoftwareApplication',
      name: titulo.split('—')[0].split('|')[0].trim(),
      description: desc,
      url,
      applicationCategory: 'UtilitiesApplication',
      operatingSystem: esIngles ? 'Any with a web browser' : 'Cualquiera con navegador web',
      browserRequirements: esIngles ? 'Requires JavaScript' : 'Requiere JavaScript',
      inLanguage: esIngles ? 'en' : 'es',
      isAccessibleForFree: true,
      offers: { '@type': 'Offer', price: '0', priceCurrency: 'USD' },
      publisher: { '@type': 'Organization', name: 'Mini Cookies', url: SITIO + '/' },
    });
  } else if (ruta === 'index.html') {
    datos.push({
      '@context': 'https://schema.org',
      '@type': 'WebSite',
      name: 'Mini Cookies',
      url: SITIO + '/',
      description: desc,
      inLanguage: esIngles ? 'en' : 'es',
      publisher: { '@type': 'Organization', name: 'Mini Cookies', url: SITIO + '/', logo: IMAGEN_SOCIAL },
    });
  } else if (ruta.startsWith('guias/')) {
    const nombre = titulo.split('—')[0].split('|')[0].trim();
    datos.push(ruta === 'guias/index.html' ? {
      '@context': 'https://schema.org', '@type': 'CollectionPage', name: nombre, description: desc, url, inLanguage: esIngles ? 'en' : 'es',
      isPartOf: { '@type': 'WebSite', name: 'Mini Cookies', url: SITIO + '/' },
    } : {
      '@context': 'https://schema.org', '@type': 'Article', headline: nombre, description: desc, url, inLanguage: esIngles ? 'en' : 'es',
      mainEntityOfPage: url, isAccessibleForFree: true,
      ...fechasDeGuia(html),
      publisher: { '@type': 'Organization', name: 'Mini Cookies', url: SITIO + '/', logo: IMAGEN_SOCIAL },
    });
  } else if (esCategoria) {
    datos.push({
      '@context': 'https://schema.org',
      '@type': 'CollectionPage',
      name: titulo.split('—')[0].split('|')[0].trim(),
      description: desc,
      url,
      inLanguage: esIngles ? 'en' : 'es',
      isPartOf: { '@type': 'WebSite', name: 'Mini Cookies', url: SITIO + '/' },
    });
  }

  if (migas.length > 1) {
    datos.push({
      '@context': 'https://schema.org',
      '@type': 'BreadcrumbList',
      itemListElement: migas.map((m, i) => ({
        '@type': 'ListItem', position: i + 1, name: m.name, item: m.item,
      })),
    });
  }

  // hreflang solo si la página existe de verdad en los dos idiomas. Declarar
  // una alternativa que no está traducida es peor que no declarar ninguna.
  const alternativas = (conIngles && conIngles.has(ruta)) ? [
    `<link rel="alternate" hreflang="es" href="${escXml(urlDe(ruta))}">`,
    `<link rel="alternate" hreflang="en" href="${escXml(urlDe('en/' + ruta))}">`,
    `<link rel="alternate" hreflang="x-default" href="${escXml(urlDe(ruta))}">`,
  ] : [];

  const etiquetas = [
    `<link rel="canonical" href="${escXml(url)}">`,
    ...alternativas,
    `<meta property="og:type" content="website">`,
    `<meta property="og:site_name" content="Mini Cookies">`,
    `<meta property="og:locale" content="${esIngles ? 'en_US' : 'es_ES'}">`,
    `<meta property="og:url" content="${escXml(url)}">`,
    `<meta property="og:title" content="${escXml(titulo)}">`,
    `<meta property="og:description" content="${escXml(desc)}">`,
    `<meta property="og:image" content="${escXml(IMAGEN_SOCIAL)}">`,
    `<meta name="twitter:card" content="summary_large_image">`,
    `<meta name="twitter:title" content="${escXml(titulo)}">`,
    `<meta name="twitter:description" content="${escXml(desc)}">`,
    `<meta name="twitter:image" content="${escXml(IMAGEN_SOCIAL)}">`,
    ...datos.map((d) => `<script type="application/ld+json">${JSON.stringify(d)}</script>`),
  ].join('\n');

  return html.replace(/<\/head>/i, etiquetas + '\n</head>');
}

// Autor y fechas de una guía: salen de la firma visible (<time datetime>) que pone generar-guias.mjs.
function fechasDeGuia(html) {
  const f = [...html.matchAll(/<p class="guia-firma"[^>]*>([\s\S]*?)<\/p>/g)][0];
  if (!f) return {};
  const t = [...f[1].matchAll(/<time datetime="(\d{4}-\d{2}-\d{2})"/g)].map((m) => m[1]);
  if (!t.length) return {};
  return { datePublished: t[0], dateModified: t[t.length - 1], author: { '@type': 'Person', name: 'Daniels Torres Solano' } };
}

/**
 * robots.txt y sitemap.xml. Sin esto el sitio depende de que alguien enlace
 * cada página para que un buscador llegue a ella.
 */
/**
 * Fecha del último commit de cada archivo del repo (AAAA-MM-DD), para el
 * <lastmod> del sitemap. Google solo confía en lastmod si es verdad: poner la
 * fecha del build en todas las páginas le enseña a ignorarlo. Si no hay
 * historial completo (clon superficial o sin git), devuelve null y el
 * sitemap sale sin lastmod, que es mejor que una fecha falsa.
 */
function fechasDeGit() {
  try {
    const git = (...a) => execFileSync('git', a, { encoding: 'utf8', maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'ignore'] });
    // Cloudflare Pages clona solo el último commit: sin historia no hay fechas. Se intenta completarlo (si no hay red
    // o permiso, sigue sin lastmod, como antes).
    if (git('rev-parse', '--is-shallow-repository').trim() !== 'false') {
      try { git('fetch', '--unshallow', '--quiet'); } catch { /* sin red: se queda superficial */ }
      if (git('rev-parse', '--is-shallow-repository').trim() !== 'false') return null;
    }
    const fechas = new Map();
    let fecha = null;
    // Del commit más nuevo al más viejo: la primera vez que aparece un archivo es su último cambio.
    for (const linea of git('log', '--format=@%cs', '--name-only', '--no-renames').split('\n')) {
      if (linea.startsWith('@')) fecha = linea.slice(1);
      else if (linea && !fechas.has(linea)) fechas.set(linea, fecha);
    }
    return fechas;
  } catch {
    return null;
  }
}

export function generarRobotsYSitemap(salida, rutas) {
  const fechas = fechasDeGit();
  // La página en inglés sale del mismo archivo que la española; la portada del
  // sitio seguro es seguro-index.html. Los menús (portada, categorías,
  // todas.html) se arman con catalogo.json: cuenta su fecha si es más nueva.
  const lastmod = (r) => {
    if (!fechas) return null;
    let fuente = r.replace(/^en\//, '');
    if (ES_SEGURO && fuente === 'index.html') fuente = 'seguro-index.html';
    let f = fechas.get(fuente) ?? null;
    if (f && !fuente.includes('/')) {
      const cat = fechas.get('catalogo.json');
      if (cat && cat > f) f = cat;
    }
    return f;
  };
  const prioridad = (r) => (r === 'index.html' ? '1.0' : r.includes('/') ? '0.7' : '0.8');

  const urls = rutas
    .map((r) => r.replace(/\\/g, '/'))
    .sort((a, b) => (a === 'index.html' ? -1 : b === 'index.html' ? 1 : a.localeCompare(b)))
    .map((r) => `  <url>
    <loc>${escXml(urlDe(r))}</loc>
${lastmod(r) ? `    <lastmod>${lastmod(r)}</lastmod>\n` : ''}    <priority>${prioridad(r)}</priority>
  </url>`)
    .join('\n');

  writeFileSync(join(salida, 'sitemap.xml'),
    `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n${urls}\n</urlset>\n`);

  // El "no al entrenamiento de IA" va acá y no en Cloudflare: su bloqueo de
  // "AI training" (2026-10-01) también le daba 403 a Googlebot, Bingbot y
  // Applebot, que alimentan IA además de la búsqueda. Estos nombres son solo
  // de entrenamiento; los buscadores y los lectores de IA siguen entrando.
  // El código fuente (GitHub, no este sitio) sí se puede usar para entrenar:
  // LICENSE.md, sección 14; esta reserva es sobre lo que sirve el sitio.
  const soloEntrenamiento = ['GPTBot', 'ClaudeBot', 'CCBot', 'Bytespider',
    'Google-Extended', 'Applebot-Extended', 'meta-externalagent'];
  writeFileSync(join(salida, 'robots.txt'),
    `# Mini Cookies — todo el sitio es público y se puede indexar.\n` +
    `User-agent: *\nAllow: /\n\n` +
    `# No a usar los textos, las guias, las imagenes ni los modelos del sitio para entrenar modelos de IA.\n` +
    soloEntrenamiento.map((ua) => `User-agent: ${ua}\n`).join('') +
    `Disallow: /\n\nSitemap: ${SITIO}/sitemap.xml\n`);

  return rutas.length;
}
