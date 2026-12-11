// Actualiza populares.json con las herramientas más visitadas de los últimos 7 días (Cloudflare Web Analytics, API GraphQL, solo lectura).
// Variables: CF_API_TOKEN (permiso «Account Analytics: Read»), CF_ACCOUNT_ID, CF_WA_SITE_TAG (opcional), MIN_VISITAS (por defecto 1: basta una visita).
// Si falla algo, sale con error y NO toca el archivo: el build sigue con el último ranking o con la lista fija de index.html.
import { readFileSync, writeFileSync } from 'node:fs';

const { CF_API_TOKEN, CF_ACCOUNT_ID, CF_WA_SITE_TAG } = process.env;
const MIN = Number(process.env.MIN_VISITAS || 1);
if (!CF_API_TOKEN || !CF_ACCOUNT_ID) throw new Error('Faltan CF_API_TOKEN o CF_ACCOUNT_ID');

const desde = new Date(Date.now() - 7 * 864e5).toISOString();
const hasta = new Date().toISOString();
const sitio = CF_WA_SITE_TAG ? ', siteTag: $siteTag' : '';
const consulta = `query ($account: String!, $desde: Time!, $hasta: Time!${CF_WA_SITE_TAG ? ', $siteTag: String!' : ''}) {
  viewer { accounts(filter: { accountTag: $account }) {
    rumPageloadEventsAdaptiveGroups(
      filter: { datetime_geq: $desde, datetime_leq: $hasta, requestPath_like: "%/herramientas/%"${sitio} }
      limit: 5000, orderBy: [count_DESC]
    ) { count dimensions { requestPath } }
  } }
}`;
const variables = { account: CF_ACCOUNT_ID, desde, hasta, ...(CF_WA_SITE_TAG && { siteTag: CF_WA_SITE_TAG }) };

const r = await fetch('https://api.cloudflare.com/client/v4/graphql', {
  method: 'POST',
  headers: { Authorization: `Bearer ${CF_API_TOKEN}`, 'Content-Type': 'application/json' },
  body: JSON.stringify({ query: consulta, variables }),
});
const j = await r.json();
if (!r.ok || j.errors?.length) throw new Error('Cloudflare: ' + JSON.stringify(j.errors || r.status));
const filas = j.data?.viewer?.accounts?.[0]?.rumPageloadEventsAdaptiveGroups;
if (!Array.isArray(filas)) throw new Error('Respuesta sin datos de RUM');

// /herramientas/unir-pdf, /herramientas/unir-pdf.html y /en/herramientas/unir-pdf cuentan como la misma herramienta.
const catalogo = JSON.parse(readFileSync('catalogo.json', 'utf8'));
const cuenta = new Map();
for (const f of filas) {
  const m = /\/herramientas\/([a-z0-9-]+?)(?:\.html)?\/?$/.exec(f.dimensions.requestPath);
  if (m && catalogo.herramientas[m[1]]) cuenta.set(m[1], (cuenta.get(m[1]) || 0) + f.count);
}
const herramientas = [...cuenta].filter(([, n]) => n >= MIN).sort((a, b) => b[1] - a[1]).slice(0, 12).map(([h]) => h);

// Solo se reescribe si cambió el orden o el conjunto: así no hay un commit (ni un despliegue) por semana sin motivo.
const actual = JSON.parse(readFileSync('populares.json', 'utf8')).herramientas || [];
if (actual.join(' ') !== herramientas.join(' ')) {
  writeFileSync('populares.json', JSON.stringify({ actualizado: hasta.slice(0, 10), herramientas }, null, 2) + '\n');
}
console.log(`${filas.length} filas, ${cuenta.size} herramientas, ${herramientas.length} con ≥${MIN} visitas:`, herramientas.join(' '));
