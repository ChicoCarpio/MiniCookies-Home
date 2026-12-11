/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
/*
 * Trabajador (Web Worker) de Dispositor para PDF con texto digital (pdf-dispositor.js). No lee con IA: recibe la página dibujada en grises y las líneas que ya
 * trae el PDF (con su caja) y devuelve la estructura (bloques y clase de cada uno). Corre onnxruntime-web con UN hilo (el sitio no tiene aislamiento de origen).
 * Dirección: dispositor-hilo.js?ort=/ruta/de/ort/&pag=/ruta/librarius-pagina.js&dis=/ruta/dispositor.js
 *   (librarius-pagina.js solo para su función de redimensionar, la misma que usa el OCR).
 * Mensajes: { tipo: 'cargar', ruta, rutaSeparador, rutaClases }  ->  { id, mb }
 *           { tipo: 'estructura', gris, w, h, lineas }          ->  { id, plano }   (lineas: [{ centro, u, largo, alto, texto }] en píxeles de la página)
 */
'use strict';
const parametros = new URLSearchParams(self.location.search);
const rutaOrt = parametros.get('ort'), rutaPagina = parametros.get('pag'), rutaDis = parametros.get('dis');
importScripts(rutaOrt + 'ort.wasm.min.js', rutaPagina, rutaDis);
ort.env.wasm.wasmPaths = rutaOrt;
ort.env.wasm.numThreads = 1;

let sesionDis = null, sesionSep = null, sesionCl = null, anchoClases;
const crear = async (ruta) => ort.InferenceSession.create(new Uint8Array(await (await fetch(ruta)).arrayBuffer()), { executionProviders: ['wasm'], graphOptimizationLevel: 'all' });

self.onmessage = async (e) => {
  const m = e.data;
  try {
    if (m.tipo === 'cargar') {
      sesionDis = await crear(m.ruta); sesionSep = await crear(m.rutaSeparador); sesionCl = await crear(m.rutaClases);
      anchoClases = m.anchoClases || undefined;               // rasgos que espera el clasificador (43, o más el de PDF digital)
      self.postMessage({ id: m.id, ok: true });
    } else if (m.tipo === 'estructura') {
      const D = self.Dispositor;
      const zonas = await D.zonasDePagina(ort, sesionDis, self.LibrariusPagina._interno.redimensionar, m.gris, m.w, m.h);
      D.tintaDeLineas(m.gris, m.w, m.h, m.lineas);                // el rasgo de tinta (negrita) del clasificador, como en el OCR
      const modelos = D.modelosDeSesiones(ort, sesionSep, sesionCl, m.w, m.h, anchoClases), rasgos = [];
      modelos.rasgosPdf = !!m.rasgosPdf;                        // PDF digital: los rasgos del PDF de cada bloque (dispositor.js, rasgosPdfDeBloque)
      // `rasgos: true` solo lo pide la investigación (datos para entrenar con este mismo código): los rasgos de cada bloque que ve el clasificador
      if (m.rasgos) modelos.alRasgos = (bs, filas) => bs.forEach((b, i) => rasgos.push({ ...b, fila: Array.from(filas[i]) }));
      self.postMessage({ id: m.id, plano: await D.organizarPlano(zonas, m.lineas, modelos), rasgos: m.rasgos ? rasgos : undefined });
    }
  } catch (err) {
    self.postMessage({ id: m.id, error: String((err && err.stack) || err) });
  }
};
