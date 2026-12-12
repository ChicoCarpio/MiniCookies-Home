/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
/*
 * Trabajador (Web Worker) de Librarius página. Dos roles, según el parámetro `rol` de su dirección:
 *   detector: tiene la sesión de Versus y la página; detecta las líneas, las recorta enderezadas y gira la página.
 *   lector:   tiene una sesión de Librarius; lee recortes.
 * Dirección: librarius-hilo.js?rol=detector|lector&ort=/ruta/de/ort/&pag=/ruta/librarius-pagina.js&modelo=/ruta/modelo.onnx
 * Cada trabajador corre onnxruntime-web con UN hilo (el sitio no tiene aislamiento de origen); el paralelismo sale de tener varios lectores.
 */
'use strict';
const parametros = new URLSearchParams(self.location.search);
const rol = parametros.get('rol'), rutaOrt = parametros.get('ort'), rutaPagina = parametros.get('pag'), rutaModelo = parametros.get('modelo'), rutaDis = parametros.get('dis');
importScripts(rutaOrt + 'ort.wasm.min.js', rutaPagina);
importScripts(new URL('modelo-integridad.js', new URL(rutaPagina, self.location.href)).href);   // ModeloIntegridad: comprueba cada modelo contra su huella
if (rutaDis) importScripts(rutaDis);                        // Dispositor (solo en el detector): la estructura de la página
ort.env.wasm.wasmPaths = rutaOrt;
ort.env.wasm.numThreads = 1;
const N = self.LibrariusPagina._nucleo;

let ctx = null, pagina = null, lineas = null, candidatas = null, dominante = null, sesionDis = null, sesionSep = null, sesionCl = null;

self.onmessage = async (e) => {
  const m = e.data;
  try {
    if (m.tipo === 'cargar') {
      const datos = await ModeloIntegridad.bytes(rutaModelo);
      const sesion = await ort.InferenceSession.create(datos, { executionProviders: ['wasm'], graphOptimizationLevel: 'all' });
      ctx = N.contextos(Object.assign({ ort, alfabeto: m.alfabeto }, m.opciones, rol === 'detector' ? { versus: sesion } : { librarius: sesion }));
      self.postMessage({ id: m.id, mb: datos.length / 1e6 });
    } else if (m.tipo === 'detectar') {                         // detector: con la página nueva, o con la que ya tiene (después de girarla)
      if (m.gris) pagina = { gris: m.gris, w: m.w, h: m.h };
      pagina.relleno = Math.trunc(N.percentil(pagina.gris, 80));
      const tiempos = {};
      lineas = await N.detectarLineas(ctx.det, pagina.gris, pagina.w, pagina.h, tiempos);
      N.alinearEje(lineas, m.eje || null);
      dominante = N.ejeDominante(lineas, m.eje || null);
      self.postMessage({ id: m.id, lineas, w: pagina.w, h: pagina.h, tiempos });
    } else if (m.tipo === 'candidatas') {                       // detector: detecta de nuevo a una escala más chica (títulos y letras grandes)
      const c = N.prepararCandidatas(await N.detectarLineas(ctx.det, pagina.gris, pagina.w, pagina.h, {}, m.lado), dominante);
      candidatas = c.candidatas;
      self.postMessage({ id: m.id, candidatas, normalChico: c.normalChico });
    } else if (m.tipo === 'recortes') {                          // detector: recortes enderezados de las líneas pedidas
      const t0 = performance.now();
      const fuente = m.de === 'candidatas' ? candidatas : lineas;
      const crops = m.indices.map((i) => N.recortarLinea(ctx.rec, pagina.gris, pagina.w, pagina.h, fuente[i], m.invertir, pagina.relleno));
      self.postMessage({ id: m.id, crops, ms: performance.now() - t0 }, crops.map((c) => c.px.buffer));
    } else if (m.tipo === 'girar') {                             // detector: gira la página que tiene
      const g = N.girarPagina(pagina.gris, pagina.w, pagina.h, m.k);
      pagina = { gris: g.gris, w: g.w, h: g.h };
      self.postMessage({ id: m.id, w: g.w, h: g.h });
    } else if (m.tipo === 'cargarDispositor') {                  // detector: la sesión de Dispositor (se pide solo con el esfuerzo alto)
      const datos = await ModeloIntegridad.bytes(m.ruta);
      sesionDis = await ort.InferenceSession.create(datos, { executionProviders: ['wasm'], graphOptimizationLevel: 'all' });
      const sep = await ModeloIntegridad.bytes(m.rutaSeparador);                  // el separador de párrafos (chico)
      sesionSep = await ort.InferenceSession.create(sep, { executionProviders: ['wasm'], graphOptimizationLevel: 'all' });
      const cls = await ModeloIntegridad.bytes(m.rutaClases);                      // y el de la clase de cada bloque
      sesionCl = await ort.InferenceSession.create(cls, { executionProviders: ['wasm'], graphOptimizationLevel: 'all' });
      self.postMessage({ id: m.id, mb: (datos.length + sep.length + cls.length) / 1e6 });
    } else if (m.tipo === 'estructura') {                        // detector: las zonas de la página que tiene (la misma orientación que las líneas) y la estructura de las líneas que se le pasan
      const D = self.Dispositor;
      const zonas = await D.zonasDePagina(ort, sesionDis, self.LibrariusPagina._interno.redimensionar, pagina.gris, pagina.w, pagina.h);
      self.postMessage({ id: m.id, plano: await D.organizarPlano(zonas, m.lineas, D.modelosDeSesiones(ort, sesionSep, sesionCl, pagina.w, pagina.h)) });
    } else if (m.tipo === 'leer') {                              // lector: un recorte
      const r = await N.leerRecorte(ctx.lec, { px: m.px, ancho: m.ancho });
      self.postMessage({ id: m.id, texto: r.texto, seguridad: r.seguridad });
    }
  } catch (err) {
    self.postMessage({ id: m.id, error: String(err && err.stack || err) });
  }
};
