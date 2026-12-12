/*! © 2026 Daniels Torres Solano (Mini Cookies). Todos los derechos reservados. Código fuente bajo la Licencia de Código Fuente de Mini Cookies: https://www.minicookies.net/terminos#codigo-fuente */
// Descarga un modelo de IA propio y comprueba que sus bytes son los que publicó el build: el SHA-256 del archivo tiene que
// coincidir con el de `assets/modelos/integridad.json`, que el build calcula de los archivos que publica.
//
//   ModeloIntegridad.bytes(url) -> Promise<Uint8Array>   rechaza si el archivo no coincide con su huella
//
// Sirve para detectar un archivo cortado, dañado o cambiado por el camino (una caché vieja, una red que lo toque); no sustituye
// a la protección del servidor. Funciona en la página y en un hilo de trabajo. Si el manifiesto no está, o el archivo no figura
// en él, o el navegador no tiene crypto.subtle (solo en https y localhost), baja el modelo sin comprobar y lo deja dicho en la
// consola: una comprobación que no se puede hacer no debe dejar sin OCR a nadie.
(function () {
  const manifiestos = {};

  function manifiestoDe(url) {
    const ruta = new URL('integridad.json', url).href;
    if (!manifiestos[ruta]) {
      manifiestos[ruta] = fetch(ruta, { cache: 'no-cache' })
        .then((r) => (r.ok ? r.json() : null))
        .catch(() => null);
    }
    return manifiestos[ruta];
  }

  const aHex = (buf) => Array.from(new Uint8Array(buf), (b) => b.toString(16).padStart(2, '0')).join('');

  async function bytes(url) {
    const absoluta = new URL(url, self.location.href);
    absoluta.search = '';
    absoluta.hash = '';
    const respuesta = await fetch(url);
    if (!respuesta.ok) throw new Error('No se pudo bajar ' + url + ' (' + respuesta.status + ')');
    const datos = new Uint8Array(await respuesta.arrayBuffer());
    const nombre = decodeURIComponent(absoluta.pathname.split('/').pop());
    const esperado = ((await manifiestoDe(absoluta.href)) || {})[nombre];
    if (!esperado || !self.crypto || !self.crypto.subtle) {
      console.warn('Modelo sin comprobar:', nombre, esperado ? '(sin crypto.subtle)' : '(sin huella en integridad.json)');
      return datos;
    }
    const huella = aHex(await self.crypto.subtle.digest('SHA-256', datos));
    if (huella !== esperado) throw new Error('El modelo ' + nombre + ' no coincide con su huella (esperada ' + esperado.slice(0, 12) + '…, recibida ' + huella.slice(0, 12) + '…)');
    return datos;
  }

  self.ModeloIntegridad = { bytes };
})();
