# Mini Cookies

Mini Cookies es un conjunto de herramientas para PDF, Word, Excel, PowerPoint, EPUB,
Markdown, texto e imágenes. Funcionan en el navegador: no hay cuenta que crear ni
programa que instalar. Los archivos no se suben a ningún servidor del sitio; se leen
y se procesan en la computadora de quien los usa.

Sitio en vivo: https://www.minicookies.net

## Qué hay

Son 115 herramientas en 11 categorías: PDF, Word, Excel y CSV, PowerPoint, texto,
Markdown, EPUB, imágenes, escáner de documentos, generales y Flujos (para encadenar
herramientas). Cada una está en español e inglés, y hay una sección de guías con
artículos prácticos agrupados por tema.

Algunos ejemplos: unir o dividir PDF, convertir entre Word y PDF, convertir entre
Excel y CSV, crear o leer archivos de PowerPoint, reconocer el texto de un escaneo
(OCR), escanear un documento con la cámara, generar códigos QR y de barras, y un
administrador de contraseñas.

## Cómo está hecho

Es HTML, CSS y JavaScript, sin backend ni base de datos. Cloudflare Pages lo publica
como sitio estático, y el trabajo lo hace el navegador de cada visitante.

Varias herramientas que normalmente dependerían de una librería externa tienen su
propio motor, escrito para este proyecto: el lector de Word, el lector y el escritor
de PowerPoint, el motor de Excel y la compresión ZIP. Las librerías de terceros que
todavía se usan están copiadas en `vendor/`, con su licencia al lado, y acreditadas en
`creditos.html`.

## Inteligencia artificial propia

El sitio tiene sus propios modelos de inteligencia artificial, diseñados y entrenados
para este proyecto, sin pesos de terceros:

- **Librarius** lee el texto de cada línea. Es el motor del OCR, que desde noviembre
  de 2026 no usa ningún otro: hay un modelo para los seis idiomas principales y otros
  para los demás idiomas latinos, los cirílicos y el chino, el japonés y el coreano.
- **Versus** encuentra las líneas de texto de una página y su inclinación.
- **Custos** encuentra las esquinas de cada documento en una foto, también cuando hay
  varios, en el escáner y en el paso «Recortar documento» de Flujos. Desde el 2026-12-14
  se entrena sin material con licencia CC BY-SA y las hojas se pueden guardar por
  separado, juntas en una página o una sola.
- **Dispositor** reconoce la estructura de una página (párrafos, títulos, imágenes con su
  pie, tablas y listas) cuando el esfuerzo está en «Alto».
- **Vestigator** y **Restitutor** encuentran un código QR en una foto y limpian su recorte
  para leerlo.

Corren en el navegador con onnxruntime-web, así que los documentos tampoco salen de la
computadora para eso. Los archivos de los modelos están en `assets/modelos/` y cada
uno lleva dentro su autor, su licencia y sus datos de entrenamiento con las
atribuciones; la misma lista está en `creditos.html`. Se pueden usar por medio de las
herramientas del sitio, pero no copiar, redistribuir ni reentrenar (ver Licencia).

## Sitio seguro

Las herramientas donde la seguridad pesa más (el administrador de contraseñas, el
envío de archivos por QR y tachar información de un PDF) viven en otro origen:
`seguro.minicookies.net`. Ese sitio no tiene publicidad ni scripts de terceros.

El envío por QR es la excepción a lo de que los archivos no salen de la computadora.
El archivo va directo de un equipo al otro, cifrado, sin pasar por un servidor del
sitio. Para saber la dirección pública de cada equipo consulta un servidor STUN de
Cloudflare. Entre redes distintas puede no conectar si los routers no lo permiten; en
la misma red funciona.

## Desarrollo

Hacen falta Node.js y npm.

```
npm install
npm run build     # genera dist/ (sitio principal) y dist-seguro/ (sitio seguro)
npm run preview   # vuelve a compilar y sirve dist/ en http://localhost:8899
```

Cómo está organizado el repositorio:

- Cada herramienta es una página de `herramientas/` con su guion en `assets/js/`. El
  catálogo (`catalogo.json`) es la lista única: de ahí salen las tarjetas, el buscador
  y los conteos.
- `build.mjs` arma `dist/` y `dist-seguro/`. Falla, a propósito, si hay un error de
  sintaxis, un marcador sin resolver, un servidor externo sin declarar (`terceros.mjs`)
  o un archivo de `vendor/` que no se publicaría; así Cloudflare conserva la versión
  anterior. También falla si el número de herramientas de este archivo se desfasa.
- `vendor/` tiene las librerías de terceros, copiadas con su licencia. Nada se carga
  desde una CDN. Las revisiones de vulnerabilidades conocidas (`npm audit`) de esas
  versiones salieron limpias el 2026-12-12.
- `SISTEMA-DE-INTERFAZ.md` explica las piezas de interfaz compartidas.
- Las pruebas del sitio (`npm run probar`, que abre las herramientas en Edge sin
  internet, y `npm run revisar`, que recorre 120 páginas a 390 y 1366 píxeles) viven en
  un repositorio privado aparte. Quien clone este repositorio puede compilar y revisar
  el resultado, pero no correrlas.

Los modelos de IA se descargan de `assets/modelos/` la primera vez que se necesitan.
Cada compilación escribe `assets/modelos/integridad.json` con el SHA-256 de cada
archivo, y el navegador lo comprueba antes de ejecutar el modelo. Si la descarga falla
o no coincide, el modelo no se ejecuta: la herramienta usa su motor clásico cuando lo
tiene (el escáner, por ejemplo) o muestra el error.

Los modelos se entrenan en otro repositorio privado. Cada modelo tiene además un
repositorio público con su ficha y el código sin datos privados:
[Custos](https://github.com/ChicoCarpio/custos),
[Librarius](https://github.com/ChicoCarpio/librarius),
[Versus](https://github.com/ChicoCarpio/versus),
[Dispositor](https://github.com/ChicoCarpio/dispositor),
[Vestigator](https://github.com/ChicoCarpio/vestigator) y
[Restitutor](https://github.com/ChicoCarpio/restitutor).

## Cómo participar

Si encontrás un error, te falta una herramienta o tenés una idea para mejorar una, abrí un
[issue](https://github.com/ChicoCarpio/MiniCookies-Home/issues/new/choose): hay
formularios para cada caso. Para comentarios más abiertos están las
[Discussions](https://github.com/ChicoCarpio/MiniCookies-Home/discussions).

No se aceptan pull requests con código. El código se publica para que se pueda leer y
estudiar, y su [licencia](LICENSE.md) no prevé contribuciones de terceros. Si querés que
algo cambie, contalo en un issue.

## Licencia

Licencia de Código Fuente y Modelos de Mini Cookies, versión 1.3. El código es de
consulta pública, no de código abierto: se puede leer, estudiar y usar para entrenar
modelos de IA, pero reutilizarlo en otros productos requiere autorización por escrito.
Los modelos de IA propios, las guías y los textos del sitio no se pueden copiar ni usar
para entrenar otros modelos sin permiso escrito; la única excepción son las licencias que los
Términos de Servicio de GitHub dan sobre lo público de GitHub (sección 13.7). Las condiciones están en
[LICENSE.md](LICENSE.md).

---

# Mini Cookies (English)

Mini Cookies is a set of tools for PDF, Word, Excel, PowerPoint, EPUB, Markdown, text
and images. They run in the browser: no account to create, nothing to install. Files
are not uploaded to any server of the site; they are read and processed on the
computer of the person using them.

Live site: https://www.minicookies.net

## What's in it

115 tools in 11 categories: PDF, Word, Excel and CSV, PowerPoint, text, Markdown,
EPUB, images, document scanner, general and Flows (to chain tools together). Each one
is available in Spanish and English, and there is a guides section with practical
articles grouped by topic.

Some examples: merge or split PDFs, convert between Word and PDF, convert between
Excel and CSV, create or read PowerPoint files, recognize the text of a scan (OCR),
scan a document with the camera, create QR codes and barcodes, and a password manager.

## How it's built

It's HTML, CSS and JavaScript, with no backend and no database. Cloudflare Pages
publishes it as a static site, and the work is done by each visitor's browser.

Several tools that would normally depend on an outside library have their own engine,
written for this project: the Word reader, the PowerPoint reader and writer, the Excel
engine, and ZIP compression. The third-party libraries still in use are copied into
`vendor/`, with their license next to them, and credited in `creditos.html`.

## Our own artificial intelligence

The site has its own AI models, designed and trained for this project, with no
third-party weights:

- **Librarius** reads the text of each line. It is the OCR engine, and since November
  2026 the only one: there is a model for the six main languages and others for the
  remaining Latin-alphabet languages, Cyrillic, and Chinese, Japanese and Korean.
- **Versus** finds the text lines of a page and their skew.
- **Custos** finds the corners of each document in a photo, also when there are several,
  in the scanner and in the “Crop document” step of Flows. Since 2026-12-14 it is trained
  without CC BY-SA material, and the sheets can be saved separately, together on one page
  or just one.
- **Dispositor** recognizes the structure of a page (paragraphs, headings, images with their
  caption, tables and lists) when the effort is set to “High”.
- **Vestigator** and **Restitutor** find a QR code in a photo and clean up its crop so it
  can be read.

They run in the browser with onnxruntime-web, so documents don't leave the computer
for this either. The model files are in `assets/modelos/`, and each one carries its
author, license and training data with attributions inside; the same list is in
`creditos.html`. They may be used through the site's tools, but not copied,
redistributed or retrained (see License).

## Secure site

The tools where security matters most (the password manager, sending files by QR and
redacting a PDF) live on a separate origin: `seguro.minicookies.net`. That site has no
ads and no third-party scripts.

Sending files by QR is the exception to the rule that files stay on the computer. The
file goes directly from one device to the other, encrypted, without passing through a
server of the site. To learn each device's public address, it asks a Cloudflare STUN
server. Between different networks it may fail if the routers don't allow it; on the
same network it works.

## Development

You need Node.js and npm.

```
npm install
npm run build     # builds dist/ (main site) and dist-seguro/ (secure site)
npm run preview   # builds again and serves dist/ at http://localhost:8899
```

How the repository is organized:

- Each tool is a page in `herramientas/` with its script in `assets/js/`. The catalog
  (`catalogo.json`) is the single list: the cards, the search and the counts come from it.
- `build.mjs` produces `dist/` and `dist-seguro/`. It fails on purpose when there is a
  syntax error, an unresolved marker, an undeclared outside server (`terceros.mjs`) or a
  `vendor/` file that would not be published, so Cloudflare keeps the previous version.
  It also fails if the tool count in this file drifts.
- `vendor/` holds the third-party libraries, copied with their license. Nothing is loaded
  from a CDN. Known-vulnerability checks (`npm audit`) on those versions came back clean
  on 2026-12-12.
- `SISTEMA-DE-INTERFAZ.md` explains the shared interface pieces.
- The site's tests (`npm run probar`, which opens the tools in Edge with no internet, and
  `npm run revisar`, which walks 120 pages at 390 and 1366 pixels) live in a separate
  private repository. Anyone cloning this repository can build and inspect the result but
  not run them.

The AI models are downloaded from `assets/modelos/` the first time they are needed. Every
build writes `assets/modelos/integridad.json` with the SHA-256 of each file, and the
browser checks it before running the model. If the download fails or doesn't match, the
model does not run: the tool uses its classic engine when it has one (the scanner, for
example) or shows the error.

The models are trained in another private repository. Each model also has a public
repository with its datasheet and the code with no private data:
[Custos](https://github.com/ChicoCarpio/custos),
[Librarius](https://github.com/ChicoCarpio/librarius),
[Versus](https://github.com/ChicoCarpio/versus),
[Dispositor](https://github.com/ChicoCarpio/dispositor),
[Vestigator](https://github.com/ChicoCarpio/vestigator) and
[Restitutor](https://github.com/ChicoCarpio/restitutor).

## How to take part

If you find a bug, miss a tool or have an idea to improve one, open an
[issue](https://github.com/ChicoCarpio/MiniCookies-Home/issues/new/choose): there is a
form for each case. For more open-ended comments, use
[Discussions](https://github.com/ChicoCarpio/MiniCookies-Home/discussions).

Pull requests with code are not accepted. The code is published so it can be read and
studied, and its [license](LICENSE.md) makes no provision for outside contributions. If
you'd like something changed, describe it in an issue.

## License

Mini Cookies Source Code and Models License, version 1.3. The code is source-available,
not open source: you can read it, study it and use it to train AI models, but reusing it
in other products requires written permission. The site's own AI models, guides and
texts may not be copied or used to train other models without written permission; the only
exception is the licenses GitHub's Terms of Service grant over public GitHub content (section 13.7). The
terms are in [LICENSE.md](LICENSE.md) (in Spanish, with an English summary).
