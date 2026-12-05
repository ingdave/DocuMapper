// Copia a public/vendor/ todo lo que la página usa de terceros, para servirlo desde el propio dominio.
// Así ningún CDN ni Google Fonts recibe la IP de quien abre la página.
// - Módulos ES que procesan los archivos: xlsx, pizzip y docxtemplater.
// - Estilos, scripts y fuentes: Bootstrap, Bootstrap Icons, JSZip y docx-preview (vista previa),
//   GSAP con MorphSVGPlugin (animaciones de los íconos)
//   y las fuentes Bricolage Grotesque, Hanken Grotesk, Spline Sans Mono y Google Sans.
// Ejecutar con `pnpm run vendor` después de actualizar cualquiera de esos paquetes.
import fs from 'fs';
import path from 'path';
import { createRequire } from 'module';
import { fileURLToPath } from 'url';

const raiz = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const destino = path.join(raiz, 'public', 'vendor');
const require = createRequire(path.join(raiz, 'package.json'));
const carpetaDe = paquete => path.join(raiz, 'node_modules', paquete);
const versionDe = paquete => JSON.parse(fs.readFileSync(path.join(carpetaDe(paquete), 'package.json'), 'utf8')).version;

// Empaqueta un módulo CommonJS y todo lo que requiere en un solo módulo ES
function empaquetarCommonJS(entrada) {
  const modulos = new Map();
  const visitar = ruta => {
    if (modulos.has(ruta)) return modulos.get(ruta).id;
    const modulo = { id: modulos.size, codigo: '' };
    modulos.set(ruta, modulo);
    const resolver = createRequire(ruta);
    modulo.codigo = fs.readFileSync(ruta, 'utf8')
      .replace(/\brequire\((["'])([^"']+)\1\)/g, (_, comilla, nombre) => `__require(${visitar(resolver.resolve(nombre))})`);
    return modulo.id;
  };
  const principal = visitar(entrada);
  if ([...modulos.values()].some(m => /\brequire\(/.test(m.codigo))) throw new Error('Quedó un require sin resolver');

  const funciones = [...modulos.values()].map(({ codigo }) => `function (module, exports, __require) {\n${codigo}\n}`);
  return `const __modulos = [\n${funciones.join(',\n')}\n];
const __cache = [];
function __require(id) {
  if (__cache[id]) return __cache[id].exports;
  const module = { exports: {} };
  __cache[id] = module;
  __modulos[id].call(module.exports, module, module.exports, __require);
  return module.exports;
}
export default __require(${principal});
`;
}

const cabecera = (paquete, licencia) =>
  `// ${paquete} ${versionDe(paquete)} (${licencia}). Archivo generado por scripts/vendor.mjs: no editar.\n`;

fs.mkdirSync(destino, { recursive: true });

// SheetJS ya se publica como módulo ES
fs.writeFileSync(path.join(destino, 'xlsx.mjs'),
  cabecera('xlsx', 'Apache-2.0') + fs.readFileSync(path.join(carpetaDe('xlsx'), 'xlsx.mjs'), 'utf8'));

// PizZip solo se publica como CommonJS
fs.writeFileSync(path.join(destino, 'pizzip.mjs'),
  cabecera('pizzip', 'MIT, incluye pako con licencia MIT y Zlib') + empaquetarCommonJS(require.resolve('pizzip')));

// docxtemplater publica una versión para el navegador que se asigna a window.docxtemplater
const docxtemplater = fs.readFileSync(path.join(carpetaDe('docxtemplater'), 'build', 'docxtemplater.min.js'), 'utf8');
fs.writeFileSync(path.join(destino, 'docxtemplater.mjs'), cabecera('docxtemplater', 'MIT') +
  `const window = { DOMParser: globalThis.DOMParser, XMLSerializer: globalThis.XMLSerializer, XMLDocument: globalThis.XMLDocument };\n` +
  `${docxtemplater}\nexport default window.docxtemplater;\n`);

// ===== Estilos, scripts y fuentes =====
// Se quita el comentario sourceMappingURL: los .map no se copian
const sinMapa = texto => texto.replace(/\n?\/[*/]# sourceMappingURL=\S+( \*\/)?\s*$/, '\n');

function copiar(paquete, origen, archivo, transformar) {
  const ruta = path.join(destino, archivo);
  fs.mkdirSync(path.dirname(ruta), { recursive: true });
  const contenido = fs.readFileSync(path.join(carpetaDe(paquete), origen));
  fs.writeFileSync(ruta, transformar ? transformar(contenido.toString('utf8')) : contenido);
}

copiar('bootstrap', 'dist/css/bootstrap.min.css', 'bootstrap/bootstrap.min.css', sinMapa);
copiar('bootstrap', 'dist/js/bootstrap.bundle.min.js', 'bootstrap/bootstrap.bundle.min.js', sinMapa);
copiar('bootstrap-icons', 'font/bootstrap-icons.min.css', 'bootstrap-icons/bootstrap-icons.min.css');
copiar('bootstrap-icons', 'font/fonts/bootstrap-icons.woff2', 'bootstrap-icons/fonts/bootstrap-icons.woff2');
copiar('bootstrap-icons', 'font/fonts/bootstrap-icons.woff', 'bootstrap-icons/fonts/bootstrap-icons.woff');
copiar('jszip', 'dist/jszip.min.js', 'preview/jszip.min.js', sinMapa);
copiar('docx-preview', 'dist/docx-preview.min.js', 'preview/docx-preview.min.js', sinMapa);
// GSAP y MorphSVGPlugin: scripts clásicos que crean window.gsap y registran el plugin solos
copiar('gsap', 'dist/gsap.min.js', 'gsap/gsap.min.js', sinMapa);
copiar('gsap', 'dist/MorphSVGPlugin.min.js', 'gsap/MorphSVGPlugin.min.js', sinMapa);

// Fuentes: solo el alfabeto latino básico (incluye tildes, ñ, ¿ y ¡), con los mismos nombres que usa tokens.css
const LATIN = 'U+0000-00FF,U+0131,U+0152-0153,U+02BB-02BC,U+02C6,U+02DA,U+02DC,U+0304,U+0308,U+0329,U+2000-206F,U+20AC,U+2122,U+2191,U+2193,U+2212,U+2215,U+FEFF,U+FFFD';
const FUENTES = [
  // Bricolage Grotesque variable, con eje de tamaño óptico (opsz) como la de Google Fonts
  { paquete: '@fontsource-variable/bricolage-grotesque', archivo: 'bricolage-grotesque-latin-opsz-normal.woff2', familia: 'Bricolage Grotesque', peso: '200 800', formato: 'woff2-variations' },
  ...[400, 500, 600, 700].map(peso => ({ paquete: '@fontsource/hanken-grotesk', archivo: `hanken-grotesk-latin-${peso}-normal.woff2`, familia: 'Hanken Grotesk', peso })),
  { paquete: '@fontsource/spline-sans-mono', archivo: 'spline-sans-mono-latin-500-normal.woff2', familia: 'Spline Sans Mono', peso: 500 },
  // Google Sans variable, para el aviso de privacidad
  { paquete: '@fontsource-variable/google-sans', archivo: 'google-sans-latin-wght-normal.woff2', familia: 'Google Sans', peso: '400 700', formato: 'woff2-variations' }
];
const reglas = FUENTES.map(({ paquete, archivo, familia, peso, formato = 'woff2' }) => {
  copiar(paquete, `files/${archivo}`, `fonts/${archivo}`);
  return `@font-face {
  font-family: '${familia}';
  font-style: normal;
  font-display: swap;
  font-weight: ${peso};
  src: url(./${archivo}) format('${formato}');
  unicode-range: ${LATIN};
}
`;
});
fs.writeFileSync(path.join(destino, 'fonts', 'fonts.css'),
  '/* Fuentes con licencia SIL Open Font License 1.1. Archivo generado por scripts/vendor.mjs: no editar. */\n' + reglas.join('\n'));

// Licencias de todo lo copiado
const LICENCIAS = {
  xlsx: 'LICENSE', pizzip: 'LICENSE.markdown', docxtemplater: 'LICENSE.md',
  bootstrap: 'LICENSE', 'bootstrap-icons': 'LICENSE', jszip: 'LICENSE.markdown', 'docx-preview': 'LICENSE',
  '@fontsource-variable/bricolage-grotesque': 'LICENSE', '@fontsource/hanken-grotesk': 'LICENSE', '@fontsource/spline-sans-mono': 'LICENSE',
  '@fontsource-variable/google-sans': 'LICENSE', gsap: 'README.md'
};
// GSAP no trae archivo LICENSE: su README enlaza la licencia estándar sin costo (https://gsap.com/standard-license)
for (const [paquete, archivo] of Object.entries(LICENCIAS)) {
  copiar(paquete, archivo, `licencias/${paquete.replace('/', '__')}.txt`);
}

const versiones = Object.fromEntries(Object.keys(LICENCIAS).map(p => [p, versionDe(p)]));
fs.writeFileSync(path.join(destino, 'versiones.json'), JSON.stringify(versiones, null, 2) + '\n');
console.log('Librerías copiadas a public/vendor/:', versiones);
