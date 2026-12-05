// Copia a public/vendor/ las librerías que el navegador usa para procesar los archivos,
// como módulos ES servidos desde el propio dominio (sin CDN).
// Ejecutar con `pnpm run vendor` después de actualizar xlsx, pizzip o docxtemplater.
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

const versiones = Object.fromEntries(['xlsx', 'pizzip', 'docxtemplater'].map(p => [p, versionDe(p)]));
fs.writeFileSync(path.join(destino, 'versiones.json'), JSON.stringify(versiones, null, 2) + '\n');
console.log('Librerías copiadas a public/vendor/:', versiones);
