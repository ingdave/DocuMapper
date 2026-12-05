// Reglas de dependencia del frontend (public/):
// - features/ importa de core/ y shared/, nunca de otra feature.
// - shared/ no importa nada de core/ ni de features/.
// - Toda ruta relativa de un import existe.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';

const PUBLIC = path.resolve('public');

function modulos(carpeta) {
  return fs.readdirSync(carpeta, { withFileTypes: true }).flatMap(entrada => {
    const ruta = path.join(carpeta, entrada.name);
    if (entrada.isDirectory()) return entrada.name === 'vendor' ? [] : modulos(ruta);
    return ruta.endsWith('.js') ? [ruta] : [];
  });
}

// import ... from './x.js', export ... from './x.js' e import('./x.js')
const importsRelativos = codigo =>
  [...codigo.matchAll(/(?:from\s+|import\s*\(\s*)['"](\.{1,2}\/[^'"]+)['"]/g)].map(m => m[1]);

const capa = ruta => path.relative(PUBLIC, ruta).split(path.sep);

const dependencias = modulos(PUBLIC).flatMap(origen =>
  importsRelativos(fs.readFileSync(origen, 'utf8')).map(spec => ({
    origen: path.relative(PUBLIC, origen),
    destino: path.resolve(path.dirname(origen), spec)
  })));

test('cada import relativo apunta a un archivo que existe', () => {
  assert.ok(dependencias.length > 0);
  for (const { origen, destino } of dependencias) {
    assert.ok(fs.existsSync(destino), `${origen} importa ${path.relative(PUBLIC, destino)}, que no existe`);
  }
});

test('una feature no importa de otra feature', () => {
  for (const { origen, destino } of dependencias) {
    const [capaOrigen, featureOrigen] = origen.split(path.sep);
    const [capaDestino, featureDestino] = capa(destino);
    if (capaOrigen === 'features' && capaDestino === 'features') {
      assert.equal(featureDestino, featureOrigen, `${origen} importa de la feature ${featureDestino}: pásalo por core/workflow.js o por shared/`);
    }
  }
});

test('shared no depende de core ni de features', () => {
  for (const { origen, destino } of dependencias) {
    if (!origen.startsWith(`shared${path.sep}`)) continue;
    assert.ok(!['core', 'features'].includes(capa(destino)[0]), `${origen} importa ${path.relative(PUBLIC, destino)}`);
  }
});
