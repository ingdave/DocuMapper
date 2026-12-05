// Fase 7: avance guardado en el navegador (la parte que no depende de IndexedDB)
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { buildSnapshot, isUsable, reachableStep, PROGRESS_SCHEMA, PROGRESS_TTL_MS } from '../../public/shared/progress-store.js';

const estado = {
  step: 5,
  excel: { name: 'datos.xlsx', headers: ['Nombre'], rows: [{ Nombre: 'Ana' }], formats: {}, repeated: [], extra: 'no se guarda' },
  word: { name: 'plantilla.docx', bytes: new Uint8Array([1, 2, 3]), tags: ['Nombre'], file: 'no se guarda', invalid: [] },
  mappings: { Nombre: 'Nombre' },
  formats: { Nombre: 'raw' },
  suggested: new Set(['Nombre']),
  previewIndex: 0,
  result: { files: ['no se guarda'] },
  naming: { prefix: 'Informe', month: 'DIC', column: 'Nombre' }
};

test('guarda lo necesario para seguir, con versión y vencimiento a las 8 horas', () => {
  const ahora = Date.UTC(2026, 11, 5, 15, 40);
  const guardado = buildSnapshot(estado, ahora);
  assert.equal(guardado.schema, PROGRESS_SCHEMA);
  assert.equal(guardado.savedAt, ahora);
  assert.equal(guardado.expiresAt - ahora, 8 * 60 * 60 * 1000);
  assert.equal(PROGRESS_TTL_MS, 8 * 60 * 60 * 1000);
  assert.deepEqual(Object.keys(guardado.excel), ['name', 'headers', 'rows', 'formats', 'repeated']);
  assert.deepEqual(Object.keys(guardado.word), ['name', 'bytes', 'tags']);
  assert.deepEqual(guardado.suggested, ['Nombre']);
  assert.deepEqual(guardado.naming, { prefix: 'Informe', month: 'DIC', column: 'Nombre' });
  // Los documentos generados no se guardan, así que a lo sumo se vuelve al paso 4
  assert.equal(guardado.result, undefined);
  assert.equal(guardado.step, 4);
  // Se puede guardar en IndexedDB: structuredClone falla con funciones o elementos de la página
  assert.doesNotThrow(() => structuredClone(guardado));
});

test('lo vencido, de otra versión o sin hoja de cálculo no se recupera', () => {
  const ahora = Date.now();
  const guardado = buildSnapshot(estado, ahora);
  assert.equal(isUsable(guardado, ahora + 1000), true);
  assert.equal(isUsable(guardado, ahora + PROGRESS_TTL_MS + 1), false);
  assert.equal(isUsable({ ...guardado, schema: PROGRESS_SCHEMA + 1 }, ahora), false);
  assert.equal(isUsable({ ...guardado, excel: null }, ahora), false);
  assert.equal(isUsable(null), false);
});

test('se abre el último paso al que se puede llegar', () => {
  const cerrados = { 4: 'falta conectar', 3: '', 2: '' };
  assert.equal(reachableStep(4, paso => cerrados[paso] || ''), 3);
  assert.equal(reachableStep(5, () => ''), 4);
  assert.equal(reachableStep(3, () => 'cerrado'), 1);
  assert.equal(reachableStep(undefined, () => ''), 1);
});

test('render() es el único punto de guardado, y «Empezar de nuevo» borra el avance', () => {
  const codigo = ruta => fs.readFileSync(`public/${ruta}`, 'utf8');
  const llamadas = fs.readdirSync('public', { recursive: true })
    .filter(ruta => ruta.endsWith('.js') && !ruta.startsWith('vendor'))
    .filter(ruta => /\bsaveProgress\(/.test(codigo(ruta)));
  assert.deepEqual(llamadas.map(r => r.replace(/\\/g, '/')).sort(), ['core/progress.js', 'shared/progress-store.js']);
  assert.match(codigo('core/screen.js'), /scheduleSave\(\);\s*\}\s*$/);
  assert.match(codigo('core/workflow.js'), /export function resetApp\(\) \{\s*forgetProgress\(\);/);
});
