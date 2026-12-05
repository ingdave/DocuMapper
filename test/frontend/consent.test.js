// Fase 5: aceptación del aviso de privacidad, guardada solo en el navegador
import { test, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { config } from '../../src/config/config.js';

// localStorage falso: Node no lo trae
const almacen = new Map();
globalThis.localStorage = {
  getItem: clave => (almacen.has(clave) ? almacen.get(clave) : null),
  setItem: (clave, valor) => almacen.set(clave, String(valor)),
  removeItem: clave => almacen.delete(clave)
};
const consent = await import('../../public/shared/consent.js');

beforeEach(() => {
  consent.retirar();
  consent.setConsentPrompt(() => {});
});

test('la versión del aviso es la misma en el navegador y en el servidor', () => {
  assert.equal(consent.POLITICA_VERSION, config.politicaVersion);
});

test('sin aceptación no se ejecuta la carga: se abre el aviso', () => {
  let cargado = false;
  let pendiente = null;
  consent.setConsentPrompt(accion => { pendiente = accion; });
  consent.withConsent(() => { cargado = true; });
  assert.equal(cargado, false);
  assert.equal(typeof pendiente, 'function');
  assert.deepEqual(consent.consentHeaders(), {});
});

test('al aceptar se guarda la versión y la fecha, y la carga sigue', () => {
  const aceptada = consent.aceptar();
  assert.equal(aceptada.version, consent.POLITICA_VERSION);
  assert.ok(!Number.isNaN(Date.parse(aceptada.fecha)));
  assert.equal(aceptada.guardarAvance, false);
  let cargado = false;
  consent.withConsent(() => { cargado = true; });
  assert.equal(cargado, true);
  assert.deepEqual(consent.consentHeaders(), { 'X-Politica-Version': consent.POLITICA_VERSION });
});

test('si cambia la versión del aviso, se vuelve a pedir', () => {
  almacen.set('documapper-autorizacion', JSON.stringify({ version: '2000-01-01', fecha: new Date().toISOString() }));
  assert.equal(consent.hasConsent(), false);
});

test('retirar la aceptación la borra del navegador', () => {
  consent.aceptar({ guardarAvance: true });
  consent.retirar();
  assert.equal(consent.hasConsent(), false);
  assert.equal(almacen.has('documapper-autorizacion'), false);
});

test('si el navegador no deja guardar, la aceptación dura mientras la página siga abierta', () => {
  const original = globalThis.localStorage;
  globalThis.localStorage = { getItem() { throw new Error('bloqueado'); }, setItem() { throw new Error('bloqueado'); }, removeItem() {} };
  try {
    assert.equal(consent.hasConsent(), false);
    consent.aceptar();
    assert.equal(consent.hasConsent(), true);
  } finally {
    globalThis.localStorage = original;
  }
});

test('la casilla del avance se puede cambiar sin cambiar la fecha de aceptación', () => {
  const aceptada = consent.aceptar();
  assert.equal(consent.wantsProgressSaved(), false);
  const cambiada = consent.setGuardarAvance(true);
  assert.equal(cambiada.fecha, aceptada.fecha);
  assert.equal(consent.wantsProgressSaved(), true);
  consent.retirar();
  assert.equal(consent.setGuardarAvance(true), null);
  assert.equal(consent.wantsProgressSaved(), false);
});
