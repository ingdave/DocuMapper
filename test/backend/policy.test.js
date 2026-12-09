// Fase 6: página pública de la política de tratamiento de datos
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import { setTimeout as esperar } from 'node:timers/promises';
import { config } from '../../src/config/config.js';

const PORT = '3992';
const URL_BASE = `http://localhost:${PORT}`;
const politica = fs.readFileSync('public/privacidad.html', 'utf8');
const app = fs.readFileSync('public/index.html', 'utf8');
let servidor;

before(async () => {
  servidor = spawn(process.execPath, ['src/server.js'], { env: { ...process.env, PORT, CONVERT_API_SECRET: '' }, stdio: 'ignore' });
  for (let i = 0; i < 40; i++) {
    assert.equal(servidor.exitCode, null, 'El servidor se cerró al arrancar');
    try {
      if ((await fetch(`${URL_BASE}/api/health`)).ok) return;
    } catch {}
    await esperar(250);
  }
  throw new Error('El servidor no arrancó');
});

after(() => servidor?.kill());

test('la política se publica con las cabeceras de seguridad y todos sus archivos existen', async () => {
  const res = await fetch(`${URL_BASE}/privacidad.html`);
  assert.equal(res.status, 200);
  assert.match(res.headers.get('content-security-policy'), /default-src 'self'/);
  const html = await res.text();
  const recursos = [...html.matchAll(/<(?:script|link)\b[^>]*\b(?:src|href)="([^"]+)"/g)]
    .filter(([etiqueta]) => !/rel="canonical"/.test(etiqueta))
    .map(m => m[1]);
  assert.ok(recursos.length > 5);
  for (const recurso of recursos) {
    assert.ok(!/^(https?:)?\/\//.test(recurso), recurso);
    assert.equal((await fetch(new URL(recurso, `${URL_BASE}/`))).status, 200, recurso);
  }
  // Sin scripts en línea: la CSP solo permite los del propio dominio
  assert.doesNotMatch(html, /<script(?![^>]*\ssrc=)[^>]*>/);
});

test('la política está a un clic desde cualquier paso, en escritorio y en celular, y se abre dentro de la app', () => {
  const barraLateral = app.slice(app.indexOf('class="sidebar-foot"'), app.indexOf('</aside>'));
  const creditosCelular = app.slice(app.indexOf('class="credit credit-stage"'));
  for (const zona of [barraLateral, creditosCelular]) assert.match(zona, /href="privacidad\.html"/);
  // Sin otra pestaña: los muestra el visor (features/privacy/policy-viewer.js)
  for (const enlace of app.match(/<a\b[^>]*href="privacidad\.html"[^>]*>/g)) {
    assert.doesNotMatch(enlace, /target=/, enlace);
  }
  assert.match(app, /<dialog\b[^>]*id="policyViewer"/);
  // Desde el aviso de privacidad y desde el diálogo del PDF
  for (const id of ['privacyModal', 'pdfModal']) {
    const inicio = app.indexOf(`id="${id}"`);
    assert.match(app.slice(inicio, app.indexOf('</div>\n    </div>\n', inicio)), /href="privacidad\.html"/, id);
  }
});

test('el contenido coincide con el código: tamaño, proveedores y sin cookies ni analítica', () => {
  assert.match(politica, new RegExp(`${config.maxArchivoMb} MB`));
  assert.match(politica, /render\.com\/privacy/);
  assert.match(politica, /render\.com\/dpa/);
  assert.match(politica, /CONVERTAPI_PRIVACY_POLICY_AND_DATA_PROCESSING_TERMS\.pdf/);
  assert.match(politica, /no usa cookies, analítica ni publicidad/);
  // El código tampoco las usa
  const propios = fs.readdirSync('public', { recursive: true }).filter(r => r.endsWith('.js') && !r.startsWith('vendor'));
  for (const ruta of propios) {
    assert.doesNotMatch(fs.readFileSync(`public/${ruta}`, 'utf8'), /document\.cookie|gtag\(|googletagmanager|analytics/i, ruta);
  }
});

test('describe las medidas sin promesas absolutas', () => {
  const texto = politica.replace(/<[^>]+>/g, ' ');
  assert.doesNotMatch(texto, /garantiza|100 ?%|totalmente segur|completamente segur|nunca se (pierde|filtra)/i);
});

test('los plazos de consultas y reclamos son los de la Ley 1581', () => {
  assert.match(politica, /10 días hábiles/);
  assert.match(politica, /5 días hábiles siguientes/);
  assert.match(politica, /15 días hábiles/);
  assert.match(politica, /8 días hábiles siguientes/);
});

test('lo que depende del abogado o del dueño está marcado', () => {
  assert.ok((politica.match(/class="pending-data"/g) || []).length >= 6);
  assert.ok((politica.match(/class="under-construction"/g) || []).length >= 4);
});
