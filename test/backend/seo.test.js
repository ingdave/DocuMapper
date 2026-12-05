// SEO: lo que Google lee para indexar DocuMapper (ver docs/seo.md)
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import { setTimeout as esperar } from 'node:timers/promises';

const PORT = '3991';
const URL_BASE = `http://localhost:${PORT}`;
const DOMINIO = 'https://documapper.onrender.com/';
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

test('robots.txt permite las páginas, bloquea la API y señala el sitemap', async () => {
  const res = await fetch(`${URL_BASE}/robots.txt`);
  assert.equal(res.status, 200);
  assert.match(res.headers.get('content-type'), /text\/plain/);
  const texto = await res.text();
  assert.match(texto, /^User-agent: \*$/m);
  assert.match(texto, /^Disallow: \/api\/$/m);
  assert.match(texto, new RegExp(`^Sitemap: ${DOMINIO}sitemap\\.xml$`, 'm'));
});

test('el sitemap lista solo páginas que existen, con el dominio publicado', async () => {
  const res = await fetch(`${URL_BASE}/sitemap.xml`);
  assert.equal(res.status, 200);
  assert.match(res.headers.get('content-type'), /xml/);
  const urls = [...(await res.text()).matchAll(/<loc>([^<]+)<\/loc>/g)].map(m => m[1]);
  assert.deepEqual(urls, [DOMINIO, `${DOMINIO}privacidad.html`]);
  for (const url of urls) {
    assert.equal((await fetch(url.replace(DOMINIO, `${URL_BASE}/`))).status, 200, url);
  }
});

test('la página principal tiene título, descripción y enlaces con el dominio publicado', () => {
  const titulo = app.match(/<title>([^<]+)<\/title>/)[1];
  const descripcion = app.match(/<meta name="description" content="([^"]+)"/)[1];
  assert.ok(titulo.length <= 60, `Título de ${titulo.length} caracteres`);
  assert.ok(descripcion.length >= 70 && descripcion.length <= 160, `Descripción de ${descripcion.length} caracteres`);
  assert.match(app, new RegExp(`<link rel="canonical" href="${DOMINIO}">`));
  assert.match(app, new RegExp(`<meta property="og:url" content="${DOMINIO}">`));
  // Todas las URL absolutas del sitio apuntan al dominio publicado
  for (const [url] of app.matchAll(/https:\/\/[a-z0-9.-]+\.onrender\.com[^"\s]*/g)) {
    assert.ok(url.startsWith(DOMINIO), url);
  }
});

test('los datos estructurados son JSON válido y describen la app', async () => {
  const bloque = app.match(/<script type="application\/ld\+json">([\s\S]*?)<\/script>/)[1];
  const datos = JSON.parse(bloque);
  assert.equal(datos['@type'], 'WebApplication');
  assert.equal(datos.name, 'DocuMapper');
  assert.equal(datos.url, DOMINIO);
  // La imagen que se muestra al compartir existe
  assert.equal((await fetch(datos.image.replace(DOMINIO, `${URL_BASE}/`))).status, 200);
});
