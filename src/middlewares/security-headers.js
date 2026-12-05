import crypto from 'crypto';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const paginaPrincipal = path.join(path.dirname(fileURLToPath(import.meta.url)), '../../public/index.html');

// Hash de cada <script> en línea de la página (el mapa de importación), para permitirlos
// en la CSP sin 'unsafe-inline'. El navegador cambia \r\n por \n antes de calcular el hash.
export function hashesDeScriptsEnLinea(html) {
  return [...html.replace(/\r\n?/g, '\n').matchAll(/<script(?![^>]*\ssrc=)[^>]*>([\s\S]*?)<\/script>/g)]
    .map(([, codigo]) => `'sha256-${crypto.createHash('sha256').update(codigo).digest('base64')}'`);
}

// La página solo habla con su propio dominio. Las excepciones son las que necesita la vista previa:
// docx-preview inserta estilos y muestra imágenes y fuentes de la plantilla como data: y blob:.
function politicaDeContenido() {
  const hashes = hashesDeScriptsEnLinea(fs.readFileSync(paginaPrincipal, 'utf8'));
  return [
    "default-src 'self'",
    `script-src 'self' ${hashes.join(' ')}`,
    "style-src 'self' 'unsafe-inline'",
    "img-src 'self' data: blob:",
    "font-src 'self' data: blob:",
    "connect-src 'self'",
    "object-src 'none'",
    "base-uri 'self'",
    "form-action 'self'",
    "frame-ancestors 'none'"
  ].join('; ');
}

const CSP = politicaDeContenido();

export function cabecerasDeSeguridad(req, res, next) {
  res.set({
    'Content-Security-Policy': CSP,
    'Referrer-Policy': 'no-referrer',
    'X-Content-Type-Options': 'nosniff',
    'X-Frame-Options': 'DENY',
    'Strict-Transport-Security': 'max-age=31536000; includeSubDomains',
    'Permissions-Policy': 'camera=(), microphone=(), geolocation=(), payment=(), usb=(), browsing-topics=()',
    'Cross-Origin-Opener-Policy': 'same-origin',
    'Cross-Origin-Resource-Policy': 'same-origin'
  });
  // Las respuestas de la API (como el PDF) no se guardan en ninguna caché
  if (req.path.startsWith('/api/')) res.set('Cache-Control', 'no-store');
  next();
}
