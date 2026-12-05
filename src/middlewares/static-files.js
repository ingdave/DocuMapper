import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';

const carpetaPublica = path.join(path.dirname(fileURLToPath(import.meta.url)), '../../public');

// Entrega la página y sus archivos
export const archivosEstaticos = express.static(carpetaPublica, {
  // Los módulos .mjs deben llegar como JavaScript para que el navegador los ejecute
  setHeaders: (res, ruta) => {
    if (ruta.endsWith('.mjs')) res.type('text/javascript');
  }
});
