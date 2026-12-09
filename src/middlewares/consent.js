import { config } from '../config/config.js';

// Exige que el navegador haya aceptado la versión vigente del aviso de privacidad.
// Va antes de recibir el archivo: sin aceptación, el documento ni siquiera se lee.
export function exigirAceptacion(req, res, next) {
  if (req.get('X-Politica-Version') !== config.politicaVersion) {
    return res.status(403).json({ error: 'Acepta el aviso de privacidad vigente antes de convertir a PDF, y si lo acabas de aceptar, recarga la página.' });
  }
  next();
}
