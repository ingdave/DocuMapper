import multer from 'multer';
import { config } from '../config/config.js';
import { registrarError } from '../lib/logger.js';

// Errores: siempre en JSON y sin rutas ni detalles internos
export function manejarErrores(error, req, res, next) {
  if (res.headersSent) return next(error);
  if (error instanceof multer.MulterError) {
    if (error.code === 'LIMIT_FILE_SIZE') {
      return res.status(413).json({ error: `El archivo supera el máximo de ${config.maxArchivoMb} MB.` });
    }
    return res.status(400).json({ error: 'No pudimos recibir el archivo. Inténtalo de nuevo.' });
  }
  registrarError(req, 'error_inesperado', error);
  res.status(500).json({ error: 'Ocurrió un error inesperado. Inténtalo de nuevo.' });
}
