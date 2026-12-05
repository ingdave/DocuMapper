import multer from 'multer';
import { config } from '../config/config.js';

// El documento se recibe en memoria: nunca se escribe en una carpeta compartida
export const subirDocumento = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: config.maxArchivoMb * 1024 * 1024, files: 1, fields: 0 }
}).single('documento');
