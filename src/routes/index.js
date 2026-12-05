import { Router } from 'express';
import { rutasPdf } from './pdf.routes.js';
import { rutasSalud } from './health.routes.js';

// Todas las rutas de /api
export const rutasApi = Router();

rutasApi.use('/pdf', rutasPdf);
rutasApi.use('/health', rutasSalud);

rutasApi.use((req, res) => {
  res.status(404).json({ error: 'Ruta no encontrada.' });
});
