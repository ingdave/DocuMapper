import { Router } from 'express';

// GET /api/health: el servidor está en pie
export const rutasSalud = Router();

rutasSalud.get('/', (req, res) => {
  res.json({ status: 'ok' });
});
