import { Router } from 'express';
import { subirDocumento } from '../middlewares/upload.js';
import { exigirAceptacion } from '../middlewares/consent.js';
import { pdfController } from '../controllers/pdf.controller.js';

// POST /api/pdf: un .docx en el campo «documento» y la cabecera X-Politica-Version; responde con el PDF
export const rutasPdf = Router();

rutasPdf.post('/', exigirAceptacion, subirDocumento, pdfController.convertir);
