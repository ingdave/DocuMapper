import { Router } from 'express';
import { subirDocumento } from '../middlewares/upload.js';
import { pdfController } from '../controllers/pdf.controller.js';

// POST /api/pdf: un .docx en el campo «documento»; responde con el PDF
export const rutasPdf = Router();

rutasPdf.post('/', subirDocumento, pdfController.convertir);
