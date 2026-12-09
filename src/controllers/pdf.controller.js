import { config } from '../config/config.js';
import { convertirAPdf } from '../services/pdf.service.js';
import { registrar, registrarError } from '../lib/logger.js';

const ZIP_SIGNATURE = 0x04034b50; // un .docx es un ZIP

const esDocx = documento => Boolean(documento) && documento.length >= 4 && documento.readUInt32LE(0) === ZIP_SIGNATURE;

// Para cuando reintentar no sirve: falta la clave, la clave no sirve o la cuenta no tiene conversiones
const NO_DISPONIBLE = 'La conversión a PDF no está disponible en este momento.';

export const pdfController = {
  // Convierte un solo documento. El navegador lo envía con un nombre neutro y recibe el PDF en la respuesta.
  convertir: async (req, res, next) => {
    if (!config.convertApiSecret) {
      return res.status(503).json({ error: NO_DISPONIBLE });
    }
    const documento = req.file?.buffer;
    if (!esDocx(documento)) {
      return res.status(400).json({ error: 'Falta el documento Word para convertir.' });
    }

    try {
      const inicio = Date.now();
      const pdf = await convertirAPdf(documento);
      registrar(req, 'pdf', { bytes: documento.length, ms: Date.now() - inicio });
      res.type('application/pdf').send(pdf);
    } catch (error) {
      registrarError(req, 'pdf_error', error);
      if (res.headersSent) return next(error);
      if (error.sinServicio) return res.status(503).json({ error: NO_DISPONIBLE });
      res.status(502).json({ error: 'No se pudo convertir a PDF, espera un momento e inténtalo de nuevo.' });
    }
  }
};
