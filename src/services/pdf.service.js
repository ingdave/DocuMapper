import { convertirConConvertApi } from '../integrations/convertapi.js';

// Convierte un .docx en PDF. Todo ocurre en memoria: el servidor no escribe ningún archivo.
export async function convertirAPdf(documento) {
  return convertirConConvertApi(documento);
}
