import fs from 'fs';
import os from 'os';
import path from 'path';
import { convertirConConvertApi } from '../integrations/convertapi.js';

// Convierte un .docx en PDF. Nada queda en el servidor: la carpeta temporal
// se borra al terminar, haya o no errores.
export async function convertirAPdf(documento) {
  let carpeta;
  try {
    carpeta = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'documapper-pdf-'));
    const entrada = path.join(carpeta, 'documento.docx');
    await fs.promises.writeFile(entrada, documento);
    const guardado = await convertirConConvertApi(entrada, carpeta);
    return await fs.promises.readFile(guardado);
  } finally {
    if (carpeta) await fs.promises.rm(carpeta, { recursive: true, force: true }).catch(() => {});
  }
}
