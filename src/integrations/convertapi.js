// Único lugar que habla con ConvertAPI
import ConvertApi from 'convertapi';
import { config } from '../config/config.js';

// Convierte el .docx de `entrada` y guarda el PDF en `carpeta`. Devuelve la ruta del PDF.
export async function convertirConConvertApi(entrada, carpeta) {
  const resultado = await ConvertApi(config.convertApiSecret).convert('pdf', { File: entrada }, 'docx');
  const [guardado] = await resultado.saveFiles(carpeta);
  return guardado;
}
