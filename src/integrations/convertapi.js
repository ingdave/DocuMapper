// Único lugar que habla con ConvertAPI. Se usa su API directa, sin el SDK:
// el SDK fuerza StoreFile=true, que guarda el PDF en sus servidores hasta 3 horas.
// https://www.convertapi.com/docx-to-pdf
import { config } from '../config/config.js';

const TIEMPO_MAXIMO_MS = 2 * 60 * 1000;

// Error de ConvertAPI con su código (por ejemplo CONVERTAPI_4011). El mensaje nunca lleva datos del documento.
class ErrorConvertApi extends Error {
  constructor(codigo) {
    super('ConvertAPI no pudo convertir el documento');
    this.name = 'ErrorConvertApi';
    this.code = `CONVERTAPI_${codigo}`;
  }
}

// Convierte un .docx en PDF en una sola petición, sin pasar por disco.
// - StoreFile=false: ConvertAPI convierte en memoria y devuelve el PDF en la respuesta, sin guardarlo.
// - El archivo viaja como documento.docx, nunca con su nombre real.
// - La clave va en la cabecera Authorization, no en la URL, para que no quede en registros.
export async function convertirConConvertApi(documento) {
  const form = new FormData();
  form.append('StoreFile', 'false');
  form.append('File', new Blob([documento]), 'documento.docx');

  const respuesta = await fetch(`${config.convertApiUrl}/convert/docx/to/pdf`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${config.convertApiSecret}`,
      Accept: 'application/octet-stream'
    },
    body: form,
    signal: AbortSignal.timeout(TIEMPO_MAXIMO_MS)
  });

  if (!respuesta.ok) {
    const cuerpo = await respuesta.json().catch(() => null);
    throw new ErrorConvertApi(Number.isInteger(cuerpo?.Code) ? cuerpo.Code : respuesta.status);
  }
  return Buffer.from(await respuesta.arrayBuffer());
}
