// Paso 5: conversión a PDF en el servidor (POST /api/pdf)
import { setProgress } from '../../core/tasks.js';
import { plural } from '../../shared/utils.js';
import { crearEntrada } from '../../shared/zip.js';
import { consentHeaders } from '../../shared/consent.js';

const API_BASE = '/api';
const PDF_PARALLEL = 4;

// Convierte un documento en el servidor. Viaja con un nombre neutro, nunca con el real.
// El PDF queda guardado en file.pdf: si ya se convirtió, no se vuelve a enviar
export async function convertToPdf(file) {
    file.pdf ??= await requestPdf(file);
    return file.pdf;
}

async function requestPdf(file) {
    const body = new FormData();
    body.append('documento', file.blob, 'documento.docx');
    let response;
    try {
        // El servidor exige la versión aceptada del aviso de privacidad
        response = await fetch(`${API_BASE}/pdf`, { method: 'POST', body, headers: consentHeaders() });
    } catch {
        throw new Error('No pudimos conectar con el servidor. Revisa tu conexión e inténtalo de nuevo.');
    }
    if (!response.ok || response.headers.get('content-type') !== 'application/pdf') {
        const data = await response.json().catch(() => null);
        throw new Error(data?.error || 'No se pudo convertir a PDF. Espera un momento e inténtalo de nuevo.');
    }
    return crearEntrada(file.nombre.replace(/\.docx$/i, '.pdf'), new Uint8Array(await response.arrayBuffer()), 'application/pdf');
}

// Convierte varios a la vez, como máximo PDF_PARALLEL, y conserva el orden
export async function convertAllToPdf(files) {
    const pdfs = new Array(files.length);
    let next = 0;
    let done = 0;
    const worker = async () => {
        while (next < files.length) {
            const index = next++;
            pdfs[index] = await convertToPdf(files[index]);
            done++;
            setProgress(`Convirtiendo ${done} de ${plural(files.length, 'documento', 'documentos')} a PDF`, done / files.length);
        }
    };
    await Promise.all(Array.from({ length: Math.min(PDF_PARALLEL, files.length) }, worker));
    return pdfs;
}
