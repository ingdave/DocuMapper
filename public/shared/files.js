// Archivos locales: elegirlos, leerlos y guardarlos en la carpeta de descargas
import { $, el } from './dom.js';
import { withConsent, hasConsent } from './consent.js';

// Tamaño máximo por archivo. Debe coincidir con maxArchivoMb en src/config/config.js
export const MAX_FILE_MB = 25;

export const isTooBig = file => file.size > MAX_FILE_MB * 1024 * 1024;
export const tooBigMessage = file => `«${file.name}» pesa más de ${MAX_FILE_MB} MB, el máximo permitido.`;

export async function readBytes(file) {
    try {
        return new Uint8Array(await file.arrayBuffer());
    } catch {
        throw new Error(`No pudimos abrir «${file.name}», y si lo cambiaste o lo moviste después de elegirlo, vuelve a cargarlo.`);
    }
}

// Guarda un archivo creado en el navegador en la carpeta de descargas
export function saveBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const link = el('a');
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60 * 1000);
}

// Los botones abren el selector de archivos y el archivo elegido pasa a `upload`.
// Sin la aceptación del aviso de privacidad, los botones abren el aviso y ningún archivo se lee.
export function connectFileInput(inputId, buttonIds, upload) {
    const input = $(inputId);
    buttonIds.forEach(id => $(id).addEventListener('click', () => withConsent(() => input.click())));
    input.addEventListener('change', () => {
        const file = input.files[0];
        input.value = ''; // permite volver a elegir el mismo archivo
        if (file && hasConsent()) upload(file);
    });
}
