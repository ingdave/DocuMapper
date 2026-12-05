// Dibuja un Word en el navegador con docx-preview. Lo usan la plantilla (paso 2)
// y la vista previa de cada documento generado (paso 5).
import { el } from './dom.js';

// Librerías que dibujan el Word. Se descargan la primera vez que se necesitan,
// desde este mismo sitio (public/vendor/preview, generado con pnpm run vendor).
const PREVIEW_LIBS = ['vendor/preview/jszip.min.js', 'vendor/preview/docx-preview.min.js'];

let previewLibs = null;

function loadScript(src) {
    return new Promise((resolve, reject) => {
        const script = el('script');
        script.src = src;
        script.onload = resolve;
        script.onerror = () => {
            script.remove();
            reject(new Error(`No se pudo cargar ${src}`));
        };
        document.head.appendChild(script);
    });
}

export function loadPreviewLibs() {
    previewLibs ??= PREVIEW_LIBS
        .reduce((ready, lib) => ready.then(() => loadScript(lib)), Promise.resolve())
        .catch(error => {
            previewLibs = null; // permite intentarlo de nuevo la próxima vez
            throw error;
        });
    return previewLibs;
}

// Dibuja el Word (File, Blob o bytes) y devuelve sus estilos y sus hojas, sin ponerlos en la página
export async function renderDocx(data) {
    await loadPreviewLibs();
    const styles = el('div');
    const pages = el('div', 'pages');
    await docx.renderAsync(data, pages, styles, {
        inWrapper: false,
        ignoreLastRenderedPageBreak: false,
        useBase64URL: true,
        renderAltChunks: false // el HTML incrustado en un Word podría ejecutar código
    });
    pages.querySelectorAll('a').forEach(link => link.removeAttribute('href'));
    return { styles, pages };
}
