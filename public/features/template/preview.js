// Paso 2: vista previa de la plantilla, con sus etiquetas resaltadas
import { state } from '../../core/state.js';
import { render } from '../../core/screen.js';
import { $, el } from '../../shared/dom.js';

// Librerías que dibujan la plantilla en el navegador. Se descargan con la primera plantilla.
// Si cambias una versión, cambia también su código de integridad.
const PREVIEW_LIBS = [
    {
        src: 'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js',
        integrity: 'sha384-+mbV2IY1Zk/X1p/nWllGySJSUN8uMs+gUAN10Or95UBH0fpj6GfKgPmgC5EXieXG'
    },
    {
        src: 'https://cdn.jsdelivr.net/npm/docx-preview@0.4.1/dist/docx-preview.min.js',
        integrity: 'sha384-DifWB1GSGsQgwTegPEbGdEMnGZpmfhUsx9A3WuHv+rfQVCFXMhawW/v4AZcP1FzL'
    }
];

let previewLibs = null;

function loadScript({ src, integrity }) {
    return new Promise((resolve, reject) => {
        const script = el('script');
        script.src = src;
        script.integrity = integrity;
        script.crossOrigin = 'anonymous';
        script.onload = resolve;
        script.onerror = () => {
            script.remove();
            reject(new Error(`No se pudo cargar ${src}`));
        };
        document.head.appendChild(script);
    });
}

function loadPreviewLibs() {
    previewLibs ??= PREVIEW_LIBS
        .reduce((ready, lib) => ready.then(() => loadScript(lib)), Promise.resolve())
        .catch(error => {
            previewLibs = null; // permite intentarlo con la siguiente plantilla
            throw error;
        });
    return previewLibs;
}

export function clearWordPreview() {
    $('wordPages').shadowRoot?.replaceChildren();
    $('wordPreview').hidden = true;
    $('wordWarning').hidden = true;
    $('legendInvalid').hidden = true;
    $('wordPreviewStatus').hidden = false;
    $('wordPreviewStatus').textContent = 'Preparando la vista previa…';
}

export async function renderWordPreview() {
    const { word } = state;
    clearWordPreview();

    try {
        await loadPreviewLibs();
        const styles = el('div');
        const pages = el('div', 'pages');
        await docx.renderAsync(word.file, pages, styles, {
            inWrapper: false,
            ignoreLastRenderedPageBreak: false,
            useBase64URL: true,
            renderAltChunks: false // el HTML incrustado en un Word podría ejecutar código
        });
        // Mientras se dibujaba, se pudo cambiar la plantilla o empezar de nuevo
        if (state.word !== word) return;

        pages.querySelectorAll('a').forEach(link => link.removeAttribute('href'));
        word.invalid = markTags(pages, word.tags);

        // Dentro del shadow DOM, los estilos de la app y los de la plantilla no se mezclan
        const base = el('style', '', `
            .pages { all: initial; display: block; }
            section.docx { margin: 0 auto 16px; background: #fff; }
            section.docx:last-child { margin-bottom: 0; }
            mark { background: var(--mark); box-shadow: inset 0 -2px var(--mark-line); color: inherit; }
            mark.invalid { background: var(--mark-invalid); box-shadow: none; text-decoration: underline wavy var(--mark-invalid-line); }
        `);
        const root = $('wordPages').shadowRoot || $('wordPages').attachShadow({ mode: 'open' });
        root.replaceChildren(styles, base, pages);

        const { invalid } = word;
        $('wordPreview').hidden = false;
        $('wordPreviewStatus').hidden = true;
        $('legendInvalid').hidden = invalid.length === 0;
        $('wordWarning').hidden = invalid.length === 0;
        $('wordWarning').textContent = `${invalid.length === 1 ? 'No se llenará' : 'No se llenarán'}: ${invalid.join(', ')}. Usa solo letras, números y guion bajo, sin espacios dentro de las llaves. Si una etiqueta está solo en el encabezado o el pie de página, ponla también en el cuerpo.`;
        render();
    } catch (error) {
        if (state.word !== word) return;
        console.warn('Vista previa no disponible:', error);
        $('wordPreviewStatus').textContent = 'No pudimos mostrar la vista previa. Revisa la lista de etiquetas: puedes continuar sin ella.';
    }
}

// Resalta las etiquetas, aunque Word las haya dividido en varias partes.
// Devuelve las que no se llenarán: el texto entre llaves debe coincidir exactamente.
function markTags(pages, tags) {
    const invalid = new Set();

    pages.querySelectorAll('p').forEach(paragraph => {
        const parts = [];
        let text = '';
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
            const node = walker.currentNode;
            if (node.parentElement.closest('p') !== paragraph) continue; // cuadros de texto
            parts.push({ node, start: text.length, end: text.length + node.data.length });
            text += node.data;
        }

        // De atrás hacia adelante, para que las posiciones anteriores sigan siendo válidas
        [...text.matchAll(/\{([^{}]+)\}/g)].reverse().forEach(match => {
            const isValid = tags.includes(match[1]);
            if (!isValid) invalid.add(match[0]);

            const matchEnd = match.index + match[0].length;
            parts.filter(part => part.start < matchEnd && part.end > match.index).forEach(({ node, start, end }) => {
                const range = document.createRange();
                range.setStart(node, Math.max(match.index, start) - start);
                range.setEnd(node, Math.min(matchEnd, end) - start);
                range.surroundContents(el('mark', isValid ? '' : 'invalid'));
            });
        });
    });

    return [...invalid];
}

// Reduce las hojas para que quepan en el ancho disponible
export function fitWordPages() {
    const available = $('wordPages').clientWidth;
    const pages = $('wordPages').shadowRoot?.querySelector('.pages');
    if (!available || !pages?.children.length) return;

    pages.style.zoom = 1;
    const widest = Math.max(...[...pages.children].map(page => page.offsetWidth));
    pages.style.zoom = Math.min(1, available / widest);
}
