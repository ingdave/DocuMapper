// Paso 2: vista previa de la plantilla, con sus etiquetas resaltadas
import { state } from '../../core/state.js';
import { render } from '../../core/screen.js';
import { $, el } from '../../shared/dom.js';
import { fitPages } from '../../shared/pages.js';
import { renderDocx } from '../../shared/docx-view.js';

export function clearWordPreview() {
    $('wordPages').shadowRoot?.replaceChildren();
    $('wordPreview').hidden = true;
    $('wordWarning').hidden = true;
    $('legendInvalid').hidden = true;
    $('wordTags').hidden = true;
    $('wordPreviewStatus').hidden = false;
    $('wordPreviewStatus').textContent = 'Preparando la vista previa…';
}

export async function renderWordPreview() {
    const { word } = state;
    clearWordPreview();

    try {
        const { styles, pages } = await renderDocx(word.file);
        // Mientras se dibujaba, se pudo cambiar la plantilla o empezar de nuevo
        if (state.word !== word) return;

        word.invalid = markTags(pages, word.tags);

        // Dentro del shadow DOM, los estilos de la app y los de la plantilla no se mezclan
        const base = el('style', '', `
            .pages { all: initial; display: block; }
            section.docx { margin: 0 auto 16px; background: #fff; }
            section.docx:last-child { margin-bottom: 0; }
            mark { background: var(--mark); color: inherit; }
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
        // Sin vista previa, la lista es la única forma de revisar las etiquetas
        $('wordPreviewStatus').textContent = 'No pudimos mostrar el documento, pero puedes continuar. Estas son sus etiquetas:';
        $('wordTags').hidden = false;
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
            parts.filter(part => part.start < matchEnd && part.end > match.index).forEach(({ node, start, end }, index) => {
                const range = document.createRange();
                range.setStart(node, Math.max(match.index, start) - start);
                range.setEnd(node, Math.min(matchEnd, end) - start);
                const mark = el('mark', isValid ? '' : 'invalid');
                // El paso 3 escribe el dato en la primera parte de la etiqueta y vacía las demás
                if (isValid) {
                    mark.dataset.tag = match[1];
                    if (index > 0) mark.dataset.rest = '';
                }
                range.surroundContents(mark);
            });
        });
    });

    return [...invalid];
}

export const fitWordPages = () => fitPages($('wordPages'));
