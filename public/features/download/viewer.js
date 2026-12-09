// Paso 5: ver un documento generado en una ventana, sin descargarlo.
// La ventana solo muestra el documento: se cierra con Esc o al hacer clic fuera.
import { $, el } from '../../shared/dom.js';
import { fitPages } from '../../shared/pages.js';
import { renderDocx } from '../../shared/docx-view.js';

// Cada dibujo tiene un número: si se abre otro documento a mitad de camino, el anterior se descarta
let drawing = 0;

// Dentro del shadow DOM, los estilos de la app y los del documento no se mezclan
const BASE_STYLES = `
    .pages { all: initial; display: block; }
    section.docx { margin: 0 auto 16px; background: #fff; box-shadow: 0 2px 12px rgb(0 0 0 / .18); }
    section.docx:last-child { margin-bottom: 0; }
`;

export async function openViewer(file) {
    const id = ++drawing;
    const host = $('docModalPages');
    const root = host.shadowRoot || host.attachShadow({ mode: 'open' });

    $('docModal').setAttribute('aria-label', `Vista previa de ${file.nombre}`);
    $('docModalStatus').hidden = false;
    $('docModalStatus').textContent = 'Preparando la vista previa…';
    root.replaceChildren();
    bootstrap.Modal.getOrCreateInstance($('docModal')).show();

    try {
        const { styles, pages } = await renderDocx(file.blob);
        if (id !== drawing) return;
        root.replaceChildren(styles, el('style', '', BASE_STYLES), pages);
        $('docModalStatus').hidden = true;
        fitPages(host);
    } catch (error) {
        if (id !== drawing) return;
        console.warn('Vista previa no disponible:', error);
        $('docModalStatus').textContent = 'No pudimos mostrar este documento, pero puedes descargarlo para abrirlo en Word.';
    }
}

export function initViewer() {
    // Las hojas se ajustan al ancho de la ventana cuando ya se ve y si cambia de tamaño
    $('docModal').addEventListener('shown.bs.modal', () => fitPages($('docModalPages')));
    window.addEventListener('resize', () => fitPages($('docModalPages')));
    // Al cerrar se suelta el documento dibujado
    $('docModal').addEventListener('hidden.bs.modal', () => {
        drawing++;
        $('docModalPages').shadowRoot?.replaceChildren();
    });
}
