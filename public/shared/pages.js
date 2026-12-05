// Hojas de una plantilla dibujada con docx-preview dentro de un shadow DOM.
// La dibuja el paso 2; el paso 3 la copia para llenarla con los datos de cada documento.

// Copia las hojas de un elemento a otro. Devuelve false si el origen todavía no tiene hojas.
export function copyPages(source, host) {
    const from = source.shadowRoot;
    if (!from?.querySelector('.pages')?.children.length) return false;

    const root = host.shadowRoot || host.attachShadow({ mode: 'open' });
    root.replaceChildren(...[...from.children].map(node => node.cloneNode(true)));
    return true;
}

// Reduce las hojas para que quepan en el ancho disponible
export function fitPages(host) {
    const available = host.clientWidth;
    const pages = host.shadowRoot?.querySelector('.pages');
    if (!available || !pages?.children.length) return;

    pages.style.zoom = 1;
    const widest = Math.max(...[...pages.children].map(page => page.offsetWidth));
    pages.style.zoom = Math.min(1, available / widest);
}
