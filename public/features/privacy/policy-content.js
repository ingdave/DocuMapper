// Lo que necesita el texto de la política, en su página y en el visor de la app:
// mostrar la versión vigente y borrar los datos
import { POLITICA_VERSION, retirar } from '../../shared/consent.js';
import { el } from '../../shared/dom.js';

// Borra todo lo que DocuMapper guarda en este navegador: almacenamiento local y de sesión, e IndexedDB.
// Un guardado de avance pendiente no escribe nada: sin aceptación, no se guarda.
async function clearBrowserData() {
    retirar();
    try {
        localStorage.clear();
        sessionStorage.clear();
    } catch {}
    try {
        const databases = (await indexedDB.databases?.()) || [];
        await Promise.all(databases.map(({ name }) => new Promise(resolve => {
            const request = indexedDB.deleteDatabase(name);
            request.onsuccess = request.onerror = request.onblocked = resolve;
        })));
    } catch {}
}

// root: el documento de privacidad.html o el contenedor del visor
export function preparePolicy(root) {
    root.querySelectorAll('.policy-version').forEach(item => {
        item.textContent = POLITICA_VERSION;
    });
    let hideTimer;
    root.querySelector('#clearBrowserData').addEventListener('click', async () => {
        await clearBrowserData();
        // Excepción: este aviso no usa showToast, va junto al botón
        const status = root.querySelector('#clearStatus');
        status.replaceChildren(el('p', 'notice notice-success policy-cleared', 'Datos borrados exitosamente'));
        clearTimeout(hideTimer);
        hideTimer = setTimeout(() => status.replaceChildren(), 5000);
    });
}
