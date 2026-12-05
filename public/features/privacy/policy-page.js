// Página de la política (privacidad.html): muestra la versión vigente y borra los datos de este navegador
import { POLITICA_VERSION, retirar } from '../../shared/consent.js';

document.querySelectorAll('.policy-version').forEach(item => {
    item.textContent = POLITICA_VERSION;
});

// Borra todo lo que DocuMapper guarda en este navegador: almacenamiento local y de sesión, e IndexedDB
async function clearBrowserData() {
    const status = document.getElementById('clearStatus');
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
    status.textContent = 'Listo. Borramos tu aceptación, tu avance guardado y tus preferencias de este navegador.';
}

document.getElementById('clearBrowserData').addEventListener('click', clearBrowserData);
