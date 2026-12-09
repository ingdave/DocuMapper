// Visor de la política dentro de la app: los enlaces a privacidad.html abren una ventana al 95 % de la
// pantalla, sin otra pestaña y sin perder lo cargado. El texto se trae de privacidad.html, donde se escribe.
// Es un <dialog> para quedar por encima de las ventanas de Bootstrap desde las que también se abre.
import { $, el } from '../../shared/dom.js';
import { preparePolicy } from './policy-content.js';

const dialog = () => $('policyViewer');
const body = () => $('policyViewerBody');

function showStatus(message) {
    const status = el('p', 'policy-viewer-status', message);
    status.setAttribute('role', 'status');
    body().replaceChildren(status);
}

async function loadPolicy() {
    showStatus('Cargando la política…');
    try {
        const response = await fetch('privacidad.html');
        if (!response.ok) throw new Error(`HTTP ${response.status}`);
        const page = new DOMParser().parseFromString(await response.text(), 'text/html');
        // En un div y no en <main>: la app ya tiene el suyo
        const policy = el('div', 'policy');
        policy.append(...page.querySelector('main.policy').childNodes);
        policy.querySelector('.policy-back')?.remove(); // «Volver a DocuMapper»: aquí se cierra la ventana
        preparePolicy(policy);
        body().replaceChildren(policy);
    } catch {
        showStatus('No pudimos cargar la política, revisa tu conexión, cierra esta ventana y ábrela de nuevo.');
    }
}

function openPolicy() {
    // Se carga la primera vez, o de nuevo si antes falló
    if (!body().querySelector('.policy')) loadPolicy();
    else body().querySelector('#clearStatus').textContent = '';
    dialog().showModal();
    body().scrollTop = 0;
}

// El índice de la política se desplaza dentro de la ventana, sin cambiar la dirección de la app
function goToSection(event) {
    const link = event.target.closest('a[href^="#"]');
    if (!link) return;
    event.preventDefault();
    const section = body().querySelector(link.getAttribute('href'));
    if (!section) return;
    section.scrollIntoView();
    section.tabIndex = -1;
    section.focus({ preventScroll: true });
}

export function initPolicyViewer() {
    document.addEventListener('click', event => {
        const link = event.target.closest('a[href="privacidad.html"]');
        // Con Ctrl, Cmd o Mayús, la persona pide otra pestaña o ventana: se respeta
        if (!link || event.ctrlKey || event.metaKey || event.shiftKey) return;
        event.preventDefault();
        openPolicy();
    });

    $('policyViewerClose').addEventListener('click', () => dialog().close());
    // Un clic en el fondo oscuro la cierra
    dialog().addEventListener('click', event => {
        if (event.target === dialog()) dialog().close();
    });
    // La ventana de Bootstrap que esté debajo no debe quitarle el foco
    dialog().addEventListener('focusin', event => event.stopPropagation());
    body().addEventListener('click', goToSection);
}
