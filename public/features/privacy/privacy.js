// Aviso de privacidad y autorización. Se abre antes de cargar el primer archivo
// y desde el enlace del paso 1. Sin la casilla obligatoria, no se lee ningún archivo.
import { $ } from '../../shared/dom.js';
import { showToast } from '../../shared/toast.js';
import { POLITICA_VERSION, aceptacion, aceptar, retirar, setConsentPrompt } from '../../shared/consent.js';

let pendingAction = null; // lo que el usuario intentaba hacer, por ejemplo abrir el selector de archivos
let returnFocus = null;

const modal = () => bootstrap.Modal.getOrCreateInstance($('privacyModal'));

function formatDate(iso) {
    return new Date(iso).toLocaleString('es-CO', { dateStyle: 'long', timeStyle: 'short' });
}

function updateButtons() {
    $('privacyContinue').disabled = !$('privacyAccept').checked;
}

// action: lo que se hará al aceptar. Sin action, el aviso solo se lee.
function openPrivacy(action = null) {
    pendingAction = action;
    returnFocus = document.activeElement;
    const current = aceptacion();

    // Las casillas siempre empiezan sin marcar
    $('privacyAccept').checked = false;
    $('privacyKeep').checked = false;
    $('privacyConsent').hidden = Boolean(current);
    $('privacyAccepted').hidden = !current;
    $('privacyContinue').hidden = Boolean(current);
    $('privacyRevoke').hidden = !current;
    $('privacyCancel').textContent = current ? 'Cerrar' : 'Cancelar';
    if (current) $('privacyAcceptedDate').textContent = formatDate(current.fecha);
    updateButtons();
    $('privacyModal').querySelector('.privacy-text').scrollTop = 0;
    modal().show();
}

function accept() {
    if (!$('privacyAccept').checked) return;
    aceptar({ guardarAvance: $('privacyKeep').checked });
    const action = pendingAction;
    pendingAction = null;
    returnFocus = null;
    modal().hide();
    // En el mismo clic: así el navegador deja abrir el selector de archivos
    action?.();
}

function revoke() {
    retirar();
    pendingAction = null;
    modal().hide();
    showToast('Retiraste tu aceptación. Te la pediremos de nuevo antes de cargar otro archivo.', 'info');
}

export function initPrivacy() {
    $('privacyVersion').textContent = POLITICA_VERSION;
    setConsentPrompt(openPrivacy);
    $('privacyOpen').addEventListener('click', () => openPrivacy());
    $('privacyAccept').addEventListener('change', updateButtons);
    $('privacyContinue').addEventListener('click', accept);
    $('privacyRevoke').addEventListener('click', revoke);
    // Al cerrar sin aceptar, no se hace nada y el foco vuelve a donde estaba
    $('privacyModal').addEventListener('hidden.bs.modal', () => {
        pendingAction = null;
        returnFocus?.focus?.({ preventScroll: true });
        returnFocus = null;
    });
}
