// Aviso de privacidad y autorización. Se abre antes de cargar el primer archivo
// y desde el enlace del paso 1. Sin la casilla obligatoria, no se lee ningún archivo.
import { $ } from '../../shared/dom.js';
import { showToast } from '../../shared/toast.js';
import { POLITICA_VERSION, aceptacion, aceptar, retirar, setConsentPrompt, setGuardarAvance } from '../../shared/consent.js';
import { scheduleSave, forgetProgress } from '../../core/progress.js';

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

    // Antes de aceptar, las casillas siempre empiezan sin marcar.
    // Ya aceptado, la casilla del avance muestra lo que el usuario eligió.
    $('privacyAccept').checked = false;
    $('privacyKeep').checked = Boolean(current?.guardarAvance);
    $('avisoAutorizacion').hidden = Boolean(current);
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
    scheduleSave();
    const action = pendingAction;
    pendingAction = null;
    returnFocus = null;
    modal().hide();
    // En el mismo clic: así el navegador deja abrir el selector de archivos
    action?.();
}

// Con el aviso ya aceptado, la casilla del avance se aplica al instante
function changeKeep() {
    if (!aceptacion()) return;
    setGuardarAvance($('privacyKeep').checked);
    if ($('privacyKeep').checked) {
        scheduleSave();
        showToast('Guardaremos tu avance en este navegador, hasta por 8 horas.', 'success');
    } else {
        forgetProgress();
        showToast('Borramos tu avance guardado y no lo guardaremos más.', 'info');
    }
}

function revoke() {
    retirar();
    forgetProgress();
    pendingAction = null;
    modal().hide();
    showToast('Retiraste tu aceptación. Te la pediremos de nuevo antes de cargar otro archivo.', 'info');
}

export function initPrivacy() {
    $('privacyVersion').textContent = POLITICA_VERSION;
    setConsentPrompt(openPrivacy);
    $('privacyOpen').addEventListener('click', () => openPrivacy());
    $('privacyAccept').addEventListener('change', updateButtons);
    $('privacyKeep').addEventListener('change', changeKeep);
    $('privacyContinue').addEventListener('click', accept);
    $('privacyRevoke').addEventListener('click', revoke);
    // Al cerrar sin aceptar, no se hace nada y el foco vuelve a donde estaba
    $('privacyModal').addEventListener('hidden.bs.modal', () => {
        pendingAction = null;
        returnFocus?.focus?.({ preventScroll: true });
        returnFocus = null;
    });
}
