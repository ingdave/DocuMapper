// Navegación entre pasos. Cada paso exige lo que produjo el anterior (guarda de navegación).
import { state, pendingTags, isMapped } from './state.js';
import { render } from './screen.js';
import { $ } from '../shared/dom.js';
import { plural } from '../shared/utils.js';
import { showToast, hideToast } from '../shared/toast.js';

// Devuelve por qué no se puede abrir el paso, o '' si se puede
export function lockReason(step) {
    if (step >= 2 && !state.excel) return 'Primero carga tu Excel.';
    if (step >= 3 && !state.word) return 'Primero carga tu plantilla Word.';
    if (step >= 4 && !isMapped()) return `Primero conecta ${plural(pendingTags().length, 'campo pendiente', 'campos pendientes')}.`;
    if (step >= 5 && !state.result) {
        return state.outdated
            ? 'Hiciste cambios, así que vuelve a generar los documentos.'
            : 'Primero genera los documentos.';
    }
    return '';
}

export function goToStep(step) {
    if (state.busy) {
        showToast('Espera a que termine la tarea actual.', 'info');
        return;
    }
    const reason = lockReason(step);
    if (reason) {
        showToast(reason, 'warn');
        return;
    }
    openStep(step);
}

export function openStep(step) {
    hideToast();
    state.step = step;
    state.error = '';
    render();
    $('stage').scrollTop = 0;
    $('stageTitle').focus({ preventScroll: true });
}

export function initNavigation() {
    document.querySelectorAll('.step-link').forEach(link => {
        link.addEventListener('click', () => goToStep(Number(link.dataset.step)));
    });
    $('backButton').addEventListener('click', () => goToStep(state.step - 1));
}
