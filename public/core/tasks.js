// Tareas largas (leer, generar, convertir) y errores, que se muestran en la barra de abajo
import { state } from './state.js';
import { render } from './screen.js';
import { renderGuide } from './guide-bar.js';
import { hideToast } from '../shared/toast.js';

const SLOW_AFTER_MS = 8000;

// Muestra el avance de una tarea larga en la barra guía.
// fraction: de 0 a 1; llena el fondo de la barra y el arco del reloj
export function setProgress(title, fraction) {
    if (!state.busy) return;
    state.busy.title = title;
    if (Number.isFinite(fraction)) state.busy.progress = Math.min(1, Math.max(0, fraction));
    renderGuide();
}

// Ejecuta una tarea a la vez y muestra el avance o el error en el mismo paso
export async function runTask(title, task) {
    if (state.busy) return;

    hideToast();
    state.error = '';
    state.busy = { title, slow: false };
    render();
    const slowTimer = setTimeout(() => {
        if (state.busy) {
            state.busy.slow = true;
            renderGuide();
        }
    }, SLOW_AFTER_MS);

    try {
        await task();
    } catch (error) {
        state.error = error.message;
    } finally {
        clearTimeout(slowTimer);
        state.busy = null;
        render();
    }
}

export function showError(message) {
    if (state.busy) return;
    state.error = message;
    render();
}
