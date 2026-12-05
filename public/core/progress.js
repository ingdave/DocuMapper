// Avance guardado (fase 7 de docs/privacidad): guarda y recupera el trabajo en este navegador.
// Un solo punto de guardado: el final de render(), agrupando los cambios seguidos.
import { state } from './state.js';
import { render } from './screen.js';
import { lockReason } from './navigation.js';
import { reconcileMappings } from '../features/mapping/mapping.js';
import { fillFilenameColumns, getNaming, setNaming } from '../features/naming/naming.js';
import { showExcel } from '../features/data/data.js';
import { showTemplate } from '../features/template/template.js';
import { showToast } from '../shared/toast.js';
import { wantsProgressSaved } from '../shared/consent.js';
import { buildSnapshot, isUsable, reachableStep, saveProgress, loadProgress, clearProgress } from '../shared/progress-store.js';

const SAVE_DELAY_MS = 400;
let saveTimer = null;

function snapshot() {
    return buildSnapshot({ ...state, naming: getNaming() });
}

async function saveNow() {
    clearTimeout(saveTimer);
    saveTimer = null;
    if (!wantsProgressSaved()) return;
    // Sin hoja de cálculo no hay nada que recuperar
    if (!state.excel) return clearProgress();
    await saveProgress(snapshot());
}

// Se llama al final de render(). Varios cambios seguidos se guardan una sola vez.
export function scheduleSave() {
    if (!wantsProgressSaved() || state.busy) return;
    clearTimeout(saveTimer);
    saveTimer = setTimeout(saveNow, SAVE_DELAY_MS);
}

// «Empezar de nuevo», desmarcar la casilla o retirar la aceptación
export function forgetProgress() {
    clearTimeout(saveTimer);
    saveTimer = null;
    return clearProgress();
}

// Al abrir la página: si hay un avance vigente y autorizado, vuelve a dibujar todo
export async function restoreProgress() {
    if (!wantsProgressSaved()) {
        await forgetProgress();
        return false;
    }
    const saved = await loadProgress();
    if (!isUsable(saved)) {
        if (saved) await forgetProgress();
        return false;
    }
    // Si el usuario ya cargó algo mientras se leía lo guardado, gana lo nuevo
    if (state.excel || state.word) return false;

    state.excel = saved.excel;
    showExcel();
    fillFilenameColumns();
    setNaming(saved.naming);

    if (saved.word) {
        const { name, bytes, tags } = saved.word;
        state.word = { name, file: new File([bytes], name), bytes, tags, invalid: [] };
        state.mappings = saved.mappings;
        state.formats = saved.formats;
        state.suggested = new Set(saved.suggested);
        reconcileMappings();
        showTemplate();
    }

    state.previewIndex = Math.min(saved.previewIndex || 0, saved.excel.rows.length - 1);
    state.step = reachableStep(saved.step, lockReason);
    render();
    const time = new Date(saved.savedAt).toLocaleTimeString('es-CO', { hour: 'numeric', minute: '2-digit' });
    showToast(`Recuperamos tu avance de las ${time}`, 'success'); // la hora ya termina en «a. m.» o «p. m.»
    return true;
}

export function initProgress() {
    // Al cerrar o recargar, se guarda lo que estaba esperando
    window.addEventListener('pagehide', () => {
        if (saveTimer) saveNow();
    });
}
