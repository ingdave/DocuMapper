// Lo que un paso le cambia a los otros. Es el único lugar donde las features se coordinan:
// una feature no importa a otra, llama a una de estas funciones.
import { resetState, markOutdated } from './state.js';
import { openStep } from './navigation.js';
import { render } from './screen.js';
import { forgetProgress, restoreProgress } from './progress.js';
import { $ } from '../shared/dom.js';
import { reconcileMappings, resetMapping } from '../features/mapping/mapping.js';
import { fillFilenameColumns, resetNaming } from '../features/naming/naming.js';
import { clearWordPreview } from '../features/template/preview.js';
import { showFileList, resetDownloads } from '../features/download/download.js';

// Paso 1: llegó otro Excel
export function excelLoaded() {
    markOutdated();
    fillFilenameColumns();
    reconcileMappings();
}

// Paso 2: llegó otra plantilla
export function templateLoaded() {
    markOutdated();
    reconcileMappings();
}

// Paso 4: los documentos están listos
export function showDownloads() {
    openStep(5);
    showFileList();
}

// ===== EMPEZAR DE NUEVO =====
export function askReset() {
    bootstrap.Modal.getOrCreateInstance($('resetModal')).show();
}

// Deja la pantalla vacía, en el paso 1
function clearScreen() {
    resetState();
    resetNaming();
    clearWordPreview();
    resetMapping();
    resetDownloads();
    render();
}

// «Empezar de nuevo»: también borra el avance guardado
export function resetApp() {
    forgetProgress();
    clearScreen();
}

// Al abrir la página: pantalla vacía y, si hay avance guardado y autorizado, se recupera
export function startApp() {
    clearScreen();
    return restoreProgress();
}

export function initReset() {
    $('resetButton').addEventListener('click', askReset);
    $('confirmReset').addEventListener('click', resetApp);
    // Al cerrar la confirmación, el foco vuelve a un lugar útil
    $('resetModal').addEventListener('hidden.bs.modal', () => $('stageTitle').focus({ preventScroll: true }));
}
