// Barra guía: dice qué hacer ahora. Su botón siempre ejecuta la siguiente acción.
import { state } from './state.js';
import { STEPS } from './steps.js';
import { $ } from '../shared/dom.js';

function getGuide() {
    if (state.busy) {
        return {
            tone: 'todo',
            icon: 'bi-hourglass-split',
            title: state.busy.title,
            text: state.busy.slow ? 'Está tardando un poco más, pero sigue en proceso. No cierres esta ventana.' : 'No cierres esta ventana.',
            action: 'Procesando'
        };
    }

    const guide = STEPS[state.step].guide();
    if (state.error) {
        return { ...guide, tone: 'error', icon: 'bi-exclamation-circle', title: 'Hay un problema por resolver', text: 'Arriba te explicamos cómo solucionarlo.' };
    }
    return guide;
}

export function renderGuide() {
    // Antes de cargar el Excel no hace falta: la zona de carga ya indica qué hacer
    const isStart = state.step === 1 && !state.excel && !state.busy;
    $('actionBar').hidden = isStart;
    if (isStart) return;

    const guide = getGuide();
    $('actionBar').dataset.tone = guide.tone;
    // Sin título, la barra muestra solo los botones
    $('guideBox').hidden = !guide.title;
    // Los íconos «notice-*» son los de los avisos (.notice); los demás, de Bootstrap Icons
    const icon = guide.icon || '';
    $('guideIcon').className = `guide-icon ${icon.startsWith('notice-') ? `notice-icon ${icon}` : `bi ${icon}`}`;
    // Solo se escribe lo que cambió, para que el lector de pantalla no lo repita
    [['guideTitle', guide.title || ''], ['guideText', guide.text || ''], ['nextButton', guide.action]].forEach(([id, text]) => {
        if ($(id).textContent !== text) $(id).textContent = text;
    });
    $('nextButton').disabled = !guide.run;
    $('nextButton').onclick = guide.run || null;
}
