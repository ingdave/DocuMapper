// Barra guía: dice qué hacer ahora. Su botón siempre ejecuta la siguiente acción.
import { state } from './state.js';
import { STEPS } from './steps.js';
import { $ } from '../shared/dom.js';
import { pop } from '../shared/motion.js';

function getGuide() {
    if (state.busy) {
        return {
            tone: 'todo',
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

// Durante una tarea larga: el reloj animado reemplaza al ícono y el fondo se llena de azul.
// Con avance conocido se llena según el avance; si no, avanza solo (data-progress="auto")
function renderBusy() {
    const bar = $('actionBar');
    const busy = Boolean(state.busy);
    const progress = state.busy?.progress;
    // Un <svg> no tiene la propiedad hidden: se cambia el atributo
    $('busyIcon').toggleAttribute('hidden', !busy);
    $('guideIcon').hidden = busy;
    bar.classList.toggle('is-busy', busy);
    if (busy && progress !== undefined) {
        bar.dataset.progress = 'known';
        bar.style.setProperty('--progress-value', Math.round(progress * 100));
    } else {
        bar.dataset.progress = busy ? 'auto' : '';
        bar.style.removeProperty('--progress-value');
    }
}

export function renderGuide() {
    // Antes de cargar el Excel no hace falta: la zona de carga ya indica qué hacer
    const isStart = state.step === 1 && !state.excel && !state.busy;
    $('actionBar').hidden = isStart;
    if (isStart) return;

    const guide = getGuide();
    $('actionBar').dataset.tone = guide.tone;
    renderBusy();
    // Sin título, la barra muestra solo los botones
    $('guideBox').hidden = !guide.title;
    const iconClass = `guide-icon bi ${guide.icon || ''}`;
    const isNewIcon = $('guideIcon').className !== iconClass;
    const isNewTitle = $('guideTitle').textContent !== (guide.title || '');
    $('guideIcon').className = iconClass;
    // big: título grande y en verde, para un mensaje corto sin texto debajo (pasos 4 y 5)
    $('guideTitle').classList.toggle('guide-title-big', Boolean(guide.big));
    // Solo se escribe lo que cambió, para que el lector de pantalla no lo repita
    [['guideTitle', guide.title || ''], ['guideText', guide.text || ''], ['nextButton', guide.action || '']].forEach(([id, text]) => {
        if ($(id).textContent !== text) $(id).textContent = text;
    });
    // Un mensaje nuevo se anuncia con un rebote del ícono; el título grande también entra rebotando
    if (!state.busy && (isNewIcon || isNewTitle)) pop($('guideIcon'));
    if (!state.busy && isNewTitle && guide.big) pop($('guideTitle'), { from: .7, rotation: 0, origin: 'left center' });
    // button: 'generate' pinta el botón de verde (paso 4)
    $('nextButton').classList.toggle('btn-generate', guide.button === 'generate');
    // menu: 'download' muestra «ZIP en Word» y «ZIP en PDF» (paso 5). Si además hay action,
    // pasan a segundo plano. Sin action, no hay botón principal
    const showMenu = guide.menu === 'download';
    $('downloadMenu').hidden = !showMenu;
    ['downloadDocx', 'downloadPdf'].forEach(id => {
        $(id).classList.toggle('btn-main', showMenu && !guide.action);
        $(id).classList.toggle('btn-quiet', showMenu && Boolean(guide.action));
    });
    $('nextButton').hidden = !guide.action;
    $('nextButton').disabled = !guide.run;
    $('nextButton').onclick = guide.run || null;
}
