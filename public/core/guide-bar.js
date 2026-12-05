// Barra guía: dice qué hacer ahora. Su botón siempre ejecuta la siguiente acción.
import { state } from './state.js';
import { STEPS } from './steps.js';
import { $ } from '../shared/dom.js';
import { pop, motion } from '../shared/motion.js';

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
        // El mensaje del error va aquí, debajo del título (ya no hay aviso arriba del paso)
        return { ...guide, tone: 'error', icon: 'notice-error guide-icon-mask', title: 'Hay un problema por resolver', text: state.error };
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

// bounce: el ícono brinca hacia arriba sin parar, para señalar algo de arriba (paso 4).
// Se crea una vez y se detiene cuando la barra deja de pedirlo. El rebote de entrada (pop)
// cancela las animaciones del ícono: entonces el brinco se vuelve a crear y espera a que termine.
let bouncing = null;

function renderBounce(shouldBounce, delay = 0) {
    const icon = $('guideIcon');
    const gsap = motion();
    const isAlive = bouncing?.getChildren().length > 0;
    if (shouldBounce && gsap && !isAlive) {
        bouncing = gsap.timeline({ repeat: -1, repeatDelay: .5, delay })
            .to(icon, { y: -7, duration: .28, ease: 'power2.out' })
            .to(icon, { y: 0, duration: .5, ease: 'bounce.out' });
    } else if (!shouldBounce && bouncing) {
        bouncing.kill();
        bouncing = null;
        globalThis.gsap?.set(icon, { clearProps: 'transform' });
    }
}

export function renderGuide() {
    // Antes de cargar el Excel no hace falta: la zona de carga ya indica qué hacer
    const isStart = state.step === 1 && !state.excel && !state.busy;
    $('actionBar').hidden = isStart;
    if (isStart) {
        renderBounce(false);
        return;
    }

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
    // Después del rebote de entrada (.55 s), si hubo uno
    renderBounce(Boolean(guide.bounce), !state.busy && (isNewIcon || isNewTitle) ? .6 : 0);
    // Botón principal: azul por defecto; verde (ready) cuando todo está bien para seguir;
    // gris cuando está apagado esperando otra acción (buttons.css, .btn-main:disabled)
    $('nextButton').classList.toggle('btn-ready', Boolean(guide.ready && guide.run));
    // menu: 'download' muestra «ZIP en Word» y «ZIP en PDF» (paso 5). Si hay otro botón principal
    // (action o resetMain), pasan a segundo plano. Sin action, no hay botón «Siguiente»
    const showMenu = guide.menu === 'download';
    $('downloadMenu').hidden = !showMenu;
    const zipQuiet = Boolean(guide.action || guide.resetMain);
    ['downloadDocx', 'downloadPdf'].forEach(id => {
        $(id).classList.toggle('btn-main', showMenu && !zipQuiet);
        $(id).classList.toggle('btn-quiet', showMenu && zipQuiet);
    });
    // resetMain: «Empezar de nuevo» es el botón principal (al terminar el paso 5)
    $('resetButton').classList.toggle('btn-main', Boolean(guide.resetMain));
    $('resetButton').classList.toggle('btn-danger-main', Boolean(guide.resetMain));
    $('resetButton').classList.toggle('btn-quiet', !guide.resetMain);
    $('nextButton').hidden = !guide.action;
    $('nextButton').disabled = !guide.run;
    $('nextButton').onclick = guide.run || null;
}
