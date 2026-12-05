// Pinta la pantalla a partir del estado: encabezado, paso visible, barra lateral y barra guía
import { state, pendingTags, isMapped } from './state.js';
import { STEPS } from './steps.js';
import { lockReason } from './navigation.js';
import { renderGuide } from './guide-bar.js';
import { scheduleSave } from './progress.js';
import { $, el } from '../shared/dom.js';
import { plural } from '../shared/utils.js';
import { hop, jelly, pop } from '../shared/motion.js';

function stepMeta(step) {
    const { excel, word, result } = state;
    switch (step) {
        case 1: return excel ? plural(excel.rows.length, 'fila', 'filas') : 'Falta el Excel';
        case 2: return word ? plural(word.tags.length, 'etiqueta', 'etiquetas') : 'Falta la plantilla';
        case 3: return excel && word ? `${word.tags.length - pendingTags().length} de ${word.tags.length} conectados` : 'Une Excel y Word';
        case 4: return result ? 'Nombres definidos' : 'Nombra los archivos';
        default:
            if (!result) return state.outdated ? 'Genera otra vez' : 'Word o PDF';
            return plural(result.files.length, 'listo', 'listos');
    }
}

function renderNav() {
    const done = {
        1: Boolean(state.excel),
        2: Boolean(state.word),
        3: isMapped(),
        4: Boolean(state.result),
        5: Boolean(state.result?.downloaded)
    };

    document.querySelectorAll('.step-link').forEach(link => {
        const step = Number(link.dataset.step);
        const current = step === state.step;
        const locked = Boolean(lockReason(step));
        const isDone = done[step] && !locked;
        const wasCurrent = link.hasAttribute('aria-current');

        link.classList.toggle('done', isDone);
        link.parentElement.classList.toggle('reached', !locked);
        link.setAttribute('aria-disabled', String(locked));
        if (current) link.setAttribute('aria-current', 'step');
        else link.removeAttribute('aria-current');

        // El visto se crea solo la primera vez, para que su animación no se corte en el siguiente render
        const mark = link.querySelector('.step-mark');
        const showCheck = isDone && !current;
        const hasCheck = Boolean(mark.querySelector('.bi-check-lg'));
        if (showCheck && !hasCheck) {
            const check = el('i', 'bi bi-check-lg');
            mark.replaceChildren(check);
            // Paso completado: el círculo brinca y el visto entra girando
            hop(mark, 6);
            pop(check, { from: 0, rotation: -120 });
        } else if (!showCheck && mark.textContent !== String(step)) {
            mark.textContent = step;
        }
        // El paso al que se llega se deforma un instante, como si lo hubieran presionado
        if (current && !wasCurrent) jelly(mark, .14);
        link.querySelector('.step-meta').textContent = stepMeta(step);
    });
}

// Ancho de la barra de desplazamiento del área de contenido (cambia con el zoom del navegador).
// layout.css lo descuenta del margen derecho para alinear el contenido con los botones de abajo,
// y guide-bar.css lo usa para que el degradado de la barra de abajo no tape la barra de desplazamiento.
// Va en .workspace para que lo vean tanto el área de contenido como la barra de abajo.
export function initStageScrollbar() {
    const stage = $('stage');
    const measure = () => stage.parentElement.style.setProperty('--scrollbar', `${stage.offsetWidth - stage.clientWidth}px`);
    new ResizeObserver(measure).observe(stage);
}

export function render() {
    const { step, excel, word, busy, error } = state;

    const { title, lead, info, plainInfo, render: renderStep } = STEPS[step];
    $('stageTitle').textContent = title;
    $('stageLead').textContent = lead || '';
    $('stageLead').hidden = !lead;
    $('stageInfo').textContent = info || '';
    $('stageInfo').hidden = !info;
    $('stageInfo').classList.toggle('notice-plain', Boolean(plainInfo));
    for (let i = 1; i <= 5; i++) $(`step${i}`).hidden = i !== step;

    $('stageError').hidden = !error;
    $('stageError').textContent = error;
    $('excelEmpty').hidden = Boolean(excel);
    $('excelLoaded').hidden = !excel;
    // Con los datos cargados, la tabla del paso 1 ocupa todo el espacio libre
    $('stage').classList.toggle('fill-table', step === 1 && Boolean(excel));
    $('wordEmpty').hidden = Boolean(word);
    $('wordLoaded').hidden = !word;

    renderStep?.();

    // Nada cambia mientras hay una tarea en curso
    $('stage').inert = Boolean(busy);
    $('stage').setAttribute('aria-busy', String(Boolean(busy)));
    $('busyLine').hidden = !busy;
    $('backButton').hidden = step === 1;
    $('backButton').disabled = Boolean(busy);
    // Botón flotante: aparece cuando hay algo cargado
    $('resetButton').hidden = !excel && !word;
    $('resetButton').disabled = Boolean(busy);

    renderNav();
    renderGuide();
    // Único punto de guardado del avance (si el usuario lo autorizó)
    scheduleSave();
}
