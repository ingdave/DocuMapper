// Paso 2: cargar la plantilla de Word y mostrar sus etiquetas
import { state } from '../../core/state.js';
import { runTask, showError } from '../../core/tasks.js';
import { goToStep } from '../../core/navigation.js';
import { templateLoaded } from '../../core/workflow.js';
import { $, el } from '../../shared/dom.js';
import { plural } from '../../shared/utils.js';
import { readBytes, isTooBig, tooBigMessage, connectFileInput } from '../../shared/files.js';
import { leerEtiquetas } from './read-tags.js';
import { renderWordPreview, fitWordPages } from './preview.js';

export function isTemplateFile(name) {
    return /\.docx$/i.test(name);
}

export function uploadWord(file) {
    if (!isTemplateFile(file.name)) {
        return showError(`«${file.name}» no es un Word .docx, y si es .doc, ábrelo en Word y guárdalo como .docx.`);
    }
    if (isTooBig(file)) return showError(tooBigMessage(file));

    return runTask('Buscando las etiquetas de tu plantilla', async () => {
        const bytes = await readBytes(file);
        const tags = leerEtiquetas(bytes);
        if (!tags.length) {
            throw new Error('No encontramos etiquetas en tu plantilla, escríbelas entre llaves en el cuerpo del documento, por ejemplo {Nombre}, y vuelve a cargarla.');
        }

        state.word = { name: file.name, file, bytes, tags, invalid: [] };
        templateLoaded();
        renderWord();
        renderWordPreview(); // sigue en segundo plano: no impide continuar
    });
}

function renderWord() {
    $('wordName').textContent = state.word.name;
    $('wordMeta').textContent = plural(state.word.tags.length, 'etiqueta encontrada', 'etiquetas encontradas');
    // Solo se muestra si la vista previa no se puede dibujar
    $('wordTags').replaceChildren(...state.word.tags.map(tag => el('li', 'tag', `{${tag}}`)));
}

// Vuelve a dibujar la plantilla que ya está en el estado (avance recuperado)
export function showTemplate() {
    renderWord();
    renderWordPreview();
}

export function guideWord() {
    const guide = { action: 'Siguiente', run: () => goToStep(3) };
    // Sin plantilla, el aviso de arriba ya explica qué hacer:
    // solo quedan Atrás y Siguiente, desactivado hasta cargarla
    if (!state.word) return { tone: 'plain', action: guide.action };
    const { invalid } = state.word;
    if (invalid.length) {
        // Hasta tres nombres, para que la barra no crezca: todas están marcadas en la vista previa
        const names = invalid.slice(0, 3).join(', ');
        const more = invalid.length > 3 ? ` y ${invalid.length - 3} más` : '';
        return {
            ...guide, tone: 'warn', icon: 'notice-warn guide-icon-mask',
            title: `${invalid.length === 1 ? 'No se llenará' : 'No se llenarán'}: ${names}${more}`,
            text: 'En Word, usa solo letras, números y guion bajo, sin espacios, en el cuerpo del documento, y vuelve a cargar la plantilla.'
        };
    }
    // Sin mensaje, como en el paso 1: la vista previa ya muestra las etiquetas (verde: se puede seguir)
    return { ...guide, tone: 'plain', ready: true };
}

export function initTemplate() {
    connectFileInput('wordInput', ['wordDropArea', 'wordChange'], uploadWord);
    window.addEventListener('resize', fitWordPages);
}
