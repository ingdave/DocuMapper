// Paso 4: nombrar los archivos y generar los documentos
import { state, markOutdated } from '../../core/state.js';
import { runTask, setProgress } from '../../core/tasks.js';
import { render } from '../../core/screen.js';
import { showDownloads } from '../../core/workflow.js';
import { $, el, addOption } from '../../shared/dom.js';
import { plural, isEmpty } from '../../shared/utils.js';
import { DEFAULT_PREFIX, MONTHS, cleanPrefix, buildFilename as filenameFor } from '../../shared/format.js';
import { generarLote } from './generate.js';

const nameOptions = (column = $('filenameColumnSelect').value) => ({
    column,
    prefix: $('initialNameInput').value,
    month: $('monthSelect').value
});

const buildFilename = (row, index, column) => filenameFor(row, index, nameOptions(column));

// Windows no distingue mayúsculas en los nombres: «Ana» y «ana» chocan
function countUniqueNames(column) {
    return new Set(state.excel.rows.map((row, index) => buildFilename(row, index, column).toLowerCase())).size;
}

export function fillFilenameColumns() {
    const select = $('filenameColumnSelect');
    const previous = select.value;
    const { headers, rows } = state.excel;
    select.replaceChildren();
    headers.forEach(header => addOption(select, header, header));

    const recommended = headers.find(header =>
        rows.every(row => !isEmpty(row[header])) && countUniqueNames(header) === rows.length);
    select.value = headers.includes(previous) ? previous : recommended || headers[0];
}

export function renderNames() {
    const { rows } = state.excel;
    const typed = $('initialNameInput').value;
    const cleaned = cleanPrefix(typed);
    $('prefixHint').textContent = typed.trim() !== cleaned
        ? 'Quitaremos los caracteres que no se pueden usar en el nombre. Revisa el resultado.'
        : `Si lo dejas vacío, usaremos ${DEFAULT_PREFIX}.`;

    const items = rows.slice(0, 4).map((row, index) => el('li', '', buildFilename(row, index)));
    if (rows.length > items.length) items.push(el('li', 'more', `y ${rows.length - items.length} más`));
    $('namePreview').replaceChildren(...items);

    const lost = rows.length - countUniqueNames();
    $('nameWarning').hidden = lost === 0;
    $('nameWarning').textContent = lost === 1
        ? 'Un nombre se repite, así que se perdería 1 documento. Elige otra columna.'
        : `Hay nombres repetidos, así que se perderían ${lost} documentos. Elige otra columna.`;
}

function onNameChange() {
    markOutdated();
    render();
}

function generateDocuments() {
    const { rows } = state.excel;

    return runTask(`Generando ${plural(rows.length, 'documento', 'documentos')}`, async () => {
        const { files, failed } = await generarLote(state.word.bytes, rows, {
            mappings: state.mappings,
            formats: state.formats,
            ...nameOptions()
        }, (done, total) => setProgress(`Generando ${done} de ${plural(total, 'documento', 'documentos')}`));

        if (!files.length) {
            throw new Error('No se pudo generar ningún documento. Abre la plantilla en Word, revisa las etiquetas y vuelve a cargarla.');
        }

        state.result = { files, failed, downloaded: false };
        state.outdated = false;
        showDownloads();
    });
}

export function guideNames() {
    const total = state.excel.rows.length;
    const unique = countUniqueNames();
    const guide = { action: `Generar ${plural(unique, 'documento', 'documentos')}`, run: generateDocuments };
    if (unique < total) {
        return {
            ...guide, tone: 'warn', icon: 'bi-exclamation-triangle', title: 'Hay nombres de archivo repetidos',
            text: `Con esta columna solo se conservarían ${unique} de ${total} documentos. Elige otra.`
        };
    }
    return {
        ...guide, tone: 'ok', icon: 'bi-check-circle',
        title: state.outdated ? 'Hiciste cambios: genera los documentos otra vez' : 'Todo listo para generar',
        text: total === 1 ? 'Revisa cómo se llamará tu documento y genéralo.' : 'Revisa cómo se llamarán tus documentos y genéralos.'
    };
}

// Prefijo, mes y columna de nombres, para el avance guardado
export function getNaming() {
    return nameOptions();
}

export function setNaming({ prefix = '', month, column } = {}) {
    $('initialNameInput').value = prefix;
    if (MONTHS.includes(month)) $('monthSelect').value = month;
    if (state.excel?.headers.includes(column)) $('filenameColumnSelect').value = column;
}

export function resetNaming() {
    $('nameForm').reset();
    $('filenameColumnSelect').replaceChildren();
    $('monthSelect').value = MONTHS[new Date().getMonth()];
}

export function initNaming() {
    $('nameForm').addEventListener('input', onNameChange);
    $('nameForm').addEventListener('submit', event => event.preventDefault());
}
