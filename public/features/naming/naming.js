// Paso 4: nombrar los archivos y generar los documentos
import { state, markOutdated } from '../../core/state.js';
import { runTask, setProgress } from '../../core/tasks.js';
import { render } from '../../core/screen.js';
import { showDownloads } from '../../core/workflow.js';
import { $, el, addOption } from '../../shared/dom.js';
import { plural } from '../../shared/utils.js';
import { MONTHS, cleanPrefix, buildFilename as filenameFor } from '../../shared/format.js';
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

// Columna elegida en «¿Qué columna distingue cada archivo?», o '' si todavía no se eligió
const chosenColumn = () => $('filenameColumnSelect').value;

// La lista empieza en «Selecciona una opción»: «Generar» queda apagado hasta elegir una columna.
// Si ya había una elegida y sigue en el Excel, se conserva
export function fillFilenameColumns() {
    const select = $('filenameColumnSelect');
    const previous = select.value;
    const { headers } = state.excel;
    select.replaceChildren();
    // Solo es el texto inicial: no se puede volver a elegir
    const placeholder = addOption(select, '', 'Selecciona una opción');
    placeholder.disabled = true;
    headers.forEach(header => addOption(select, header, header));
    select.value = headers.includes(previous) ? previous : '';
}

// Una fila del Explorador: logo de Word, nombre del archivo y tipo
function fileRow(name) {
    const icon = el('img', 'file-icon');
    icon.src = 'assets/images/wordlogo.png';
    icon.alt = '';
    const label = el('span', 'file-name');
    label.append(icon, el('span', '', name));
    const item = el('li', 'file');
    item.append(label, el('span', 'explorer-type', 'Documento de Word'));
    return item;
}

export function renderNames() {
    const { rows } = state.excel;
    const typed = $('initialNameInput').value;
    // Solo avisa si hay caracteres que no se pueden usar; vacío, el nombre va sin prefijo
    $('prefixHint').hidden = typed.trim() === cleanPrefix(typed);

    const items = rows.slice(0, 4).map((row, index) => fileRow(buildFilename(row, index)));
    if (rows.length > items.length) items.push(el('li', 'more', `y ${rows.length - items.length} más`));
    $('namePreview').replaceChildren(...items);
    $('nameCount').textContent = plural(rows.length, 'elemento', 'elementos');

    // Alerta debajo del Explorador: cuántos documentos se perderían por los nombres repetidos.
    // Sin columna elegida no hay nombres repetidos que avisar
    const lost = chosenColumn() ? rows.length - countUniqueNames() : 0;
    $('nameWarning').hidden = lost === 0;
    $('nameWarning').textContent = lost
        ? `Perderás ${lost} de tus ${rows.length} documentos, por favor elige otra columna.`
        : '';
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
        }, (done, total) => setProgress(`Generando ${done} de ${plural(total, 'documento', 'documentos')}`, done / total));

        if (!files.length) {
            throw new Error('No se pudo generar ningún documento, así que abre la plantilla en Word, revisa las etiquetas y vuelve a cargarla.');
        }

        state.result = { files, failed, downloaded: false };
        state.outdated = false;
        showDownloads();
    });
}

export function guideNames() {
    const total = state.excel.rows.length;
    const unique = countUniqueNames();
    const guide = { action: 'Generar', run: generateDocuments };
    // La columna es obligatoria: sin ella, «Generar» se ve pero está apagado (sin run)
    if (!chosenColumn()) {
        return {
            // Mensaje corto en rojo; el dedo brinca señalando arriba, hacia los campos
            ...guide, run: null, tone: 'required', icon: 'hand-required guide-icon-mask', bounce: true,
            title: 'Rellena los campos obligatorios'
        };
    }
    if (unique < total) {
        // Abajo solo el título, grande en amarillo; cuántos se pierden va en la alerta
        // de debajo del Explorador (renderNames)
        return {
            ...guide, tone: 'repeated', icon: 'notice-warn guide-icon-mask',
            title: total - unique === 1 ? 'Hay un nombre de archivo repetido' : 'Hay nombres de archivo repetidos'
        };
    }
    return {
        ...guide, tone: 'success', icon: 'notice-success guide-icon-mask', ready: true,
        title: state.outdated ? 'Hiciste cambios: genera los documentos otra vez' : 'Todo listo para generar',
        // Grande y en verde, como «Listos para descargar». El aviso de cambios es largo: va normal
        big: !state.outdated
    };
}

// Prefijo, mes y columna de nombres, para el avance guardado
export function getNaming() {
    return nameOptions();
}

export function setNaming({ prefix = '', month, column } = {}) {
    $('initialNameInput').value = prefix;
    $('monthSelect').value = MONTHS.includes(month) ? month : '';
    if (state.excel?.headers.includes(column)) $('filenameColumnSelect').value = column;
}

export function resetNaming() {
    $('nameForm').reset();
    $('filenameColumnSelect').replaceChildren();
}

export function initNaming() {
    $('nameForm').addEventListener('input', onNameChange);
    $('nameForm').addEventListener('submit', event => event.preventDefault());
}
