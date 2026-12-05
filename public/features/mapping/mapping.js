// Paso 3: conectar cada etiqueta de Word con una columna de Excel
import { state, pendingTags, markOutdated } from '../../core/state.js';
import { render } from '../../core/screen.js';
import { goToStep } from '../../core/navigation.js';
import { $, el, addOption } from '../../shared/dom.js';
import { plural, isEmpty } from '../../shared/utils.js';
import { formatValue } from '../../shared/format.js';
import { copyPages, fitPages } from '../../shared/pages.js';
import { jelly, hop } from '../../shared/motion.js';

// Sin tildes, sin mayúsculas y sin signos: «Fecha Inicio» y «fechainicio» coinciden
const normalizeName = text => text.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');

function isNumericColumn(column) {
    if (state.excel.formats[column]) return true;
    return state.excel.rows
        .map(row => row[column])
        .filter(value => !isEmpty(value))
        .slice(0, 5)
        .some(value => typeof value === 'number' || (String(value).trim() !== '' && !isNaN(Number(value))));
}

function assignColumn(tag, column) {
    state.suggested.delete(tag);
    if (!column) {
        delete state.mappings[tag];
        delete state.formats[tag];
        return;
    }
    state.mappings[tag] = column;
    state.formats[tag] = state.excel.formats[column] || 'raw';
}

// Conserva las conexiones válidas y sugiere solo las que tienen el mismo nombre
export function reconcileMappings() {
    if (!state.excel || !state.word) return;

    const { headers } = state.excel;
    const previous = { mappings: state.mappings, formats: state.formats, suggested: state.suggested };
    state.mappings = {};
    state.formats = {};
    state.suggested = new Set();

    state.word.tags.forEach(tag => {
        const column = previous.mappings[tag];
        if (column && headers.includes(column)) {
            assignColumn(tag, column);
            if (isNumericColumn(column)) state.formats[tag] = previous.formats[tag];
            if (previous.suggested.has(tag)) state.suggested.add(tag);
            return;
        }

        const name = normalizeName(tag);
        const matches = name ? headers.filter(header => normalizeName(header) === name) : [];
        if (matches.length === 1) {
            assignColumn(tag, matches[0]);
            state.suggested.add(tag);
        }
    });
    buildMappingRows();
}

function buildMappingRows() {
    $('mappingContainer').replaceChildren(...state.word.tags.map((tag, index) => {
        const row = el('li', 'map-row');
        row.dataset.tag = tag;

        const label = el('label', 'map-tag', `{${tag}}`);
        label.htmlFor = `column-${index}`;

        const wire = el('span', 'map-wire');
        wire.setAttribute('aria-hidden', 'true');

        const columnSelect = el('select', 'form-select map-column');
        columnSelect.id = `column-${index}`;
        columnSelect.setAttribute('aria-describedby', `note-${index}`);
        addOption(columnSelect, '', 'Elige una columna');
        state.excel.headers.forEach(header => addOption(columnSelect, header, header));

        const detail = el('div', 'map-detail');
        const formatLabel = el('label', '', 'Formato');
        formatLabel.htmlFor = `format-${index}`;
        const formatSelect = el('select', 'form-select map-format');
        formatSelect.id = `format-${index}`;
        addOption(formatSelect, 'raw', 'Como está en Excel');
        addOption(formatSelect, 'currency', 'Moneda ($ 1.500)');
        addOption(formatSelect, 'thousands', 'Miles (1.500)');
        addOption(formatSelect, 'percentage', 'Porcentaje (25,00%)');
        detail.append(formatLabel, formatSelect);

        const note = el('p', 'map-note');
        note.id = `note-${index}`;

        columnSelect.addEventListener('change', () => {
            const wasConnected = row.classList.contains('connected');
            assignColumn(tag, columnSelect.value);
            markOutdated();
            updateMappingRow(row);
            render();
            // Recién conectada: la etiqueta y la columna se deforman como si se unieran de golpe
            if (!wasConnected && columnSelect.value) {
                jelly(label, .1);
                jelly(columnSelect, .06);
            }
        });
        formatSelect.addEventListener('change', () => {
            state.formats[tag] = formatSelect.value;
            markOutdated();
            render();
        });

        row.append(label, wire, columnSelect, detail, note);
        updateMappingRow(row);
        return row;
    }));
}

function updateMappingRow(row) {
    const tag = row.dataset.tag;
    const column = state.mappings[tag] || '';
    const note = row.querySelector('.map-note');

    row.classList.toggle('connected', Boolean(column));
    row.querySelector('.map-column').value = column;
    row.querySelector('.map-format').value = state.formats[tag] || 'raw';
    row.querySelector('.map-detail').hidden = !column || !isNumericColumn(column);

    const emptyCount = column ? state.excel.rows.filter(item => isEmpty(item[column])).length : 0;
    const messages = [];
    if (state.suggested.has(tag)) messages.push('Sugerida por su nombre.');
    if (emptyCount) messages.push(`${plural(emptyCount, 'documento tendrá', 'documentos tendrán')} este espacio en blanco.`);
    note.textContent = messages.join(' ');
    note.classList.toggle('warn', emptyCount > 0);
}

function focusNextPending() {
    const row = [...$('mappingContainer').children].find(item => !state.mappings[item.dataset.tag]);
    if (!row) return;
    const select = row.querySelector('.map-column');
    select.focus({ preventScroll: true });
    row.scrollIntoView({ block: 'center' });
}

export function renderMapping() {
    const total = state.word.tags.length;
    const connected = total - pendingTags().length;
    $('mapProgressText').textContent = `${connected} de ${plural(total, 'campo conectado', 'campos conectados')}`;
    $('mapProgressFill').style.transform = `scaleX(${connected / total})`;
    // Al conectar el último campo, el ícono de listo aparece brincando
    const isAllDone = connected === total;
    if (isAllDone && $('mapDone').hidden) hop($('mapDone'), 10);
    $('mapDone').hidden = !isAllDone;

    const { rows } = state.excel;
    $('previewTitle').textContent = `Documento ${state.previewIndex + 1} de ${rows.length}`;
    $('previewPrev').disabled = state.previewIndex === 0;
    $('previewNext').disabled = state.previewIndex === rows.length - 1;

    const hasTemplate = showTemplate();
    $('mapDoc').hidden = !hasTemplate;
    $('previewData').hidden = hasTemplate;
    if (hasTemplate) {
        fillTemplate(rows[state.previewIndex]);
        fitPages($('mapPages'));
    } else {
        renderDataList(rows[state.previewIndex]);
    }
}

// Copia la plantilla dibujada en el paso 2 (#wordPages) una sola vez por plantilla;
// luego solo se cambian los datos
let copiedFor = null;

function showTemplate() {
    if (copiedFor === state.word) return true;
    if (!copyPages($('wordPages'), $('mapPages'))) {
        $('mapPages').shadowRoot?.replaceChildren();
        copiedFor = null;
        return false;
    }
    $('mapPages').shadowRoot.appendChild(el('style', '', `
        mark[data-tag].empty:not([data-rest])::before { content: 'en blanco'; color: #6b7280; font-style: italic; }
    `));
    copiedFor = state.word;
    return true;
}

// Cada etiqueta conectada muestra el dato del documento; las demás siguen como {etiqueta}
function fillTemplate(row) {
    $('mapPages').shadowRoot.querySelectorAll('mark[data-tag]').forEach(mark => {
        mark.dataset.original ??= mark.textContent;
        const column = state.mappings[mark.dataset.tag];
        if (!column) {
            mark.className = '';
            mark.textContent = mark.dataset.original;
            return;
        }
        const value = formatValue(row[column], state.formats[mark.dataset.tag]);
        mark.className = value === '' ? 'empty' : 'filled';
        mark.textContent = 'rest' in mark.dataset ? '' : value;
    });
}

// Respaldo sin plantilla: la lista de etiquetas con su dato
function renderDataList(row) {
    $('previewData').replaceChildren(...state.word.tags.map(tag => {
        const column = state.mappings[tag];
        const value = column ? formatValue(row[column], state.formats[tag]) : '';
        const item = el('div');
        item.appendChild(el('dt', '', `{${tag}}`));
        if (!column) item.appendChild(el('dd', 'pending', 'Sin conectar'));
        else if (value === '') item.appendChild(el('dd', 'empty-value', 'Quedará en blanco'));
        else item.appendChild(el('dd', '', value));
        return item;
    }));
}

function movePreview(change) {
    const last = state.excel.rows.length - 1;
    state.previewIndex = Math.min(last, Math.max(0, state.previewIndex + change));
    renderMapping();
}

export function guideMapping() {
    const pending = pendingTags();
    // Sin mensaje: la barra fija de arriba ya dice cuántos faltan y marca cuando están todos
    if (pending.length) return { tone: 'plain', action: 'Ir al campo pendiente', run: focusNextPending };
    return { tone: 'plain', action: 'Siguiente', run: () => goToStep(4), ready: true };
}

export function resetMapping() {
    $('mappingContainer').replaceChildren();
    $('mapPages').shadowRoot?.replaceChildren();
    copiedFor = null;
}

export function initMapping() {
    $('previewPrev').addEventListener('click', () => movePreview(-1));
    $('previewNext').addEventListener('click', () => movePreview(1));
    window.addEventListener('resize', () => fitPages($('mapPages')));
}
