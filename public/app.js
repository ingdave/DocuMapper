const API_BASE = '/api';
const DEFAULT_PREFIX = 'Informe_supervision';
const MONTHS = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN', 'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC'];
const SLOW_AFTER_MS = 8000;
// El servidor borra los documentos generados después de 15 minutos
const RESULT_LIFETIME_MS = 15 * 60 * 1000;
// Tamaño máximo por archivo. Debe coincidir con MAX_ARCHIVO_MB en src/almacen.js
const MAX_FILE_MB = 25;
// Hojas de cálculo que se pueden cargar. Debe coincidir con SHEET_EXTENSIONS en excelController.js
const SHEET_EXTENSIONS = ['.xlsx', '.xlsm', '.xlsb', '.xls', '.ods', '.numbers', '.csv', '.tsv'];

// Videos de la guía. Para activar uno, escribe su ruta, por ejemplo:
// cargar: 'assets/videos/cargar.mp4'
const GUIDE_CLIPS = {
    cargar: '',
    conectar: '',
    generar: '',
    descargar: ''
};

// Librerías que dibujan la plantilla en el navegador. Se descargan con la primera plantilla.
// Si cambias una versión, cambia también su código de integridad.
const PREVIEW_LIBS = [
    {
        src: 'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js',
        integrity: 'sha384-+mbV2IY1Zk/X1p/nWllGySJSUN8uMs+gUAN10Or95UBH0fpj6GfKgPmgC5EXieXG'
    },
    {
        src: 'https://cdn.jsdelivr.net/npm/docx-preview@0.4.1/dist/docx-preview.min.js',
        integrity: 'sha384-DifWB1GSGsQgwTegPEbGdEMnGZpmfhUsx9A3WuHv+rfQVCFXMhawW/v4AZcP1FzL'
    }
];

const STEPS = {
    // lead: texto bajo el título (opcional)
    // info: aviso informativo debajo (opcional). plainInfo: el aviso va sobre fondo blanco
    1: { title: 'Carga tus datos', info: 'Elige el Excel con tus datos y cada fila será un documento.', plainInfo: true },
    2: { title: 'Carga tu plantilla', info: 'Elige tu plantilla de Word. Debe tener etiquetas entre llaves, como {Nombre}.', plainInfo: true },
    3: { title: 'Conecta los campos', lead: 'Elige qué columna de Excel llena cada etiqueta de Word.' },
    4: { title: 'Nombra y genera', lead: 'Decide cómo se llamarán los archivos y revisa los nombres antes de generarlos.' },
    5: { title: 'Descarga tus documentos', lead: 'Elige el formato y guarda los documentos en tu equipo.' }
};

const $ = id => document.getElementById(id);

// ===== ESTADO =====
function createState() {
    return {
        step: 1,
        busy: null,        // { title, slow }
        error: '',
        excel: null,       // { name, headers, rows, formats, repeated }
        word: null,        // { name, file, tags, invalid }
        mappings: {},      // etiqueta -> columna
        formats: {},       // etiqueta -> formato
        suggested: new Set(),
        previewIndex: 0,
        result: null,      // { lote, files: [{ archivo, filename }], failed, expiresAt, downloaded }
        outdated: false    // hubo cambios después de generar
    };
}

let state = createState();

const plural = (count, one, many) => `${count} ${count === 1 ? one : many}`;
const isEmpty = value => value === undefined || value === null || value === '';
const pendingTags = () => state.word ? state.word.tags.filter(tag => !state.mappings[tag]) : [];
const isMapped = () => Boolean(state.excel && state.word) && pendingTags().length === 0;
const isExpired = () => Boolean(state.result) && Date.now() >= state.result.expiresAt;

function el(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined) node.textContent = text;
    return node;
}

function addOption(select, value, text) {
    const option = el('option', '', text);
    option.value = value;
    select.appendChild(option);
}

// tone: 'success' | 'warn' | 'error' | 'info'. Usa los mismos avisos .notice de la página.
function showToast(message, tone = 'info') {
    const body = $('toastMessage');
    body.textContent = message;
    body.className = `toast-body notice notice-${tone}`;
    bootstrap.Toast.getOrCreateInstance($('liveToast')).show();
}

function hideToast() {
    bootstrap.Toast.getInstance($('liveToast'))?.hide();
}

// ===== COMUNICACIÓN CON EL SERVIDOR =====
async function request(path, options) {
    let response;
    try {
        response = await fetch(`${API_BASE}${path}`, { method: 'POST', ...options });
    } catch {
        throw new Error('No pudimos conectar con el servidor. Revisa tu conexión e inténtalo de nuevo. Si cambiaste el archivo después de elegirlo, vuelve a cargarlo.');
    }

    const data = await response.json().catch(() => null);
    if (!response.ok || !data || data.success === false) {
        throw new Error(data?.error || 'El servidor no respondió como esperábamos. Espera un momento e inténtalo de nuevo.');
    }
    return data;
}

function sendJson(path, body) {
    return request(path, {
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(body)
    });
}

function sendFile(path, file) {
    const body = new FormData();
    body.append('file', file);
    return request(path, { body });
}

// Ejecuta una tarea a la vez y muestra el avance o el error en el mismo paso
async function runTask(title, task) {
    if (state.busy) return;

    hideToast();
    state.error = '';
    state.busy = { title, slow: false };
    render();
    const slowTimer = setTimeout(() => {
        if (state.busy) {
            state.busy.slow = true;
            renderGuide();
        }
    }, SLOW_AFTER_MS);

    let failed = false;
    try {
        await task();
    } catch (error) {
        failed = true;
        state.error = error.message;
    } finally {
        clearTimeout(slowTimer);
        state.busy = null;
        render();
        if (failed) $('stage').scrollTop = 0;
    }
}

// ===== NAVEGACIÓN =====
function lockReason(step) {
    if (step >= 2 && !state.excel) return 'Primero carga tu Excel.';
    if (step >= 3 && !state.word) return 'Primero carga tu plantilla Word.';
    if (step >= 4 && !isMapped()) return `Primero conecta ${plural(pendingTags().length, 'campo pendiente', 'campos pendientes')}.`;
    if (step >= 5 && !state.result) {
        return state.outdated
            ? 'Hiciste cambios. Vuelve a generar los documentos.'
            : 'Primero genera los documentos.';
    }
    return '';
}

function goToStep(step) {
    if (state.busy) {
        showToast('Espera a que termine la tarea actual.', 'info');
        return;
    }
    const reason = lockReason(step);
    if (reason) {
        showToast(reason, 'warn');
        return;
    }
    openStep(step);
}

function openStep(step) {
    hideToast();
    state.step = step;
    state.error = '';
    render();
    $('stage').scrollTop = 0;
    $('stageTitle').focus({ preventScroll: true });
}

// Si algo cambia después de generar, los archivos anteriores ya no corresponden
function markOutdated() {
    if (state.result) {
        state.result = null;
        state.outdated = true;
    }
}

// ===== PASOS 1 Y 2: ARCHIVOS =====
const isSheetFile = name => SHEET_EXTENSIONS.some(extension => name.toLowerCase().endsWith(extension));

const isTooBig = file => file.size > MAX_FILE_MB * 1024 * 1024;
const tooBigMessage = file => `«${file.name}» pesa más de ${MAX_FILE_MB} MB, el máximo permitido.`;

function uploadExcel(file) {
    if (!isSheetFile(file.name)) {
        return showError(`«${file.name}» no es una hoja de cálculo. Usa un archivo .xlsx, .xls, .ods o .csv.`);
    }
    if (isTooBig(file)) return showError(tooBigMessage(file));

    return runTask('Leyendo tu Excel', async () => {
        const data = await sendFile('/excel/parse', file);
        if (!data.headers?.length) {
            throw new Error('No encontramos los nombres de las columnas. Escríbelos en la fila 1 de la primera hoja y vuelve a cargar el Excel.');
        }
        if (!data.data?.length) {
            throw new Error('Tu Excel tiene columnas, pero no datos. Agrega al menos una fila debajo de los nombres y vuelve a cargarlo.');
        }

        const headers = [...new Set(data.headers)];
        state.excel = {
            name: file.name,
            headers,
            rows: data.data,
            formats: data.columnFormats || {},
            repeated: headers.filter(header => data.headers.indexOf(header) !== data.headers.lastIndexOf(header))
        };
        state.previewIndex = 0;
        markOutdated();
        fillFilenameColumns();
        reconcileMappings();
        renderExcel();
    });
}

function uploadWord(file) {
    if (!/\.docx$/i.test(file.name)) {
        return showError(`«${file.name}» no es un Word .docx. Si es .doc, ábrelo en Word y guárdalo como .docx.`);
    }
    if (isTooBig(file)) return showError(tooBigMessage(file));

    return runTask('Buscando las etiquetas de tu plantilla', async () => {
        const data = await sendFile('/word/extract-variables', file);
        if (!data.placeholders?.length) {
            throw new Error('No encontramos etiquetas en tu plantilla. Escríbelas entre llaves en el cuerpo del documento, por ejemplo {Nombre}, y vuelve a cargarla.');
        }

        state.word = { name: file.name, file, tags: data.placeholders, invalid: [] };
        markOutdated();
        reconcileMappings();
        renderWord();
        renderWordPreview(); // sigue en segundo plano: no impide continuar
    });
}

function showError(message) {
    if (state.busy) return;
    state.error = message;
    render();
    $('stage').scrollTop = 0;
}

function receiveFiles(files) {
    if (state.busy || !files.length) return;
    const isExcelStep = state.step === 1;
    const isExpected = isExcelStep ? isSheetFile : name => /\.docx$/i.test(name);
    const file = [...files].find(item => isExpected(item.name)) || files[0];
    if (isExcelStep) uploadExcel(file);
    else uploadWord(file);
}

function renderExcel() {
    const { name, headers, rows, repeated } = state.excel;
    $('excelName').textContent = name;
    $('excelMeta').textContent = `${plural(rows.length, 'fila', 'filas')} y ${plural(headers.length, 'columna', 'columnas')}`;
    $('excelTableTitle').textContent = 'Tus datos';

    $('excelWarning').hidden = repeated.length === 0;
    $('excelWarning').textContent = `Hay columnas con el mismo nombre (${repeated.join(', ')}). Solo se usará la última de cada una. Si necesitas las demás, cámbiales el nombre y vuelve a cargar el Excel.`;

    const headRow = el('tr');
    headers.forEach(header => {
        const cell = el('th', '', header);
        cell.scope = 'col';
        headRow.appendChild(cell);
    });
    const head = el('thead');
    head.appendChild(headRow);

    // Todas las filas: la tabla se desplaza por dentro (styles.css, .fill-table)
    const body = el('tbody');
    rows.forEach(row => {
        const line = el('tr');
        headers.forEach(header => {
            const value = row[header];
            if (isEmpty(value)) {
                line.appendChild(el('td', 'empty-value', 'Vacío'));
                return;
            }
            const text = String(value);
            const cell = el('td', '', text);
            // Las celdas largas se cortan con «…»: al pasar el mouse se ve el texto completo
            if (text.length > 30) cell.title = text;
            line.appendChild(cell);
        });
        body.appendChild(line);
    });
    $('excelTable').replaceChildren(head, body);
}

function renderWord() {
    $('wordName').textContent = state.word.name;
    $('wordMeta').textContent = plural(state.word.tags.length, 'etiqueta encontrada', 'etiquetas encontradas');
    $('wordTags').replaceChildren(...state.word.tags.map(tag => el('li', 'tag', `{${tag}}`)));
}

// ===== VISTA PREVIA DE LA PLANTILLA =====
let previewLibs = null;

function loadScript({ src, integrity }) {
    return new Promise((resolve, reject) => {
        const script = el('script');
        script.src = src;
        script.integrity = integrity;
        script.crossOrigin = 'anonymous';
        script.onload = resolve;
        script.onerror = () => {
            script.remove();
            reject(new Error(`No se pudo cargar ${src}`));
        };
        document.head.appendChild(script);
    });
}

function loadPreviewLibs() {
    previewLibs ??= PREVIEW_LIBS
        .reduce((ready, lib) => ready.then(() => loadScript(lib)), Promise.resolve())
        .catch(error => {
            previewLibs = null; // permite intentarlo con la siguiente plantilla
            throw error;
        });
    return previewLibs;
}

function clearWordPreview() {
    $('wordPages').shadowRoot?.replaceChildren();
    $('wordPreview').hidden = true;
    $('wordWarning').hidden = true;
    $('legendInvalid').hidden = true;
    $('wordPreviewStatus').hidden = false;
    $('wordPreviewStatus').textContent = 'Preparando la vista previa…';
}

async function renderWordPreview() {
    const { word } = state;
    clearWordPreview();

    try {
        await loadPreviewLibs();
        const styles = el('div');
        const pages = el('div', 'pages');
        await docx.renderAsync(word.file, pages, styles, {
            inWrapper: false,
            ignoreLastRenderedPageBreak: false,
            useBase64URL: true,
            renderAltChunks: false // el HTML incrustado en un Word podría ejecutar código
        });
        // Mientras se dibujaba, se pudo cambiar la plantilla o empezar de nuevo
        if (state.word !== word) return;

        pages.querySelectorAll('a').forEach(link => link.removeAttribute('href'));
        word.invalid = markTags(pages, word.tags);

        // Dentro del shadow DOM, los estilos de la app y los de la plantilla no se mezclan
        const base = el('style', '', `
            .pages { all: initial; display: block; }
            section.docx { margin: 0 auto 16px; background: #fff; }
            section.docx:last-child { margin-bottom: 0; }
            mark { background: var(--mark); box-shadow: inset 0 -2px var(--mark-line); color: inherit; }
            mark.invalid { background: var(--mark-invalid); box-shadow: none; text-decoration: underline wavy var(--mark-invalid-line); }
        `);
        const root = $('wordPages').shadowRoot || $('wordPages').attachShadow({ mode: 'open' });
        root.replaceChildren(styles, base, pages);

        const { invalid } = word;
        $('wordPreview').hidden = false;
        $('wordPreviewStatus').hidden = true;
        $('legendInvalid').hidden = invalid.length === 0;
        $('wordWarning').hidden = invalid.length === 0;
        $('wordWarning').textContent = `${invalid.length === 1 ? 'No se llenará' : 'No se llenarán'}: ${invalid.join(', ')}. Usa solo letras, números y guion bajo, sin espacios dentro de las llaves. Si una etiqueta está solo en el encabezado o el pie de página, ponla también en el cuerpo.`;
        render();
    } catch (error) {
        if (state.word !== word) return;
        console.warn('Vista previa no disponible:', error);
        $('wordPreviewStatus').textContent = 'No pudimos mostrar la vista previa. Revisa la lista de etiquetas: puedes continuar sin ella.';
    }
}

// Resalta las etiquetas, aunque Word las haya dividido en varias partes.
// Devuelve las que el servidor no llenará: el texto entre llaves debe coincidir exactamente.
function markTags(pages, tags) {
    const invalid = new Set();

    pages.querySelectorAll('p').forEach(paragraph => {
        const parts = [];
        let text = '';
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
            const node = walker.currentNode;
            if (node.parentElement.closest('p') !== paragraph) continue; // cuadros de texto
            parts.push({ node, start: text.length, end: text.length + node.data.length });
            text += node.data;
        }

        // De atrás hacia adelante, para que las posiciones anteriores sigan siendo válidas
        [...text.matchAll(/\{([^{}]+)\}/g)].reverse().forEach(match => {
            const isValid = tags.includes(match[1]);
            if (!isValid) invalid.add(match[0]);

            const matchEnd = match.index + match[0].length;
            parts.filter(part => part.start < matchEnd && part.end > match.index).forEach(({ node, start, end }) => {
                const range = document.createRange();
                range.setStart(node, Math.max(match.index, start) - start);
                range.setEnd(node, Math.min(matchEnd, end) - start);
                range.surroundContents(el('mark', isValid ? '' : 'invalid'));
            });
        });
    });

    return [...invalid];
}

// Reduce las hojas para que quepan en el ancho disponible
function fitWordPages() {
    const available = $('wordPages').clientWidth;
    const pages = $('wordPages').shadowRoot?.querySelector('.pages');
    if (!available || !pages?.children.length) return;

    pages.style.zoom = 1;
    const widest = Math.max(...[...pages.children].map(page => page.offsetWidth));
    pages.style.zoom = Math.min(1, available / widest);
}

// ===== PASO 3: CONEXIÓN =====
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
function reconcileMappings() {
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
            assignColumn(tag, columnSelect.value);
            markOutdated();
            updateMappingRow(row);
            render();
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

// Mismo formato que aplica el servidor (mappingController.js)
function formatValue(value, format) {
    if (isEmpty(value)) return '';
    if (!format || format === 'raw') return String(value);

    const number = typeof value === 'number' ? value : parseFloat(String(value).replace(/[^0-9.\-]/g, ''));
    if (isNaN(number)) return String(value);

    if (format === 'percentage') {
        const percentage = number < 1 && number > -1 ? number * 100 : number;
        return `${percentage.toFixed(2).replace('.', ',')}%`;
    }

    const [whole, decimals] = Math.abs(number).toFixed(number % 1 !== 0 ? 2 : 0).split('.');
    const grouped = whole.replace(/\B(?=(\d{3})+(?!\d))/g, '.') + (decimals ? `,${decimals}` : '');
    const signed = number < 0 ? `-${grouped}` : grouped;
    return format === 'currency' ? `$ ${signed}` : signed;
}

function renderMapping() {
    const total = state.word.tags.length;
    const connected = total - pendingTags().length;
    $('mapProgressText').textContent = `${connected} de ${plural(total, 'campo conectado', 'campos conectados')}`;
    $('mapProgressFill').style.transform = `scaleX(${connected / total})`;

    const { rows } = state.excel;
    $('previewTitle').textContent = `Documento ${state.previewIndex + 1} de ${rows.length}`;
    $('previewPrev').disabled = state.previewIndex === 0;
    $('previewNext').disabled = state.previewIndex === rows.length - 1;

    $('previewData').replaceChildren(...state.word.tags.map(tag => {
        const column = state.mappings[tag];
        const value = column ? formatValue(rows[state.previewIndex][column], state.formats[tag]) : '';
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

// ===== PASO 4: NOMBRES =====
// Quita los caracteres que no se pueden usar en nombres de archivo o enlaces
const cleanPrefix = text => text.replace(/[\\/:*?"<>|#%]/g, '').replace(/^[.\s]+/, '').trim();

// Mismo nombre que crea el servidor (mappingController.js)
function buildFilename(row, index, column = $('filenameColumnSelect').value) {
    const source = column && row[column] ? row[column] : Object.values(row)[0] || `doc_${index + 1}`;
    const name = String(source).trim()
        .replace(/\s+/g, '_')
        .replace(/[^a-zA-Z0-9áéíóúÁÉÍÓÚñÑ_]/g, '')
        .substring(0, 50);
    const prefix = cleanPrefix($('initialNameInput').value) || DEFAULT_PREFIX;
    return `${prefix}_${$('monthSelect').value}_${name}.docx`;
}

// Windows no distingue mayúsculas en los nombres: «Ana» y «ana» chocan
function countUniqueNames(column) {
    return new Set(state.excel.rows.map((row, index) => buildFilename(row, index, column).toLowerCase())).size;
}

function fillFilenameColumns() {
    const select = $('filenameColumnSelect');
    const previous = select.value;
    const { headers, rows } = state.excel;
    select.replaceChildren();
    headers.forEach(header => addOption(select, header, header));

    const recommended = headers.find(header =>
        rows.every(row => !isEmpty(row[header])) && countUniqueNames(header) === rows.length);
    select.value = headers.includes(previous) ? previous : recommended || headers[0];
}

function renderNames() {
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
        const startedAt = Date.now();
        // El servidor no guarda la plantilla: viaja en cada generación y se borra al terminar
        const body = new FormData();
        body.append('plantilla', state.word.file);
        body.append('datos', JSON.stringify({
            mappings: state.mappings,
            excelData: rows,
            filenameColumn: $('filenameColumnSelect').value,
            month: $('monthSelect').value,
            initialName: cleanPrefix($('initialNameInput').value) || DEFAULT_PREFIX,
            formatOptions: state.formats
        }));
        const data = await request('/mapping/generate', { body });

        const files = data.files || [];
        if (!files.length) {
            throw new Error('No se pudo generar ningún documento. Abre la plantilla en Word, revisa las etiquetas y vuelve a cargarla.');
        }

        state.result = {
            lote: data.lote,
            files,
            failed: data.failed || [],
            expiresAt: startedAt + RESULT_LIFETIME_MS,
            downloaded: false
        };
        state.outdated = false;
        const { result } = state;
        setTimeout(() => {
            if (state.result === result) render();
        }, result.expiresAt - Date.now() + 100);

        $('fileFilter').value = '';
        openStep(5);
        renderFileList();
    });
}

// ===== PASO 5: DESCARGAS =====
function renderFileList() {
    const query = $('fileFilter').value.trim().toLowerCase();
    const { lote, files } = state.result;
    const matches = files.filter(file => file.filename.toLowerCase().includes(query));

    // La dirección lleva solo el lote y el número; el nombre real lo pone el servidor al descargar
    $('downloadList').replaceChildren(...matches.map(({ archivo, filename }) => {
        const item = el('li');
        const link = el('a');
        link.href = `${API_BASE}/download/${lote}/${archivo}`;
        link.download = filename;
        link.setAttribute('aria-label', `Descargar ${filename}`);
        const icon = el('i', 'bi bi-download');
        icon.setAttribute('aria-hidden', 'true');
        link.append(icon, 'Descargar');
        item.append(el('span', '', filename), link);
        return item;
    }));
    $('filterEmpty').hidden = matches.length > 0;
}

function renderResult() {
    const { files, failed } = state.result;
    const expired = isExpired();
    $('fileListTitle').textContent = plural(files.length, 'documento', 'documentos');
    $('fileFilter').hidden = files.length < 8;
    $('downloadDocx').disabled = $('downloadPdf').disabled = expired || Boolean(state.busy);
    $('listHead').hidden = $('downloadList').hidden = expired;
    if (expired) $('filterEmpty').hidden = true;

    const messages = [];
    const lost = state.excel.rows.length - failed.length - files.length;
    if (failed.length) messages.push(`No se pudieron generar los documentos de estos registros: ${failed.join(', ')}. El registro 1 es la primera fila con datos de tu Excel.`);
    if (lost > 0) messages.push(`${plural(lost, 'documento se reemplazó', 'documentos se reemplazaron')} por tener el mismo nombre que otro.`);
    $('resultWarning').hidden = messages.length === 0;
    $('resultWarning').textContent = messages.join(' ');
}

function downloadAll(type) {
    const isPdf = type === 'pdf';
    const title = isPdf ? 'Convirtiendo tus documentos a PDF' : 'Preparando el ZIP con tus documentos';

    return runTask(title, async () => {
        const { result } = state;
        const total = result.files.length;
        const data = await sendJson(`/mapping/download-all-${type}`, { lote: result.lote });

        const link = el('a');
        link.href = data.downloadUrl;
        link.download = '';
        document.body.appendChild(link);
        link.click();
        link.remove();

        const included = data.incluidos;
        if (included < total) {
            throw new Error(`El ZIP incluye ${included} de ${total} documentos. Espera un momento e inténtalo de nuevo. Si faltan otra vez, vuelve a generarlos.`);
        }
        result.downloaded = true;
    });
}

// ===== BARRA GUÍA =====
// Dice qué hacer ahora. Su botón siempre ejecuta la siguiente acción.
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

    const guide = { 1: guideExcel, 2: guideWord, 3: guideMapping, 4: guideNames, 5: guideDownload }[state.step]();
    if (state.error) {
        return { ...guide, tone: 'error', icon: 'bi-exclamation-circle', title: 'Hay un problema por resolver', text: 'Arriba te explicamos cómo solucionarlo.' };
    }
    return guide;
}

function guideExcel() {
    // Sin mensaje: la tabla ya muestra los datos, solo queda el botón
    return { tone: 'plain', action: 'Siguiente', run: () => goToStep(2) };
}

function guideWord() {
    const guide = { action: 'Siguiente', run: () => goToStep(3) };
    // Sin plantilla, el aviso de arriba ya explica qué hacer:
    // solo quedan Atrás y Siguiente, desactivado hasta cargarla
    if (!state.word) return { tone: 'plain', action: guide.action };
    if (state.word.invalid.length) {
        return {
            ...guide, tone: 'warn', icon: 'bi-exclamation-triangle', title: 'Hay etiquetas que no se llenarán',
            text: 'Corrige en Word las que están en amarillo y vuelve a cargar la plantilla.'
        };
    }
    return {
        ...guide, tone: 'success', icon: 'notice-success', title: 'Tu plantilla está lista',
        text: 'Revisa que las etiquetas sean correctas. Si todo está bien, continúa.'
    };
}

function guideMapping() {
    const pending = pendingTags();
    if (pending.length) {
        return {
            tone: 'todo', icon: 'bi-link-45deg',
            title: pending.length === 1 ? 'Te falta conectar 1 campo' : `Te falta conectar ${pending.length} campos`,
            text: `Sigue con {${pending[0]}}: elige la columna que tiene ese dato.`,
            action: 'Ir al campo pendiente', run: focusNextPending
        };
    }
    return {
        tone: 'ok', icon: 'bi-check-circle', title: 'Todos los campos están conectados',
        text: 'Revisa los datos de algunos documentos en la vista previa y continúa.',
        action: 'Siguiente', run: () => goToStep(4)
    };
}

function guideNames() {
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

function guideDownload() {
    if (isExpired()) {
        return {
            tone: 'warn', icon: 'bi-clock-history', title: 'Se acabó el tiempo para descargar',
            text: 'Tus datos y conexiones siguen aquí. Solo tienes que generar los documentos otra vez.',
            action: 'Volver a generar', run: generateDocuments
        };
    }
    const until = new Date(state.result.expiresAt).toLocaleTimeString('es-CO', { hour: 'numeric', minute: '2-digit' });
    if (state.result.downloaded) {
        return {
            tone: 'ok', icon: 'bi-check-circle', title: 'La descarga empezó',
            text: `Busca el ZIP en tu carpeta de descargas. Si lo necesitas otra vez, la hora límite es ${until}`,
            action: 'Crear otro lote', run: askReset
        };
    }
    const count = state.result.files.length;
    return {
        tone: 'ok', icon: 'bi-check-circle',
        title: count === 1 ? 'Tu documento está listo' : `Tus ${count} documentos están listos`,
        text: `Se borrarán del servidor. Hora límite para descargarlos: ${until}`,
        action: 'Descargar todo en Word', run: () => downloadAll('docx')
    };
}

function renderGuide() {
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

// ===== PANTALLA =====
function stepMeta(step) {
    const { excel, word, result } = state;
    switch (step) {
        case 1: return excel ? plural(excel.rows.length, 'fila', 'filas') : 'Falta el Excel';
        case 2: return word ? plural(word.tags.length, 'etiqueta', 'etiquetas') : 'Falta la plantilla';
        case 3: return excel && word ? `${word.tags.length - pendingTags().length} de ${word.tags.length} conectados` : 'Une Excel y Word';
        case 4: return result ? 'Nombres definidos' : 'Nombra los archivos';
        default:
            if (!result) return state.outdated ? 'Genera otra vez' : 'Word o PDF';
            return isExpired() ? 'Tiempo agotado' : plural(result.files.length, 'listo', 'listos');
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

        link.classList.toggle('done', isDone);
        link.parentElement.classList.toggle('reached', !locked);
        link.setAttribute('aria-disabled', String(locked));
        if (current) link.setAttribute('aria-current', 'step');
        else link.removeAttribute('aria-current');

        const mark = link.querySelector('.step-mark');
        if (isDone && !current) mark.replaceChildren(el('i', 'bi bi-check-lg'));
        else mark.textContent = step;
        link.querySelector('.step-meta').textContent = stepMeta(step);
    });
}

function render() {
    const { step, excel, word, busy, error } = state;

    const { title, lead, info, plainInfo } = STEPS[step];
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

    if (step === 2) fitWordPages();
    if (step === 3) renderMapping();
    if (step === 4) renderNames();
    if (step === 5) renderResult();

    // Nada cambia mientras hay una tarea en curso
    $('stage').inert = Boolean(busy);
    $('stage').setAttribute('aria-busy', String(Boolean(busy)));
    $('busyLine').hidden = !busy;
    $('backButton').hidden = step === 1;
    $('backButton').disabled = Boolean(busy);
    $('resetButton').disabled = Boolean(busy) || (!excel && !word);

    renderNav();
    renderGuide();
}

// ===== EMPEZAR DE NUEVO Y GUÍA =====
function askReset() {
    bootstrap.Modal.getOrCreateInstance($('resetModal')).show();
}

function resetApp() {
    state = createState();
    $('nameForm').reset();
    $('filenameColumnSelect').replaceChildren();
    $('monthSelect').value = MONTHS[new Date().getMonth()];
    clearWordPreview();
    $('mappingContainer').replaceChildren();
    $('downloadList').replaceChildren();
    $('fileFilter').value = '';
    render();
}

function openHelp() {
    document.querySelectorAll('.guide-step').forEach(item => {
        item.open = Number(item.dataset.step) === state.step;
    });
    bootstrap.Offcanvas.getOrCreateInstance($('helpPanel')).show();
}

function loadGuideClips() {
    document.querySelectorAll('.guide-clip').forEach(slot => {
        const source = GUIDE_CLIPS[slot.dataset.clip];
        if (!source) return;
        const video = el('video');
        video.src = source;
        video.controls = true;
        video.muted = true;
        video.playsInline = true;
        video.preload = 'metadata';
        slot.appendChild(video);
    });
}

// ===== EVENTOS =====
function connectFileInput(inputId, buttonIds, upload) {
    const input = $(inputId);
    buttonIds.forEach(id => $(id).addEventListener('click', () => input.click()));
    input.addEventListener('change', () => {
        const file = input.files[0];
        input.value = ''; // permite volver a elegir el mismo archivo
        if (file) upload(file);
    });
}

connectFileInput('excelInput', ['excelDropArea', 'excelChange'], uploadExcel);
connectFileInput('wordInput', ['wordDropArea', 'wordChange'], uploadWord);

// Se puede soltar el archivo en cualquier parte de la ventana
const hasFiles = event => event.dataTransfer?.types.includes('Files');

window.addEventListener('dragover', event => {
    if (!hasFiles(event)) return;
    event.preventDefault();
    const canDrop = state.step <= 2 && !state.busy;
    event.dataTransfer.dropEffect = canDrop ? 'copy' : 'none';
    document.body.classList.toggle('dragging', canDrop);
});
window.addEventListener('dragleave', event => {
    if (!event.relatedTarget) document.body.classList.remove('dragging');
});
window.addEventListener('drop', event => {
    document.body.classList.remove('dragging');
    if (!hasFiles(event)) return;
    event.preventDefault();
    if (state.step <= 2) receiveFiles(event.dataTransfer.files);
});

document.querySelectorAll('.step-link').forEach(link => {
    link.addEventListener('click', () => goToStep(Number(link.dataset.step)));
});
window.addEventListener('resize', fitWordPages);
$('backButton').addEventListener('click', () => goToStep(state.step - 1));
$('previewPrev').addEventListener('click', () => movePreview(-1));
$('previewNext').addEventListener('click', () => movePreview(1));
$('nameForm').addEventListener('input', onNameChange);
$('nameForm').addEventListener('submit', event => event.preventDefault());
$('downloadDocx').addEventListener('click', () => downloadAll('docx'));
$('downloadPdf').addEventListener('click', () => downloadAll('pdf'));
$('fileFilter').addEventListener('input', renderFileList);
$('helpButton').addEventListener('click', openHelp);
$('resetButton').addEventListener('click', askReset);
$('confirmReset').addEventListener('click', resetApp);
// Al cerrar la confirmación, el foco vuelve a un lugar útil
$('resetModal').addEventListener('hidden.bs.modal', () => $('stageTitle').focus({ preventScroll: true }));

loadGuideClips();
resetApp();
