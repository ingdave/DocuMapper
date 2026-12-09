// Paso 1: cargar la hoja de cálculo y mostrar sus datos
import { state } from '../../core/state.js';
import { runTask, showError } from '../../core/tasks.js';
import { goToStep } from '../../core/navigation.js';
import { excelLoaded } from '../../core/workflow.js';
import { $, el } from '../../shared/dom.js';
import { plural, isEmpty } from '../../shared/utils.js';
import { readBytes, isTooBig, tooBigMessage, connectFileInput } from '../../shared/files.js';
import { isSheetFile } from './sheet-formats.js';

export function uploadExcel(file) {
    if (!isSheetFile(file.name)) {
        return showError(`«${file.name}» no es una hoja de cálculo, usa un archivo .xlsx, .xls, .ods o .csv.`);
    }
    if (isTooBig(file)) return showError(tooBigMessage(file));

    return runTask('Leyendo tu Excel', async () => {
        const [{ leerHoja }, bytes] = await Promise.all([import('./read-sheet.js'), readBytes(file)]);
        const data = leerHoja(file.name, bytes);
        if (!data.headers?.length) {
            throw new Error('No encontramos los nombres de las columnas, escríbelos en la fila 1 de la primera hoja y vuelve a cargar el Excel.');
        }
        if (!data.data?.length) {
            throw new Error('Tu Excel tiene columnas pero no datos, agrega al menos una fila debajo de los nombres y vuelve a cargarlo.');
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
        excelLoaded();
        renderExcel();
    });
}

function renderExcel() {
    const { name, headers, rows, repeated } = state.excel;
    $('excelName').textContent = name;
    $('excelMeta').textContent = `${plural(rows.length, 'fila', 'filas')} y ${plural(headers.length, 'columna', 'columnas')}`;
    $('excelTableTitle').textContent = 'Tus datos';

    $('excelWarning').hidden = repeated.length === 0;
    $('excelWarning').textContent = `Hay columnas con el mismo nombre (${repeated.join(', ')}), así que solo se usará la última de cada una, y si necesitas las demás, cámbiales el nombre y vuelve a cargar el Excel.`;

    const headRow = el('tr');
    headers.forEach(header => {
        const cell = el('th', '', header);
        cell.scope = 'col';
        headRow.appendChild(cell);
    });
    const head = el('thead');
    head.appendChild(headRow);

    // Todas las filas: la tabla se desplaza por dentro (data.css, .fill-table)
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

// Vuelve a dibujar la hoja de cálculo que ya está en el estado (avance recuperado)
export function showExcel() {
    renderExcel();
}

export function guideExcel() {
    // Sin mensaje: la tabla ya muestra los datos, solo queda el botón (verde: se puede seguir)
    return { tone: 'plain', action: 'Siguiente', run: () => goToStep(2), ready: true };
}

export function initData() {
    connectFileInput('excelInput', ['excelDropArea', 'excelChange'], uploadExcel);
}
