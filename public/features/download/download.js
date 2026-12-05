// Paso 5: descargar los documentos, uno a uno o todos en un ZIP (Word o PDF)
import { state } from '../../core/state.js';
import { runTask } from '../../core/tasks.js';
import { askReset } from '../../core/workflow.js';
import { $, el } from '../../shared/dom.js';
import { plural } from '../../shared/utils.js';
import { saveBlob } from '../../shared/files.js';
import { crearZip } from '../../shared/zip.js';
import { convertAllToPdf } from './pdf.js';

function renderFileList() {
    const query = $('fileFilter').value.trim().toLowerCase();
    const matches = state.result.files.filter(file => file.nombre.toLowerCase().includes(query));

    $('downloadList').replaceChildren(...matches.map(file => {
        const item = el('li');
        const link = el('a');
        link.href = '#';
        link.setAttribute('aria-label', `Descargar ${file.nombre}`);
        link.addEventListener('click', event => {
            event.preventDefault();
            saveBlob(file.blob, file.nombre);
        });
        const icon = el('i', 'bi bi-download');
        icon.setAttribute('aria-hidden', 'true');
        link.append(icon, 'Descargar');
        item.append(el('span', '', file.nombre), link);
        return item;
    }));
    $('filterEmpty').hidden = matches.length > 0;
}

// Lista completa de un lote recién generado, sin el filtro anterior
export function showFileList() {
    $('fileFilter').value = '';
    renderFileList();
}

export function renderResult() {
    const { files, failed } = state.result;
    $('fileListTitle').textContent = plural(files.length, 'documento', 'documentos');
    $('fileFilter').hidden = files.length < 8;
    $('downloadDocx').disabled = $('downloadPdf').disabled = Boolean(state.busy);

    const messages = [];
    const lost = state.excel.rows.length - failed.length - files.length;
    if (failed.length) messages.push(`No se pudieron generar los documentos de estos registros: ${failed.join(', ')}. El registro 1 es la primera fila con datos de tu Excel.`);
    if (lost > 0) messages.push(`${plural(lost, 'documento se reemplazó', 'documentos se reemplazaron')} por tener el mismo nombre que otro.`);
    $('resultWarning').hidden = messages.length === 0;
    $('resultWarning').textContent = messages.join(' ');
}

// Antes de cada envío a ConvertAPI se pide confirmación. Sin ella no sale ninguna petición.
function askPdf() {
    if (state.busy) return;
    bootstrap.Modal.getOrCreateInstance($('pdfModal')).show();
}

function downloadAll(type) {
    const isPdf = type === 'pdf';
    const { result } = state;
    const title = isPdf ? 'Convirtiendo tus documentos a PDF' : 'Preparando el ZIP con tus documentos';

    return runTask(title, async () => {
        const files = isPdf ? await convertAllToPdf(result.files) : result.files;
        saveBlob(crearZip(files), isPdf ? 'documentos-pdf.zip' : 'documentos.zip');
        result.downloaded = true;
    });
}

export function guideDownload() {
    if (state.result.downloaded) {
        return {
            tone: 'ok', icon: 'bi-check-circle', title: 'La descarga empezó',
            text: 'Busca el ZIP en tu carpeta de descargas. Puedes descargarlo otra vez mientras no cierres esta página.',
            action: 'Crear otro lote', run: askReset
        };
    }
    const count = state.result.files.length;
    return {
        tone: 'ok', icon: 'bi-check-circle',
        title: count === 1 ? 'Tu documento está listo' : `Tus ${count} documentos están listos`,
        text: 'Se crearon en tu equipo y no se enviaron a ningún servidor.',
        action: 'Descargar todo en Word', run: () => downloadAll('docx')
    };
}

export function resetDownloads() {
    $('downloadList').replaceChildren();
    $('fileFilter').value = '';
}

export function initDownload() {
    $('downloadDocx').addEventListener('click', () => downloadAll('docx'));
    $('downloadPdf').addEventListener('click', askPdf);
    $('confirmPdf').addEventListener('click', () => downloadAll('pdf'));
    // Al cerrar la confirmación, el foco vuelve al botón del PDF
    $('pdfModal').addEventListener('hidden.bs.modal', () => $('downloadPdf').focus({ preventScroll: true }));
    $('fileFilter').addEventListener('input', renderFileList);
}
