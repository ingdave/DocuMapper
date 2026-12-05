// Paso 5: descargar los documentos, uno a uno o todos en un ZIP (Word o PDF)
import { state } from '../../core/state.js';
import { runTask } from '../../core/tasks.js';
import { askReset } from '../../core/workflow.js';
import { $, el } from '../../shared/dom.js';
import { plural } from '../../shared/utils.js';
import { saveBlob } from '../../shared/files.js';
import { crearZip } from '../../shared/zip.js';
import { formatSize } from '../../shared/format.js';
import { convertAllToPdf } from './pdf.js';
import { openViewer, initViewer } from './viewer.js';
import { motion, enterList, hop } from '../../shared/motion.js';

// Ícono de descarga (bandeja con flecha). Toma el color del texto
const DOWNLOAD_ICON = '<svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true">'
    + '<path class="dl-tray" d="M22 17V19C22 20.6569 20.6568 22 19 22L5.00002 22C3.34317 22 2.00002 20.6569 2.00002 19L2.00002 17C2.00002 16.4477 1.55231 16 1.00003 16C0.44775 16 0 16.4477 0 17L0 19C0.00332812 21.76 2.23997 23.9967 5.00002 24L19 24C21.76 23.9967 23.9967 21.76 24 19V17C24 16.4477 23.5523 16 23 16C22.4477 16 22 16.4477 22 17Z"/>'
    + '<path class="dl-arrow" d="M11.0006 0.999941L11.0326 16.7769C10.8697 16.6892 10.7196 16.5796 10.5866 16.4509L6.70757 12.5719C6.3239 12.1747 5.69081 12.1636 5.29359 12.5473C4.89632 12.931 4.88531 13.5641 5.26898 13.9613C5.27704 13.9696 5.28525 13.9778 5.29359 13.9859L9.17259 17.8669C10.7346 19.4285 13.2666 19.4285 14.8286 17.8669L18.7076 13.9879C19.1048 13.6043 19.1158 12.9712 18.7321 12.5739C18.3485 12.1767 17.7154 12.1657 17.3182 12.5494C17.3098 12.5574 17.3016 12.5656 17.2936 12.5739L13.4146 16.4529C13.2993 16.5649 13.1711 16.6626 13.0326 16.7439L13.0006 0.999941C13.0006 0.44766 12.5529 -4.3869e-05 12.0006 -4.3869e-05C11.4483 -4.3869e-05 11.0006 0.44766 11.0006 0.999941Z"/>'
    + '</svg>';

// Al descargar, la flecha cae dentro de la bandeja, que se hunde y rebota como gelatina
function dropArrow(button) {
    const gsap = motion();
    if (!gsap) return;
    const arrow = button.querySelector('.dl-arrow');
    const tray = button.querySelector('.dl-tray');
    const cleanUp = () => [arrow, tray].forEach(path => path.removeAttribute('transform'));
    gsap.timeline({ onComplete: cleanUp, defaults: { overwrite: true } })
        .to(arrow, { y: 7, opacity: 0, duration: .18, ease: 'power2.in' })
        .to(tray, { scaleY: .7, scaleX: 1.12, svgOrigin: '12 24', duration: .12, ease: 'power1.out' }, '-=.04')
        .to(tray, { scaleY: 1, scaleX: 1, svgOrigin: '12 24', duration: .55, ease: 'elastic.out(1.2, .3)' })
        .fromTo(arrow, { y: -9, opacity: 0 }, { y: 0, opacity: 1, duration: .45, ease: 'bounce.out' }, '<');
}

// Al pasar el puntero, la flecha baja un poco hacia la bandeja y vuelve
function nudgeArrow(button) {
    const gsap = motion();
    const arrow = button.querySelector('.dl-arrow');
    if (!gsap || gsap.isTweening(arrow)) return;
    gsap.to(arrow, { y: 3, duration: .2, ease: 'power1.inOut', yoyo: true, repeat: 1, onComplete: () => arrow.removeAttribute('transform') });
}

// Vista de la lista: 'list' o 'cards'. Se recuerda en este navegador
const VIEW_KEY = 'documapper-file-view';

// Logo, nombre, tamaño y descarga. Toda la fila (o tarjeta) abre la vista previa;
// el botón de descarga queda encima y descarga
function fileItem(file) {
    const icon = el('img', 'file-logo');
    icon.src = 'assets/images/wordlogo.png';
    icon.alt = '';
    const open = el('button', 'file-open', file.nombre);
    open.type = 'button';
    open.title = 'Ver sin descargar';
    open.addEventListener('click', () => openViewer(file));
    const download = el('button', 'file-download');
    download.type = 'button';
    download.title = 'Descargar';
    download.setAttribute('aria-label', `Descargar ${file.nombre}`);
    download.innerHTML = DOWNLOAD_ICON;
    download.addEventListener('click', () => {
        saveBlob(file.blob, file.nombre);
        dropArrow(download);
    });
    download.addEventListener('pointerenter', () => nudgeArrow(download));
    const size = el('span', 'file-size', formatSize(file.blob.size));
    const item = el('li');
    item.append(icon, open, size, download);
    return item;
}

function renderFileList() {
    const query = $('fileFilter').value.trim().toLowerCase();
    const matches = state.result.files.filter(file => file.nombre.toLowerCase().includes(query));
    $('downloadList').replaceChildren(...matches.map(file => fileItem(file)));
    $('filterEmpty').hidden = matches.length > 0;
}

function setView(view) {
    if (view !== 'list' && view !== 'cards') return;
    $('downloadList').dataset.view = view;
    document.querySelectorAll('.view-btn').forEach(button => button.setAttribute('aria-pressed', String(button.dataset.view === view)));
    try {
        localStorage.setItem(VIEW_KEY, view);
    } catch {}
}

// Lista completa de un lote recién generado, sin el filtro anterior
export function showFileList() {
    $('fileFilter').value = '';
    renderFileList();
    enterList($('downloadList').children);
}

export function renderResult() {
    const { files, failed } = state.result;
    $('fileListTitle').textContent = plural(files.length, 'documento', 'documentos');
    $('fileFilter').hidden = files.length < 8;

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

// «ZIP en Word» y «ZIP en PDF» descargan todo. Después de la primera descarga quedan en segundo plano
// y el botón principal pasa a «Crear otro lote»
export function guideDownload() {
    const guide = { tone: 'success', icon: 'notice-success guide-icon-mask', menu: 'download' };
    if (state.result.downloaded) {
        // Fondo con degradado verde, título grande y texto en verde
        return {
            ...guide, tone: 'downloaded', big: true, title: 'La descarga empezó',
            text: 'Búscala en tu carpeta de Descargas. Además, puedes volver a descargarla mientras no cierres esta página.',
            action: 'Crear otro lote', run: askReset
        };
    }
    return { ...guide, title: 'Listos para descargar', big: true };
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
    initViewer();
    // Al cambiar entre lista y tarjetas, el ícono del botón brinca y los documentos entran escalonados
    document.querySelectorAll('.view-btn').forEach(button => button.addEventListener('click', () => {
        if ($('downloadList').dataset.view === button.dataset.view) return;
        setView(button.dataset.view);
        hop(button.querySelector('.bi'), 5);
        enterList($('downloadList').children);
    }));
    try {
        setView(localStorage.getItem(VIEW_KEY));
    } catch {}
}
