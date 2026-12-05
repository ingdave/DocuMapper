// Se puede soltar el archivo en cualquier parte de la ventana, en los pasos 1 y 2
import { state } from './state.js';
import { withConsent } from '../shared/consent.js';
import { uploadExcel } from '../features/data/data.js';
import { isSheetFile } from '../features/data/sheet-formats.js';
import { uploadWord, isTemplateFile } from '../features/template/template.js';

function receiveFiles(files) {
    if (state.busy || !files.length) return;
    const isExcelStep = state.step === 1;
    const isExpected = isExcelStep ? isSheetFile : isTemplateFile;
    const file = [...files].find(item => isExpected(item.name)) || files[0];
    if (isExcelStep) uploadExcel(file);
    else uploadWord(file);
}

const hasFiles = event => event.dataTransfer?.types.includes('Files');

export function initFileDrop() {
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
        // Sin la aceptación del aviso, primero se muestra el aviso; el archivo se lee solo si se acepta
        const files = [...event.dataTransfer.files];
        if (state.step <= 2) withConsent(() => receiveFiles(files));
    });
}
