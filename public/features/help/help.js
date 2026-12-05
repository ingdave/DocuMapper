// Panel «Guía de uso»: se abre en el paso actual y puede mostrar videos
import { state } from '../../core/state.js';
import { $, el } from '../../shared/dom.js';

// Videos de la guía. Para activar uno, escribe su ruta, por ejemplo:
// cargar: 'assets/videos/cargar.mp4'
const GUIDE_CLIPS = {
    cargar: '',
    conectar: '',
    generar: '',
    descargar: ''
};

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

export function initHelp() {
    $('helpButton').addEventListener('click', openHelp);
    loadGuideClips();
}
