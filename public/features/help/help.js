// Ventana «Guía de uso»: el manual completo. A la izquierda va el índice y a la derecha una sección
// a la vez, con Anterior y Siguiente al final. Se abre en la sección del paso actual.
// Animaciones: cada GIF de assets/guia tiene al lado su primer cuadro en WebP, con el mismo nombre.
// Un GIF solo se descarga cuando su sección se ve, y se detiene al cambiar de sección o al cerrar
// la guía. Si la persona pidió reducir el movimiento, empieza detenido y lo reproduce ella.
import { state } from '../../core/state.js';
import { $, el } from '../../shared/dom.js';

const reducedMotion = globalThis.matchMedia?.('(prefers-reduced-motion: reduce)');

const guide = () => $('helpPanel');
const content = () => $('helpBody');
const nav = () => guide().querySelector('.guide-nav');
const sections = () => [...guide().querySelectorAll('.guide-step')];
const titleOf = section => section.querySelector('.guide-step-title').textContent;

let guideOpen = false;

// Marca en el índice el paso en que está la persona
const here = el('span', 'guide-nav-here', 'Estás aquí');

const posterOf = gif => gif.replace(/\.gif$/, '.webp');

function iconButton(className, icon, text) {
    const button = el('button', className);
    button.type = 'button';
    button.appendChild(el('i', `bi ${icon}`)).setAttribute('aria-hidden', 'true');
    button.appendChild(el('span', '', text));
    return button;
}

// stopped: muestra el primer cuadro. loading: descarga el GIF. playing: el GIF se mueve
function setState(figure, value) {
    figure.dataset.state = value;
    const stopped = value === 'stopped';
    const toggle = figure.querySelector('.guide-media-toggle');
    toggle.querySelector('i').className = `bi ${stopped ? 'bi-play-fill' : 'bi-pause-fill'}`;
    toggle.querySelector('span').textContent = stopped ? 'Reproducir' : 'Detener';
}

function play(figure) {
    const gif = figure.dataset.gif;
    setState(figure, 'loading');
    // Se descarga aparte para no dejar la imagen en blanco mientras llega
    const loader = new Image();
    loader.onload = () => {
        if (figure.dataset.state !== 'loading') return;
        figure.querySelector('img').src = gif;
        setState(figure, 'playing');
    };
    loader.onerror = () => {
        if (figure.dataset.state === 'loading') setState(figure, 'stopped');
    };
    loader.src = gif;
}

function stop(figure) {
    setState(figure, 'stopped');
    figure.querySelector('img').src = posterOf(figure.dataset.gif);
}

function showMedia(figure) {
    const img = figure.querySelector('img');
    if (figure.dataset.image) {
        if (!img.getAttribute('src')) img.src = figure.dataset.image;
        return;
    }
    if (figure.dataset.visible) return;
    figure.dataset.visible = 'true';
    stop(figure);
    if (!reducedMotion?.matches) play(figure);
}

function hideMedia(figure) {
    if (!figure.dataset.gif || !figure.dataset.visible) return;
    delete figure.dataset.visible;
    stop(figure);
}

function syncSection(section) {
    const visible = guideOpen && !section.hidden;
    section.querySelectorAll('.guide-media').forEach(figure => (visible ? showMedia(figure) : hideMedia(figure)));
}

// Vista en grande: muestra lo mismo que la figura, en movimiento o detenido
function openZoom(figure) {
    const gif = figure.dataset.gif;
    const source = figure.dataset.image || (figure.dataset.state === 'stopped' ? posterOf(gif) : gif);
    const caption = figure.querySelector('figcaption')?.textContent.trim() ?? '';
    const image = $('guideZoomImage');
    image.src = source;
    image.alt = caption;
    $('guideZoomCaption').textContent = caption;
    $('guideZoom').showModal();
}

// Los botones van debajo de la imagen para no tapar lo que muestra la animación.
// Sobre la imagen detenida solo queda un ícono de reproducir: un clic en ella la reproduce,
// y en movimiento, la amplía
function prepareMedia(figure) {
    const frame = figure.querySelector('.guide-media-frame');
    const bar = el('div', 'guide-media-bar');
    frame.after(bar);
    if (figure.dataset.gif) {
        const cue = frame.appendChild(el('span', 'guide-media-cue'));
        cue.setAttribute('aria-hidden', 'true');
        cue.appendChild(el('i', 'bi bi-play-fill'));
        const toggle = bar.appendChild(iconButton('guide-media-toggle', 'bi-play-fill', 'Reproducir'));
        toggle.addEventListener('click', () => (figure.dataset.state === 'stopped' ? play(figure) : stop(figure)));
        setState(figure, 'stopped');
    }
    const zoom = bar.appendChild(iconButton('guide-media-zoom', 'bi-arrows-angle-expand', 'Ampliar'));
    zoom.addEventListener('click', () => openZoom(figure));
    frame.querySelector('img').addEventListener('click', () => (figure.dataset.state === 'stopped' ? play(figure) : openZoom(figure)));
}

function initZoom() {
    const dialog = $('guideZoom');
    $('guideZoomClose').addEventListener('click', () => dialog.close());
    // Un clic en el fondo oscuro la cierra
    dialog.addEventListener('click', event => {
        if (event.target === dialog) dialog.close();
    });
    // Esc cierra solo la vista en grande, no la guía
    dialog.addEventListener('keydown', event => {
        if (event.key === 'Escape') event.stopPropagation();
    });
    dialog.addEventListener('close', () => $('guideZoomImage').removeAttribute('src'));
}

// Anterior y Siguiente llevan a las secciones vecinas; en la primera y la última, falta uno
function setPagerLink(link, section) {
    link.hidden = !section;
    if (!section) return;
    link.setAttribute('href', `#${section.id}`);
    link.querySelector('strong').textContent = titleOf(section);
}

// En el celular el índice es una fila que se desplaza de lado: deja a la vista la sección actual
function revealCurrentLink() {
    const link = nav().querySelector('[aria-current]');
    if (!link) return;
    const box = nav().getBoundingClientRect();
    const item = link.getBoundingClientRect();
    if (item.left < box.left || item.right > box.right) nav().scrollLeft += item.left - box.left - 16;
    if (item.top < box.top || item.bottom > box.bottom) nav().scrollTop += item.top - box.top - 16;
}

function showSection(section) {
    const list = sections();
    list.forEach(item => { item.hidden = item !== section; });
    nav().querySelectorAll('a').forEach(link => {
        if (link.getAttribute('href') === `#${section.id}`) link.setAttribute('aria-current', 'true');
        else link.removeAttribute('aria-current');
    });
    const index = list.indexOf(section);
    setPagerLink($('guidePrev'), list[index - 1]);
    setPagerLink($('guideNext'), list[index + 1]);
    list.forEach(syncSection);
    revealCurrentLink();
}

// Desplaza la sección hasta un elemento, con un poco de aire arriba, o al principio si no hay ninguno
function scrollToElement(target) {
    const scroller = content();
    scroller.scrollTop = target
        ? scroller.scrollTop + target.getBoundingClientRect().top - scroller.getBoundingClientRect().top - 12
        : 0;
}

// Muestra la sección del destino y lleva hasta él. El índice deja el foco donde está, para seguir
// recorriéndolo; los demás enlaces lo pasan al destino
function goTo(id, moveFocus) {
    const target = document.getElementById(id);
    const section = target?.closest('.guide-step');
    if (!section) return;
    if (section.hidden) showSection(section);
    scrollToElement(target === section ? null : target);
    if (!moveFocus) return;
    const focusable = target === section ? section.querySelector('.guide-step-title') : target;
    if (!focusable.matches('a, button')) focusable.tabIndex = -1;
    focusable.focus({ preventScroll: true });
}

function openHelp() {
    const current = guide().querySelector(`.guide-step[data-step="${state.step}"]`) ?? sections()[0];
    showSection(current);
    const stepLink = nav().querySelector(`a[data-step="${state.step}"]`);
    if (stepLink) stepLink.append(here);
    else here.remove();
    // Bootstrap lleva arriba el .modal-body al abrir; mientras la guía está cerrada, no se puede
    bootstrap.Modal.getOrCreateInstance(guide()).show();
}

export function initHelp() {
    $('helpButton').addEventListener('click', openHelp);
    guide().querySelectorAll('.guide-media').forEach(prepareMedia);
    initZoom();

    guide().addEventListener('show.bs.modal', () => {
        guideOpen = true;
        sections().forEach(syncSection);
    });
    guide().addEventListener('shown.bs.modal', revealCurrentLink);
    guide().addEventListener('hidden.bs.modal', () => {
        guideOpen = false;
        sections().forEach(syncSection);
        $('helpButton').focus({ preventScroll: true });
    });

    guide().addEventListener('click', event => {
        const link = event.target.closest('a[href^="#guia-"]');
        if (!link) return;
        event.preventDefault();
        goTo(link.getAttribute('href').slice(1), !link.closest('.guide-nav'));
    });
}
