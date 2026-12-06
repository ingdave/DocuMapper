// Movimiento de la barra lateral, con GSAP (shared/motion.js):
// - el círculo del paso actual brinca cada cierto tiempo, para recordar dónde estás;
// - al pasar el puntero o llegar con el teclado: el círculo de cada paso se anima (cinco
//   animaciones que se turnan), el ícono de modo oscuro / modo claro brinca dando una vuelta,
//   el libro de «Guía de uso» se abre y se cierra, y el escudo de «Política de privacidad» se balancea.
// Sin GSAP o con «reducir movimiento» no pasa nada: la barra se ve y funciona igual.
import { motion, hop } from '../shared/motion.js';

// Segundos entre un brinco del paso actual y el siguiente, y antes del primero
const HOP_EVERY = 7;
const HOP_FIRST = 4;

// Brinco del círculo del paso actual. No brinca si la pestaña está oculta, si hay una tarea
// en curso (el área del paso está ocupada) o si el puntero está sobre la barra lateral
function hopCurrentStep() {
    const mark = document.querySelector('.step-link[aria-current] .step-mark');
    const isBusy = document.hidden
        || document.getElementById('stage')?.getAttribute('aria-busy') === 'true'
        || document.querySelector('.sidebar')?.matches(':hover');
    if (mark && !isBusy) hop(mark, 6);
    // Se vuelve a programar siempre: si ahora no tocaba, lo intenta después
    globalThis.gsap?.delayedCall(HOP_EVERY, hopCurrentStep);
}

// ===== Animaciones de los círculos de los pasos =====
// Todas terminan con el círculo en su estado de CSS. Cada una fija su punto de giro al empezar,
// porque GSAP conserva el que dejó la anterior (el brinco y la moneda giran desde abajo)
const settle = (gsap, mark, origin = '50% 50%') => gsap
    .timeline({ onComplete: () => gsap.set(mark, { clearProps: 'transform' }) })
    .set(mark, { transformOrigin: origin });

// Moneda: sube girando una vuelta sobre su eje vertical, como una moneda lanzada, y cae con un rebote
function flipCoin(gsap, mark) {
    settle(gsap, mark, '50% 100%')
        .set(mark, { transformPerspective: 200 })
        .to(mark, { y: -6, rotationY: 180, duration: .22, ease: 'power2.out' })
        .to(mark, { y: 0, rotationY: 360, duration: .22, ease: 'power2.in' })
        .to(mark, { scaleX: 1.12, scaleY: .88, duration: .08, ease: 'power1.out' })
        .to(mark, { scaleX: 1, scaleY: 1, duration: .45, ease: 'elastic.out(1, .4)' });
}

// Latido: crece y se encoge dos veces, como un corazón
function heartbeat(gsap, mark) {
    settle(gsap, mark)
        .to(mark, { scale: 1.25, duration: .12, ease: 'power2.out' })
        .to(mark, { scale: .95, duration: .12, ease: 'power2.in' })
        .to(mark, { scale: 1.15, duration: .1, ease: 'power2.out' })
        .to(mark, { scale: 1, duration: .5, ease: 'elastic.out(1.1, .4)' });
}

// Trompo: da una vuelta completa sobre sí mismo, se pasa un poco y regresa
function spinTop(gsap, mark) {
    settle(gsap, mark)
        .to(mark, { rotation: 360, duration: .7, ease: 'back.out(1.8)' })
        .to(mark, { scale: 1.15, duration: .2, ease: 'power2.out', yoyo: true, repeat: 1 }, 0);
}

// Sacudida: se mueve de lado a lado, como diciendo que no, cada vez menos, y se detiene
function shake(gsap, mark) {
    settle(gsap, mark)
        .to(mark, { x: -5, rotation: -8, duration: .07, ease: 'sine.out' })
        .to(mark, { x: 5, rotation: 8, duration: .09, ease: 'sine.inOut' })
        .to(mark, { x: -3, rotation: -5, duration: .09, ease: 'sine.inOut' })
        .to(mark, { x: 2, rotation: 3, duration: .09, ease: 'sine.inOut' })
        .to(mark, { x: 0, rotation: 0, duration: .3, ease: 'elastic.out(1, .4)' });
}

// Las cinco, en el orden en que se turnan. La primera es el mismo brinco del paso actual
const STEP_MOVES = [(gsap, mark) => hop(mark, 6), flipCoin, heartbeat, spinTop, shake];

// Cada círculo empieza con una animación distinta (el primero con la primera, el segundo con la
// segunda…) y pasa a la siguiente cada vez que se anima. Si ya se está moviendo, no empieza otra
function stepMover(start) {
    let next = start;
    return mark => {
        const gsap = motion();
        if (!gsap || gsap.isTweening(mark)) return;
        STEP_MOVES[next % STEP_MOVES.length](gsap, mark);
        next++;
    };
}

// Ícono del tema (luna o sol): brinca dando una vuelta en el aire y cae aplastándose un poco.
// Se mueve el contenedor de los dos íconos: theme-motion.js anima la luna y el sol por dentro
function twirlTheme(icon) {
    const gsap = motion();
    if (!gsap || gsap.isTweening(icon)) return;
    gsap.timeline({ defaults: { transformOrigin: '50% 50%' }, onComplete: () => gsap.set(icon, { clearProps: 'transform' }) })
        .to(icon, { y: -7, rotation: 180, scaleX: .9, scaleY: 1.1, duration: .22, ease: 'power2.out' })
        .to(icon, { y: 0, rotation: 360, scaleX: 1.15, scaleY: .85, duration: .2, ease: 'power2.in' })
        .to(icon, { scaleX: 1, scaleY: 1, duration: .5, ease: 'elastic.out(1.1, .35)' });
}

// Libro: se cierra hacia el lomo (se angosta) y se vuelve a abrir con un rebote, ladeándose un poco
function flipBook(icon) {
    const gsap = motion();
    if (!gsap || gsap.isTweening(icon)) return;
    gsap.timeline({ onComplete: () => gsap.set(icon, { clearProps: 'transform' }) })
        .to(icon, { scaleX: .15, rotation: -8, duration: .16, ease: 'power2.in', transformOrigin: '50% 50%' })
        .to(icon, { scaleX: 1, duration: .55, ease: 'elastic.out(1.1, .4)' })
        .to(icon, { rotation: 0, duration: .45, ease: 'back.out(3)' }, '<');
}

// Escudo: crece un poco y se balancea desde la punta de abajo, como un péndulo que se detiene
function swingShield(icon) {
    const gsap = motion();
    if (!gsap || gsap.isTweening(icon)) return;
    gsap.timeline({ defaults: { transformOrigin: '50% 100%' }, onComplete: () => gsap.set(icon, { clearProps: 'transform' }) })
        .to(icon, { scale: 1.18, rotation: -14, duration: .14, ease: 'power2.out' })
        .to(icon, { rotation: 11, duration: .14, ease: 'sine.inOut' })
        .to(icon, { rotation: -6, duration: .14, ease: 'sine.inOut' })
        .to(icon, { scale: 1, rotation: 0, duration: .5, ease: 'elastic.out(1, .4)' });
}

// Al pasar el puntero o al llegar con Tab (no al tocar: en celular el toque ya abre el enlace)
// iconSelector: lo que se anima dentro de target
function onEnter(target, animate, iconSelector = '.side-icon') {
    const icon = target?.querySelector(iconSelector);
    if (!icon) return;
    target.addEventListener('pointerenter', event => {
        if (event.pointerType !== 'touch') animate(icon);
    });
    target.addEventListener('focus', () => {
        if (target.matches(':focus-visible')) animate(icon);
    });
}

export function initSidebarMotion() {
    globalThis.gsap?.delayedCall(HOP_FIRST, hopCurrentStep);
    document.querySelectorAll('.step-link').forEach((link, index) => onEnter(link, stepMover(index), '.step-mark'));
    onEnter(document.getElementById('themeToggle'), twirlTheme, '.theme-icons');
    onEnter(document.getElementById('helpButton'), flipBook);
    onEnter(document.querySelector('.sidebar-foot a[href="privacidad.html"]'), swingShield);
}
