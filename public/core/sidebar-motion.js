// Movimiento de la barra lateral, con GSAP (shared/motion.js):
// - el círculo del paso actual brinca cada cierto tiempo, para recordar dónde estás;
// - el libro de «Guía de uso» se abre y se cierra, y el escudo de «Política de privacidad»
//   se balancea, al pasar el puntero o llegar con el teclado.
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
function onEnter(target, animate) {
    const icon = target?.querySelector('.side-icon');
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
    onEnter(document.getElementById('helpButton'), flipBook);
    onEnter(document.querySelector('.sidebar-foot a[href="privacidad.html"]'), swingShield);
}
