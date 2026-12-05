// Efectos de movimiento de los íconos, con GSAP (public/vendor/gsap, se carga antes que main.js).
// Si GSAP no cargó o la persona pidió reducir el movimiento, cada efecto no hace nada:
// la página se ve y funciona igual, solo sin la animación.

const reducedMotion = globalThis.matchMedia?.('(prefers-reduced-motion: reduce)');

// Con GSAP, <html class="gsap">: el CSS apaga las animaciones que GSAP reemplaza
if (globalThis.gsap) globalThis.document?.documentElement.classList.add('gsap');

// GSAP listo para usar, o null si no hay que animar
export function motion() {
    const gsap = globalThis.gsap;
    if (!gsap || reducedMotion?.matches) return null;
    return gsap;
}

// Si un efecto empieza antes de que termine el anterior, el nuevo lo reemplaza
// y el elemento vuelve a su estilo de CSS al terminar
const own = { overwrite: true, clearProps: 'transform' };

// Aparece creciendo con un rebote: para un ícono que acaba de cambiar
// origin: punto desde el que crece (un texto, desde la izquierda: 'left center')
export function pop(element, { from = .4, rotation = -25, origin = '50% 50%' } = {}) {
    const gsap = motion();
    if (!gsap || !element) return;
    gsap.fromTo(element, { scale: from, rotation, opacity: 0, transformOrigin: origin }, {
        scale: 1, rotation: 0, opacity: 1, duration: .55, ease: 'back.out(2.6)', ...own, clearProps: 'transform,opacity'
    });
}

// Brinca: sube, cae aplastándose un poco y se recupera como gelatina
export function hop(element, height = 8) {
    const gsap = motion();
    if (!gsap || !element) return;
    gsap.timeline({ defaults: { overwrite: 'auto' }, onComplete: () => gsap.set(element, { clearProps: 'transform' }) })
        .to(element, { y: -height, scaleX: .9, scaleY: 1.12, duration: .18, ease: 'power2.out', transformOrigin: '50% 100%' })
        .to(element, { y: 0, scaleX: 1.15, scaleY: .85, duration: .16, ease: 'power2.in' })
        .to(element, { scaleX: 1, scaleY: 1, duration: .5, ease: 'elastic.out(1.1, .35)' });
}

// Se deforma como gelatina en su lugar, sin moverse: para confirmar una acción
export function jelly(element, strength = .08) {
    const gsap = motion();
    if (!gsap || !element) return;
    gsap.timeline({ defaults: { overwrite: 'auto' }, onComplete: () => gsap.set(element, { clearProps: 'transform' }) })
        .to(element, { scaleX: 1 + strength, scaleY: 1 - strength, duration: .12, ease: 'power1.out' })
        .to(element, { scaleX: 1, scaleY: 1, duration: .6, ease: 'elastic.out(1.2, .3)' });
}

// Entrada escalonada de una lista: cada elemento sube y aparece un poco después del anterior.
// Solo los primeros (los que se ven); el resto aparece sin animación
export function enterList(elements, limit = 24) {
    const gsap = motion();
    const items = [...elements].slice(0, limit);
    if (!gsap || !items.length) return;
    gsap.fromTo(items, { y: 14, opacity: 0 }, {
        y: 0, opacity: 1, duration: .4, ease: 'power3.out', stagger: .035, ...own, clearProps: 'transform,opacity'
    });
}
