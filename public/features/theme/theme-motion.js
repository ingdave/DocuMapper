// Animación del botón de tema de la barra lateral, con GSAP y MorphSVG:
// - a oscuro: la luna se deforma hasta ser el centro del sol y los rayos salen girando, uno tras otro;
// - a claro: los rayos se recogen y el centro del sol se deforma de vuelta en luna.
// Además, en modo claro la luna brinca y se balancea cada cierto tiempo, para invitar al modo oscuro.
// theme.js cambia el tema; aquí solo se anima el cambio. Sin GSAP, sin MorphSVG o con
// «reducir movimiento», quedan las transiciones de CSS (theme.css).
import { motion } from '../../shared/motion.js';

// El centro del sol (círculo de radio 4.5) dibujado como trazo, para poder deformarlo
const SUN_CORE = 'M12 7.5a4.5 4.5 0 1 1 0 9a4.5 4.5 0 1 1 0-9Z';

// Segundos entre un brinco de la luna y el siguiente, y antes del primero
const TEASE_EVERY = 6;
const TEASE_FIRST = 3;

export function initThemeMotion() {
    const button = document.getElementById('themeToggle');
    const moon = button?.querySelector('.icon-moon');
    const sun = button?.querySelector('.icon-sun');
    const moonPath = moon?.querySelector('path');
    const rays = sun ? [...sun.querySelectorAll('.sun-rays path')] : [];
    if (!moonPath || !rays.length) return;

    const MOON = moonPath.getAttribute('d');
    const root = document.documentElement;
    let theme = root.dataset.theme;
    let timeline = null;

    // Devuelve todo a su estado de CSS (theme.css decide qué ícono se ve)
    function cleanUp() {
        const gsap = motion() || globalThis.gsap;
        gsap?.set([moon, sun, ...rays], { clearProps: 'all' });
        gsap?.set(moonPath, { clearProps: 'fillOpacity' });
        rays.forEach(ray => ray.removeAttribute('transform'));
        moonPath.setAttribute('d', MOON);
        button.classList.remove('theme-morphing');
    }

    function animate(toDark) {
        const gsap = motion();
        if (!gsap || !globalThis.MorphSVGPlugin) return;
        // Si el anterior (o un brinco de la luna) no terminó, se completa de golpe antes de empezar el nuevo
        timeline?.progress(1);
        teaser?.progress(1);

        // Mientras dura, GSAP manda: sin las transiciones de CSS
        button.classList.add('theme-morphing');
        const shown = { opacity: 1, rotation: 0, scale: 1 };
        const hidden = { opacity: 0 };

        timeline = gsap.timeline({ onComplete: cleanUp });
        if (toDark) {
            gsap.set(moon, shown);
            gsap.set(sun, hidden);
            timeline
                // La luna es sólida y el centro del sol solo un trazo: el relleno se desvanece al deformarse
                .to(moonPath, { morphSVG: SUN_CORE, fillOpacity: 0, duration: .35, ease: 'power2.inOut' })
                .set(moon, hidden)
                .set(sun, shown)
                .fromTo(rays, { scale: 0, svgOrigin: '12 12' }, {
                    scale: 1, svgOrigin: '12 12', duration: .45, ease: 'back.out(3)', stagger: .03
                })
                .fromTo(sun, { rotation: -60 }, { rotation: 0, duration: .7, ease: 'elastic.out(1, .45)' }, '<');
        } else {
            gsap.set(sun, shown);
            gsap.set(moon, hidden);
            timeline
                .to(rays, { scale: 0, svgOrigin: '12 12', duration: .2, ease: 'power2.in', stagger: { each: .02, from: 'end' } })
                .to(sun, { rotation: 45, duration: .3, ease: 'power2.in' }, '<')
                .set(sun, hidden)
                .set(moonPath, { attr: { d: SUN_CORE }, fillOpacity: 0 })
                .set(moon, shown)
                .to(moonPath, { morphSVG: MOON, duration: .55, ease: 'back.out(2)' })
                .to(moonPath, { fillOpacity: 1, duration: .35, ease: 'power1.out' }, '<')
                .fromTo(moon, { rotation: 40 }, { rotation: 0, duration: .6, ease: 'elastic.out(1, .5)' }, '<');
        }
    }

    // Brinco de la luna: sube estirándose, cae aplastada, se balancea como un columpio y queda quieta
    let teaser = null;
    function tease() {
        const gsap = motion();
        const isBusy = timeline?.isActive() || document.hidden || button.matches(':hover, :focus-visible');
        if (gsap && theme !== 'dark' && !isBusy) {
            teaser = gsap.timeline({ onComplete: () => gsap.set(moon, { clearProps: 'transform' }) })
                .set(moon, { transformOrigin: '50% 100%' })
                .to(moon, { y: -6, scaleX: .85, scaleY: 1.15, rotation: -18, duration: .22, ease: 'power2.out' })
                .to(moon, { y: 0, scaleX: 1.2, scaleY: .8, rotation: 0, duration: .18, ease: 'power2.in' })
                .to(moon, { scaleX: 1, scaleY: 1, duration: .5, ease: 'elastic.out(1.2, .35)' })
                .to(moon, { rotation: 14, duration: .16, ease: 'sine.inOut' }, '<')
                .to(moon, { rotation: -8, duration: .16, ease: 'sine.inOut' })
                .to(moon, { rotation: 0, duration: .4, ease: 'elastic.out(1, .4)' });
        }
        // Se vuelve a programar siempre: si ahora no tocaba (oscuro, pestaña oculta, puntero encima), lo intenta después
        globalThis.gsap?.delayedCall(TEASE_EVERY, tease);
    }
    globalThis.gsap?.delayedCall(TEASE_FIRST, tease);

    // theme.js cambia data-theme al hacer clic o cuando cambia el tema del sistema
    new MutationObserver(() => {
        const next = root.dataset.theme;
        if (next === theme) return;
        theme = next;
        animate(next === 'dark');
    }).observe(root, { attributes: true, attributeFilter: ['data-theme'] });
}
