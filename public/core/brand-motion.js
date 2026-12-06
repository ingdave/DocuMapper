// Animación del logo de la barra lateral, con GSAP y MorphSVG (shared/motion.js):
// 1. las hojas de Excel y Word se recogen hacia la costura que las une, la flecha se vuelve
//    un destello y las letras del nombre son absorbidas hacia ese mismo punto;
// 2. los íconos toman impulso hacia afuera y chocan en la costura;
// 3. el choque lanza las letras: salen disparadas girando, vuelan en arco y caen rebotando en su lugar;
// 4. pegados, los íconos giran juntos una vuelta y se despliegan: las hojas crecen desde el choque
//    (MorphSVG deforma su silueta) y el destello se estira hasta ser la flecha.
// Pasa al abrir la página y al pasar el puntero por el logo. Empieza y termina en el logo
// completo: sin GSAP, sin MorphSVG o con «reducir movimiento», el logo y el nombre quedan quietos.
import { motion } from '../shared/motion.js';

// Costura entre la hoja de Excel y la de Word, en unidades del dibujo: ahí chocan y giran
const SEAM_X = 714;
const SEAM_Y = 492;
const SEAM = `${SEAM_X} ${SEAM_Y}`;

// Media semilla a cada lado de la costura: las hojas se recogen en ella y vuelven a crecer desde ella
const seed = side => `M${SEAM_X} ${SEAM_Y - 2}A2 2 0 0 ${side} ${SEAM_X} ${SEAM_Y + 2}Z`;
const EXCEL_SEED = seed(0);
const WORD_SEED = seed(1);

// Destello de cuatro puntas, centrado en la costura: de él sale la flecha
const SPARK = 'M714 392L738 468L814 492L738 516L714 592L690 516L614 492L690 468Z';

// Cuánto se corre cada ícono para tocar la costura (Excel termina en x 475 y Word empieza en 907)
const EXCEL_TO_SEAM = 239;
const WORD_TO_SEAM = -193;

// Segundos entre una letra y la siguiente al absorberlas y al lanzarlas
const PULL_EVERY = .025;
const THROW_EVERY = .02;

// Parte el nombre en letras para lanzarlas de a una. Los lectores de pantalla leen el nombre
// completo en un texto oculto; las letras animadas se les ocultan
function splitName(name) {
    const text = name.textContent.trim();
    const readable = document.createElement('span');
    readable.className = 'visually-hidden';
    readable.textContent = text;

    const letters = [...text].map(char => {
        const letter = document.createElement('span');
        letter.textContent = char;
        return letter;
    });
    const shown = document.createElement('span');
    shown.setAttribute('aria-hidden', 'true');
    shown.append(...letters);

    name.replaceChildren(readable, shown);
    return letters;
}

export function initBrandMotion() {
    const brand = document.querySelector('.brand');
    const logo = brand?.querySelector('.brand-logo');
    const name = brand?.querySelector('.brand-name');
    const gsap = globalThis.gsap;
    if (!logo || !name || !gsap || !globalThis.MorphSVGPlugin) return;
    gsap.registerPlugin(globalThis.MorphSVGPlugin);

    const spin = logo.querySelector('.logo-spin');
    const excel = logo.querySelector('.logo-excel');
    const word = logo.querySelector('.logo-word');
    const excelShape = logo.querySelector('.logo-excel-shape');
    const wordShape = logo.querySelector('.logo-word-shape');
    const depth = logo.querySelector('.logo-excel-depth');
    const arrow = logo.querySelector('.logo-arrow');
    // Trazos del logo completo: la animación termina en ellos
    const shapes = new Map([excelShape, wordShape, arrow].map(path => [path, path.getAttribute('d')]));
    const letters = splitName(name);
    let timeline = null;

    // Devuelve el logo y el nombre a su estado de la página
    function cleanUp() {
        const moved = [spin, excel, word, arrow];
        gsap.set([...moved, depth, name, ...letters], { clearProps: 'all' });
        moved.forEach(element => element.removeAttribute('transform'));
        shapes.forEach((d, path) => path.setAttribute('d', d));
    }

    // Distancia, en píxeles, del centro de cada letra quieta al punto del choque
    function lettersToSeam() {
        const seam = new DOMPoint(SEAM_X, SEAM_Y).matrixTransform(logo.getScreenCTM());
        return letters.map(letter => {
            const box = letter.getBoundingClientRect();
            return { x: seam.x - (box.left + box.width / 2), y: seam.y - (box.top + box.height / 2) };
        });
    }

    function play() {
        const animate = motion();
        if (!animate || timeline?.isActive()) return;

        // Mientras dura, las letras pueden moverse y girar (en línea no aceptan transformaciones)
        // y salir del recuadro del nombre, que normalmente recorta con «…»
        animate.set(name, { overflow: 'visible' });
        animate.set(letters, { display: 'inline-block' });
        const toSeam = lettersToSeam();
        const tumble = () => animate.utils.random([-1, 1]) * animate.utils.random(90, 200);

        timeline = animate.timeline({ onComplete: cleanUp })
            // 1. Hojas, flecha y letras se recogen hacia la costura
            .to(excelShape, { morphSVG: EXCEL_SEED, duration: .45, ease: 'power2.in' }, 0)
            .to(wordShape, { morphSVG: WORD_SEED, duration: .45, ease: 'power2.in' }, 0)
            .to(depth, { opacity: 0, duration: .2 }, 0)
            .to(arrow, { morphSVG: SPARK, duration: .3, ease: 'power2.in' }, 0)
            .to(arrow, { scale: 0, svgOrigin: SEAM, duration: .15, ease: 'power2.in' }, '>')
            .to(letters, {
                x: index => toSeam[index].x, y: index => toSeam[index].y, rotation: tumble, scale: .2, opacity: 0,
                duration: .35, ease: 'power2.in', stagger: PULL_EVERY
            }, 0)
            // 2. Los íconos toman impulso hacia afuera y se lanzan contra la costura
            .to(excel, { x: -40, rotation: -12, transformOrigin: '50% 50%', duration: .3, ease: 'power2.out' }, .2)
            .to(word, { x: 40, rotation: 12, transformOrigin: '50% 50%', duration: .3, ease: 'power2.out' }, .2)
            .to(excel, { x: EXCEL_TO_SEAM, rotation: 0, duration: .3, ease: 'power3.in' }, .5)
            .to(word, { x: WORD_TO_SEAM, rotation: 0, duration: .3, ease: 'power3.in' }, .5)
            // Choque: se aplastan uno contra otro y salta el destello
            .addLabel('crash', .8)
            .to(excel, { scaleX: .8, scaleY: 1.1, transformOrigin: '100% 50%', duration: .08, ease: 'power2.out' }, 'crash')
            .to(word, { scaleX: .8, scaleY: 1.1, transformOrigin: '0% 50%', duration: .08, ease: 'power2.out' }, 'crash')
            .to(arrow, { scale: 1, svgOrigin: SEAM, duration: .25, ease: 'back.out(3)' }, 'crash')
            // 3. El choque lanza las letras: salen disparadas y frenan al llegar a su lugar mientras suben
            //    en arco (las de más lejos, más alto) y caen rebotando; en el vuelo dejan de girar y
            //    recuperan su tamaño
            .addLabel('throw', 'crash+=.04')
            .to(letters, { x: 0, duration: .65, ease: 'power4.out', stagger: THROW_EVERY }, 'throw')
            .to(letters, { y: index => -(14 + index * 1.5), duration: .25, ease: 'power2.out', stagger: THROW_EVERY }, 'throw')
            .to(letters, { y: 0, duration: .45, ease: 'bounce.out', stagger: THROW_EVERY }, 'throw+=.25')
            .to(letters, { rotation: 0, duration: .7, ease: 'power3.out', stagger: THROW_EVERY }, 'throw')
            .to(letters, { scale: 1, duration: .4, ease: 'back.out(2)', stagger: THROW_EVERY }, 'throw')
            .to(letters, { opacity: 1, duration: .1, stagger: THROW_EVERY }, 'throw')
            // 4. Pegados, giran juntos una vuelta. Casi al final de la vuelta se despliegan: los íconos
            //    vuelven a su lugar, las hojas crecen desde el choque y el destello se estira hasta ser
            //    la flecha. Desplegarse después de girar evita que el logo abierto barra la barra lateral
            .to(spin, { rotation: 360, svgOrigin: SEAM, duration: .9, ease: 'power3.out' }, 'crash+=.06')
            .to([excel, word], { scaleX: 1, scaleY: 1, duration: .6, ease: 'elastic.out(1, .45)' }, 'crash+=.08')
            .addLabel('unfold', 'crash+=.45')
            .to([excel, word], { x: 0, duration: .8, ease: 'back.out(1.2)' }, 'unfold')
            .to(excelShape, { morphSVG: shapes.get(excelShape), duration: .8, ease: 'power3.out' }, 'unfold')
            .to(wordShape, { morphSVG: shapes.get(wordShape), duration: .8, ease: 'power3.out' }, 'unfold')
            .to(arrow, { morphSVG: shapes.get(arrow), duration: .7, ease: 'back.out(1.4)' }, 'unfold+=.1')
            .to(depth, { opacity: 1, duration: .4 }, 'unfold+=.5');
    }

    // Al pasar el puntero (no al tocar: en celular solo se ve al abrir la página)
    brand.addEventListener('pointerenter', event => {
        if (event.pointerType !== 'touch') play();
    });
    gsap.delayedCall(.3, play);
}
