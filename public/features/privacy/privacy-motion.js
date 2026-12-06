// Movimiento de los íconos del aviso de privacidad, con GSAP y MorphSVG (shared/motion.js).
// Cada ícono cuenta su punto:
// - equipo: el portátil se vuelve celular, luego tableta y vuelve a ser portátil;
// - PDF: se va deslizándose y desvaneciéndose, como si viajara a convertirse, y regresa con su marca;
// - organización: el edificio se vuelve dos edificios, luego tres, luego una base de datos y vuelve;
// - ojo: la raya se recoge, el ojo parpadea dos veces y la raya lo vuelve a tachar;
// - derechos: la insignia de la persona pasa del visto bueno a un engranaje (actualizar o rectificar),
//   luego a un menos (suprimir) y vuelve al visto bueno.
// Se animan al abrir el aviso, uno tras otro, y cada uno al pasar el puntero por su punto.
// Empiezan y terminan en el ícono del HTML: sin GSAP, sin MorphSVG o con «reducir movimiento», quedan quietos.
import { motion } from '../../shared/motion.js';

// ===== Trazos a los que se transforman (Bootstrap Icons, en su cuadrícula de 16) =====

// Celular y tableta (bi-phone, bi-tablet), con su botón en el mismo trazo
const PHONE = 'M11 1a1 1 0 0 1 1 1v12a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V2a1 1 0 0 1 1-1zM5 0a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h6a2 2 0 0 0 2-2V2a2 2 0 0 0-2-2zM8 14a1 1 0 1 0 0-2 1 1 0 0 0 0 2';
const TABLET = 'M12 1a1 1 0 0 1 1 1v12a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V2a1 1 0 0 1 1-1zM4 0a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h8a2 2 0 0 0 2-2V2a2 2 0 0 0-2-2zM8 14a1 1 0 1 0 0-2 1 1 0 0 0 0 2';

// Edificios con el mismo grosor de línea que bi-building: contorno de 1, esquinas redondeadas
// por fuera y ventanas de 1.5. Se dibujan con el relleno par-impar (fill-rule="evenodd")
const rounded = (x, y, w, h, r) => `M${x + r} ${y}h${w - 2 * r}a${r} ${r} 0 0 1 ${r} ${r}v${h - 2 * r}a${r} ${r} 0 0 1 -${r} ${r}h-${w - 2 * r}a${r} ${r} 0 0 1 -${r} -${r}v-${h - 2 * r}a${r} ${r} 0 0 1 ${r} -${r}z`;
// columns y floors: dónde empieza cada columna y cada piso de ventanas
function tower(x, y, w, h, columns, floors) {
    const wall = rounded(x, y, w, h, 1) + `M${x + 1} ${y + 1}h${w - 2}v${h - 2}h-${w - 2}z`;
    return wall + columns.flatMap(column => floors.map(floor => rounded(column, floor, 1.5, 1.5, .4))).join('');
}
// Cada edificio es un trazo aparte: así cada uno se deforma solo y sus ventanas no se cruzan con las de otro.
// Dos edificios: el primero se angosta a la izquierda y sale uno bajo a la derecha
const TWO_BUILDINGS = {
    first: tower(1, 0, 8, 16, [3, 5.5], [2, 4.5, 7, 9.5, 12]),
    right: tower(10, 6, 5, 10, [11.75], [7.75, 10.25, 12.75])
};
// Tres edificios: el primero pasa al centro y es el más alto, el de la derecha se achica
// y sale otro a la izquierda
const THREE_BUILDINGS = {
    first: tower(5.75, 0, 4.5, 16, [7.25], [1.75, 4.25, 6.75, 9.25, 11.75]),
    right: tower(11, 8, 4.5, 8, [12.5], [9.75, 12.25]),
    left: tower(.5, 5, 4.5, 11, [2], [6.75, 9.25, 11.75])
};
// Base de datos (bi-database)
const DATABASE = 'M4.318 2.687C5.234 2.271 6.536 2 8 2s2.766.27 3.682.687C12.644 3.125 13 3.627 13 4c0 .374-.356.875-1.318 1.313C10.766 5.729 9.464 6 8 6s-2.766-.27-3.682-.687C3.356 4.875 3 4.373 3 4c0-.374.356-.875 1.318-1.313M13 5.698V7c0 .374-.356.875-1.318 1.313C10.766 8.729 9.464 9 8 9s-2.766-.27-3.682-.687C3.356 7.875 3 7.373 3 7V5.698c.271.202.58.378.904.525C4.978 6.711 6.427 7 8 7s3.022-.289 4.096-.777A5 5 0 0 0 13 5.698M14 4c0-1.007-.875-1.755-1.904-2.223C11.022 1.289 9.573 1 8 1s-3.022.289-4.096.777C2.875 2.245 2 2.993 2 4v9c0 1.007.875 1.755 1.904 2.223C4.978 15.71 6.427 16 8 16s3.022-.289 4.096-.777C13.125 14.755 14 14.007 14 13zm-1 4.698V10c0 .374-.356.875-1.318 1.313C10.766 11.729 9.464 12 8 12s-2.766-.27-3.682-.687C3.356 10.875 3 10.373 3 10V8.698c.271.202.58.378.904.525C4.978 9.71 6.427 10 8 10s3.022-.289 4.096-.777A5 5 0 0 0 13 8.698m0 3V13c0 .374-.356.875-1.318 1.313C10.766 14.729 9.464 15 8 15s-2.766-.27-3.682-.687C3.356 13.875 3 13.373 3 13v-1.302c.271.202.58.378.904.525C4.978 12.71 6.427 13 8 13s3.022-.289 4.096-.777c.324-.147.633-.323.904-.525';

// Ojo cerrado: solo queda la mitad de abajo del contorno de bi-eye, como un párpado
const CLOSED_EYE = 'M0 8s3 5.5 8 5.5S16 8 16 8h-1.172q-.086.13-.195.288c-.335.48-.83 1.12-1.465 1.755C11.879 11.332 10.119 12.5 8 12.5s-3.879-1.168-5.168-2.457A13 13 0 0 1 1.172 8z';

// Insignias de la persona: engranaje (bi-person-gear) y menos (bi-person-dash)
const GEAR = 'M11.886 9.46c.18-.613 1.048-.613 1.229 0l.043.148a.64.64 0 0 0 .921.382l.136-.074c.561-.306 1.175.308.87.869l-.075.136a.64.64 0 0 0 .382.92l.149.045c.612.18.612 1.048 0 1.229l-.15.043a.64.64 0 0 0-.38.921l.074.136c.305.561-.309 1.175-.87.87l-.136-.075a.64.64 0 0 0-.92.382l-.045.149c-.18.612-1.048.612-1.229 0l-.043-.15a.64.64 0 0 0-.921-.38l-.136.074c-.561.305-1.175-.309-.87-.87l.075-.136a.64.64 0 0 0-.382-.92l-.148-.045c-.613-.18-.613-1.048 0-1.229l.148-.043a.64.64 0 0 0 .382-.921l-.074-.136c-.306-.561.308-1.175.869-.87l.136.075a.64.64 0 0 0 .92-.382zM14 12.5a1.5 1.5 0 1 0-3 0 1.5 1.5 0 0 0 3 0';
const DASH = 'M12.5 16a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7M11 12h3a.5.5 0 0 1 0 1h-3a.5.5 0 0 1 0-1';

// Segundos entre el comienzo de un ícono y el del siguiente al abrir el aviso
const INTRO_EVERY = .15;

// ===== Animaciones =====
// Cada una recibe GSAP, el ícono y sus trazos quietos (para volver a ellos), y devuelve su línea de tiempo

// Portátil → celular → tableta → portátil
function devices(gsap, icon, shapes) {
    const device = icon.querySelector('.pi-device');
    return gsap.timeline({ defaults: { duration: .45, ease: 'back.inOut(1.4)' } })
        .to(device, { morphSVG: PHONE })
        .to(device, { morphSVG: TABLET }, '+=.3')
        .to(device, { morphSVG: shapes.get(device), ease: 'back.out(1.6)' }, '+=.3');
}

// Se va hacia la derecha inclinándose y desvaneciéndose, regresa y su marca de PDF aparece con un rebote.
// Se corre menos que el espacio que lo separa del texto, para no pasar por encima del párrafo
function pdf(gsap, icon) {
    const mark = icon.querySelector('.pi-pdf-mark');
    return gsap.timeline()
        .to(icon, { x: 14, skewX: -12, opacity: 0, duration: .3, ease: 'power2.in' })
        .set(mark, { scale: 0, svgOrigin: '8 10.5' })
        .fromTo(icon, { x: 14, skewX: 12 }, { x: 0, skewX: 0, opacity: 1, duration: .55, ease: 'back.out(1.7)' }, '+=.25')
        .to(mark, { scale: 1, svgOrigin: '8 10.5', duration: .45, ease: 'back.out(3)' }, '-=.2');
}

// Un edificio → dos → tres → base de datos → un edificio. Los edificios nuevos salen del suelo;
// para la base de datos, los de los lados se juntan en el del centro, que se vuelve la base de datos
function organization(gsap, icon, shapes) {
    const first = icon.querySelector('.pi-org');
    const [right, left] = icon.querySelectorAll('.pi-org-more');
    const rise = { scaleY: 1, duration: .5, ease: 'back.out(1.6)' };
    return gsap.timeline({ defaults: { duration: .45, ease: 'power2.inOut' } })
        .to(first, { morphSVG: TWO_BUILDINGS.first })
        .set(right, { attr: { d: TWO_BUILDINGS.right }, scaleY: 0, svgOrigin: '12.5 16' }, 0)
        .to(right, rise, .1)
        .addLabel('three', '+=.3')
        .to(first, { morphSVG: THREE_BUILDINGS.first }, 'three')
        .to(right, { morphSVG: THREE_BUILDINGS.right }, 'three')
        .set(left, { attr: { d: THREE_BUILDINGS.left }, scaleY: 0, svgOrigin: '2.75 16' }, 'three')
        .to(left, rise, 'three+=.1')
        .addLabel('data', '+=.35')
        .to([left, right], { scale: .4, opacity: 0, svgOrigin: '8 9', duration: .35, ease: 'power2.in' }, 'data')
        .to(first, { morphSVG: DATABASE, ease: 'back.out(1.4)' }, 'data')
        .to(first, { morphSVG: shapes.get(first), ease: 'back.out(1.4)' }, '+=.6');
}

// La raya se recoge hacia su punta de arriba, el ojo parpadea dos veces y la raya lo vuelve a tachar
function eye(gsap, icon, shapes) {
    const lid = icon.querySelector('.pi-eye-lid');
    const iris = icon.querySelector('.pi-eye-iris');
    // La raya y el hueco que abre la máscara a su alrededor se recogen juntos
    const slash = icon.querySelectorAll('.pi-eye-slash, .pi-eye-cut');
    // Al cerrarse, el párpado de arriba baja hasta el de abajo y el iris se aplana con él
    const blink = () => gsap.timeline()
        .to(lid, { morphSVG: CLOSED_EYE, duration: .12, ease: 'power2.in' })
        .to(iris, { scaleY: 0, svgOrigin: '8 11', duration: .12, ease: 'power2.in' }, '<')
        .to(lid, { morphSVG: shapes.get(lid), duration: .2, ease: 'power2.out' }, '+=.06')
        .to(iris, { scaleY: 1, svgOrigin: '8 11', duration: .2, ease: 'power2.out' }, '<');
    return gsap.timeline()
        .to(slash, { attr: { 'stroke-dashoffset': 1 }, duration: .3, ease: 'power2.in' })
        .add(blink(), '+=.1')
        .add(blink(), '+=.2')
        .to(slash, { attr: { 'stroke-dashoffset': 0 }, duration: .35, ease: 'power2.out' }, '+=.15');
}

// Visto bueno → engranaje que gira → menos → visto bueno. El engranaje y el menos se ven
// iguales a media vuelta: la insignia gira media vuelta al llegar al engranaje y la otra media al volver
function rights(gsap, icon, shapes) {
    const badge = icon.querySelector('.pi-badge');
    return gsap.timeline({ defaults: { svgOrigin: '12.5 12.5' } })
        .to(badge, { morphSVG: GEAR, rotation: 180, duration: .6, ease: 'power2.inOut' })
        .to(badge, { morphSVG: DASH, duration: .35, ease: 'power2.inOut' }, '+=.15')
        .to(badge, { morphSVG: shapes.get(badge), rotation: 360, duration: .6, ease: 'back.out(1.6)' }, '+=.3');
}

const MOVES = { devices, pdf, organization, eye, rights };

export function initPrivacyMotion() {
    const modal = document.getElementById('privacyModal');
    const icons = modal ? [...modal.querySelectorAll('.privacy-icon')] : [];
    const gsap = globalThis.gsap;
    if (!icons.length || !gsap || !globalThis.MorphSVGPlugin) return;
    gsap.registerPlugin(globalThis.MorphSVGPlugin);

    const players = icons.map(icon => {
        const build = MOVES[icon.dataset.move];
        const parts = [...icon.querySelectorAll('path')];
        // Trazos del ícono quieto: la animación termina en ellos (los que no tienen trazo, sin él)
        const shapes = new Map(parts.map(path => [path, path.getAttribute('d')]));
        let timeline = null;

        // Devuelve el ícono a su estado del HTML
        function cleanUp() {
            gsap.set([icon, ...parts], { clearProps: 'all' });
            parts.forEach(path => {
                const d = shapes.get(path);
                path.removeAttribute('transform');
                if (d) path.setAttribute('d', d);
                else path.removeAttribute('d');
            });
        }

        return {
            play() {
                const animate = motion();
                if (!animate || !build || timeline?.isActive()) return;
                timeline = build(animate, icon, shapes).eventCallback('onComplete', cleanUp);
            },
            // Termina de golpe la animación en curso
            finish() {
                timeline?.progress(1);
            }
        };
    });

    // Al abrir el aviso, uno tras otro. Al cerrarlo, todos quedan quietos
    let intro = null;
    modal.addEventListener('shown.bs.modal', () => {
        intro = gsap.timeline();
        players.forEach((player, index) => intro.call(player.play, null, index * INTRO_EVERY));
    });
    modal.addEventListener('hide.bs.modal', () => {
        intro?.kill();
        players.forEach(player => player.finish());
    });

    // Al pasar el puntero por un punto (no al tocar: en celular ya se animan al abrir el aviso)
    icons.forEach((icon, index) => icon.closest('li')?.addEventListener('pointerenter', event => {
        if (event.pointerType !== 'touch') players[index].play();
    }));
}
