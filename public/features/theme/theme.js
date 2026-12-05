// Modo claro u oscuro, y el botón que lo cambia: en la barra lateral (index.html)
// o flotante y arrastrable a una esquina (privacidad.html).
// Se carga en <head>, antes de pintar la página, para que no se vea un destello del otro tema.
(() => {
    const THEME_KEY = 'documapper-theme';
    const CORNER_KEY = 'documapper-theme-corner';
    const CORNERS = ['top-left', 'top-right', 'bottom-left', 'bottom-right'];
    const DEFAULT_CORNER = 'top-right';
    // Color de la barra del navegador en celular, igual a --canvas de cada tema
    const BAR_COLORS = { light: '#e7eeeb', dark: '#0f1513' };
    // Píxeles que debe moverse el puntero para que cuente como arrastre y no como clic
    const DRAG_THRESHOLD = 6;

    const root = document.documentElement;
    const systemDark = window.matchMedia('(prefers-color-scheme: dark)');
    const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)');

    // localStorage puede fallar (modo privado o datos bloqueados): la app sigue funcionando sin recordar
    function read(key) {
        try {
            return localStorage.getItem(key);
        } catch {
            return null;
        }
    }

    function save(key, value) {
        try {
            localStorage.setItem(key, value);
        } catch {}
    }

    function savedTheme() {
        const theme = read(THEME_KEY);
        return theme === 'dark' || theme === 'light' ? theme : null;
    }

    let button = null;

    function applyTheme(theme) {
        root.dataset.theme = theme;
        root.dataset.bsTheme = theme; // Bootstrap: guía, ventana de confirmación y campos
        document.querySelector('meta[name="theme-color"]')?.setAttribute('content', BAR_COLORS[theme]);
        if (!button) return;
        const isDark = theme === 'dark';
        button.setAttribute('aria-label', isDark ? 'Cambiar a modo claro' : 'Cambiar a modo oscuro');
        // En la barra lateral (index.html) el botón dice a qué modo cambia
        const label = document.getElementById('themeLabel');
        if (label) label.textContent = isDark ? 'Modo claro' : 'Modo oscuro';
        if (isFloating()) button.title = `${isDark ? 'Modo claro' : 'Modo oscuro'}. Arrástralo o usa las flechas para llevarlo a otra esquina.`;
    }

    // Solo el botón flotante (privacidad.html) se arrastra a otra esquina
    const isFloating = () => button.classList.contains('theme-toggle');

    function toggleTheme() {
        const next = root.dataset.theme === 'dark' ? 'light' : 'dark';
        save(THEME_KEY, next);
        applyTheme(next);
    }

    // Si la persona nunca eligió un tema, se usa el del sistema y se sigue sus cambios
    applyTheme(savedTheme() || (systemDark.matches ? 'dark' : 'light'));
    systemDark.addEventListener('change', event => {
        if (!savedTheme()) applyTheme(event.matches ? 'dark' : 'light');
    });

    const savedCorner = read(CORNER_KEY);
    root.dataset.toggleCorner = CORNERS.includes(savedCorner) ? savedCorner : DEFAULT_CORNER;

    // Lleva el botón a una esquina. Con animate, se desliza desde donde estaba.
    function moveToCorner(corner, animate) {
        const before = button.getBoundingClientRect();
        button.style.cssText = ''; // quita la posición que tenía mientras se arrastraba
        root.dataset.toggleCorner = corner;
        save(CORNER_KEY, corner);
        if (!animate || reducedMotion.matches) return;

        const after = button.getBoundingClientRect();
        button.animate(
            [{ transform: `translate(${before.left - after.left}px, ${before.top - after.top}px)` }, { transform: 'none' }],
            { duration: 280, easing: 'cubic-bezier(.2, .7, .2, 1)' }
        );
    }

    function setUpButton() {
        button = document.getElementById('themeToggle');
        if (!button) return;
        applyTheme(root.dataset.theme);
        if (!isFloating()) {
            button.addEventListener('click', toggleTheme);
            return;
        }

        let drag = null;
        // El navegador dispara un clic al soltar un arrastre: ese clic no debe cambiar el tema
        let ignoreClicksUntil = 0;

        button.addEventListener('pointerdown', event => {
            if (event.button !== 0) return;
            const rect = button.getBoundingClientRect();
            drag = {
                id: event.pointerId,
                startX: event.clientX,
                startY: event.clientY,
                offsetX: event.clientX - rect.left,
                offsetY: event.clientY - rect.top,
                moved: false
            };
            button.setPointerCapture(event.pointerId);
        });

        button.addEventListener('pointermove', event => {
            if (!drag || event.pointerId !== drag.id) return;
            const distance = Math.hypot(event.clientX - drag.startX, event.clientY - drag.startY);
            if (!drag.moved && distance < DRAG_THRESHOLD) return;

            drag.moved = true;
            button.classList.add('dragging');
            // Sigue al puntero sin salirse de la ventana
            const x = Math.min(Math.max(event.clientX - drag.offsetX, 0), window.innerWidth - button.offsetWidth);
            const y = Math.min(Math.max(event.clientY - drag.offsetY, 0), window.innerHeight - button.offsetHeight);
            button.style.cssText = `left: ${x}px; top: ${y}px; right: auto; bottom: auto;`;
        });

        function endDrag(event) {
            if (!drag || event.pointerId !== drag.id) return;
            const { moved } = drag;
            drag = null;
            if (!moved) return;

            button.classList.remove('dragging');
            // Al soltarlo, va a la esquina más cercana
            const rect = button.getBoundingClientRect();
            const vertical = rect.top + rect.height / 2 < window.innerHeight / 2 ? 'top' : 'bottom';
            const horizontal = rect.left + rect.width / 2 < window.innerWidth / 2 ? 'left' : 'right';
            moveToCorner(`${vertical}-${horizontal}`, true);
            ignoreClicksUntil = performance.now() + 400;
        }

        button.addEventListener('pointerup', endDrag);
        button.addEventListener('pointercancel', endDrag);

        button.addEventListener('click', () => {
            if (performance.now() >= ignoreClicksUntil) toggleTheme();
        });

        // Alternativa al arrastre: las flechas llevan el botón a la esquina en esa dirección
        button.addEventListener('keydown', event => {
            const [vertical, horizontal] = root.dataset.toggleCorner.split('-');
            const corner = {
                ArrowUp: `top-${horizontal}`,
                ArrowDown: `bottom-${horizontal}`,
                ArrowLeft: `${vertical}-left`,
                ArrowRight: `${vertical}-right`
            }[event.key];
            if (!corner) return;
            event.preventDefault();
            if (corner !== root.dataset.toggleCorner) moveToCorner(corner, true);
        });
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', setUpButton);
    } else {
        setUpButton();
    }
})();
