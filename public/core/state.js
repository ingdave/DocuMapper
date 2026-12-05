// Estado de la app: una sola fuente de verdad para todos los pasos

function createState() {
    return {
        step: 1,
        busy: null,        // { title, slow }
        error: '',
        excel: null,       // { name, headers, rows, formats, repeated }
        word: null,        // { name, file, bytes, tags, invalid }
        mappings: {},      // etiqueta -> columna
        formats: {},       // etiqueta -> formato
        suggested: new Set(),
        previewIndex: 0,
        result: null,      // { files: [{ nombre, blob, crc, tamano }], failed, downloaded }
        outdated: false    // hubo cambios después de generar
    };
}

// Los demás módulos leen siempre el estado actual: al reiniciar, `state` apunta al objeto nuevo
export let state = createState();

export function resetState() {
    state = createState();
}

export function pendingTags() {
    return state.word ? state.word.tags.filter(tag => !state.mappings[tag]) : [];
}

export function isMapped() {
    return Boolean(state.excel && state.word) && pendingTags().length === 0;
}

// Si algo cambia después de generar, los archivos anteriores ya no corresponden
export function markOutdated() {
    if (state.result) {
        state.result = null;
        state.outdated = true;
    }
}
