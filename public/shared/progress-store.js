// Avance guardado: copia del trabajo en IndexedDB, solo en este navegador y solo si el usuario
// marcó la casilla opcional del aviso de privacidad. Vence 8 horas después del último cambio.
// Si el navegador no deja guardar (modo privado o datos bloqueados), todo sigue funcionando sin recordar.

// Cambia PROGRESS_SCHEMA si cambia la forma de lo guardado: lo anterior se descarta
export const PROGRESS_SCHEMA = 1;
export const PROGRESS_TTL_MS = 8 * 60 * 60 * 1000;
export const PROGRESS_DB = 'documapper-avance';
const STORE = 'avance';
const KEY = 'actual';

// Lo que se guarda. No incluye los documentos generados: se vuelven a generar en segundos.
export function buildSnapshot({ step, excel, word, mappings, formats, suggested, previewIndex, naming }, now = Date.now()) {
    return {
        schema: PROGRESS_SCHEMA,
        savedAt: now,
        expiresAt: now + PROGRESS_TTL_MS,
        step: Math.min(step, 4),
        excel: excel && { name: excel.name, headers: excel.headers, rows: excel.rows, formats: excel.formats, repeated: excel.repeated },
        word: word && { name: word.name, bytes: word.bytes, tags: word.tags },
        mappings: { ...mappings },
        formats: { ...formats },
        suggested: [...suggested],
        previewIndex,
        naming: { ...naming }
    };
}

// Sirve si es de esta versión, no ha vencido y tiene al menos la hoja de cálculo
export function isUsable(saved, now = Date.now()) {
    return Boolean(saved) && saved.schema === PROGRESS_SCHEMA && saved.expiresAt > now && Boolean(saved.excel);
}

// El paso más avanzado al que se puede volver: lockReason(paso) dice por qué un paso está cerrado
export function reachableStep(savedStep, lockReason) {
    let step = Math.max(1, Math.min(savedStep || 1, 4));
    while (step > 1 && lockReason(step)) step--;
    return step;
}

// ===== IndexedDB =====
// Cada operación abre la base y la cierra al terminar, para que borrarla nunca quede bloqueado
function openDb() {
    return new Promise((resolve, reject) => {
        const request = globalThis.indexedDB.open(PROGRESS_DB, 1);
        request.onupgradeneeded = () => request.result.createObjectStore(STORE);
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
        request.onblocked = () => reject(new Error('IndexedDB bloqueado'));
    });
}

async function withStore(mode, operation) {
    const db = await openDb();
    try {
        return await new Promise((resolve, reject) => {
            const transaction = db.transaction(STORE, mode);
            const request = operation(transaction.objectStore(STORE));
            transaction.oncomplete = () => resolve(request.result);
            transaction.onerror = transaction.onabort = () => reject(transaction.error);
        });
    } finally {
        db.close();
    }
}

export async function saveProgress(snapshot) {
    try {
        await withStore('readwrite', store => store.put(snapshot, KEY));
        return true;
    } catch {
        return false;
    }
}

export async function loadProgress() {
    try {
        return (await withStore('readonly', store => store.get(KEY))) || null;
    } catch {
        return null;
    }
}

// Borra la base completa: IndexedDB queda vacío
export function clearProgress() {
    return new Promise(resolve => {
        try {
            const request = globalThis.indexedDB.deleteDatabase(PROGRESS_DB);
            request.onsuccess = request.onerror = request.onblocked = () => resolve();
        } catch {
            resolve();
        }
    });
}
