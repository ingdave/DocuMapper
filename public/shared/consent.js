// Aceptación del aviso de privacidad (Ley 1581 de 2012). Se guarda solo en este navegador,
// con la versión del aviso y la fecha. Si la versión cambia, se vuelve a pedir.

// Debe coincidir con politicaVersion en src/config/config.js. Cámbiala cuando cambie el texto del aviso.
export const POLITICA_VERSION = '2026-12-08';

const CLAVE = 'documapper-autorizacion';
// Si el navegador no deja guardar (modo privado o datos bloqueados), la aceptación dura mientras la página siga abierta
let enMemoria = null;

function leer() {
    try {
        const guardado = globalThis.localStorage?.getItem(CLAVE);
        if (guardado) return JSON.parse(guardado);
    } catch {}
    return enMemoria;
}

// La aceptación vigente, o null si no hay o es de otra versión del aviso
export function aceptacion() {
    const actual = leer();
    return actual?.version === POLITICA_VERSION ? actual : null;
}

export const hasConsent = () => Boolean(aceptacion());

// guardarAvance: casilla opcional para recordar el trabajo en este navegador (la usa el avance guardado)
export function aceptar({ guardarAvance = false } = {}) {
    const nueva = { version: POLITICA_VERSION, fecha: new Date().toISOString(), guardarAvance: Boolean(guardarAvance) };
    enMemoria = nueva;
    try {
        globalThis.localStorage?.setItem(CLAVE, JSON.stringify(nueva));
    } catch {}
    return nueva;
}

// Cambia solo la casilla del avance guardado; la fecha de aceptación se conserva
export function setGuardarAvance(guardarAvance) {
    const actual = aceptacion();
    if (!actual) return null;
    const nueva = { ...actual, guardarAvance: Boolean(guardarAvance) };
    enMemoria = nueva;
    try {
        globalThis.localStorage?.setItem(CLAVE, JSON.stringify(nueva));
    } catch {}
    return nueva;
}

export const wantsProgressSaved = () => Boolean(aceptacion()?.guardarAvance);

// El titular puede revocar la autorización en cualquier momento
export function retirar() {
    enMemoria = null;
    try {
        globalThis.localStorage?.removeItem(CLAVE);
    } catch {}
}

// La ventana del aviso la registra features/privacy. Hasta entonces, nada se carga.
let pedirAceptacion = () => {};

export function setConsentPrompt(abrirAviso) {
    pedirAceptacion = abrirAviso;
}

// Ejecuta `accion` (cargar un archivo) solo con la aceptación vigente. Si falta, abre el aviso
// y la ejecuta después de aceptar.
export function withConsent(accion) {
    if (hasConsent()) return accion();
    pedirAceptacion(accion);
}

// Cabecera que exige POST /api/pdf
export const consentHeaders = () => {
    const actual = aceptacion();
    return actual ? { 'X-Politica-Version': actual.version } : {};
};
