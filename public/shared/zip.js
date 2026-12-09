// ZIP sin compresión armado por partes. Los documentos ya vienen comprimidos (un .docx es un ZIP),
// así que comprimirlos otra vez no ahorra espacio. Cada documento queda como un Blob aparte
// y el ZIP final es un Blob hecho de esas partes: el navegador no tiene que copiar todo en memoria.

const TABLA_CRC = Array.from({ length: 256 }, (_, n) => {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    return c >>> 0;
});

export function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) crc = TABLA_CRC[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
}

// Un archivo listo para el ZIP. Se calcula el CRC mientras los bytes están en memoria.
export function crearEntrada(nombre, bytes, tipo = 'application/octet-stream') {
    return { nombre, blob: new Blob([bytes], { type: tipo }), crc: crc32(bytes), tamano: bytes.length };
}

// Fecha y hora en el formato de MS-DOS que usa el ZIP
function fechaDos(fecha) {
    const hora = (fecha.getHours() << 11) | (fecha.getMinutes() << 5) | (fecha.getSeconds() >> 1);
    const dia = ((fecha.getFullYear() - 1980) << 9) | ((fecha.getMonth() + 1) << 5) | fecha.getDate();
    return { hora, dia };
}

export function crearZip(entradas, fecha = new Date()) {
    const codificador = new TextEncoder();
    const { hora, dia } = fechaDos(fecha);
    const partes = [];
    const central = [];
    let posicion = 0;

    for (const { nombre, blob, crc, tamano } of entradas) {
        const nombreBytes = codificador.encode(nombre);
        const local = new DataView(new ArrayBuffer(30));
        local.setUint32(0, 0x04034b50, true);  // firma
        local.setUint16(4, 20, true);          // versión necesaria
        local.setUint16(6, 0x0800, true);      // nombre en UTF-8
        local.setUint16(8, 0, true);           // sin compresión
        local.setUint16(10, hora, true);
        local.setUint16(12, dia, true);
        local.setUint32(14, crc, true);
        local.setUint32(18, tamano, true);
        local.setUint32(22, tamano, true);
        local.setUint16(26, nombreBytes.length, true);
        partes.push(local, nombreBytes, blob);

        const registro = new DataView(new ArrayBuffer(46));
        registro.setUint32(0, 0x02014b50, true);
        registro.setUint16(4, 20, true);
        registro.setUint16(6, 20, true);
        registro.setUint16(8, 0x0800, true);
        registro.setUint16(10, 0, true);
        registro.setUint16(12, hora, true);
        registro.setUint16(14, dia, true);
        registro.setUint32(16, crc, true);
        registro.setUint32(20, tamano, true);
        registro.setUint32(24, tamano, true);
        registro.setUint16(28, nombreBytes.length, true);
        registro.setUint32(42, posicion, true);
        central.push(registro, nombreBytes);

        posicion += 30 + nombreBytes.length + tamano;
    }

    const tamanoCentral = central.reduce((suma, parte) => suma + parte.byteLength, 0);
    if (entradas.length > 0xffff || posicion + tamanoCentral > 0xffffffff) {
        throw new Error('El ZIP sería demasiado grande, así que genera los documentos en lotes más pequeños.');
    }

    const fin = new DataView(new ArrayBuffer(22));
    fin.setUint32(0, 0x06054b50, true);
    fin.setUint16(8, entradas.length, true);
    fin.setUint16(10, entradas.length, true);
    fin.setUint32(12, tamanoCentral, true);
    fin.setUint32(16, posicion, true);

    return new Blob([...partes, ...central, fin], { type: 'application/zip' });
}
