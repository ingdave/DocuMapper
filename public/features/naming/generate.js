// Rellena la plantilla con cada fila. Todo ocurre en el equipo del usuario.
import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import { crearEntrada } from '../../shared/zip.js';
import { formatValue, buildFilename } from '../../shared/format.js';

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const escaparRegex = texto => texto.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

// Prepara la plantilla una vez y devuelve una función que crea el documento de una fila
export function crearGenerador(plantilla, { mappings, formats = {} }) {
    const bytes = plantilla instanceof Uint8Array ? plantilla : new Uint8Array(plantilla);
    const etiquetas = Object.entries(mappings).map(([tag, column]) => ({
        tag, column, format: formats[tag] || 'raw',
        regex: new RegExp(`\\{\\s*${escaparRegex(tag.trim())}\\s*\\}`, 'gi')
    }));

    // Método alternativo: reemplazar las etiquetas directamente en el XML
    const rellenarXml = valores => {
        const zip = new PizZip(bytes);
        let xml = zip.file('word/document.xml').asText();
        for (const { tag, regex } of etiquetas) xml = xml.replace(regex, () => String(valores[tag]).trim());
        xml = xml.replace(/\{\s*[a-zA-Z0-9_áéíóúñÁÉÍÓÚÑ]+\s*\}/g, ''); // etiquetas sin conectar
        zip.file('word/document.xml', xml);
        return zip;
    };

    return row => {
        const valores = {};
        for (const { tag, column, format } of etiquetas) valores[tag] = formatValue(row[column], format);

        let zip;
        let usedFallback = false;
        try {
            const doc = new Docxtemplater(new PizZip(bytes), { linebreaks: true, errorLogging: false, nullGetter: () => '' });
            doc.render(valores);
            zip = doc.getZip();
        } catch {
            zip = rellenarXml(valores);
            usedFallback = true;
        }
        return { bytes: zip.generate({ type: 'uint8array', compression: 'DEFLATE' }), usedFallback };
    };
}

const pausa = () => new Promise(resolve => setTimeout(resolve, 0));

// Genera todos los documentos. Cada uno queda como Blob, listo para descargar o meter en el ZIP.
// Si dos filas dan el mismo nombre (sin distinguir mayúsculas), la última reemplaza a la anterior.
export async function generarLote(plantilla, rows, opciones, alAvanzar = () => {}) {
    const generar = crearGenerador(plantilla, opciones);
    const porNombre = new Map();
    const failed = [];
    let alternativos = 0;

    for (let i = 0; i < rows.length; i++) {
        try {
            const { bytes, usedFallback } = generar(rows[i] || {});
            if (usedFallback) alternativos++;
            const nombre = buildFilename(rows[i] || {}, i, opciones);
            porNombre.set(nombre.toLowerCase(), crearEntrada(nombre, bytes, DOCX));
        } catch {
            failed.push(i + 1);
        }
        alAvanzar(i + 1, rows.length);
        await pausa(); // deja respirar a la página entre documentos
    }

    return { files: [...porNombre.values()], failed, alternativos };
}
