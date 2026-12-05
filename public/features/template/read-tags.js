// Busca las etiquetas {Nombre} de una plantilla Word, en el equipo del usuario
import PizZip from 'pizzip';

// Letras (con tildes), números y guiones bajos, sin espacios internos
const ETIQUETA = /\{\s*([a-zA-Z0-9_áéíóúñÁÉÍÓÚÑ]+)\s*\}/g;

const buscar = texto => [...new Set([...texto.matchAll(ETIQUETA)].map(m => m[1]))];

// Word puede partir una etiqueta en varios <w:r>: se quitan las marcas XML y se busca en el texto
export function leerEtiquetas(plantilla) {
    const bytes = plantilla instanceof Uint8Array ? plantilla : new Uint8Array(plantilla);
    try {
        const xml = new PizZip(bytes).file('word/document.xml');
        return xml ? buscar(xml.asText().replace(/<[^>]+>/g, '')) : [];
    } catch {
        // Alternativa: buscar en el archivo completo
        return buscar(new TextDecoder('latin1').decode(bytes).replace(/<[^>]+>/g, ''));
    }
}
