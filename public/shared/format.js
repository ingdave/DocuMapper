// Formato de los valores y nombre de cada archivo. Lo usan la vista previa del paso 3
// y la generación del paso 4. Todo ocurre en el equipo del usuario.
import { isEmpty } from './utils.js';

export const DEFAULT_PREFIX = 'Informe_supervision';
export const MONTHS = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN', 'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC'];

// Formato colombiano: punto para miles y coma para decimales
export function formatValue(value, format) {
    if (isEmpty(value)) return '';
    if (!format || format === 'raw') return String(value);

    const number = typeof value === 'number' ? value : parseFloat(String(value).replace(/[^0-9.\-]/g, ''));
    if (isNaN(number)) return String(value);

    if (format === 'percentage') {
        // 0,25 se muestra como 25,00 %
        const percentage = number < 1 && number > -1 ? number * 100 : number;
        return `${percentage.toFixed(2).replace('.', ',')}%`;
    }

    const [whole, decimals] = Math.abs(number).toFixed(number % 1 !== 0 ? 2 : 0).split('.');
    const grouped = whole.replace(/\B(?=(\d{3})+(?!\d))/g, '.') + (decimals ? `,${decimals}` : '');
    const signed = number < 0 ? `-${grouped}` : grouped;
    return format === 'currency' ? `$ ${signed}` : signed;
}

// Quita los caracteres que no se pueden usar en nombres de archivo
export const cleanPrefix = text => String(text || '').replace(/[\\/:*?"<>|#%]/g, '').replace(/^[.\s]+/, '').trim();

// PREFIJO_MES_valor.docx. index empieza en 0.
export function buildFilename(row, index, { column, prefix, month } = {}) {
    const source = column && row[column] ? row[column] : Object.values(row)[0] || `doc_${index + 1}`;
    const name = String(source).trim()
        .replace(/\s+/g, '_')
        .replace(/[^a-zA-Z0-9áéíóúÁÉÍÓÚñÑ_]/g, '')
        .substring(0, 50);
    return `${cleanPrefix(prefix) || DEFAULT_PREFIX}_${month || MONTHS[new Date().getMonth()]}_${name}.docx`;
}
