// Los cinco pasos del asistente, en orden: su texto y qué feature los atiende.
// guide: lo que dice la barra guía. render: lo que se vuelve a pintar al mostrar el paso.
import { guideExcel } from '../features/data/data.js';
import { guideWord } from '../features/template/template.js';
import { fitWordPages } from '../features/template/preview.js';
import { guideMapping, renderMapping } from '../features/mapping/mapping.js';
import { guideNames, renderNames } from '../features/naming/naming.js';
import { guideDownload, renderResult } from '../features/download/download.js';

// lead: texto bajo el título (opcional)
// info: aviso informativo debajo (opcional). plainInfo: el aviso va sobre fondo blanco
export const STEPS = {
    1: {
        title: 'Carga tus datos', info: 'Elige el Excel con tus datos y cada fila será un documento.', plainInfo: true,
        guide: guideExcel
    },
    2: {
        title: 'Carga tu plantilla', info: 'Revisa que cada una esté en el cuerpo del documento, entre llaves y sin espacios, y si falta alguna, guarda el Word y vuelve a cargarlo.', plainInfo: true,
        guide: guideWord, render: fitWordPages
    },
    3: {
        title: 'Conecta los campos', info: 'Elige qué columna de Excel llena cada etiqueta de Word.', plainInfo: true,
        guide: guideMapping, render: renderMapping
    },
    4: {
        title: 'Nombra y genera', info: 'Decide cómo se llamarán los archivos y revisa los nombres antes de generarlos.', plainInfo: true,
        guide: guideNames, render: renderNames
    },
    5: {
        title: 'Descarga tus documentos', lead: 'Elige el formato y guarda los documentos en tu equipo.',
        guide: guideDownload, render: renderResult
    }
};
