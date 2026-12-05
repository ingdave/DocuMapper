import express from 'express';
import { asignarId } from './middlewares/request-id.js';
import { cabecerasDeSeguridad } from './middlewares/security-headers.js';
import { archivosEstaticos } from './middlewares/static-files.js';
import { manejarErrores } from './middlewares/error-handler.js';
import { rutasApi } from './routes/index.js';

// Las hojas de cálculo, las plantillas y los documentos se procesan en el navegador.
// El servidor solo entrega la página y convierte a PDF cuando el usuario lo pide.
// Orden: middlewares → rutas → errores.

export const app = express();
app.disable('x-powered-by');

// Sin CORS: la página y la API están en el mismo dominio
app.use(asignarId);
app.use(cabecerasDeSeguridad);
app.use(archivosEstaticos);
app.use('/api', rutasApi);
app.use(manejarErrores);
