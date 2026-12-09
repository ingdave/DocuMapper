// Configuración del servidor. Es el único archivo que lee las variables de entorno.

// Lee .env si existe. Las variables que ya trae el entorno (las de Render, por ejemplo) no se reemplazan
try {
  process.loadEnvFile();
} catch (error) {
  if (error.code !== 'ENOENT') throw error;
}

export const config = {
  port: process.env.PORT || 3000,
  // Tamaño máximo por archivo. Debe coincidir con MAX_FILE_MB en public/shared/files.js
  maxArchivoMb: 25,
  // Versión vigente del aviso de privacidad. Debe coincidir con POLITICA_VERSION en public/shared/consent.js.
  // /api/pdf solo convierte si el navegador envía esta versión en X-Politica-Version.
  politicaVersion: '2026-12-08',
  // Clave de ConvertAPI. Sin ella, la conversión a PDF responde 503.
  convertApiSecret: process.env.CONVERT_API_SECRET,
  // Dirección de ConvertAPI. Las pruebas la cambian por un servidor falso local.
  convertApiUrl: (process.env.CONVERT_API_URL || 'https://v2.convertapi.com').replace(/\/$/, '')
};
