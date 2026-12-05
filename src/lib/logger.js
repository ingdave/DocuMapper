// Render guarda todo lo que la app escribe en la consola. Por eso los registros
// nunca llevan valores de celdas, nombres de archivo ni mensajes de error:
// solo el evento, conteos, tiempos, el tipo de error y un identificador por petición.

function escribir(salida, req, evento, datos) {
  salida(JSON.stringify({ hora: new Date().toISOString(), peticion: req?.id, evento, ...datos }));
}

// El código (ENOENT, LIMIT_FILE_SIZE...) o la clase del error. El mensaje puede traer rutas o datos.
function tipoDeError(error) {
  if (typeof error?.code === 'string' && /^[A-Z0-9_]+$/.test(error.code)) return error.code;
  return error?.name || 'Error';
}

export function registrar(req, evento, datos = {}) {
  escribir(console.log, req, evento, datos);
}

export function registrarError(req, evento, error) {
  escribir(console.error, req, evento, { tipo: tipoDeError(error) });
}
