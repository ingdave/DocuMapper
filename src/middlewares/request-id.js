import { randomUUID } from 'crypto';

// Un identificador corto por petición, para relacionar los registros sin guardar datos personales
export function asignarId(req, res, next) {
  req.id = randomUUID().slice(0, 8);
  next();
}
