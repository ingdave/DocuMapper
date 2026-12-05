// Ayudas pequeñas que usan varios pasos

// «1 fila», «3 filas»
export const plural = (count, one, many) => `${count} ${count === 1 ? one : many}`;

export const isEmpty = value => value === undefined || value === null || value === '';
