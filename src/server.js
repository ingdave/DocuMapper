// Arranque: toma la app ya armada y escucha el puerto
import { app } from './app.js';
import { config } from './config/config.js';

app.listen(config.port, () => {
  console.log(`Servidor ejecutándose en http://localhost:${config.port}`);
});
