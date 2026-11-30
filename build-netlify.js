const fs = require('fs');
const path = require('path');

const root = __dirname;
const output = path.join(root, 'dist');
const files = [
  ['index_namoca3.html', 'index.html'],
  ['pedido-namoca.html', 'pedido-namoca.html'],
  ['logo_namoca_new.png', 'logo_namoca_new.png'],
  ['frasco.jpeg', 'frasco.jpeg'],
  ['contenido.jpeg', 'contenido.jpeg']
];

fs.mkdirSync(output, { recursive: true });

files.forEach(function (entry) {
  const source = path.join(root, entry[0]);
  const destination = path.join(output, entry[1]);
  if (!fs.existsSync(source)) {
    throw new Error('Falta el archivo requerido para publicar: ' + entry[0]);
  }
  fs.copyFileSync(source, destination);
});

console.log('Sitio preparado en dist/.');
