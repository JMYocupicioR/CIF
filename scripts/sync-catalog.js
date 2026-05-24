/**
 * Sincroniza data/cif_catalog.js desde data/cif_catalog.json.
 * Se ejecuta en el build de Vercel para mantener una sola fuente de verdad.
 */
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const jsonPath = path.join(root, 'data', 'cif_catalog.json');
const jsPath = path.join(root, 'data', 'cif_catalog.js');

const json = fs.readFileSync(jsonPath, 'utf8').trim();
JSON.parse(json); // validar JSON antes de escribir

const output = [
  '// Generado automáticamente en build — no editar manualmente',
  '// Fuente: data/cif_catalog.json',
  'window.CIF_CATALOG = ' + json + ';',
  ''
].join('\n');

fs.writeFileSync(jsPath, output, 'utf8');
console.log('Catálogo CIF sincronizado:', jsPath);
