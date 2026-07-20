/* Empacota src/app.js (+ docx) e injeta no template src/index.html,
   gerando o aplicativo em arquivo único: dist/LaudoSantosEngenharia.html */
import { build } from 'esbuild';
import { readFileSync, writeFileSync, mkdirSync } from 'fs';
import { fileURLToPath } from 'url';
import path from 'path';

const raiz = path.dirname(path.dirname(fileURLToPath(import.meta.url)));

const res = await build({
  entryPoints: [path.join(raiz, 'src/app.js')],
  bundle: true,
  minify: true,
  format: 'iife',
  platform: 'browser',
  write: false,
  logLevel: 'warning',
});

const js = res.outputFiles[0].text
  .replace(/<\/script>/gi, '<\\/script>'); // não fechar a tag do template

const template = readFileSync(path.join(raiz, 'src/index.html'), 'utf8');
const html = template.replace('/*__BUNDLE__*/', () => js);

mkdirSync(path.join(raiz, 'dist'), { recursive: true });
const saida = path.join(raiz, 'dist/LaudoSantosEngenharia.html');
writeFileSync(saida, html);
console.log('OK ->', saida, '(' + (html.length / 1024).toFixed(0) + ' KB)');
