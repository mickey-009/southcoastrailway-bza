// Copies the pdf.js worker into /public so the browser can load it as a plain static file.
import { copyFileSync, existsSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const src = join(root, 'node_modules/pdfjs-dist/build/pdf.worker.min.mjs');
const dest = join(root, 'public/pdf.worker.min.mjs');

if (existsSync(src)) {
  copyFileSync(src, dest);
  console.log('Copied pdf.js worker to public/');
} else {
  console.warn('pdfjs-dist worker not found; PDF templates will not work until it is installed.');
}
